#!/usr/bin/env python3
"""Compare inventories against both the authorized slide scope and exact edit payloads."""
from __future__ import annotations

import argparse
import copy
import json
import math
import sys
from pathlib import Path
from typing import Any

from common import SkillError, ensure_distinct_paths, ensure_new_file, load_json, write_json

OPERATION_FIELDS = {
    "set_text": {"text", "paragraphs", "xml_sha256"},
    "replace_text": {"text", "paragraphs", "xml_sha256"},
    "set_table_cell": {"table", "xml_sha256"},
    "replace_chart_data": {"chart", "xml_sha256"},
}


def shape_changes(before: list[dict[str, Any]], after: list[dict[str, Any]]) -> dict[str, Any]:
    before_map = {item["object_path"]: item for item in before}
    after_map = {item["object_path"]: item for item in after}
    added = sorted(after_map.keys() - before_map.keys())
    removed = sorted(before_map.keys() - after_map.keys())
    changed = []
    for object_path in sorted(before_map.keys() & after_map.keys()):
        old, new = before_map[object_path], after_map[object_path]
        fields = [
            key
            for key in set(old) | set(new)
            if key != "semantic_sha256" and old.get(key) != new.get(key)
        ]
        if fields:
            changed.append({"object_path": object_path, "shape_id": old.get("shape_id"), "fields": sorted(fields)})
    return {"added": added, "removed": removed, "changed": changed}


def finite_numbers(values: Any) -> list[float]:
    if not isinstance(values, list):
        raise SkillError(f"Chart values must be an array: {values!r}")
    converted = []
    for value in values:
        number = float(value)
        if not math.isfinite(number):
            raise SkillError(f"Non-finite chart value: {value!r}")
        converted.append(number)
    return converted


def validate_chart_payload(old: dict[str, Any], new: dict[str, Any], operation: dict[str, Any]) -> list[str]:
    errors = []
    dynamic = {"categories", "series", "xml_sha256", "embedded_workbook_sha256", "embedded_workbook_error"}
    for key in set(old) | set(new):
        if key not in dynamic and old.get(key) != new.get(key):
            errors.append(f"unauthorized chart property {key}")
    expected_categories = [str(value) for value in operation.get("categories", [])]
    if new.get("categories") != expected_categories:
        errors.append("actual chart categories do not match the operation")
    series_specs = operation.get("series", [])
    actual_series = new.get("series", [])
    if len(actual_series) != len(series_specs):
        errors.append("actual chart series count does not match the operation")
    for index, (expected, actual) in enumerate(zip(series_specs, actual_series)):
        if actual.get("name") != str(expected.get("name")):
            errors.append(f"series {index} name differs from the operation")
        if actual.get("number_format") != expected.get("number_format"):
            errors.append(f"series {index} number_format differs from the operation")
        try:
            if finite_numbers(actual.get("values")) != finite_numbers(expected.get("values")):
                errors.append(f"series {index} values differ from the operation")
            if "value_tokens" in actual and finite_numbers(actual["value_tokens"]) != finite_numbers(expected.get("values")):
                errors.append(f"series {index} cached value tokens differ from the operation")
        except (SkillError, TypeError, ValueError) as exc:
            errors.append(f"series {index} has invalid numeric values: {exc}")
    return errors


def validate_shape_payload(
    old: dict[str, Any], new: dict[str, Any], operations: list[dict[str, Any]]
) -> list[str]:
    """Apply planned text/table operations to inventory data and require exact final content."""
    errors = []
    expected_text = old.get("text")
    expected_table = copy.deepcopy(old.get("table"))
    text_used = False
    table_used = False
    chart_operation = None
    for operation in operations:
        op = operation.get("op")
        if op == "set_text":
            text_used = True
            expected_text = str(operation.get("text", ""))
        elif op == "replace_text":
            text_used = True
            old_token = operation.get("old")
            new_token = operation.get("new")
            if not old_token or new_token is None or expected_text is None:
                errors.append("invalid replace_text payload or non-text target")
                continue
            occurrences = expected_text.count(old_token)
            required = 1 if not operation.get("all_occurrences") else max(occurrences, 1)
            if occurrences != required:
                errors.append(f"replace_text occurrence mismatch in inventory: required {required}, found {occurrences}")
                continue
            expected_text = expected_text.replace(old_token, str(new_token))
        elif op == "set_table_cell":
            table_used = True
            row, column = operation.get("row"), operation.get("column")
            try:
                expected_table[row - 1][column - 1] = str(operation.get("text", ""))
            except (IndexError, TypeError):
                errors.append(f"table cell out of range in operation: {row}, {column}")
        elif op == "replace_chart_data":
            chart_operation = operation
        else:
            errors.append(f"unsupported operation {op!r}")
    if text_used and new.get("text") != expected_text:
        errors.append("actual text does not match the sequential text operations")
    if table_used and new.get("table") != expected_table:
        errors.append("actual table differs outside the authorized cell(s) or from the requested value")
    if chart_operation is not None:
        if "chart" not in old or "chart" not in new:
            errors.append("replace_chart_data target is not a chart in both inventories")
        else:
            errors.extend(validate_chart_payload(old["chart"], new["chart"], chart_operation))
    return errors


def compare(
    before: dict[str, Any], after: dict[str, Any], allowed_slides: set[int], plan: dict[str, Any] | None = None
) -> dict[str, Any]:
    planned_shapes: dict[int, dict[int, list[dict[str, Any]]]] = {}
    planned_notes: dict[int, list[dict[str, Any]]] = {}
    if plan is not None:
        for operation in plan.get("changes", []):
            slide_index = operation["slide"]
            if operation.get("op") == "set_notes":
                planned_notes.setdefault(slide_index, []).append(operation)
            else:
                planned_shapes.setdefault(slide_index, {}).setdefault(operation["shape_id"], []).append(operation)
    result: dict[str, Any] = {
        "schema_version": 1,
        "allowed_slides": sorted(allowed_slides),
        "before_sha256": before.get("source_sha256"),
        "after_sha256": after.get("source_sha256"),
        "slides": [],
        "errors": [],
    }
    if before.get("slide_count") != after.get("slide_count"):
        result["errors"].append("Slide count changed")
    before_ids = [slide["slide_id"] for slide in before.get("slides", [])]
    after_ids = [slide["slide_id"] for slide in after.get("slides", [])]
    if before_ids != after_ids:
        result["errors"].append("Slide IDs or order changed")
    for key in ("slide_width_emu", "slide_height_emu", "masters"):
        if before.get(key) != after.get(key):
            result["errors"].append(f"Presentation-level property changed: {key}")
    for old, new in zip(before.get("slides", []), after.get("slides", [])):
        index = old["slide_index"]
        objects = shape_changes(old["shapes"], new["shapes"])
        changed_fields = [
            key
            for key in ("slide_id", "layout", "role", "notes", "references", "slide_auxiliary")
            if old.get(key) != new.get(key)
        ]
        changed = bool(objects["added"] or objects["removed"] or objects["changed"] or changed_fields)
        if index in allowed_slides and changed and plan is None:
            result["errors"].append(f"Slide {index}: an edit plan is required to authorize object-level changes")
        if plan is not None:
            before_by_id = {shape["shape_id"]: shape for shape in old["shapes"]}
            after_by_id = {shape["shape_id"]: shape for shape in new["shapes"]}
            for shape_id, operations in planned_shapes.get(index, {}).items():
                if shape_id not in before_by_id or shape_id not in after_by_id:
                    result["errors"].append(f"Slide {index} shape {shape_id}: planned target is missing")
                    continue
                for message in validate_shape_payload(before_by_id[shape_id], after_by_id[shape_id], operations):
                    result["errors"].append(f"Slide {index} shape {shape_id}: {message}")
            if index in planned_notes:
                expected_notes = str(planned_notes[index][-1].get("text", ""))
                if new.get("notes") != expected_notes:
                    result["errors"].append(f"Slide {index}: actual notes do not match the final set_notes payload")
        if index in allowed_slides and changed and plan is not None:
            if objects["added"] or objects["removed"]:
                result["errors"].append(f"Slide {index}: plan does not permit added/removed objects")
            for object_change in objects["changed"]:
                shape_id = object_change["shape_id"]
                operations = planned_shapes.get(index, {}).get(shape_id, [])
                if not operations:
                    result["errors"].append(f"Slide {index} shape {shape_id}: change is not in the edit plan")
                    continue
                permitted_fields = set().union(
                    *(OPERATION_FIELDS.get(operation.get("op"), set()) for operation in operations)
                )
                unexpected_fields = set(object_change["fields"]) - permitted_fields
                if unexpected_fields:
                    result["errors"].append(
                        f"Slide {index} shape {shape_id}: unauthorized fields {sorted(unexpected_fields)}"
                    )
            for field in changed_fields:
                if field == "notes" and index in planned_notes:
                    continue
                if field == "references" and (
                    index in planned_notes
                    or any(
                        operation.get("op") in {"set_text", "replace_text"}
                        for operations in planned_shapes.get(index, {}).values()
                        for operation in operations
                    )
                ):
                    continue
                result["errors"].append(f"Slide {index}: unauthorized page-level field {field}")
        slide_result = {
            "slide_index": index,
            "slide_id": old["slide_id"],
            "authorized": index in allowed_slides,
            "changed": changed,
            "changed_fields": changed_fields,
            "objects": objects,
        }
        if changed and index not in allowed_slides:
            slide_result["status"] = "unauthorized_change"
            result["errors"].append(f"Slide {index} changed outside authorized scope")
        elif changed:
            slide_result["status"] = "authorized_change"
        else:
            slide_result["status"] = "unchanged"
        result["slides"].append(slide_result)
    result["status"] = "passed" if not result["errors"] else "failed"
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--before", required=True)
    parser.add_argument("--after", required=True)
    parser.add_argument("--allowed-slides", type=int, nargs="+", required=True)
    parser.add_argument("--plan", help="Edit plan used to authorize individual objects and operations")
    parser.add_argument("--output", required=True)
    args = parser.parse_args()
    try:
        ensure_distinct_paths(before=args.before, after=args.after, plan=args.plan, output=args.output)
        ensure_new_file(args.output)
        allowed = set(args.allowed_slides)
        if any(index < 1 for index in allowed):
            raise SkillError("allowed-slides uses one-based positive indices")
        plan = load_json(args.plan) if args.plan else None
        result = compare(load_json(args.before), load_json(args.after), allowed, plan)
        write_json(args.output, result)
        print(json.dumps({"status": result["status"], "errors": result["errors"], "output": args.output}, ensure_ascii=False))
        return 0 if result["status"] == "passed" else 3
    except SkillError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
