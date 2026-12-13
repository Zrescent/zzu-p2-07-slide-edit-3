#!/usr/bin/env python3
"""Apply a scoped, transactional edit plan to an existing PPTX without overwriting history."""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import tempfile
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData

from common import (
    SkillError,
    assert_version_available,
    commit_version,
    ensure_distinct_paths,
    ensure_new_file,
    load_json,
    sha256_file,
)
from compare_pptx import compare as compare_inventories
from inspect_pptx import chart_inventory, inspect_file, iter_shapes

CITATION_RE = re.compile(r"\[\d+(?:\s*[-,–]\s*\d+)*\]")
FIGURE_RE = re.compile(r"(?:图|表|Fig\.?|Figure|Table)\s*\d+(?:[-.]\d+)?", re.IGNORECASE)
NUMBER_RE = re.compile(
    r"(?<![\w.])-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?"
    r"(?:\s?(?:%|‰|ppm|ppb|ms|s|min|h|Hz|kHz|MHz|GHz|eV|keV|MeV|GeV|"
    r"mV|V|mA|A|nM|μM|µM|mM|M|nm|μm|µm|mm|cm|m|km|ng|μg|µg|mg|g|kg|"
    r"mL|L|K|kPa|MPa|Pa|bar))?(?![\w.])",
    re.IGNORECASE,
)


def find_shape(slide: Any, shape_id: int) -> Any:
    matches = [shape for _, shape in iter_shapes(slide.shapes) if shape.shape_id == shape_id]
    if len(matches) != 1:
        raise SkillError(f"Slide {slide.slide_id}: shape_id {shape_id} matches {len(matches)} objects")
    return matches[0]


def selected_slide(prs: Any, slide_index: int) -> Any:
    if not isinstance(slide_index, int) or isinstance(slide_index, bool):
        raise SkillError(f"Invalid slide index: {slide_index!r}")
    if slide_index < 1 or slide_index > len(prs.slides):
        raise SkillError(f"Slide index out of range: {slide_index}")
    return prs.slides[slide_index - 1]


def set_text(shape: Any, operation: dict[str, Any]) -> None:
    if not getattr(shape, "has_text_frame", False):
        raise SkillError(f"Shape {shape.shape_id} has no editable text frame")
    expected = operation.get("expected_text")
    if expected is not None and shape.text != expected:
        raise SkillError(f"Shape {shape.shape_id} expected_text does not match the original")
    if "text" not in operation:
        raise SkillError("set_text requires text")
    shape.text = str(operation["text"])
    shape.text_frame.word_wrap = True


def replace_text(shape: Any, operation: dict[str, Any]) -> None:
    if not getattr(shape, "has_text_frame", False):
        raise SkillError(f"Shape {shape.shape_id} has no editable text frame")
    old = operation.get("old")
    new = operation.get("new")
    if not old or new is None:
        raise SkillError("replace_text requires non-empty old and a new value")
    expected = operation.get("expected_text")
    if expected is not None and shape.text != expected:
        raise SkillError(f"Shape {shape.shape_id} expected_text does not match the original")
    occurrences = shape.text.count(old)
    required = 1 if not operation.get("all_occurrences") else max(occurrences, 1)
    if occurrences != required:
        raise SkillError(f"Shape {shape.shape_id}: expected {required} occurrence(s) of {old!r}, found {occurrences}")
    replaced = 0
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run_occurrences = run.text.count(old)
            if run_occurrences:
                run.text = run.text.replace(old, str(new))
                replaced += run_occurrences
    if replaced != occurrences:
        raise SkillError(
            f"Shape {shape.shape_id}: text spans multiple runs; use set_text with expected_text to avoid partial formatting changes"
        )


def set_table_cell(shape: Any, operation: dict[str, Any]) -> None:
    if not getattr(shape, "has_table", False):
        raise SkillError(f"Shape {shape.shape_id} is not a table")
    row, column = operation.get("row"), operation.get("column")
    if not isinstance(row, int) or not isinstance(column, int) or row < 1 or column < 1:
        raise SkillError("set_table_cell uses one-based positive row and column")
    try:
        cell = shape.table.cell(row - 1, column - 1)
    except IndexError as exc:
        raise SkillError(f"Table cell out of range: {row}, {column}") from exc
    if operation.get("expected_text") is not None and cell.text != operation["expected_text"]:
        raise SkillError(f"Table cell {row},{column} expected_text does not match")
    cell.text = str(operation.get("text", ""))


def replace_chart_data(shape: Any, operation: dict[str, Any]) -> None:
    if not getattr(shape, "has_chart", False):
        raise SkillError(f"Shape {shape.shape_id} is not a chart")
    chart = shape.chart
    chart_type = str(chart.chart_type).upper()
    if "SCATTER" in chart_type or "BUBBLE" in chart_type:
        raise SkillError("XY/scatter/bubble replacement is rejected; use category charts or a reviewed manual edit")
    categories = operation.get("categories")
    series_specs = operation.get("series")
    if not isinstance(categories, list) or not categories:
        raise SkillError("replace_chart_data categories must be a non-empty array")
    if not isinstance(series_specs, list) or not series_specs:
        raise SkillError("replace_chart_data series must be a non-empty array")
    before = chart_inventory(chart)
    new_formats = [series.get("number_format") for series in series_specs]
    if any(not value for value in new_formats):
        raise SkillError("Every replacement chart series requires explicit number_format")
    old_formats = [series.get("number_format") for series in before["series"]]
    if not operation.get("allow_number_format_change", False) and new_formats != old_formats:
        raise SkillError(f"Chart number formats changed without permission: {old_formats} -> {new_formats}")
    data = CategoryChartData()
    data.categories = categories
    for series in series_specs:
        values = series.get("values")
        if not isinstance(values, list) or len(values) != len(categories):
            raise SkillError(f"Series {series.get('name')!r} values must match categories length")
        converted = []
        for value in values:
            if isinstance(value, bool):
                raise SkillError("Boolean chart values are not allowed")
            try:
                number = float(value)
            except (TypeError, ValueError) as exc:
                raise SkillError(f"Invalid chart value {value!r}") from exc
            if not math.isfinite(number):
                raise SkillError(f"Non-finite chart value {value!r}")
            converted.append(number)
        data.add_series(str(series["name"]), converted, series["number_format"])
    chart.replace_data(data)


def scoped_texts(inventory_slide: dict[str, Any]) -> dict[str, str]:
    """Keep visible text separate by object so token swaps cannot cancel out globally."""
    texts = {"notes": inventory_slide.get("notes", "")}
    for shape in inventory_slide["shapes"]:
        parts = [shape.get("text", "")]
        for row in shape.get("table", []):
            parts.extend(row)
        if "chart" in shape:
            chart = shape["chart"]
            parts.append(chart.get("title", ""))
            parts.extend(chart.get("axis_titles", {}).values())
            parts.extend(chart.get("categories", []))
            parts.extend(series.get("name", "") for series in chart.get("series", []))
        texts[f"shape:{shape['object_path']}"] = "\n".join(parts)
    return texts


def token_key(slide_index: int, scope: str, token: str) -> str:
    return json.dumps([slide_index, scope, token], ensure_ascii=False, separators=(",", ":"))


def canonical_chart_value(value: Any) -> str:
    try:
        number = Decimal(str(value))
    except (InvalidOperation, ValueError) as exc:
        raise SkillError(f"Invalid chart value token: {value!r}") from exc
    if not number.is_finite():
        raise SkillError(f"Non-finite chart value token: {value!r}")
    normalized = number.normalize()
    return str(normalized) if normalized else "0"


def protected_tokens(inventory: dict[str, Any], preserve: dict[str, Any]) -> dict[str, Counter]:
    categories = {name: Counter() for name in ("number", "figure", "citation", "term", "unit", "chart_value")}
    for slide in inventory["slides"]:
        slide_index = slide["slide_index"]
        for scope, text in scoped_texts(slide).items():
            citations = list(CITATION_RE.finditer(text))
            figures = list(FIGURE_RE.finditer(text))
            if preserve.get("citations", True):
                categories["citation"].update(
                    token_key(slide_index, scope, match.group(0)) for match in citations
                )
            if preserve.get("figure_labels", True):
                categories["figure"].update(token_key(slide_index, scope, match.group(0)) for match in figures)
            masked = list(text)
            for match in citations + figures:
                masked[match.start() : match.end()] = " " * (match.end() - match.start())
            if preserve.get("numeric_tokens", True):
                categories["number"].update(
                    token_key(slide_index, scope, match.group(0))
                    for match in NUMBER_RE.finditer("".join(masked))
                )
            for term in preserve.get("terms", []):
                categories["term"][token_key(slide_index, scope, term)] += text.count(term)
            for unit in preserve.get("units", []):
                categories["unit"][token_key(slide_index, scope, unit)] += len(
                    re.findall(re.escape(unit), text, re.IGNORECASE)
                )
        for shape in slide["shapes"]:
            for series_index, series in enumerate(shape.get("chart", {}).get("series", [])):
                scope = f"shape:{shape['object_path']}:series:{series_index}"
                categories["chart_value"].update(
                    token_key(slide_index, scope, canonical_chart_value(token))
                    for token in series.get("value_tokens", [])
                )
    return categories


def decode_token_key(key: str) -> tuple[int, str, str]:
    slide_index, scope, token = json.loads(key)
    return slide_index, scope, token


def check_preservation(before: dict[str, Any], after: dict[str, Any], plan: dict[str, Any]) -> dict[str, Any]:
    preserve = plan.get("preserve", {})
    before_tokens = protected_tokens(before, preserve)
    after_tokens = protected_tokens(after, preserve)
    allowed_changes = []
    for change in plan.get("allow_token_changes", []):
        kind = change.get("kind", "number")
        old, new = change.get("old"), change.get("new")
        if kind not in before_tokens or not old or new is None or not change.get("reason"):
            raise SkillError(f"Invalid allow_token_changes entry: {change}")
        if kind == "chart_value":
            old, new = canonical_chart_value(old), canonical_chart_value(new)
        count = change.get("count", 1)
        if not isinstance(count, int) or isinstance(count, bool) or count < 1:
            raise SkillError(f"Allowed token change count must be a positive integer: {change}")
        matches = []
        for key, occurrences in before_tokens[kind].items():
            slide_index, scope, token = decode_token_key(key)
            if token != old or occurrences < 1:
                continue
            if change.get("slide") is not None and change["slide"] != slide_index:
                continue
            if change.get("shape_id") is not None:
                scope_path = scope.split(":", 2)[1] if scope.startswith("shape:") else ""
                if scope_path.split("/")[-1] != str(change["shape_id"]):
                    continue
            matches.append((key, occurrences))
        available = sum(occurrences for _, occurrences in matches)
        if available < count:
            raise SkillError(f"Allowed original token does not occur {count} time(s) in scope: {kind} {old!r}")
        if count < available and len(matches) != 1:
            raise SkillError(
                f"Partial token replacement is ambiguous across {len(matches)} objects; add slide/shape_id: {change}"
            )
        remaining = count
        for old_key, occurrences in matches:
            if remaining == 0:
                break
            slide_index, scope, _ = decode_token_key(old_key)
            allocated = occurrences if count == available else min(occurrences, remaining)
            before_tokens[kind][old_key] -= allocated
            before_tokens[kind][token_key(slide_index, scope, new)] += allocated
            remaining -= allocated
        allowed_changes.append(change)
    differences = {}
    for kind in before_tokens:
        if before_tokens[kind] != after_tokens[kind]:
            differences[kind] = {
                "expected_after_allowed_changes": dict(before_tokens[kind]),
                "actual": dict(after_tokens[kind]),
            }
    if differences:
        raise SkillError("Protected scoped token check failed: " + json.dumps(differences, ensure_ascii=False))
    return {"status": "passed", "scope": "slide and object", "allowed_token_changes": allowed_changes}


def apply_plan(source: Path, plan_path: Path, output: Path, record_path: Path) -> dict[str, Any]:
    plan = load_json(plan_path)
    if not isinstance(plan, dict):
        raise SkillError("Edit plan must be a JSON object")
    for key in ("version_id", "parent_version", "base_sha256", "allowed_slides", "changes"):
        if key not in plan:
            raise SkillError(f"Edit plan missing required field: {key}")
    assert_version_available(output, str(plan["version_id"]))
    actual_hash = sha256_file(source)
    if actual_hash != plan["base_sha256"]:
        raise SkillError(f"Base SHA-256 mismatch: expected {plan['base_sha256']}, actual {actual_hash}")
    if source == output:
        raise SkillError("Input and output must differ; history is immutable")
    allowed = plan["allowed_slides"]
    if not isinstance(allowed, list) or not allowed or len(set(allowed)) != len(allowed):
        raise SkillError("allowed_slides must be a non-empty array of unique slide indices")
    changes = plan["changes"]
    if not isinstance(changes, list) or not changes:
        raise SkillError("changes must be a non-empty array")
    operation_slides = {operation.get("slide") for operation in changes}
    if operation_slides != set(allowed):
        raise SkillError(f"allowed_slides must exactly match operation slides: {allowed} vs {sorted(operation_slides, key=str)}")
    before = inspect_file(source)
    prs = Presentation(str(source))
    executed = []
    for operation in changes:
        if not operation.get("reason"):
            raise SkillError(f"Every operation requires a reason: {operation}")
        slide_index = operation["slide"]
        slide = selected_slide(prs, slide_index)
        op = operation.get("op")
        if op == "set_notes":
            if "text" not in operation:
                raise SkillError("set_notes requires text")
            slide.notes_slide.notes_text_frame.text = str(operation["text"])
            target_id = None
        else:
            if not isinstance(operation.get("shape_id"), int):
                raise SkillError(f"Operation {op} requires integer shape_id")
            shape = find_shape(slide, operation["shape_id"])
            target_id = shape.shape_id
            if op == "set_text":
                set_text(shape, operation)
            elif op == "replace_text":
                replace_text(shape, operation)
            elif op == "set_table_cell":
                set_table_cell(shape, operation)
            elif op == "replace_chart_data":
                replace_chart_data(shape, operation)
            else:
                raise SkillError(f"Unsupported or unsafe edit operation: {op!r}")
        executed.append(dict(operation, resolved_shape_id=target_id))
    ensure_new_file(output)
    descriptor, temporary = tempfile.mkstemp(prefix=output.name + ".", suffix=".pptx", dir=output.parent)
    os.close(descriptor)
    try:
        prs.save(temporary)
        after = inspect_file(temporary)
        preservation = check_preservation(before, after, plan)
        if before["slide_count"] != after["slide_count"]:
            raise SkillError("Local edit unexpectedly changed slide count")
        before_order = [slide["slide_id"] for slide in before["slides"]]
        after_order = [slide["slide_id"] for slide in after["slides"]]
        if before_order != after_order:
            raise SkillError("Local edit unexpectedly changed slide IDs or order")
        object_review = compare_inventories(before, after, set(allowed), plan)
        if object_review["status"] != "passed":
            raise SkillError("Object-level plan validation failed: " + json.dumps(object_review["errors"], ensure_ascii=False))
        os.replace(temporary, output)
    except Exception:
        Path(temporary).unlink(missing_ok=True)
        raise
    record = {
        "schema_version": 1,
        "version_id": str(plan["version_id"]),
        "parent_version": str(plan["parent_version"]),
        "base_file": str(source),
        "base_sha256": actual_hash,
        "output_file": str(output),
        "output_sha256": sha256_file(output),
        "allowed_slides": allowed,
        "unchanged_slides": [index for index in range(1, before["slide_count"] + 1) if index not in allowed],
        "changes": executed,
        "preservation": preservation,
        "object_review": {"status": object_review["status"], "errors": object_review["errors"]},
        "rollback": str(source),
        "rollback_method": "Open the base_file/rollback PPTX; no historical version is overwritten.",
    }
    commit_version(output, record, record_path)
    return record


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True)
    parser.add_argument("--plan", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--record", required=True)
    args = parser.parse_args()
    try:
        source = Path(args.input).resolve()
        if not source.is_file():
            raise SkillError(f"Input presentation not found: {source}")
        output = ensure_new_file(args.output)
        record_path = ensure_new_file(args.record)
        ensure_distinct_paths(input=source, plan=args.plan, output=output, record=record_path)
        record = apply_plan(source, Path(args.plan).resolve(), output, record_path)
        print(json.dumps({"status": "success", "output": str(output), "record": str(record_path)}, ensure_ascii=False))
        return 0
    except (SkillError, KeyError, TypeError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
