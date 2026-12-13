#!/usr/bin/env python3
"""Create result.json while preserving case_id and the complete original output_contract."""
from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any

from common import SkillError, ensure_distinct_paths, load_json, parse_json_or_string, sha256_file, utc_now, write_json

METADATA_LIST_FIELDS = ("sources", "versions", "changes", "limitations", "uncertainties", "human_review")


def output_file(output_dir: Path, value: str) -> tuple[str, dict[str, Any]]:
    candidate = Path(value)
    resolved = candidate.resolve() if candidate.is_absolute() else (output_dir / candidate).resolve()
    try:
        relative = resolved.relative_to(output_dir)
    except ValueError as exc:
        raise SkillError(f"Delivered file is outside output directory: {resolved}") from exc
    if not resolved.is_file():
        raise SkillError(f"Delivered file not found: {resolved}")
    return relative.as_posix(), {
        "path": relative.as_posix(),
        "bytes": resolved.stat().st_size,
        "sha256": sha256_file(resolved),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--status", required=True, choices=["success", "partial", "missing_input", "failed"])
    parser.add_argument("--primary")
    parser.add_argument("--file", action="append", default=[])
    parser.add_argument("--metadata", help="JSON object with sources/versions/changes/limitations/uncertainties/human_review")
    parser.add_argument("--source", action="append", default=[])
    parser.add_argument("--version", action="append", default=[])
    parser.add_argument("--change", action="append", default=[])
    parser.add_argument("--limitation", action="append", default=[])
    parser.add_argument("--uncertainty", action="append", default=[])
    parser.add_argument("--human-review", action="append", default=[])
    parser.add_argument("--result", required=True)
    args = parser.parse_args()
    try:
        case = load_json(args.case)
        if not isinstance(case, dict) or "case_id" not in case or "output_contract" not in case:
            raise SkillError("case.json must contain case_id and output_contract")
        output_dir = Path(args.output_dir).resolve()
        result_path = Path(args.result).resolve()
        result_path.relative_to(output_dir)
        metadata = load_json(args.metadata) if args.metadata else {}
        if not isinstance(metadata, dict):
            raise SkillError("metadata must be a JSON object")
        if args.status == "success" and not args.primary:
            raise SkillError("Successful delivery requires --primary")
        files: dict[str, dict[str, Any]] = {}
        for value in args.file:
            relative, record = output_file(output_dir, value)
            files[relative] = record
        primary_relative = None
        if args.primary:
            primary_relative, primary_record = output_file(output_dir, args.primary)
            files.setdefault(primary_relative, primary_record)
        ensure_distinct_paths(case=args.case, metadata=args.metadata, result=result_path)
        for relative in files:
            ensure_distinct_paths(result=result_path, delivered=output_dir / relative)
        result: dict[str, Any] = {
            "case_id": case["case_id"],
            "output_contract": copy.deepcopy(case["output_contract"]),
            "status": args.status,
            "primary_file": primary_relative,
            "files": list(files.values()),
            "sources": [],
            "versions": [],
            "changes": [],
            "limitations": [],
            "uncertainties": [],
            "human_review": [],
            "created_at": utc_now(),
        }
        for field in METADATA_LIST_FIELDS:
            values = metadata.get(field, [])
            if not isinstance(values, list):
                raise SkillError(f"metadata.{field} must be an array")
            result[field].extend(values)
        for field, values in (
            ("sources", args.source),
            ("versions", args.version),
            ("changes", args.change),
            ("limitations", args.limitation),
            ("uncertainties", args.uncertainty),
            ("human_review", args.human_review),
        ):
            result[field].extend(parse_json_or_string(value) for value in values)
        for key, value in metadata.items():
            if key not in METADATA_LIST_FIELDS and key not in result:
                result[key] = value
        write_json(result_path, result)
        verified = load_json(result_path)
        if (
            verified["case_id"] != case["case_id"]
            or verified["output_contract"] != case["output_contract"]
            or verified["status"] != args.status
        ):
            raise SkillError("Post-write contract/status preservation check failed")
        print(json.dumps({"status": args.status, "result": str(result_path), "files": len(files)}, ensure_ascii=False))
        return 0
    except (SkillError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
