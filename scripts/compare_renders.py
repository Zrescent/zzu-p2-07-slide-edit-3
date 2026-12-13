#!/usr/bin/env python3
"""Measure page-by-page pixel differences and reject visual changes outside authorized pages."""
from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops

from common import SkillError, load_json, sha256_file, write_json


def page_paths(directory: Path) -> list[Path]:
    if not directory.is_dir():
        raise SkillError(f"Preview directory not found: {directory}")
    manifest_path = directory / "render_manifest.json"
    if manifest_path.is_file():
        manifest = load_json(manifest_path)
        pages = manifest.get("pages", [])
        if not pages:
            raise SkillError(f"Preview manifest has no pages: {manifest_path}")
        paths = []
        for position, page in enumerate(pages, start=1):
            if page.get("slide_index") != position:
                raise SkillError(f"Preview manifest page indices are not continuous: {manifest_path}")
            relative = Path(page["file"])
            if relative.is_absolute():
                raise SkillError(f"Preview manifest contains an absolute page path: {relative}")
            resolved = (directory / relative).resolve()
            try:
                resolved.relative_to(directory.resolve())
            except ValueError as exc:
                raise SkillError(f"Preview manifest page escapes its directory: {relative}") from exc
            paths.append(resolved)
        return paths
    paths = sorted(directory.glob("slide-*.png"))
    if not paths:
        raise SkillError(f"Preview directory has no slide PNG files: {directory}")
    return paths


def pixel_difference(before_path: Path, after_path: Path, tolerance: int) -> tuple[float, int, list[int] | None, Image.Image]:
    with Image.open(before_path) as before_source, Image.open(after_path) as after_source:
        before = before_source.convert("RGB")
        after = after_source.convert("RGB")
    if before.size != after.size:
        raise SkillError(f"Render dimensions differ: {before_path} {before.size} vs {after_path} {after.size}")
    difference = ImageChops.difference(before, after)
    channels = [channel.point(lambda value: 255 if value > tolerance else 0) for channel in difference.split()]
    mask = ImageChops.lighter(ImageChops.lighter(channels[0], channels[1]), channels[2])
    changed_pixels = sum(mask.histogram()[1:])
    total_pixels = before.size[0] * before.size[1]
    ratio = changed_pixels / total_pixels
    bbox = mask.getbbox()
    overlay = Image.new("RGB", before.size, (255, 40, 40))
    marked = Image.composite(overlay, before, mask)
    visualization = Image.blend(before, marked, 0.75)
    return ratio, changed_pixels, list(bbox) if bbox else None, visualization


def compare(before_dir: Path, after_dir: Path, allowed: set[int], tolerance: int, max_outside: float, diff_dir: Path) -> dict[str, Any]:
    before_pages = page_paths(before_dir)
    after_pages = page_paths(after_dir)
    result: dict[str, Any] = {
        "schema_version": 1,
        "allowed_slides": sorted(allowed),
        "channel_tolerance": tolerance,
        "max_outside_ratio": max_outside,
        "slides": [],
        "errors": [],
    }
    if len(before_pages) != len(after_pages):
        result["errors"].append(f"Page count differs: {len(before_pages)} vs {len(after_pages)}")
    for index, (before_path, after_path) in enumerate(zip(before_pages, after_pages), start=1):
        if not before_path.is_file() or not after_path.is_file():
            raise SkillError(f"Missing rendered page pair at slide {index}: {before_path}, {after_path}")
        if before_path.resolve() == after_path.resolve():
            raise SkillError(f"Before and after page refer to the same file: {before_path}")
        ratio, pixels, bbox, visualization = pixel_difference(before_path, after_path, tolerance)
        page = {
            "slide_index": index,
            "authorized": index in allowed,
            "changed_pixel_ratio": ratio,
            "changed_pixels": pixels,
            "difference_bbox_px": bbox,
            "before": str(before_path),
            "after": str(after_path),
        }
        if pixels:
            diff_dir.mkdir(parents=True, exist_ok=True)
            diff_path = diff_dir / f"slide-{index:03d}-diff.png"
            visualization.save(diff_path)
            page["diff_file"] = str(diff_path)
            page["diff_sha256"] = sha256_file(diff_path)
        if index not in allowed and pixels:
            page["status"] = "unauthorized_visual_change"
            result["errors"].append(f"Slide {index} has {pixels} changed pixels outside the authorized scope")
        elif pixels:
            page["status"] = "authorized_visual_change" if index in allowed else "within_tolerance"
        else:
            page["status"] = "pixel_identical"
        result["slides"].append(page)
    result["status"] = "passed" if not result["errors"] else "failed"
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--before", required=True)
    parser.add_argument("--after", required=True)
    parser.add_argument("--allowed-slides", type=int, nargs="+", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--diff-dir", required=True)
    parser.add_argument("--channel-tolerance", type=int, default=0)
    parser.add_argument("--max-outside-ratio", type=float, default=0.0)
    args = parser.parse_args()
    try:
        if (
            args.channel_tolerance != 0
            or not math.isfinite(args.max_outside_ratio)
            or args.max_outside_ratio != 0
        ):
            raise SkillError("Verification requires zero channel tolerance and zero outside-page difference")
        result = compare(
            Path(args.before).resolve(),
            Path(args.after).resolve(),
            set(args.allowed_slides),
            args.channel_tolerance,
            args.max_outside_ratio,
            Path(args.diff_dir).resolve(),
        )
        write_json(args.output, result)
        print(json.dumps({"status": result["status"], "errors": result["errors"], "output": args.output}, ensure_ascii=False))
        return 0 if result["status"] == "passed" else 3
    except SkillError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
