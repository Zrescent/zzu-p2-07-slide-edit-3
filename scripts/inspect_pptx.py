#!/usr/bin/env python3
"""Inventory slide objects, chart data, notes, references, masters and layouts."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any, Iterable

from lxml import etree
from pptx import Presentation
from pptx import __version__ as pptx_version
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

from common import SkillError, ensure_distinct_paths, ensure_new_file, sha256_file, write_json

REFERENCE_RE = re.compile(
    r"(?:\[\d+(?:\s*[-,–]\s*\d+)*\]|doi\s*:|https?://|参考文献|references?)",
    re.IGNORECASE,
)


def canonical_xml_hash(element: Any) -> str:
    payload = etree.tostring(element, method="c14n", with_comments=False)
    return hashlib.sha256(payload).hexdigest()


def category_labels(categories: Iterable[Any]) -> list[str]:
    labels: list[str] = []
    for category in categories:
        label = getattr(category, "label", None)
        labels.append("" if label is None else str(label))
    return labels


def chart_inventory(chart: Any) -> dict[str, Any]:
    result: dict[str, Any] = {
        "chart_type": str(chart.chart_type),
        "has_title": bool(chart.has_title),
        "series": [],
        "xml_sha256": canonical_xml_hash(chart.element),
    }
    if chart.has_title:
        result["title"] = chart.chart_title.text_frame.text
    result["axis_titles"] = {}
    for axis_name in ("category_axis", "value_axis"):
        try:
            axis = getattr(chart, axis_name)
            if axis.has_title:
                result["axis_titles"][axis_name] = axis.axis_title.text_frame.text
        except (ValueError, AttributeError):
            continue
    try:
        result["categories"] = category_labels(chart.plots[0].categories)
    except (IndexError, AttributeError, TypeError, ValueError) as exc:
        result["categories_error"] = str(exc)
        result["categories"] = []
    for series in chart.series:
        # python-pptx 1.0.2 exposes series formatting, but not the cached
        # numeric format as a public Series.number_format property.
        format_nodes = series._element.xpath(".//c:numCache/c:formatCode | .//c:numLit/c:formatCode")
        number_format = format_nodes[0].text if format_nodes else getattr(series, "number_format", None)
        value_nodes = series._element.xpath(".//c:numCache/c:pt/c:v | .//c:numLit/c:pt/c:v")
        result["series"].append(
            {
                "name": str(series.name),
                "values": list(series.values),
                "value_tokens": [node.text for node in value_nodes],
                "number_format": number_format,
            }
        )
    try:
        workbook = chart.part.chart_workbook.xlsx_part
        result["embedded_workbook_sha256"] = (
            hashlib.sha256(workbook.blob).hexdigest() if workbook is not None else None
        )
    except (AttributeError, ValueError) as exc:
        result["embedded_workbook_error"] = str(exc)
    return result


def iter_shapes(shapes: Iterable[Any], prefix: str = "") -> Iterable[tuple[str, Any]]:
    for shape in shapes:
        path = f"{prefix}{shape.shape_id}"
        yield path, shape
        if shape.shape_type == 6:  # GROUP
            yield from iter_shapes(shape.shapes, prefix=path + "/")


def shape_inventory(shape: Any, object_path: str) -> dict[str, Any]:
    item: dict[str, Any] = {
        "object_path": object_path,
        "shape_id": shape.shape_id,
        "name": shape.name,
        "shape_type": str(shape.shape_type),
        "left_emu": shape.left,
        "top_emu": shape.top,
        "width_emu": shape.width,
        "height_emu": shape.height,
        "rotation": shape.rotation,
        "xml_sha256": canonical_xml_hash(shape.element),
    }
    if shape.is_placeholder:
        item["placeholder"] = {
            "idx": shape.placeholder_format.idx,
            "type": str(shape.placeholder_format.type),
        }
    if getattr(shape, "has_text_frame", False):
        item["text"] = shape.text
        item["paragraphs"] = [paragraph.text for paragraph in shape.text_frame.paragraphs]
    if getattr(shape, "has_table", False):
        item["table"] = [
            [cell.text for cell in row.cells] for row in shape.table.rows
        ]
    if getattr(shape, "has_chart", False):
        item["chart"] = chart_inventory(shape.chart)
    return item


def slide_role(slide: Any, shapes: list[dict[str, Any]], index: int) -> str:
    layout = slide.slide_layout.name.lower()
    text = "\n".join(item.get("text", "") for item in shapes)
    if REFERENCE_RE.search(text) and ("参考文献" in text or "references" in text.lower()):
        return "references"
    if any("chart" in item for item in shapes):
        return "evidence-chart"
    if "section" in layout:
        return "section"
    if index == 1 or layout in {"title slide", "title"}:
        return "title"
    return "content"


def build_inventory(prs: Any, source: str | Path) -> dict[str, Any]:
    slides: list[dict[str, Any]] = []
    for index, slide in enumerate(prs.slides, start=1):
        shapes = [shape_inventory(shape, path) for path, shape in iter_shapes(slide.shapes)]
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text
        references = []
        for item in shapes:
            for line in item.get("text", "").splitlines():
                if REFERENCE_RE.search(line):
                    references.append({"shape_id": item["shape_id"], "text": line})
        for line in notes.splitlines():
            if REFERENCE_RE.search(line):
                references.append({"shape_id": None, "text": line})
        auxiliary: dict[str, Any] = {}
        for child in slide.element:
            local_name = etree.QName(child).localname
            if local_name == "cSld":
                auxiliary["cSld_attributes"] = dict(child.attrib)
                for nested in child:
                    if etree.QName(nested).localname == "bg":
                        auxiliary["background_xml_sha256"] = canonical_xml_hash(nested)
            else:
                auxiliary[f"{local_name}_xml_sha256"] = canonical_xml_hash(child)
        slide_item = {
            "slide_index": index,
            "slide_id": slide.slide_id,
            "layout": slide.slide_layout.name,
            "role": slide_role(slide, shapes, index),
            "shapes": shapes,
            "notes": notes,
            "references": references,
            "slide_auxiliary": auxiliary,
            "slide_xml_sha256": canonical_xml_hash(slide.element),
        }
        fingerprint_payload = json.dumps(slide_item, ensure_ascii=False, sort_keys=True, default=str)
        slide_item["semantic_sha256"] = hashlib.sha256(fingerprint_payload.encode("utf-8")).hexdigest()
        slides.append(slide_item)
    masters = []
    for master_index, master in enumerate(prs.slide_masters, start=1):
        try:
            theme_part = master.part.part_related_by(RT.THEME)
            theme_hash = canonical_xml_hash(theme_part.element)
        except (KeyError, AttributeError):
            theme_hash = None
        masters.append(
            {
                "master_index": master_index,
                "name": master.name,
                "xml_sha256": canonical_xml_hash(master.element),
                "theme_xml_sha256": theme_hash,
                "layouts": [
                    {
                        "name": layout.name,
                        "partname": str(layout.part.partname),
                        "xml_sha256": canonical_xml_hash(layout.element),
                    }
                    for layout in master.slide_layouts
                ],
            }
        )
    return {
        "schema_version": 1,
        "source": str(Path(source).resolve()),
        "source_sha256": sha256_file(source),
        "python_pptx_version": pptx_version,
        "slide_width_emu": prs.slide_width,
        "slide_height_emu": prs.slide_height,
        "slide_count": len(prs.slides),
        "masters": masters,
        "slides": slides,
    }


def inspect_file(source: str | Path) -> dict[str, Any]:
    path = Path(source).resolve()
    if not path.is_file():
        raise SkillError(f"Presentation not found: {path}")
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        raise SkillError(f"Cannot open presentation {path}: {exc}") from exc
    return build_inventory(prs, path)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()
    try:
        ensure_distinct_paths(input=args.input, output=args.output)
        ensure_new_file(args.output)
        inventory = inspect_file(args.input)
        write_json(args.output, inventory)
        print(json.dumps({"status": "success", "output": args.output, "slides": inventory["slide_count"]}, ensure_ascii=False))
        return 0
    except SkillError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
