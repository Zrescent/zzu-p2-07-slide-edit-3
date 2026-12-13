#!/usr/bin/env python3
"""Build an editable academic deck from a validated JSON specification and real template."""
from __future__ import annotations

import argparse
import json
import math
import os
import sys
import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Inches, Pt

from common import (
    SkillError,
    assert_version_available,
    commit_version,
    ensure_distinct_paths,
    ensure_new_file,
    load_json,
    resolve_input_path,
    sha256_file,
    write_json,
)

CHART_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "area": XL_CHART_TYPE.AREA,
    "radar": XL_CHART_TYPE.RADAR,
}


def numeric_value(value: Any) -> float:
    if isinstance(value, bool):
        raise SkillError("Boolean is not valid chart data")
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise SkillError(f"Non-numeric chart value: {value!r}") from exc
    if not math.isfinite(number):
        raise SkillError(f"Non-finite chart value: {value!r}")
    return number


def remove_template_slides(prs: Any) -> None:
    slide_id_list = prs.slides._sldIdLst
    for slide_id in list(slide_id_list):
        relationship_id = slide_id.rId
        slide_id_list.remove(slide_id)
        prs.part.drop_rel(relationship_id)


def select_layout(prs: Any, name: str) -> Any:
    matches = [layout for layout in prs.slide_layouts if layout.name == name]
    if len(matches) != 1:
        available = [layout.name for layout in prs.slide_layouts]
        raise SkillError(f"Layout {name!r} must match exactly one template layout; available={available}")
    return matches[0]


def set_shape_text(shape: Any, text: str, font_size: float | None = None, font_name: str | None = None) -> None:
    shape.text = text
    if not shape.has_text_frame:
        return
    shape.text_frame.word_wrap = True
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if font_size is not None:
                run.font.size = Pt(font_size)
            if font_name:
                run.font.name = font_name


def add_text(slide: Any, spec: dict[str, Any]) -> Any:
    required = ["left", "top", "width", "height"]
    if any(key not in spec for key in required):
        raise SkillError(f"Text object requires {required}: {spec}")
    shape = slide.shapes.add_textbox(
        Inches(spec["left"]), Inches(spec["top"]), Inches(spec["width"]), Inches(spec["height"])
    )
    shape.name = spec.get("name", "Evidence text")
    set_shape_text(shape, str(spec.get("text", "")), spec.get("font_size"), spec.get("font_name"))
    if spec.get("bold") is not None:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.bold = bool(spec["bold"])
    if spec.get("color"):
        color = str(spec["color"]).lstrip("#")
        if len(color) != 6:
            raise SkillError(f"Text color must be RRGGBB: {color}")
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor.from_string(color.upper())
    return shape


def add_chart(slide: Any, spec: dict[str, Any]) -> Any:
    chart_kind = spec.get("chart_type", "column")
    if chart_kind not in CHART_TYPES:
        raise SkillError(f"Unsupported chart_type {chart_kind!r}; choose {sorted(CHART_TYPES)}")
    categories = spec.get("categories")
    series_specs = spec.get("series")
    if not isinstance(categories, list) or not categories:
        raise SkillError("Chart categories must be a non-empty array")
    if not isinstance(series_specs, list) or not series_specs:
        raise SkillError("Chart series must be a non-empty array")
    data = CategoryChartData()
    data.categories = categories
    for series in series_specs:
        values = series.get("values")
        if not isinstance(values, list) or len(values) != len(categories):
            raise SkillError(f"Series {series.get('name')!r} values must match categories length")
        number_format = series.get("number_format")
        if not number_format:
            raise SkillError("Every generated chart series requires an explicit number_format")
        data.add_series(str(series["name"]), [numeric_value(v) for v in values], number_format)
    frame = slide.shapes.add_chart(
        CHART_TYPES[chart_kind],
        Inches(spec["left"]),
        Inches(spec["top"]),
        Inches(spec["width"]),
        Inches(spec["height"]),
        data,
    )
    frame.name = spec.get("name", "Evidence chart")
    chart = frame.chart
    chart.has_title = bool(spec.get("title"))
    if chart.has_title:
        chart.chart_title.text_frame.text = str(spec["title"])
    chart.has_legend = bool(spec.get("legend", len(series_specs) > 1))
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    for axis_name, title_key in (("category_axis", "x_axis_title"), ("value_axis", "y_axis_title")):
        if spec.get(title_key):
            try:
                axis = getattr(chart, axis_name)
                axis.has_title = True
                axis.axis_title.text_frame.text = str(spec[title_key])
            except (ValueError, AttributeError):
                if chart_kind not in {"pie", "doughnut"}:
                    raise
    return frame


def add_table(slide: Any, spec: dict[str, Any]) -> Any:
    rows = spec.get("rows")
    if not isinstance(rows, list) or not rows or not all(isinstance(row, list) for row in rows):
        raise SkillError("Table rows must be a non-empty rectangular array")
    columns = len(rows[0])
    if columns == 0 or any(len(row) != columns for row in rows):
        raise SkillError("Table rows must have equal non-zero column counts")
    shape = slide.shapes.add_table(
        len(rows), columns, Inches(spec["left"]), Inches(spec["top"]), Inches(spec["width"]), Inches(spec["height"])
    )
    shape.name = spec.get("name", "Evidence table")
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            cell = shape.table.cell(row_index, column_index)
            cell.text = str(value)
            if spec.get("font_size"):
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(spec["font_size"])
    return shape


def add_image(slide: Any, spec: dict[str, Any], base_dir: Path) -> Any:
    image_path = resolve_input_path(spec["path"], base_dir)
    if not image_path.is_file():
        raise SkillError(f"Image not found: {image_path}")
    picture = slide.shapes.add_picture(
        str(image_path), Inches(spec["left"]), Inches(spec["top"]), Inches(spec["width"]), Inches(spec["height"])
    )
    picture.name = spec.get("name", image_path.stem)
    description = spec.get("alt_text") or spec.get("source_locator") or image_path.name
    picture.element.nvPicPr.cNvPr.set("descr", str(description))
    return picture


def populate_body_placeholder(slide: Any, text: str, font_size: float | None = None) -> None:
    accepted = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}
    candidates = [shape for shape in slide.placeholders if shape.placeholder_format.type in accepted]
    if not candidates:
        raise SkillError(f"Layout {slide.slide_layout.name!r} has no body/object/subtitle placeholder")
    set_shape_text(candidates[0], text, font_size)


def validate_evidence(
    slide_spec: dict[str, Any], base_dir: Path, slide_index: int, object_map: dict[str, int]
) -> list[dict[str, Any]]:
    evidence_items = slide_spec.get("evidence", [])
    role = slide_spec.get("role", "content")
    if not isinstance(evidence_items, list):
        raise SkillError(f"Slide {slide_index}: evidence must be an array")
    if not evidence_items and role not in {"title", "section"}:
        raise SkillError(f"Slide {slide_index}: non-title/section slide requires evidence")
    checked = []
    for item in evidence_items:
        if not item.get("source") or not item.get("locator") or not item.get("claim"):
            raise SkillError(f"Slide {slide_index}: each evidence item needs source, locator and claim")
        if item.get("object_name") and item["object_name"] not in object_map:
            raise SkillError(f"Slide {slide_index}: evidence object_name not found or ambiguous: {item['object_name']}")
        enriched = dict(item)
        source = str(item["source"])
        if not source.startswith(("https://", "http://", "doi:")):
            source_path = resolve_input_path(source, base_dir)
            if not source_path.is_file():
                raise SkillError(f"Slide {slide_index}: evidence source not found: {source_path}")
            enriched["source"] = str(source_path)
            enriched["source_sha256"] = sha256_file(source_path)
        checked.append(enriched)
    return checked


def build(spec_path: Path, output: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    spec = load_json(spec_path)
    version_id = str(spec.get("version_id", "v1")) if isinstance(spec, dict) else "v1"
    assert_version_available(output, version_id)
    if not isinstance(spec, dict) or not isinstance(spec.get("slides"), list) or not spec["slides"]:
        raise SkillError("Specification must contain a non-empty slides array")
    if spec.get("slide_count") != len(spec["slides"]):
        raise SkillError("slide_count must equal the actual slides array length")
    durations = [slide.get("minutes") for slide in spec["slides"]]
    if any(not isinstance(value, (int, float)) or value <= 0 for value in durations):
        raise SkillError("Every slide requires a positive minutes value")
    if "duration_minutes" in spec and abs(sum(durations) - spec["duration_minutes"]) > 1e-6:
        raise SkillError("Slide minutes must sum exactly to duration_minutes")
    template = resolve_input_path(spec["template"], spec_path.parent)
    if not template.is_file():
        raise SkillError(f"Real template not found: {template}")
    prs = Presentation(str(template))
    if not prs.slide_masters or not prs.slide_layouts:
        raise SkillError("Template has no usable slide master/layout")
    remove_template_slides(prs)
    manifest: dict[str, Any] = {
        "schema_version": 1,
        "template": str(template),
        "template_sha256": sha256_file(template),
        "audience": spec.get("audience"),
        "duration_minutes": spec.get("duration_minutes"),
        "slide_count": spec["slide_count"],
        "slides": [],
    }
    evidence_output: list[dict[str, Any]] = []
    for slide_index, slide_spec in enumerate(spec["slides"], start=1):
        layout = select_layout(prs, slide_spec["layout"])
        slide = prs.slides.add_slide(layout)
        if slide_spec.get("title"):
            if slide.shapes.title is None:
                raise SkillError(f"Slide {slide_index}: layout has no title placeholder")
            set_shape_text(slide.shapes.title, str(slide_spec["title"]), slide_spec.get("title_font_size"))
        if slide_spec.get("body"):
            populate_body_placeholder(slide, str(slide_spec["body"]), slide_spec.get("body_font_size"))
        object_map: dict[str, int] = {}
        def register_object(shape: Any) -> None:
            if shape.name in object_map:
                raise SkillError(f"Slide {slide_index}: duplicate object name {shape.name!r}")
            object_map[shape.name] = shape.shape_id

        for shape in slide.shapes:
            register_object(shape)
        for object_spec in slide_spec.get("objects", []):
            kind = object_spec.get("kind")
            if kind == "text":
                shape = add_text(slide, object_spec)
            elif kind == "chart":
                shape = add_chart(slide, object_spec)
            elif kind == "table":
                shape = add_table(slide, object_spec)
            elif kind == "image":
                shape = add_image(slide, object_spec, spec_path.parent)
            else:
                raise SkillError(f"Slide {slide_index}: unsupported object kind {kind!r}")
            register_object(shape)
        evidence = validate_evidence(slide_spec, spec_path.parent, slide_index, object_map)
        references = slide_spec.get("references", [])
        if references:
            reference_text = "\n".join(str(item) for item in references)
            reference_box = slide_spec.get(
                "reference_box",
                {"left": 0.5, "top": prs.slide_height / 914400 - 0.55, "width": prs.slide_width / 914400 - 1.0, "height": 0.4},
            )
            reference_shape = add_text(
                slide,
                {**reference_box, "kind": "text", "name": "References", "text": reference_text, "font_size": 9},
            )
            register_object(reference_shape)
        note_lines = [
            f"角色: {slide_spec.get('role', 'content')}",
            f"主张: {slide_spec.get('claim', slide_spec.get('title', ''))}",
            f"建议时长: {slide_spec['minutes']} 分钟",
        ]
        if slide_spec.get("speaker_notes"):
            note_lines.append("讲述备注: " + str(slide_spec["speaker_notes"]))
        if evidence:
            note_lines.append("证据:")
            note_lines.extend(f"- {item['claim']} | {item['source']} | {item['locator']}" for item in evidence)
        if references:
            note_lines.append("引用: " + "；".join(str(item) for item in references))
        slide.notes_slide.notes_text_frame.text = "\n".join(note_lines)
        manifest["slides"].append(
            {
                "slide_index": slide_index,
                "slide_id": slide.slide_id,
                "role": slide_spec.get("role", "content"),
                "layout": layout.name,
                "minutes": slide_spec["minutes"],
                "objects": object_map,
            }
        )
        evidence_output.append(
            {
                "slide_index": slide_index,
                "slide_id": slide.slide_id,
                "claim": slide_spec.get("claim", slide_spec.get("title", "")),
                "objects": object_map,
                "evidence": evidence,
                "notes": "\n".join(note_lines),
                "references": references,
            }
        )
    ensure_new_file(output)
    descriptor, temporary = tempfile.mkstemp(prefix=output.name + ".", suffix=".pptx", dir=output.parent)
    os.close(descriptor)
    try:
        prs.save(temporary)
        os.replace(temporary, output)
    except Exception:
        Path(temporary).unlink(missing_ok=True)
        raise
    manifest["output"] = str(output)
    manifest["output_sha256"] = sha256_file(output)
    manifest["version_id"] = version_id
    manifest["version_reason"] = spec.get("version_reason", "Initial generation from supplied materials and template")
    return manifest, evidence_output


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--spec", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--manifest", required=True)
    parser.add_argument("--evidence", help="Defaults to evidence.json beside the PPTX")
    args = parser.parse_args()
    output = Path(args.output).resolve()
    manifest_path = Path(args.manifest).resolve()
    evidence_path = Path(args.evidence).resolve() if args.evidence else output.parent / "evidence.json"
    created = False
    committed = False
    try:
        ensure_distinct_paths(spec=args.spec, output=output, manifest=manifest_path, evidence=evidence_path)
        ensure_new_file(output)
        ensure_new_file(manifest_path)
        ensure_new_file(evidence_path)
        manifest, evidence = build(Path(args.spec).resolve(), output)
        created = output.exists()
        write_json(manifest_path, manifest)
        write_json(evidence_path, {"schema_version": 1, "slides": evidence})
        commit_version(
            output,
            {
                "version_id": manifest["version_id"],
                "parent_version": None,
                "reason": manifest["version_reason"],
                "rollback": None,
            },
        )
        committed = True
        print(json.dumps({"status": "success", "output": str(output), "evidence": str(evidence_path)}, ensure_ascii=False))
        return 0
    except (SkillError, KeyError, TypeError, ValueError) as exc:
        if created and not committed:
            output.unlink(missing_ok=True)
            manifest_path.unlink(missing_ok=True)
            evidence_path.unlink(missing_ok=True)
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
