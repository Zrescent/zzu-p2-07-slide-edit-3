#!/usr/bin/env python3
"""Export a real PPTX to PDF with LibreOffice/PowerPoint, then rasterize each PDF page."""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

import pymupdf
from pptx import Presentation

from common import SkillError, sha256_file, utc_now, write_json


def run_command(command: list[str], timeout: int = 150) -> subprocess.CompletedProcess:
    try:
        return subprocess.run(command, capture_output=True, text=True, timeout=timeout, check=False)
    except FileNotFoundError as exc:
        raise SkillError(f"Renderer executable not found: {command[0]}") from exc
    except subprocess.TimeoutExpired as exc:
        raise SkillError(f"Renderer timed out after {timeout}s: {command[0]}") from exc


def libreoffice_executable() -> str:
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if executable:
        return executable
    candidates = [
        Path(os.environ.get("PROGRAMFILES", "C:/Program Files")) / "LibreOffice/program/soffice.exe",
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    raise SkillError("LibreOffice/soffice not found")


def export_libreoffice(source: Path, output_dir: Path) -> tuple[Path, str]:
    executable = libreoffice_executable()
    with tempfile.TemporaryDirectory(prefix="lo-profile-", dir=output_dir) as profile:
        profile_uri = Path(profile).resolve().as_uri()
        command = [
            executable,
            "--headless",
            f"-env:UserInstallation={profile_uri}",
            "--convert-to",
            "pdf:impress_pdf_Export",
            "--outdir",
            str(output_dir),
            str(source),
        ]
        completed = run_command(command)
    pdf = output_dir / f"{source.stem}.pdf"
    if completed.returncode != 0 or not pdf.is_file():
        raise SkillError(f"LibreOffice export failed: {completed.stdout}\n{completed.stderr}")
    return pdf, "libreoffice"


def export_powerpoint(source: Path, output_dir: Path) -> tuple[Path, str]:
    if os.name != "nt":
        raise SkillError("PowerPoint COM export is only available on Windows")
    pdf = output_dir / f"{source.stem}.pdf"
    script = Path(__file__).resolve().with_name("export_powerpoint.ps1")
    command = [
        "powershell.exe",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
        "-Path",
        str(source),
        "-PdfPath",
        str(pdf),
    ]
    completed = run_command(command)
    if completed.returncode != 0 or not pdf.is_file():
        raise SkillError(f"PowerPoint export failed: {completed.stdout}\n{completed.stderr}")
    return pdf, "powerpoint"


def pdf_to_png(pdf: Path, output_dir: Path, dpi: int) -> list[dict[str, Any]]:
    try:
        document = pymupdf.open(pdf)
    except Exception as exc:
        raise SkillError(f"Cannot open exported PDF {pdf}: {exc}") from exc
    pages = []
    try:
        if document.page_count < 1:
            raise SkillError("Exported PDF has no pages")
        for index, page in enumerate(document, start=1):
            pixmap = page.get_pixmap(dpi=dpi, alpha=False)
            target = output_dir / f"slide-{index:03d}.png"
            pixmap.save(target)
            pages.append(
                {
                    "slide_index": index,
                    "file": target.name,
                    "width_px": pixmap.width,
                    "height_px": pixmap.height,
                    "sha256": sha256_file(target),
                }
            )
    finally:
        document.close()
    return pages


def render(source: Path, output_dir: Path, engine: str, dpi: int) -> dict[str, Any]:
    if not source.is_file():
        raise SkillError(f"Presentation not found: {source}")
    output_dir.parent.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = output_dir / f"{source.stem}.pdf"
    if pdf_path.exists() or any(output_dir.glob("slide-*.png")) or (output_dir / "render_manifest.json").exists():
        raise SkillError(f"Preview output is not empty; choose a new directory: {output_dir}")
    if engine == "libreoffice":
        exporters = [export_libreoffice]
    elif engine == "powerpoint":
        exporters = [export_powerpoint]
    elif engine == "auto":
        exporters = [export_powerpoint, export_libreoffice] if os.name == "nt" else [export_libreoffice]
    else:
        raise SkillError(f"Unknown render engine: {engine}")
    failures = []
    with tempfile.TemporaryDirectory(prefix=".render-staging-", dir=output_dir.parent) as staging_value:
        staging = Path(staging_value)
        for exporter in exporters:
            try:
                (staging / f"{source.stem}.pdf").unlink(missing_ok=True)
                pdf, used_engine = exporter(source, staging)
                break
            except SkillError as exc:
                failures.append(str(exc))
        else:
            raise SkillError("No real renderer succeeded: " + " | ".join(failures))
        pages = pdf_to_png(pdf, staging, dpi)
        slide_count = len(Presentation(str(source)).slides)
        if len(pages) != slide_count:
            raise SkillError(f"Rendered page count {len(pages)} does not match PPTX slide count {slide_count}")
        manifest = {
            "schema_version": 1,
            "source": str(source),
            "source_sha256": sha256_file(source),
            "engine": used_engine,
            "rendered_at": utc_now(),
            "dpi": dpi,
            "pdf": pdf.name,
            "pdf_sha256": sha256_file(pdf),
            "slide_count": slide_count,
            "pages": pages,
            "fallback_errors": failures,
        }
        write_json(staging / "render_manifest.json", manifest)
        for artifact in staging.iterdir():
            shutil.move(str(artifact), str(output_dir / artifact.name))
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--engine", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    parser.add_argument("--dpi", type=int, default=144)
    args = parser.parse_args()
    try:
        if args.dpi < 72 or args.dpi > 300:
            raise SkillError("dpi must be between 72 and 300")
        output_dir = Path(args.output_dir).resolve()
        manifest = render(Path(args.input).resolve(), output_dir, args.engine, args.dpi)
        manifest_path = output_dir / "render_manifest.json"
        print(json.dumps({"status": "success", "manifest": str(manifest_path), "engine": manifest["engine"]}, ensure_ascii=False))
        return 0
    except SkillError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
