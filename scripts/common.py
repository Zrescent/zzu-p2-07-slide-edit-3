"""Shared, side-effect-light helpers for the academic slide skill."""
from __future__ import annotations

import hashlib
import json
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


class SkillError(RuntimeError):
    """A user-actionable validation or execution failure."""


def load_json(path: str | Path) -> Any:
    source = Path(path)
    try:
        with source.open("r", encoding="utf-8-sig") as handle:
            return json.load(handle)
    except FileNotFoundError as exc:
        raise SkillError(f"JSON input not found: {source}") from exc
    except json.JSONDecodeError as exc:
        raise SkillError(f"Invalid JSON in {source}: {exc}") from exc


def write_json(path: str | Path, data: Any) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
    fd, temporary = tempfile.mkstemp(prefix=target.name + ".", suffix=".tmp", dir=target.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(payload)
        os.replace(temporary, target)
    except Exception:
        if os.path.exists(temporary):
            os.unlink(temporary)
        raise
    return target


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def ensure_new_file(path: str | Path) -> Path:
    target = Path(path).resolve()
    if target.exists():
        raise SkillError(f"Refusing to overwrite existing output: {target}")
    target.parent.mkdir(parents=True, exist_ok=True)
    return target


def resolve_input_path(value: str | Path, base_dir: str | Path) -> Path:
    path = Path(value)
    if not path.is_absolute():
        path = Path(base_dir) / path
    return path.resolve()


def ensure_distinct_paths(**named_paths: str | Path | None) -> None:
    """Reject aliases that could overwrite an input or another deliverable."""
    items = [(name, Path(path).resolve()) for name, path in named_paths.items() if path is not None]
    for index, (left_name, left_path) in enumerate(items):
        for right_name, right_path in items[index + 1 :]:
            same = left_path == right_path
            if not same and left_path.exists() and right_path.exists():
                try:
                    same = left_path.samefile(right_path)
                except OSError:
                    same = False
            if same:
                raise SkillError(f"Paths must be distinct: {left_name} and {right_name} both refer to {left_path}")


def version_manifest_path(output_file: Path) -> Path:
    return output_file.parent / "versions" / "manifest.json"


def assert_version_available(output_file: Path, version_id: str) -> None:
    manifest_path = version_manifest_path(output_file)
    if manifest_path.exists():
        manifest = load_json(manifest_path)
        if any(item.get("version_id") == version_id for item in manifest.get("versions", [])):
            raise SkillError(f"Version already exists in manifest: {version_id}")


def update_version_manifest(output_file: Path, record: dict[str, Any]) -> Path:
    """Append an immutable version entry next to a delivered presentation."""
    manifest_path = output_file.parent / "versions" / "manifest.json"
    if manifest_path.exists():
        manifest = load_json(manifest_path)
    else:
        manifest = {"schema_version": 1, "versions": []}
    version_id = record["version_id"]
    if any(item["version_id"] == version_id for item in manifest["versions"]):
        raise SkillError(f"Version already exists in manifest: {version_id}")
    entry = dict(record)
    entry["file"] = os.path.relpath(output_file, output_file.parent)
    entry["sha256"] = sha256_file(output_file)
    entry["recorded_at"] = utc_now()
    manifest["versions"].append(entry)
    write_json(manifest_path, manifest)
    return manifest_path


def commit_version(output_file: Path, record: dict[str, Any], record_path: Path | None = None) -> None:
    """Commit manifest/record atomically enough to avoid unregistered new versions."""
    manifest_path = version_manifest_path(output_file)
    original_manifest = manifest_path.read_bytes() if manifest_path.exists() else None
    try:
        update_version_manifest(output_file, record)
        if record_path is not None:
            write_json(record_path, record)
    except Exception:
        if original_manifest is None:
            manifest_path.unlink(missing_ok=True)
        else:
            manifest_path.write_bytes(original_manifest)
        output_file.unlink(missing_ok=True)
        if record_path is not None:
            record_path.unlink(missing_ok=True)
        raise


def parse_json_or_string(value: str) -> Any:
    stripped = value.strip()
    if stripped.startswith("{") or stripped.startswith("[") or stripped.startswith('"'):
        try:
            return json.loads(stripped)
        except json.JSONDecodeError as exc:
            raise SkillError(f"Invalid JSON command-line value: {value}") from exc
    return value
