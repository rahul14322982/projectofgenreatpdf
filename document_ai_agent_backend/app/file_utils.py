from __future__ import annotations

import json
import re
import uuid
from pathlib import Path
from typing import Any, Optional

from app.config import GENERATED_DIR

_FILE_ID_PATTERN = re.compile(r"^[a-f0-9]{12,64}$")

_MEDIA_TYPES: dict[str, str] = {
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".pdf": "application/pdf",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}


def parse_json_content(content_json: str) -> dict[str, Any]:
    """Parse structured JSON content passed by the LLM tool call."""
    if not isinstance(content_json, str) or not content_json.strip():
        raise ValueError("content_json must be a non-empty JSON string.")

    raw = content_json.strip()

    if raw.startswith("```"):
        raw = re.sub(r"^```(?:json|JSON)?\s*", "", raw)
        raw = re.sub(r"\s*```$", "", raw).strip()

    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ValueError(
            f"Invalid JSON provided in content_json: {exc.msg} (line {exc.lineno}, col {exc.colno})."
        ) from exc

    if not isinstance(parsed, dict):
        raise ValueError("content_json must decode to a JSON object (dictionary).")

    return parsed


def safe_stem(title: str, default: str = "document", max_length: int = 60) -> str:
    """Sanitize a document title into a filesystem-safe filename stem."""
    if not isinstance(title, str):
        return default

    cleaned = title.strip().lower()
    cleaned = re.sub(r"[^\w\s-]", "", cleaned, flags=re.ASCII)
    cleaned = re.sub(r"[\s-]+", "_", cleaned).strip("_")

    if not cleaned:
        return default

    return cleaned[:max_length].rstrip("_") or default


def allocate_path(title: str, extension: str) -> tuple[str, str, Path]:
    """Allocate a collision-free UUID-backed path inside GENERATED_DIR."""
    GENERATED_DIR.mkdir(parents=True, exist_ok=True)

    ext = extension.lower().lstrip(".")
    if not ext.isalnum():
        raise ValueError(f"Invalid file extension: {extension!r}")

    file_id = uuid.uuid4().hex
    stem = safe_stem(title)
    display_filename = f"{stem}.{ext}"
    stored_filename = f"{file_id}__{display_filename}"
    disk_path = (GENERATED_DIR / stored_filename).resolve()

    if GENERATED_DIR not in disk_path.parents:
        raise ValueError("Resolved file path escaped the generated directory.")

    return file_id, display_filename, disk_path


def find_file_by_id(file_id: str) -> Optional[tuple[Path, str]]:
    """Validate file_id and locate the corresponding generated file on disk."""
    if not isinstance(file_id, str) or not _FILE_ID_PATTERN.fullmatch(file_id.strip()):
        return None

    clean_id = file_id.strip()
    if not GENERATED_DIR.exists():
        return None

    matches = sorted(GENERATED_DIR.glob(f"{clean_id}__*.*"))
    for candidate in matches:
        resolved = candidate.resolve()
        if GENERATED_DIR in resolved.parents and resolved.is_file():
            parts = resolved.name.split("__", 1)
            display_filename = parts[1] if len(parts) == 2 else resolved.name
            return resolved, display_filename

    return None


def is_valid_file_id(file_id: str) -> bool:
    """Check whether file_id matches the expected UUID hex format."""
    return isinstance(file_id, str) and bool(_FILE_ID_PATTERN.fullmatch(file_id.strip()))


def get_media_type(filename: str) -> str:
    """Return the MIME type for a generated document filename."""
    suffix = Path(filename).suffix.lower()
    return _MEDIA_TYPES.get(suffix, "application/octet-stream")


def result_payload(
    file_id: str,
    filename: str,
    file_path: Path,
    doc_format: str,
    summary: str = "",
) -> str:
    """Verify the generated file exists and is non-empty, then return JSON payload."""
    if not file_path.exists() or not file_path.is_file():
        raise RuntimeError(f"Expected generated file does not exist: {file_path.name}")

    size_bytes = file_path.stat().st_size
    if size_bytes <= 0:
        raise RuntimeError(f"Generated file is empty (0 bytes): {file_path.name}")

    payload = {
        "status": "success",
        "file_id": file_id,
        "filename": filename,
        "format": doc_format.upper(),
        "download_url": f"/download/{file_id}",
        "size_bytes": size_bytes,
        "message": summary or f"Successfully generated {doc_format.upper()} file '{filename}'.",
    }
    return json.dumps(payload)


def error_payload(message: str) -> str:
    """Return a structured JSON error string for tool failures."""
    return json.dumps({"status": "error", "message": message})