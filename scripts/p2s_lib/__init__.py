"""Internal helper library for the paper-to-academic-ppt DeepSeek Harness Skill.

Tier-0 module: pure Python standard library only (zero third-party top-level imports).
"""

from __future__ import annotations

import hashlib
import json
import os
import pathlib
import tempfile
from typing import Any

VERSION = "2.1.0"
SCHEMA_RESULT_V2 = "p2s.result.v2"
SCHEMA_PLAN_V2 = "p2s.slide_plan.v2"
SCHEMA_PATCH_V2 = "p2s.edit_patch.v2"


def atomic_write_bytes(path: pathlib.Path, data: bytes) -> None:
    """Write bytes atomically using a sibling temporary file and os.replace."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent))
    tmp_path = pathlib.Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_path, path)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def atomic_write_text(path: pathlib.Path, text: str) -> None:
    """Write UTF-8 LF text atomically without BOM."""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    atomic_write_bytes(path, normalized.encode("utf-8"))


def atomic_write_json(path: pathlib.Path, payload: Any, *, indent: int = 2) -> None:
    """Serialize JSON atomically as UTF-8 LF text."""
    body = json.dumps(payload, indent=indent, ensure_ascii=False, sort_keys=False) + "\n"
    atomic_write_text(path, body)


def read_json(path: pathlib.Path, default: Any = None) -> Any:
    """Read UTF-8 JSON file, returning default if absent or unreadable."""
    if not path.is_file():
        return default
    try:
        raw = path.read_bytes()
        if raw.startswith(b"\xef\xbb\xbf"):
            raw = raw[3:]
        return json.loads(raw.decode("utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError):
        return default


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: pathlib.Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def safe_rel_posix(path: pathlib.Path, base: pathlib.Path) -> str:
    try:
        return path.resolve().relative_to(base.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def make_issue(
    issue_id: str,
    category: str,
    subcode: str,
    field_or_slide: str,
    detail: str,
    evidence_ref: str = "",
    mitigation: str = "",
) -> dict[str, str]:
    """Build a structured entry aligned with the verbatim 3-way failure taxonomy."""
    category_labels = {
        "missing_material": "missing_material",
        "indeterminable": "indeterminable",
        "execution_failed": "execution_failed",
    }
    cat = category_labels.get(category, "execution_failed")
    return {
        "id": issue_id,
        "category": cat,
        "subcode": subcode,
        "field_or_slide": field_or_slide,
        "detail": detail,
        "evidence_ref": evidence_ref,
        "mitigation": mitigation,
    }
