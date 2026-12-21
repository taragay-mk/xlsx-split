"""Filename sanitization and collision-safe path resolution utilities."""

from __future__ import annotations

import re
from pathlib import Path

_FORBIDDEN_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_WHITESPACE_RE = re.compile(r"\s+")
_WINDOWS_RESERVED = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)


def sanitize_filename(name: str, fallback: str = "sheet") -> str:
    """Clean OS-forbidden characters and excess whitespace while preserving Turkish letters.

    Returns ``fallback`` (default ``"sheet"``) when nothing usable remains after cleaning.
    """
    cleaned = _FORBIDDEN_CHARS_RE.sub(" ", name or "")
    cleaned = _WHITESPACE_RE.sub(" ", cleaned).strip(" .")
    if not cleaned:
        return fallback
    if cleaned.upper() in _WINDOWS_RESERVED:
        cleaned = f"{cleaned}_sheet"
    return cleaned


def resolve_unique_path(
    output_dir: Path,
    stem: str,
    suffix: str = ".xlsx",
    used_paths: set[Path] | None = None,
) -> Path:
    """Return a non-colliding file path by appending ``_2``, ``_3``, ... when needed."""
    ext = suffix if not suffix or suffix.startswith(".") else f".{suffix}"
    candidate = output_dir / f"{stem}{ext}"
    taken = used_paths if used_paths is not None else set()

    counter = 2
    while candidate.exists() or candidate in taken:
        candidate = output_dir / f"{stem}_{counter}{ext}"
        counter += 1

    if used_paths is not None:
        used_paths.add(candidate)
    return candidate
