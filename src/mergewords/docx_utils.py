from __future__ import annotations

from pathlib import Path


def sorted_docx_paths(paths: list[Path]) -> list[Path]:
    """Return unique .docx paths sorted by filename."""

    unique_paths = {path.resolve() for path in paths}
    return sorted(unique_paths, key=lambda path: path.name.casefold())