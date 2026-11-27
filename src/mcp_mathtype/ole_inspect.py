from __future__ import annotations

from pathlib import Path
from typing import Any

from .docx_inspect import inspect_docx


def inspect_ole_objects(path: str | Path) -> dict[str, Any]:
    """Return DOCX object classification with OLE-specific details."""

    return inspect_docx(path)
