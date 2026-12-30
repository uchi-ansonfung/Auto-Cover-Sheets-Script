"""Drag-and-drop path helpers for the Qt GUI."""

from __future__ import annotations

import sys
from pathlib import Path
from urllib.parse import unquote, urlparse


def dnd_available() -> bool:
    """Qt provides native file drops."""
    return True


def dnd_import_error() -> str | None:
    return None


def parse_drop_paths(data: str) -> list[Path]:
    """
    Parse a drop payload into paths.

    Handles brace-wrapped paths with spaces and ``file://`` URLs.
    """
    if not data:
        return []
    raw = data.strip()
    paths: list[str] = []
    token = ""
    in_brace = False
    for ch in raw:
        if ch == "{":
            in_brace = True
            token = ""
            continue
        if ch == "}":
            in_brace = False
            if token:
                paths.append(token)
            token = ""
            continue
        if ch in (" ", "\n", "\r", "\t") and not in_brace:
            if token:
                paths.append(token)
                token = ""
            continue
        token += ch
    if token:
        paths.append(token)

    result: list[Path] = []
    for item in paths:
        text = item.strip().strip('"')
        if not text:
            continue
        if text.startswith("file:"):
            parsed = urlparse(text)
            text = unquote(parsed.path)
            if sys.platform == "win32" and text.startswith("/"):
                text = text.lstrip("/")
        result.append(Path(text))
    return result


def paths_from_mime_urls(urls: list) -> list[Path]:
    """Convert Qt QUrl drops to local paths."""
    result: list[Path] = []
    for url in urls:
        local = url.toLocalFile() if hasattr(url, "toLocalFile") else ""
        if local:
            result.append(Path(local))
    return result
