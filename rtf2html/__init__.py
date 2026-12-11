"""RTF to HTML converter that follows Microsoft Word's RTF display model."""
from __future__ import annotations

from pathlib import Path

from .model import Document
from .parser import Parser
from .render import HtmlRenderer

__all__ = ["parse_rtf", "render_html", "convert", "Document"]


def parse_rtf(data: bytes | str) -> Document:
    if isinstance(data, str):
        data = data.encode("latin-1", errors="replace")
    return Parser().parse(data)


def render_html(doc: Document, **options) -> str:
    return HtmlRenderer(doc, options).render()


def convert(source: str | Path | bytes, **options) -> str:
    """Convert an RTF path or raw bytes to a standalone HTML document."""
    if isinstance(source, (str, Path)):
        data = Path(source).read_bytes()
    else:
        data = source
    return render_html(parse_rtf(data), **options)
