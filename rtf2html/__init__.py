"""RTF/DOCX to HTML converter following Microsoft Word's display model."""
from __future__ import annotations

from pathlib import Path

from .model import Document
from .parser import Parser
from .docx import DocxParser
from .render import HtmlRenderer

__all__ = ["parse_rtf", "parse_docx", "render_html", "convert", "Document"]


def parse_rtf(data: bytes | str) -> Document:
    if isinstance(data, str):
        data = data.encode("latin-1", errors="replace")
    return Parser().parse(data)


def parse_docx(data: bytes | str | Path) -> Document:
    """Parse a DOCX package (path or bytes) into the shared document model."""
    if isinstance(data, (str, Path)):
        data = Path(data).read_bytes()
    return DocxParser(data).parse()


def render_html(doc: Document, **options) -> str:
    return HtmlRenderer(doc, options).render()


def convert(source: str | Path | bytes, **options) -> str:
    """Convert an RTF/DOCX path or raw bytes to a standalone HTML document."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        data = path.read_bytes()
        is_docx = path.suffix.lower() in (".docx", ".docm") or data[:2] == b"PK"
    else:
        data = source
        is_docx = data[:2] == b"PK"
    doc = parse_docx(data) if is_docx else parse_rtf(data)
    return render_html(doc, **options)
