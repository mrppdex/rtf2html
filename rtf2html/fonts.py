"""Locate and embed fonts used by the document.

Microsoft Word ships its document fonts (Calibri, Cambria, ...) inside the app
bundle instead of installing them system-wide.  A browser therefore substitutes
Times/Arial unless the fonts are embedded.  For exact Word-like rendering this
module locates the matching font files and emits @font-face rules with data
URIs.
"""
from __future__ import annotations

import base64
import os
from pathlib import Path

SEARCH_DIRS = [
    "/Applications/Microsoft Word.app/Contents/Resources/DFonts",
    "/Library/Fonts",
    "/Library/Fonts/Microsoft",
    "/System/Library/Fonts",
    "/System/Library/Fonts/Supplemental",
    os.path.expanduser("~/Library/Fonts"),
    "C:/Windows/Fonts",
    os.path.expanduser("~/.fonts"),
    "/usr/share/fonts",
    "/usr/local/share/fonts",
]

STYLE_SUFFIXES = {
    "normal": ["", "regular", "-regular", "_regular"],
    "bold": ["b", "bd", "bold", "-bold", "_bold", " b"],
    "italic": ["i", "it", "italic", "-italic", "_italic", " i"],
    "bolditalic": ["z", "bi", "bdit", "bolditalic", "bold italic",
                   "-bolditalic", "_bolditalic"],
}

MIME = {
    ".ttf": "font/ttf",
    ".otf": "font/otf",
    ".ttc": "font/collection",
    ".dfont": "font/dfont",
}


def _norm(s: str) -> str:
    return "".join(ch for ch in s.lower() if ch.isalnum())


class FontLibrary:
    def __init__(self, dirs=None):
        self.dirs = SEARCH_DIRS if dirs is None else dirs
        self._index: dict[str, Path] | None = None

    def _build(self):
        idx: dict[str, Path] = {}
        for d in self.dirs:
            try:
                entries = os.scandir(d)
            except OSError:
                continue
            with entries:
                for e in entries:
                    if not e.is_file():
                        continue
                    p = Path(e.path)
                    if p.suffix.lower() not in MIME:
                        continue
                    idx.setdefault(_norm(p.stem), p)
        self._index = idx

    def find(self, family: str) -> dict[str, Path]:
        if self._index is None:
            self._build()
        fam = _norm(family)
        if not fam:
            return {}
        bases = [fam]
        for suffix in ("psmt", "mt"):
            if fam.endswith(suffix) and len(fam) > len(suffix):
                bases.append(fam[:-len(suffix)])
        out: dict[str, Path] = {}
        assert self._index is not None
        for style, suffixes in STYLE_SUFFIXES.items():
            found = False
            for base in bases:
                for s in suffixes:
                    c = base + _norm(s)
                    if c in self._index:
                        out[style] = self._index[c]
                        found = True
                        break
                if found:
                    break
        return out


SYSTEM_DIRS = [d for d in SEARCH_DIRS if "Microsoft Word.app" not in d]


def build_font_css(names: list[str], chars: set[str] | None = None,
                   max_bytes: int = 24 * 1024 * 1024):
    if chars is None:
        chars = set(chr(c) for c in range(0x20, 0x7F))
    # Always include basic punctuation and the characters Word commonly emits.
    chars = set(chars) | set(chr(c) for c in range(0x20, 0x7F)) | set(
        "\u00a0\u00ad\u2010\u2011\u2012\u2013\u2014\u2018\u2019\u201c\u201d"
        "\u2022\u2026\u20ac"
    )
    return _build_font_css(tuple(names), frozenset(chars), max_bytes)


from functools import lru_cache


@lru_cache(maxsize=8)
def _build_font_css(names: tuple, chars: frozenset, max_bytes: int):
    lib = FontLibrary()
    system = FontLibrary(SYSTEM_DIRS)
    css: list[str] = []
    aliases: dict[str, str] = {}
    total = 0
    used_alias = 0
    for name in names:
        # If the family is installed system-wide the browser can use it directly.
        if system.find(name):
            continue
        files = lib.find(name)
        if not files:
            continue
        alias = f"RTFEmbedded{used_alias}"
        used_alias += 1
        faces = []
        for style in ("normal", "bold", "italic", "bolditalic"):
            path = files.get(style)
            if path is None:
                continue
            try:
                size = path.stat().st_size
                if total + size > max_bytes:
                    continue
                data = _subset_font(path, chars) if path.suffix.lower() in (".ttf", ".otf", ".ttc") else None
                if data is None:
                    data = path.read_bytes()
            except OSError:
                continue
            total += len(data)
            b64 = base64.b64encode(data).decode("ascii")
            weight = "700" if "bold" in style else "400"
            fstyle = "italic" if "italic" in style else "normal"
            mime = MIME.get(path.suffix.lower(), "font/ttf")
            faces.append(
                f"@font-face{{font-family:'{alias}';src:url(data:{mime};base64,{b64}) "
                f"format('{_format(path.suffix.lower())}');font-weight:{weight};"
                f"font-style:{fstyle};font-display:block;}}"
            )
        if faces:
            css.extend(faces)
            aliases[name.strip().lower()] = alias
    return "\n".join(css), aliases


def _subset_font(path: Path, chars: frozenset) -> bytes | None:
    try:
        import logging
        logging.getLogger("fontTools.subset").setLevel(logging.ERROR)
        logging.getLogger("fontTools").setLevel(logging.ERROR)
        from fontTools import subset
        from fontTools.ttLib import TTFont, TTCollection
        import io
        import tempfile

        if path.suffix.lower() == ".ttc":
            coll = TTCollection(str(path))
            font = coll.fonts[0]
        else:
            font = TTFont(str(path))
        options = subset.Options()
        options.layout_features = ["*"]
        options.name_IDs = ["*"]
        options.name_legacy = True
        options.hinting = True
        options.glyph_names = False
        options.notdef_outline = True
        options.recalc_bounds = True
        subsetter = subset.Subsetter(options=options)
        subsetter.populate(unicodes=[ord(c) for c in chars if ord(c) <= 0x10FFFF])
        subsetter.subset(font)
        fd, tmp = tempfile.mkstemp(suffix=".ttf")
        os.close(fd)
        font.save(tmp)
        try:
            with open(tmp, "rb") as fh:
                return fh.read()
        finally:
            try:
                os.unlink(tmp)
            except OSError:
                pass
    except Exception:
        return None


def _format(suffix: str) -> str:
    if suffix in (".ttf", ".ttc", ".dfont"):
        return "truetype"
    if suffix == ".otf":
        return "opentype"
    return "truetype"
