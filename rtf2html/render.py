"""HTML renderer for the RTF document model.

The output is a standalone HTML document with a page-shaped presentation that
mimics Word's print layout.  CSS uses absolute pt units from the RTF document.
"""
from __future__ import annotations

import base64
import html
import re
from typing import Optional

from .model import (
    Border, BreakItem, Bookmark, Cell, CharProps, Document, FieldItem,
    Footnote, FootnoteRef, ImageItem, PageBreak, Paragraph, ParaProps, Row,
    Section, Shape, ShapeItem, TabItem, Table, TextItem,
)
from .parser import PUA_TRANSLATION
from .fonts import build_font_css, FontLibrary

_FONT_LIBRARY = FontLibrary()


BORDER_STYLES = {
    "none": "none",
    "single": "solid",
    "thick": "solid",
    "double": "double",
    "dotted": "dotted",
    "dashed": "dashed",
    "dashed-small": "dashed",
    "hairline": "solid",
    "triple": "double",  # CSS has no triple border; double is closest
    "shadow": "solid",
}

FONT_FALLBACK = {
    "froman": "serif",
    "fswiss": "sans-serif",
    "fmodern": "monospace",
    "fscript": "cursive",
    "fdecor": "fantasy",
    "ftech": "monospace",
    "fnil": "serif",
    "fbidi": "serif",
}


def esc(text: str) -> str:
    return html.escape(text, quote=False)


def attr(text: str) -> str:
    return html.escape(text, quote=True)


def pt(value: float) -> str:
    if abs(value - round(value)) < 0.001:
        return f"{int(round(value))}pt"
    return f"{value:.2f}".rstrip("0").rstrip(".") + "pt"


def hexcolor(rgb: tuple[int, int, int]) -> str:
    return "#{:02x}{:02x}{:02x}".format(*[max(0, min(255, int(c))) for c in rgb])


def shade_color(base: tuple[int, int, int], fg: tuple[int, int, int],
                pattern: int | None) -> tuple[int, int, int]:
    """Approximate Word's patterned shading as a solid blend of foreground
    over background.  Word's pattern value is hundredths of a percent."""
    if not pattern or pattern <= 0:
        return base
    t = min(1.0, pattern / 10000.0)
    return (
        round(base[0] * (1 - t) + fg[0] * t),
        round(base[1] * (1 - t) + fg[1] * t),
        round(base[2] * (1 - t) + fg[2] * t),
    )


class HtmlRenderer:
    def __init__(self, doc: Document, options: Optional[dict] = None):
        self.doc = doc
        self.options = options or {}
        self.show_hidden = bool(self.options.get("show_hidden", False))
        self.page_mode = self.options.get("page_mode", "sheets")  # sheets|continuous
        self._footnote_notes: list[Footnote] = []
        self._section_notes: list[Footnote] = []
        self._shape_index = 0
        self._font_alias: dict[str, str] = {}
        self._font_css = ""
        self._line_ratio_cache: dict[str, float] = {}
        if self.options.get("embed_fonts", True):
            names = []
            for f in doc.fonts:
                n = f.name.strip()
                if n and n not in names:
                    names.append(n)
            self._font_css, self._font_alias = build_font_css(names, self._collect_chars(doc))

    def _collect_chars(self, doc: Document) -> set[str]:
        chars: set[str] = set()

        def blocks(bs):
            for b in bs:
                if isinstance(b, Paragraph):
                    for it in b.marker:
                        if isinstance(it, TextItem):
                            chars.update(it.text)
                    for it in b.items:
                        item(it)
                elif isinstance(b, Table):
                    for row in b.rows:
                        for cell in row.cells:
                            blocks(cell.blocks)

        def item(it):
            if isinstance(it, TextItem):
                chars.update(it.text)
            elif isinstance(it, FieldItem):
                blocks(it.blocks)
                for sub in it.items:
                    item(sub)
            elif isinstance(it, FootnoteRef):
                blocks(it.note.blocks)
            elif isinstance(it, ShapeItem):
                blocks(it.shape.blocks)

        for s in doc.sections:
            blocks(s.blocks)
            for v in list(s.headers.values()) + list(s.footers.values()):
                blocks(v)
        for n in doc.footnotes:
            blocks(n.blocks)
        return chars

    # ------------------------------------------------------------------
    # Top level
    # ------------------------------------------------------------------
    def render(self) -> str:
        title = self.doc.title or "RTF document"
        sections = self.doc.sections or [Section()]
        pages = []
        for idx, section in enumerate(sections):
            pages.append(self._render_section(section, idx))
        body = "".join(pages)
        css = self._base_css(sections)
        if self._font_css:
            css = self._font_css + "\n" + css
        script = self._script()
        body_class = ' class="rtf-continuous"' if self.page_mode == "continuous" else ""
        return (
            "<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n"
            "<meta charset=\"utf-8\">\n"
            f"<title>{esc(title)}</title>\n"
            f"<style>\n{css}\n</style>\n</head>\n<body{body_class}>\n"
            f"{body}\n<script>\n{script}\n</script>\n</body>\n</html>\n"
        )

    def _base_css(self, sections: list[Section]) -> str:
        css = r"""
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; }
body {
  background: #f0f0f0;
  color: #000;
  font-family: "Times New Roman", Times, serif;
  font-size: 12pt;
  -webkit-print-color-adjust: exact;
  print-color-adjust: exact;
}
.rtf-doc { padding: 24px 0; }
.rtf-page {
  position: relative;
  margin: 0 auto 24px auto;
  background: #fff;
  box-shadow: 0 0 7px rgba(0, 0, 0, 0.30);
  overflow: visible;
}
.rtf-content { position: relative; }
.rtf-p {
  margin: 0;
  padding: 0;
  white-space: pre-wrap;
  overflow-wrap: normal;
  word-break: normal;
  position: relative;
}
.rtf-p.rtf-empty { min-height: 1em; }
.rtf-border-group { position: relative; }
.rtf-border-group > .rtf-p { border: none; }
.rtf-content > .rtf-p:first-child, .rtf-content > .rtf-border-group:first-child { margin-top: 0 !important; }
.rtf-tab { display: inline-block; width: 0; overflow: hidden; vertical-align: baseline; text-indent: 0; }
.rtf-tabbar { display: inline-block; width: 0; border-left: 0.75pt solid currentColor; height: 1.1em; vertical-align: text-bottom; }
.rtf-marker { display: inline-block; vertical-align: baseline; white-space: pre; text-indent: 0; }
.rtf-list-text { white-space: pre-wrap; }
.rtf-table { border-collapse: collapse; table-layout: fixed; margin: 0; }
.rtf-table td { vertical-align: top; padding: 0; }
.rtf-table p { margin: 0; }
.rtf-image { display: inline-block; vertical-align: -1.5pt; max-width: none; }
.rtf-image-wrap { display: inline-block; vertical-align: -1.5pt; overflow: hidden; }
.rtf-shape { position: absolute; overflow: hidden; }
.rtf-shape-content { position: relative; }
.rtf-shape p { margin: 0; }
.rtf-page-break { display: block; height: 0; margin: 0; }
.rtf-header, .rtf-footer { position: absolute; }
.rtf-header { top: 0; }
.rtf-footer { bottom: 0; }
.rtf-footnotes { margin-top: 18pt; }
.rtf-footnote-sep { width: 2in; border-top: 0.5pt solid #000; margin: 0 0 4pt 0; }
.rtf-footnote { font-size: 10pt; }
.rtf-fnref { font-size: 65%; vertical-align: 33%; line-height: 0; }
.rtf-fnref a { color: inherit; text-decoration: none; }
.rtf-unsupported-image { display: inline-block; border: 0.5pt solid #999; background: #eee; color: #666; font: 8pt sans-serif; text-align: center; }
.rtf-field-page { white-space: nowrap; }
.rtf-link { color: #0563c1; text-decoration: underline; }
.rtf-ins { color: #0000ff; text-decoration: underline; }
.rtf-del { color: #c00000; text-decoration: line-through; }
.rtf-clear { clear: both; }
.rtf-print-only { display: none; }
body.rtf-continuous { background: #fff; }
body.rtf-continuous .rtf-page { box-shadow: none; margin: 0 auto; }
body.rtf-continuous .rtf-content { margin: 0 auto; }
@media print {
  body { background: #fff; }
  .rtf-doc { padding: 0; }
  .rtf-page { margin: 0 !important; box-shadow: none !important;
              width: var(--rtf-pw) !important; height: var(--rtf-ph) !important;
              min-height: 0 !important;
              break-after: page; page-break-after: always; }
  .rtf-page-break { border: none; margin: 0; height: 0; }
}
"""
        # Named @page rules, one per section, so different paper sizes work in print.
        for idx, s in enumerate(sections):
            w = s.paperw / 20.0
            h = s.paperh / 20.0
            if s.landscape and w < h:
                w, h = h, w
            css += (
                f"@page rtfsec{idx} {{ size: {pt(w)} {pt(h)}; margin: 0; }}\n"
            )
            css += f".rtf-page.rtfsec{idx} {{ page: rtfsec{idx}; }}\n"
        return css

    # ------------------------------------------------------------------
    # Sections / pages
    # ------------------------------------------------------------------
    def _render_section(self, s: Section, idx: int) -> str:
        w = s.paperw / 20.0
        h = s.paperh / 20.0
        if s.landscape and w < h:
            w, h = h, w
        style = (
            f"width:{pt(w)};min-height:{pt(h)};"
            f"padding:{pt(s.margt/20)} {pt(s.margr/20)} {pt(s.margb/20)} {pt(s.margl/20)};"
            f"--rtf-pw:{pt(w)};--rtf-ph:{pt(h)};"
        )
        page_start = f' data-page-start="{s.page_start}"' if s.page_start else "" 
        content_w = w - s.margl / 20 - s.margr / 20
        self._section_notes = []
        content = self._render_blocks(s.blocks)
        notes = ""
        if self._section_notes:
            notes = self._render_footnotes(self._section_notes)
        header = self._render_header_footer(s.headers.get("default") or s.headers.get("first"), s, "header")
        footer = self._render_header_footer(s.footers.get("default") or s.footers.get("first"), s, "footer")
        return (
            f'<div class="rtf-page rtfsec{idx}" data-section="{idx}" style="{style}"{page_start}>'
            f'{header}<div class="rtf-content" style="width:{pt(content_w)}">'
            f'{content}{notes}</div>{footer}</div>'
        )

    def _render_header_footer(self, blocks, section: Section, kind: str) -> str:
        if not blocks:
            return ""
        left = section.margl / 20
        right = section.margr / 20
        width = section.paperw / 20 - left - right
        if kind == "header":
            pos = f"left:{pt(left)};width:{pt(width)};top:{pt(section.header_y/20)};"
            cls = "rtf-header"
        else:
            pos = f"left:{pt(left)};width:{pt(width)};bottom:{pt(section.footer_y/20)};"
            cls = "rtf-footer"
        inner = self._render_blocks(blocks)
        return f'<div class="{cls}" style="{pos}">{inner}</div>'

    def _render_footnotes(self, notes: list[Footnote]) -> str:
        out = ['<div class="rtf-footnotes"><div class="rtf-footnote-sep"></div>']
        for note in list(notes):
            out.append(f'<div class="rtf-footnote" id="rtf-fn{note.number}">')
            out.append(f'<a class="rtf-fnref" href="#rtf-fnref{note.number}">{note.number}</a> ')
            for block in note.blocks:
                out.append(self._render_block(block))
            out.append("</div>")
        out.append("</div>")
        return "".join(out)

    # ------------------------------------------------------------------
    # Blocks
    # ------------------------------------------------------------------
    def _render_blocks(self, blocks: list) -> str:
        out: list[str] = []
        i = 0
        n = len(blocks)
        while i < n:
            b = blocks[i]
            if isinstance(b, Paragraph) and b.props.borders.any():
                sig = b.props.borders.signature()
                j = i + 1
                while (j < n and isinstance(blocks[j], Paragraph)
                       and blocks[j].props.borders.any()
                       and blocks[j].props.borders.signature() == sig):
                    j += 1
                out.append(self._render_border_group(blocks[i:j]))
                i = j
            else:
                out.append(self._render_block(b))
                i += 1
        return "".join(out)

    def _render_border_group(self, paras: list[Paragraph]) -> str:
        first = paras[0].props.borders
        last = paras[-1].props.borders
        css = ["position:relative"]
        # Only outer edges of the group are drawn; all paragraphs share them.
        sides = {
            "top": first.top, "bottom": last.bottom,
            "left": first.left or last.left, "right": first.right or last.right,
        }
        pad = {"top": 0, "bottom": 0, "left": 0, "right": 0}
        for side, border in sides.items():
            if border and border.style != "none":
                width = self._border_width(border)
                color = self._border_color(border)
                css.append(f"border-{side}:{width:.2f}pt {BORDER_STYLES.get(border.style,'solid')} {color}")
                # Word reserves the border width plus explicit spacing above and
                # below the text; horizontal borders do not indent the text.
                if side in ("top", "bottom"):
                    pad[side] = width + border.space / 20.0
        css.append(f"padding:{pt(pad['top'])} {pt(pad['right'])} {pt(pad['bottom'])} {pt(pad['left'])}")
        inner = []
        for k, p in enumerate(paras):
            cc = self._para_css(p)
            content = self._render_para_inner(p) or "<br>"
            inner.append(f'<div class="rtf-p" style="{cc}"{self._para_data(p)}>{content}</div>')
        return f'<div class="rtf-border-group" style="{";".join(css)}">{"".join(inner)}</div>'

    def _render_block(self, block) -> str:
        if isinstance(block, Paragraph):
            return self._render_paragraph(block)
        if isinstance(block, Table):
            return self._render_table(block)
        if isinstance(block, PageBreak):
            return '<div class="rtf-page-break"></div>'
        return ""

    def _render_paragraph(self, p: Paragraph) -> str:
        css = self._para_css(p)
        inner = self._render_para_inner(p)
        if not inner:
            inner = "<br>"
        cls = "rtf-p"
        if not p.items:
            cls += " rtf-empty"
        data = self._para_data(p)
        if p.props.pagebb:
            data += ' data-pagebb="1"'
        return f'<div class="{cls}" style="{css}"{data}>{inner}</div>'

    def _first_text_props(self, p: Paragraph):
        def find(items):
            for it in items:
                if isinstance(it, TextItem):
                    return it.props
                if isinstance(it, FieldItem):
                    r = find(it.items)
                    if r is not None:
                        return r
            return None
        for it in p.marker:
            if isinstance(it, TextItem):
                return it.props
        r = find(p.items)
        if r is not None:
            return r
        if self.doc.fonts:
            return CharProps(font=self.doc.default_font, size=24)
        return None

    def _para_base_line_height(self, p: Paragraph) -> float:
        best = 0.0

        def visit(items):
            nonlocal best
            for it in items:
                if isinstance(it, TextItem):
                    best = max(best, self._font_line_ratio(it.props.font) * it.props.size / 2.0)
                elif isinstance(it, FieldItem):
                    if it.props:
                        best = max(best, self._font_line_ratio(it.props.font) * it.props.size / 2.0)
                    visit(it.items)
                elif isinstance(it, ShapeItem):
                    pass

        visit(p.items)
        for it in p.marker:
            if isinstance(it, TextItem):
                best = max(best, self._font_line_ratio(it.props.font) * it.props.size / 2.0)
        if best <= 0:
            idx = self.doc.default_font
            best = self._font_line_ratio(idx) * 12.0
        return best

    def _font_line_ratio(self, font_idx: int) -> float:
        f = self.doc.font(font_idx)
        name = (f.name or "Times New Roman").strip()
        if name.lower() in self._line_ratio_cache:
            return self._line_ratio_cache[name.lower()]
        ratio = None
        try:
            from .fonts import FontLibrary
            lib = _FONT_LIBRARY
            files = lib.find(name)
            path = files.get("normal")
            if path is not None:
                from fontTools.ttLib import TTFont, TTCollection
                if path.suffix.lower() == ".ttc":
                    font = TTCollection(str(path)).fonts[0]
                else:
                    font = TTFont(str(path))
                upm = font["head"].unitsPerEm
                h = font["hhea"]
                ratio = (h.ascent - h.descent + h.lineGap) / upm
        except Exception:
            ratio = None
        if ratio is None or ratio <= 0:
            n = name.lower()
            if "calibri" in n:
                ratio = 1.2207
            elif "cambria" in n:
                ratio = 1.17
            elif any(k in n for k in ("times", "georgia")):
                ratio = 1.15
            elif any(k in n for k in ("courier", "consolas")):
                ratio = 1.13
            elif any(k in n for k in ("arial", "helvetica")):
                ratio = 1.15
            else:
                ratio = 1.2
        self._line_ratio_cache[name.lower()] = ratio
        return ratio

    def _para_data(self, p: Paragraph) -> str:
        stops = []
        for t in p.props.tabs:
            if t.kind == "bar":
                continue
            stops.append({"pos": t.pos / 20.0, "kind": t.kind})
        if not stops:
            return f' data-deftab="{p.props.default_tab/20.0:g}"'
        import json
        return (f' data-deftab="{p.props.default_tab/20.0:g}"'
                f' data-tabs="{attr(json.dumps(stops))}"')

    def _para_css(self, p: Paragraph) -> str:
        pr = p.props
        css = []
        base = self._first_text_props(p)
        if base is not None:
            f = self.doc.font(base.font)
            name = (f.name or "Times New Roman").strip()
            alias = self._font_alias.get(name.lower())
            fam = f"'{alias}'" if alias else f"'{name.replace(chr(39), '')}'"
            css.append(f"font-family:{fam},{self._font_fallback(name, f.family)}")
            css.append(f"font-size:{pt(base.size/2.0)}")
        if pr.align == "center":
            css.append("text-align:center")
        elif pr.align == "right":
            css.append("text-align:right")
        elif pr.align == "justify":
            css.append("text-align:justify")
        elif pr.align == "distribute":
            css.append("text-align:justify")
        if pr.li:
            css.append(f"margin-left:{pt(pr.li/20)}")
        if pr.ri:
            css.append(f"margin-right:{pt(pr.ri/20)}")
        if pr.fi:
            css.append(f"text-indent:{pt(pr.fi/20)}")
        base_lh = self._para_base_line_height(p)
        extra = 0.0
        if pr.sl and pr.slmult:
            target_lh = base_lh * pr.sl / 240.0
            extra = max(0.0, target_lh - base_lh)
            css.append(f"line-height:{pt(target_lh)}")
        elif pr.sl:
            val = abs(pr.sl) / 20.0
            if pr.sl > 0:
                # Positive \sl without \slmult means "at least".
                val = max(val, base_lh)
            css.append(f"line-height:{pt(val)}")
            if pr.sl < 0:
                extra = 0.0
            else:
                extra = max(0.0, val - base_lh)
        else:
            css.append(f"line-height:{pt(base_lh)}")
        base_size = base.size / 2.0 if base is not None else 12.0
        mt = (0.67 * base_size if pr.sb_auto else pr.sb / 20.0) - extra / 2.0
        mb = (0.67 * base_size if pr.sa_auto else pr.sa / 20.0) + extra / 2.0
        if mt:
            css.append(f"margin-top:{pt(mt)}")
        if mb:
            css.append(f"margin-bottom:{pt(mb)}")
        if pr.shading is not None:
            col = self.doc.color(pr.shading)
            if col:
                fg = self.doc.color(pr.shading_fg) or (0, 0, 0)
                css.append(f"background-color:{hexcolor(shade_color(col, fg, pr.shading_pattern))}")
        if pr.pagebb:
            css.append("break-before:page")
        if pr.rtl:
            css.append("direction:rtl")
        if pr.keepn:
            css.append("break-after:avoid")
        if pr.keep:
            css.append("break-inside:avoid")
        if pr.frame:
            css.append("position:absolute")
        return ";".join(css)

    def _render_para_inner(self, p: Paragraph) -> str:
        out: list[str] = []
        # list marker
        if p.marker:
            marker = list(p.marker)
            jc = (p.list_info or {}).get("jc", 0)
            align = {1: "center", 2: "right"}.get(jc, "left")
            if align == "left":
                out.append(self._render_marker_items(marker))
                if p.marker_auto_tab:
                    out.append('<span class="rtf-tab" data-kind="left" data-pos="0"></span>')
            else:
                while marker and isinstance(marker[-1], TabItem):
                    marker.pop()
                hang = -p.props.fi
                marker_html = self._render_marker_items(marker)
                out.append(
                    f'<span class="rtf-marker" style="width:{pt(max(0,hang)/20)};'
                    f'text-align:{align}">{marker_html}</span>'
                )
        out.append(self._render_items(p.items, p))
        return "".join(out)

    def _render_marker_items(self, items: list) -> str:
        parts = []
        for it in items:
            if isinstance(it, TextItem):
                parts.append(self._render_text(it.text, it.props))
            elif isinstance(it, TabItem):
                parts.append('<span class="rtf-tab" data-kind="left" data-pos="0"></span>')
        return "".join(parts)

    def _render_items(self, items: list, p: Optional[Paragraph] = None) -> str:
        parts = []
        for it in items:
            if isinstance(it, TextItem):
                parts.append(self._render_text(it.text, it.props))
            elif isinstance(it, TabItem):
                parts.append('<span class="rtf-tab" data-kind="left" data-pos="0"></span>')
            elif isinstance(it, BreakItem):
                if it.kind == "line":
                    parts.append("<br>")
                elif it.kind == "page":
                    parts.append('<div class="rtf-page-break"></div>')
                elif it.kind == "column":
                    parts.append('<br style="break-after:column">')
            elif isinstance(it, ImageItem):
                parts.append(self._render_image(it))
            elif isinstance(it, FieldItem):
                parts.append(self._render_field(it))
            elif isinstance(it, FootnoteRef):
                if it.note not in self._section_notes:
                    self._section_notes.append(it.note)
                parts.append(
                    f'<sup class="rtf-fnref"><a id="rtf-fnref{it.note.number}" '
                    f'href="#rtf-fn{it.note.number}">{it.note.number}</a></sup>'
                )
            elif isinstance(it, Bookmark):
                parts.append(f'<a id="{attr(it.name)}"></a>')
            elif isinstance(it, ShapeItem):
                parts.append(self._render_shape(it.shape, p))
        return "".join(parts)

    # ------------------------------------------------------------------
    # Character formatting
    # ------------------------------------------------------------------
    def _render_text(self, text: str, cp: CharProps) -> str:
        if not text:
            return ""
        is_symbol = self._is_symbol_font(cp)
        if is_symbol:
            text = "".join(PUA_TRANSLATION.get(ord(ch), ch) for ch in text)
        else:
            text = "".join(PUA_TRANSLATION.get(ord(ch), ch) for ch in text)
        style = self._char_css(cp)
        body = esc(text)
        if cp.hidden and not self.show_hidden:
            return ""
        if cp.revision == "insert":
            body = f'<ins class="rtf-ins" style="{style}">{body}</ins>'
            return body
        if cp.revision == "delete":
            body = f'<del class="rtf-del" style="{style}">{body}</del>'
            return body
        if style:
            body = f'<span style="{style}">{body}</span>'
        if cp.vert == "super":
            return (f'<sup style="line-height:0;font-size:100%;vertical-align:0;'
                    f'position:relative;top:{pt(-cp.size / 2.0 * 0.33)}">{body}</sup>')
        if cp.vert == "sub":
            return (f'<sub style="line-height:0;font-size:100%;vertical-align:0;'
                    f'position:relative;top:{pt(cp.size / 2.0 * 0.14)}">{body}</sub>')
        return body

    @staticmethod
    def _font_fallback(name: str, family: str) -> str:
        n = name.lower()
        if any(k in n for k in ("courier", "consolas", "mono", "lucida console")):
            return "monospace"
        if any(k in n for k in ("brush", "script", "hand", "comic")):
            return "cursive"
        if any(k in n for k in ("old english", "blackletter", "gothic")):
            return "fantasy"
        if family in ("froman",):
            return "serif"
        if family in ("fswiss", "fmodern"):
            return "sans-serif"
        if any(k in n for k in ("times", "georgia", "cambria", "garamond",
                                "book antiqua", "palatino", "constantia")):
            return "serif"
        if any(k in n for k in ("calibri", "arial", "helvetica", "verdana",
                                "tahoma", "segoe", "aptos", "futura",
                                "gill", "trebuchet")):
            return "sans-serif"
        return FONT_FALLBACK.get(family, "serif")

    def _is_symbol_font(self, cp: CharProps) -> bool:
        f = self.doc.font(cp.font)
        return f.charset == 2 or f.name.strip().lower() in {
            "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings",
            "marlett", "mt extra",
        }

    def _char_css(self, cp: CharProps) -> str:
        css = []
        f = self.doc.font(cp.font)
        name = (f.name or "Times New Roman").strip()
        alias = self._font_alias.get(name.lower())
        fallback = self._font_fallback(name, f.family)
        if alias:
            css.append(f"font-family:'{alias}',{fallback}")
        else:
            css.append(f"font-family:'{name.replace(chr(39), '')}',{fallback}")
        size = cp.size / 2.0
        css.append(f"font-size:{pt(size)}")
        if cp.bold:
            css.append("font-weight:bold")
        if cp.italic:
            css.append("font-style:italic")
        if cp.underline:
            css.append("text-decoration-line:underline")
            style = cp.underline
            if style == "double":
                css.append("text-decoration-style:double")
            elif style in ("dotted",):
                css.append("text-decoration-style:dotted")
            elif style in ("dashed", "dash-dot", "dash-dot-dot", "long-dash"):
                css.append("text-decoration-style:dashed")
            elif style in ("wave", "heavy-wave", "double-wave"):
                css.append("text-decoration-style:wavy")
            if style in ("thick", "heavy-wave"):
                css.append("text-decoration-thickness:2px")
        if cp.strike:
            css.append("text-decoration-line:line-through")
            if cp.underline:
                css.append("text-decoration-line:underline line-through")
        if cp.caps:
            css.append("text-transform:uppercase")
        if cp.smallcaps:
            css.append("font-variant:small-caps")
        col = self.doc.color(cp.color)
        if col:
            css.append(f"color:{hexcolor(col)}")
        hl = self.doc.color(cp.highlight) if cp.highlight else None
        if hl:
            css.append(f"background-color:{hexcolor(hl)}")
        elif cp.shading is not None and cp.shading_pattern and cp.shading_pattern > 0:
            sh = self.doc.color(cp.shading)
            if sh:
                fg = self.doc.color(cp.shading_fg) or (0, 0, 0)
                css.append(f"background-color:{hexcolor(shade_color(sh, fg, cp.shading_pattern))}")
        if cp.vert == "super":
            css.append(f"font-size:{pt(cp.size / 2.0 * 0.65)}")
        elif cp.vert == "sub":
            css.append(f"font-size:{pt(cp.size / 2.0 * 0.65)}")
        elif cp.vert == "up":
            css.append(f"vertical-align:{pt(cp.vert_offset/2)}")
        elif cp.vert == "down":
            css.append(f"vertical-align:{pt(-cp.vert_offset/2)}")
        if cp.expand:
            css.append(f"letter-spacing:{pt(cp.expand/4)}")
        elif cp.expand_twips:
            css.append(f"letter-spacing:{pt(cp.expand_twips/20)}")
        if cp.scale != 100:
            css.append("display:inline-block")
            css.append(f"transform:scaleX({cp.scale/100.0:.3f})")
            css.append("transform-origin:left center")
        if cp.outline:
            col = self.doc.color(cp.color) or (0, 0, 0)
            css.append("color:transparent")
            css.append(f"-webkit-text-stroke:0.6pt {hexcolor(col)}")
        if cp.shadow:
            css.append("text-shadow:1pt 1pt 0 #808080")
        if cp.rtl:
            css.append("direction:rtl")
            css.append("unicode-bidi:embed")
        return ";".join(css)

    # ------------------------------------------------------------------
    # Images / shapes / fields
    # ------------------------------------------------------------------
    def _render_image(self, img: ImageItem) -> str:
        if img.mime not in ("image/png", "image/jpeg", "image/gif", "image/webp",
                            "image/svg+xml"):
            w = pt(img.width_pt)
            h = pt(img.height_pt)
            return (f'<span class="rtf-unsupported-image" style="width:{w};height:{h};'
                    f'line-height:{h}">image</span>')
        b64 = base64.b64encode(img.data).decode("ascii")
        src = f"data:{img.mime};base64,{b64}"
        w = img.width_pt
        h = img.height_pt
        inner = (f'<img class="rtf-image" src="{src}" width="{max(1, round(w))}" '
                 f'height="{max(1, round(h))}" '
                 f'style="width:{pt(w)};height:{pt(h)}" alt="">')
        if img.crop_l or img.crop_r or img.crop_t or img.crop_b:
            cw = max(1.0, w - img.crop_l - img.crop_r)
            ch = max(1.0, h - img.crop_t - img.crop_b)
            inner = (f'<span class="rtf-image-wrap" style="width:{pt(cw)};height:{pt(ch)}">'
                     f'<span style="display:inline-block;margin-left:{pt(-img.crop_l)};'
                     f'margin-top:{pt(-img.crop_t)}">{inner}</span></span>')
        return inner

    def _render_shape(self, shape: Shape, p: Optional[Paragraph]) -> str:
        self._shape_index += 1
        css = [
            f"left:{pt(shape.left/20)}",
            f"top:{pt(shape.top/20)}",
            f"width:{pt(shape.width/20)}",
            f"height:{pt(shape.height/20)}",
            f"z-index:{shape.z}",
        ]
        if shape.fill:
            css.append(f"background:{hexcolor(shape.fill)}")
        if shape.line:
            css.append(f"border:{max(0.25, shape.line_width):.2f}pt solid {hexcolor(shape.line)}")
        if shape.shape_type == 2:
            css.append("border-radius:6pt")
        elif shape.shape_type == 3:
            css.append("border-radius:50%")
        css.append(f"padding:{pt(shape.pad_t)} {pt(shape.pad_r)} {pt(shape.pad_b)} {pt(shape.pad_l)}")
        inner = "".join(self._render_block(b) for b in shape.blocks)
        if not inner and shape.text:
            inner = esc(shape.text)
        return (f'<div class="rtf-shape" data-shape="{self._shape_index}" '
                f'style="{";".join(css)}"><div class="rtf-shape-content">{inner}</div></div>')

    def _render_field(self, field: FieldItem) -> str:
        instr = field.instr.strip()
        upper = instr.upper()
        result = self._render_items(field.items)
        if field.blocks:
            result += "".join(self._render_block(b) for b in field.blocks)
        if upper.startswith("HYPERLINK"):
            href = self._hyperlink_target(instr)
            if href:
                return f'<a class="rtf-link" href="{attr(href)}">{result or attr(href)}</a>'
            return result
        if upper.startswith("PAGE") and not upper.startswith("PAGEREF"):
            return (f'<span class="rtf-field rtf-field-page" data-field="PAGE">'
                    f'{result or "1"}</span>')
        if upper.startswith("NUMPAGES"):
            return (f'<span class="rtf-field rtf-field-page" data-field="NUMPAGES">'
                    f'{result or "1"}</span>')
        if upper.startswith("SECTIONPAGES"):
            return (f'<span class="rtf-field rtf-field-page" data-field="SECTIONPAGES">'
                    f'{result or "1"}</span>')
        if upper.startswith("SYMBOL"):
            if result:
                return result
            sym = self._symbol_from_instr(instr)
            if sym:
                return sym
            return ""
        return result

    def _hyperlink_target(self, instr: str) -> str:
        m = re.search(r'HYPERLINK\s+(?:"([^"]*)"|(\S+))', instr, re.I)
        url = ""
        if m:
            url = m.group(1) if m.group(1) is not None else m.group(2)
        bm = re.search(r'\\l\s+"([^"]+)"', instr, re.I)
        if bm:
            if url:
                return url + "#" + bm.group(1)
            return "#" + bm.group(1)
        return url

    def _symbol_from_instr(self, instr: str) -> str:
        m = re.search(r"SYMBOL\s+(-?\d+)", instr, re.I)
        if not m:
            return ""
        try:
            code = int(m.group(1))
        except ValueError:
            return ""
        if code < 0:
            code += 65536
        if code in PUA_TRANSLATION:
            return esc(PUA_TRANSLATION[code])
        try:
            return esc(chr(code))
        except ValueError:
            return ""

    # ------------------------------------------------------------------
    # Tables
    # ------------------------------------------------------------------
    def _render_table(self, table: Table) -> str:
        trgaph = table.trgaph / 20.0
        width = table.width / 20.0 if table.width else 0
        margin_left = table.trleft / 20.0
        style = ["border-collapse:collapse", "table-layout:fixed"]
        if width:
            style.append(f"width:{pt(width)}")
        if margin_left:
            style.append(f"margin-left:{pt(margin_left)}")
        if table.alignment == "center":
            style.append("margin-left:auto;margin-right:auto")
        elif table.alignment == "right":
            style.append("margin-left:auto")
        out = [f'<table class="rtf-table" style="{";".join(style)}">']
        if table.col_widths:
            out.append("<colgroup>")
            for w in table.col_widths:
                out.append(f'<col style="width:{pt(w/20)}">')
            out.append("</colgroup>")
        # header rows
        header_rows = [r for r in table.rows if r.header]
        body_rows = [r for r in table.rows if not r.header]
        if header_rows:
            out.append("<thead>")
            for row in header_rows:
                out.append(self._render_row(row, trgaph))
            out.append("</thead>")
        out.append("<tbody>")
        for row in body_rows:
            out.append(self._render_row(row, trgaph))
        out.append("</tbody></table>")
        return "".join(out)

    def _render_row(self, row: Row, trgaph: float) -> str:
        style = []
        if row.height:
            h = abs(row.height) / 20.0
            style.append(f"height:{pt(h)}")
        if row.align == "center":
            style.append("text-align:center")
        return f'<tr style="{";".join(style)}">{self._render_cells(row, trgaph)}</tr>'

    def _render_cells(self, row: Row, trgaph: float) -> str:
        out = []
        rowpad = row.padding or {}
        for cell in row.cells:
            if cell.skip:
                continue
            style = []
            w = cell.props.get("_w")
            if w:
                style.append(f"width:{pt(w/20)}")
            pad = cell.props.get("padding")
            if not pad and rowpad:
                pad = {
                    "clpadl": rowpad.get("trpaddl"),
                    "clpadr": rowpad.get("trpaddr"),
                    "clpadt": rowpad.get("trpaddt"),
                    "clpadb": rowpad.get("trpaddb"),
                }
            if pad:
                left = pad.get("clpadl") or pad.get("clpadfl")
                right = pad.get("clpadr") or pad.get("clpadfr")
                top = pad.get("clpadt") or pad.get("clpadft")
                bottom = pad.get("clpadb") or pad.get("clpadfb")
                if left is not None:
                    style.append(f"padding-left:{pt(left/20)}")
                if right is not None:
                    style.append(f"padding-right:{pt(right/20)}")
                if top is not None:
                    style.append(f"padding-top:{pt(top/20)}")
                if bottom is not None:
                    style.append(f"padding-bottom:{pt(bottom/20)}")
            borders = cell.props.get("borders") or {}
            for side, b in borders.items():
                if b.style == "none":
                    style.append(f"border-{side}:none")
                else:
                    width = self._border_width(b)
                    style.append(
                        f"border-{side}:{width:.2f}pt {BORDER_STYLES.get(b.style,'solid')} "
                        f"{self._border_color(b)}"
                    )
            if cell.props.get("shading") is not None:
                col = self.doc.color(cell.props["shading"])
                if col:
                    fg = self.doc.color(cell.props.get("shading_fg")) or (0, 0, 0)
                    style.append(f"background-color:{hexcolor(shade_color(col, fg, cell.props.get('shading_pattern')))}")
            valign = cell.props.get("valign", "top")
            style.append(f"vertical-align:{valign}")
            span = ""
            if cell.colspan > 1:
                span += f' colspan="{cell.colspan}"'
            if cell.rowspan > 1:
                span += f' rowspan="{cell.rowspan}"'
            inner = "".join(self._render_block(b) for b in cell.blocks)
            out.append(f'<td class="rtf-cell"{span} style="{";".join(style)}">{inner}</td>')
        return "".join(out)

    @staticmethod
    def _border_width(border: Border) -> float:
        width = max(0.25, border.width / 20.0)
        if border.style == "double":
            width = max(3.0, width)
        elif border.style in ("dotted", "dashed", "dashed-small", "hairline"):
            width = max(0.75, width)
        return width

    def _border_color(self, border: Border) -> str:
        if border.color and border.color > 0:
            col = self.doc.color(border.color)
            if col:
                return hexcolor(col)
        return "#000000"

    # ------------------------------------------------------------------
    # JS layout
    # ------------------------------------------------------------------
    def _script(self) -> str:
        return r"""
(function () {
  function pxToPt(px) { return px * 72 / 96; }
  function originOf(el) {
    var cell = el.closest('.rtf-cell') || el.closest('td');
    var base = cell || el.closest('.rtf-content') || document.body;
    var r = base.getBoundingClientRect();
    var cs = getComputedStyle(base);
    return r.left + parseFloat(cs.paddingLeft || '0') + parseFloat(cs.borderLeftWidth || '0');
  }
  function textWidthAfter(tab, nextTab, end) {
    var range = document.createRange();
    range.setStartAfter(tab);
    if (nextTab) range.setEndBefore(nextTab);
    else range.setEndAfter(end);
    try { return range.getBoundingClientRect().width; } catch (e) { return 0; }
  }
  function decimalWidth(tab, nextTab, end) {
    var node = tab.nextSibling;
    while (node) {
      if (node === nextTab) break;
      if (node.nodeType === 3) {
        var idx = node.data.indexOf('.');
        if (idx >= 0) {
          var r = document.createRange();
          r.setStart(node, 0);
          r.setEnd(node, idx);
          return r.getBoundingClientRect().width;
        }
      }
      if (node.querySelector) {
        var walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
        var t;
        while ((t = walker.nextNode())) {
          var j = t.data.indexOf('.');
          if (j >= 0) {
            var rr = document.createRange();
            rr.setStart(t, 0);
            rr.setEnd(t, j);
            return rr.getBoundingClientRect().width;
          }
        }
      }
      node = node.nextSibling;
    }
    return textWidthAfter(tab, nextTab, end);
  }
  function parseStops(par) {
    var stops = [];
    par.querySelectorAll('.rtf-tab[data-pos]').forEach(function (t) {
      var v = parseFloat(t.getAttribute('data-pos'));
      if (!isNaN(v)) stops.push({ pos: v, kind: t.getAttribute('data-kind') || 'left' });
    });
    par.querySelectorAll(':scope > .rtf-border-group .rtf-tab').forEach(function(){});
    return stops;
  }
  function layoutTabs(par) {
    var tabs = Array.prototype.slice.call(par.querySelectorAll('.rtf-tab'));
    if (!tabs.length) return;
    var origin = originOf(par);
    var custom = [];
    try {
      var raw = par.getAttribute('data-tabs');
      if (raw) {
        JSON.parse(raw).forEach(function (s) {
          if (s && typeof s.pos === 'number' && s.pos > 0) {
            custom.push({ pos: s.pos, kind: s.kind || 'left' });
          }
        });
      }
    } catch (e) {}
    custom.sort(function (a, b) { return a.pos - b.pos; });
    var defaultStep = parseFloat(par.getAttribute('data-deftab') || '36');
    var i;
    for (i = 0; i < tabs.length; i++) {
      var tab = tabs[i];
      tab.style.display = 'inline-block';
      tab.style.width = '0px';
      var x = pxToPt(tab.getBoundingClientRect().left - origin);
      var nextTab = null;
      for (var k = i + 1; k < tabs.length; k++) { nextTab = tabs[k]; break; }
      var stop = null, kind = 'left';
      for (var c = 0; c < custom.length; c++) {
        if (custom[c].pos > x + 0.05) { stop = custom[c].pos; kind = custom[c].kind; break; }
      }
      if (stop === null) {
        stop = (Math.floor(x / defaultStep) + 1) * defaultStep;
      }
      var w = stop - x;
      var segW = 0;
      if (kind === 'right' || kind === 'center' || kind === 'decimal') {
        segW = kind === 'decimal'
          ? decimalWidth(tab, nextTab, par)
          : textWidthAfter(tab, nextTab, par);
        segW = pxToPt(segW);
        if (kind === 'right') w -= segW;
        else if (kind === 'center') w -= segW / 2;
        else w -= segW;
      }
      if (!isFinite(w)) w = 0;
      if (w < 0) w = 0;
      tab.style.width = w + 'pt';
    }
  }
  function paginate() {
    var originals = Array.prototype.slice.call(document.querySelectorAll('.rtf-page'));
    originals.forEach(function (page) {
      var content = page.querySelector('.rtf-content');
      if (!content) return;
      var cs = getComputedStyle(page);
      var ph = parseFloat(cs.getPropertyValue('--rtf-ph')) || (page.getBoundingClientRect().height * 72 / 96);
      var avail = (ph * 96 / 72) - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);
      var kids = Array.prototype.slice.call(content.children);
      content.innerHTML = '';
      var current = page;
      function newPage() {
        var clone = current.cloneNode(true);
        var c = clone.querySelector('.rtf-content');
        if (c) c.innerHTML = '';
        clone.removeAttribute('id');
        clone.removeAttribute('data-page-start');
        current.parentNode.insertBefore(clone, current.nextSibling);
        current = clone;
      }
      function afterBreak(child) {
        var isBreak = (child.classList && child.classList.contains('rtf-page-break')) ||
                      (child.querySelector && child.querySelector('.rtf-page-break'));
        if (isBreak) {
          newPage();
          content = current.querySelector('.rtf-content');
        }
      }
      function place(child) {
        if (child.getAttribute('data-pagebb') === '1' && content.children.length) {
          newPage(); content = current.querySelector('.rtf-content');
        }
        content.appendChild(child);
        var foot = child.classList && child.classList.contains('rtf-footnotes');
        if (foot) { afterBreak(child); return; }
        var h = content.getBoundingClientRect().height;
        if (h > avail + 1 && content.children.length > 1) {
          child.parentNode.removeChild(child);
          newPage();
          content = current.querySelector('.rtf-content');
          place(child);
          return;
        }
        afterBreak(child);
      }
      kids.forEach(place);
    });
  }
  function layoutAll() {
    document.querySelectorAll('.rtf-p').forEach(layoutTabs);
  }
  function pageNumbers() {
    var pages = Array.prototype.slice.call(document.querySelectorAll('.rtf-page'));
    var num = 1;
    pages.forEach(function (p, i) {
      var ps = p.getAttribute('data-page-start');
      if (ps) num = parseInt(ps, 10) || 1;
      var sectionCount = 1;
      var next = pages[i + 1];
      if (!next || next.getAttribute('data-page-start') ||
          next.getAttribute('data-section') !== p.getAttribute('data-section')) {
        var sid = p.getAttribute('data-section');
        sectionCount = pages.filter(function (q) {
          return q.getAttribute('data-section') === sid;
        }).length;
      }
      p.querySelectorAll('.rtf-field-page').forEach(function (el) {
        var f = el.getAttribute('data-field');
        if (f === 'PAGE') el.textContent = String(num);
        else if (f === 'NUMPAGES') el.textContent = String(pages.length);
        else if (f === 'SECTIONPAGES') el.textContent = String(sectionCount);
      });
      num += 1;
    });
  }
  var started = false;
  function run() {
    if (started) return;
    started = true;
    if (!document.body.classList.contains('rtf-continuous')) {
      try { paginate(); } catch (e) {}
    }
    layoutAll();
    pageNumbers();
  }
  window.addEventListener('beforeprint', function () { layoutAll(); pageNumbers(); });
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(run);
  window.addEventListener('load', run);
})();
"""
