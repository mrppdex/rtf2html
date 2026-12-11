"""DOCX (OOXML WordprocessingML) importer.

Produces the same internal document model as the RTF importer, so the HTML
renderer and Word-metric layout rules are shared.

The importer follows Word's handling of the OOXML document model:

* style inheritance (docDefaults -> paragraph/character styles -> direct)
* theme fonts and theme colours
* section properties and header/footer references
* numbering definitions and counters
* tables with gridSpan/vMerge, cell margins, borders and shading
* fields, hyperlinks, footnotes/endnotes, revisions
* VML pictures/text boxes and DrawingML inline/anchor pictures
"""
from __future__ import annotations

import base64
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional
from xml.etree import ElementTree as ET

from .model import (
    Border, BorderSet, Bookmark, BreakItem, Cell, CharProps, Document, FieldItem,
    Font, Footnote, FootnoteRef, ImageItem, PageBreak, Paragraph, ParaProps,
    Row, Section, Shape, ShapeItem, TabItem, TabStop, Table, TextItem,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def q(ns: str, tag: str) -> str:
    return "{%s}%s" % (ns, tag)


def ln(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def ch(e, name: str, ns: str = W):
    if e is None:
        return None
    return e.find(q(ns, name))


def chs(e, name: str, ns: str = W):
    if e is None:
        return []
    return e.findall(q(ns, name))


def wval(e, default=None):
    if e is None:
        return default
    v = e.get(q(W, "val"))
    return default if v is None else v


def onoff(e, default=False) -> bool:
    if e is None:
        return default
    v = e.get(q(W, "val"))
    if v is None:
        return True
    return v.lower() not in ("0", "false", "off", "none")


def twips(e, default=0) -> int:
    if e is None:
        return default
    try:
        return int(e.get(q(W, "w"), default))
    except (TypeError, ValueError):
        return default


def emu_to_pt(v) -> float:
    try:
        return float(v) / 12700.0
    except (TypeError, ValueError):
        return 0.0


def hex_to_rgb(value: str):
    value = (value or "").strip().lstrip("#")
    if len(value) == 6:
        try:
            return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))
        except ValueError:
            pass
    return None


HIGHLIGHT = {
    "black": "000000", "blue": "0000FF", "cyan": "00FFFF", "green": "00FF00",
    "magenta": "FF00FF", "red": "FF0000", "yellow": "FFFF00", "white": "FFFFFF",
    "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
    "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000",
    "darkGray": "808080", "lightGray": "C0C0C0",
}

UNDERLINE = {
    "single": "single", "words": "words", "double": "double",
    "thick": "thick", "dotted": "dotted", "dottedHeavy": "dotted",
    "dash": "dashed", "dashedHeavy": "dashed", "dashLong": "dashed",
    "dashLongHeavy": "dashed", "dotDash": "dash-dot",
    "dashDotHeavy": "dash-dot", "dotDotDash": "dash-dot-dot",
    "dashDotDotHeavy": "dash-dot-dot", "wave": "wave",
    "wavyHeavy": "heavy-wave", "wavyDouble": "double-wave", "none": None,
}

BORDER_STYLE = {
    "single": "single", "thick": "thick", "double": "double",
    "dotted": "dotted", "dashed": "dashed", "dotDash": "dashed",
    "dotDotDash": "dashed", "triple": "triple", "thinThickSmallGap": "double",
    "thickThinSmallGap": "double", "thinThickThinSmallGap": "triple",
    "wave": "single", "doubleWave": "double",
    "dashSmallGap": "dashed", "dotDash": "dashed", "dotDotDash": "dashed",
}

NUMFMT = {
    "decimal": 0, "upperRoman": 1, "lowerRoman": 2, "upperLetter": 3,
    "lowerLetter": 4, "ordinal": 5, "cardinalText": 6, "ordinalText": 7,
    "decimalZero": 22, "bullet": 23, "none": 255,
    "decimalFullWidth": 0, "decimalHalfWidth": 0, "decimalEnclosedCircle": 0,
    "decimalEnclosedFullstop": 0, "decimalEnclosedParen": 0,
    "decimalEnclosedCircleChinese": 0, "ideographTraditional": 0,
    "chineseCounting": 0, "taiwaneseCounting": 0, "japaneseCounting": 0,
    "koreanCounting": 0, "hebrew1": 0, "arabicAlpha": 0, "arabicAbjad": 0,
}


@dataclass
class StyleDef:
    sid: str
    typ: str
    name: str = ""
    based: Optional[str] = None
    link: Optional[str] = None
    ppr: dict = field(default_factory=dict)
    rpr: dict = field(default_factory=dict)
    tblpr: dict = field(default_factory=dict)
    default: bool = False


@dataclass
class NumLevel:
    ilvl: int = 0
    start: int = 1
    fmt: str = "decimal"
    text: str = "%1."
    jc: str = "left"
    suff: str = "tab"
    ppr: dict = field(default_factory=dict)
    rpr: dict = field(default_factory=dict)


@dataclass
class NumDef:
    num_id: int
    abstract_id: int
    levels: dict[int, NumLevel] = field(default_factory=dict)
    start_override: dict[int, int] = field(default_factory=dict)
    lvl_override: dict[int, NumLevel] = field(default_factory=dict)


class DocxParser:
    def __init__(self, data: bytes):
        self.zip = zipfile.ZipFile(io.BytesIO(data))
        self.names = set(self.zip.namelist())
        self.doc = Document()
        self.doc.colors = [None]
        self._color_ids: dict[str, int] = {}
        self._font_ids: dict[str, int] = {}
        self.doc.fonts = []
        self.doc.font_map = {}
        self.theme_fonts = {"major": "Times New Roman", "minor": "Times New Roman"}
        self.theme_colors: dict[str, str] = {}
        self.styles: dict[str, StyleDef] = {}
        self.default_para = ""
        self.default_char = ""
        self.default_table = ""
        self.doc_ppr: dict = {}
        self.doc_rpr: dict = {}
        self.rels: dict[str, tuple[str, str]] = {}
        self.numbering: dict[int, NumDef] = {}
        self.num_counters: dict[int, dict[int, int]] = {}
        self.notes: dict[tuple[str, str], Footnote] = {}
        self.note_num = 0
        self.field_stack: list[dict] = []
        self.sect = Section()
        self.section_headers: list[tuple[dict, dict]] = []
        self.pending_page_break = False
        self.default_tab = 720

    # ------------------------------------------------------------------
    # Public
    # ------------------------------------------------------------------
    def parse(self) -> Document:
        self._read_theme()
        self._read_rels()
        self._read_settings()
        self._read_styles()
        self._read_numbering()
        self._read_notes()
        root = self._xml("word/document.xml")
        body = ch(root, "body")
        if body is None:
            return self.doc
        # Set default font from docDefaults so empty documents still resolve.
        base_font = self.doc_rpr.get("font_name") or self.theme_fonts.get("minor")
        self.doc.default_font = self.font_id(base_font or "Times New Roman")
        self._parse_blocks(body, self.sect.blocks, top_level=True)
        self._finish_section(ch(body, "sectPr"))
        if not self.doc.sections and self.sect.blocks:
            self.doc.sections.append(self.sect)
        self.doc.default_font = self.font_id(base_font or "Times New Roman")
        if not self.doc.fonts:
            self.doc.fonts.append(Font())
            self.doc.font_map[0] = self.doc.fonts[0]
        return self.doc

    # ------------------------------------------------------------------
    # Package helpers
    # ------------------------------------------------------------------
    def _xml(self, part: str):
        if part not in self.names:
            return None
        return ET.fromstring(self.zip.read(part))

    def _read_rels(self):
        root = self._xml("word/_rels/document.xml.rels")
        if root is None:
            return
        for rel in root:
            rid = rel.get("Id")
            target = rel.get("Target") or ""
            typ = rel.get("Type") or ""
            mode = rel.get("TargetMode") or ""
            if mode == "External":
                self.rels[rid] = (target, "External:" + target)
                continue
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("word/"):
                target = "word/" + target
            self.rels[rid] = (target, typ)

    def _part_rels(self, part: str) -> dict[str, tuple[str, str]]:
        base = part.rsplit("/", 1)[0]
        name = part.rsplit("/", 1)[-1]
        root = self._xml(f"{base}/_rels/{name}.rels")
        out = {}
        if root is not None:
            for rel in root:
                target = rel.get("Target") or ""
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif not target.startswith("word/"):
                    target = "word/" + target
                out[rel.get("Id")] = (target, rel.get("Type") or "")
        return out

    def font_id(self, name: Optional[str]) -> int:
        name = (name or "Times New Roman").strip() or "Times New Roman"
        key = name.lower()
        if key in self._font_ids:
            return self._font_ids[key]
        idx = len(self.doc.fonts)
        f = Font(name=name)
        self.doc.fonts.append(f)
        self.doc.font_map[idx] = f
        self._font_ids[key] = idx
        return idx

    def color_id(self, value: Optional[str]) -> int:
        if not value:
            return 0
        value = value.strip().lstrip("#").upper()
        if value in ("AUTO", ""):
            return 0
        if value in self._color_ids:
            return self._color_ids[value]
        rgb = hex_to_rgb(value)
        if rgb is None:
            return 0
        idx = len(self.doc.colors)
        self.doc.colors.append(rgb)
        self._color_ids[value] = idx
        return idx

    # ------------------------------------------------------------------
    # Theme / styles
    # ------------------------------------------------------------------
    def _read_theme(self):
        root = self._xml("word/theme/theme1.xml")
        if root is None:
            return
        fs = root.find(".//" + q(A, "fontScheme"))
        if fs is not None:
            for which in ("major", "minor"):
                node = fs.find(q(A, which + "Font"))
                if node is not None:
                    latin = node.find(q(A, "latin"))
                    if latin is not None and latin.get("typeface"):
                        self.theme_fonts[which] = latin.get("typeface")
        clr = root.find(".//" + q(A, "clrScheme"))
        if clr is not None:
            for item in clr:
                name = ln(item.tag)
                srgb = item.find(q(A, "srgbClr"))
                sysc = item.find(q(A, "sysClr"))
                if srgb is not None and srgb.get("val"):
                    self.theme_colors[name] = srgb.get("val")
                elif sysc is not None and sysc.get("lastClr"):
                    self.theme_colors[name] = sysc.get("lastClr")

    def _read_settings(self):
        root = self._xml("word/settings.xml")
        if root is None:
            return
        dts = ch(root, "defaultTabStop")
        if dts is not None:
            try:
                self.default_tab = int(wval(dts, "720"))
            except ValueError:
                pass

    def _read_styles(self):
        root = self._xml("word/styles.xml")
        if root is None:
            return
        defaults = ch(root, "docDefaults")
        if defaults is not None:
            rpr = ch(defaults, "rPrDefault")
            if rpr is not None:
                self.doc_rpr = self.parse_rpr(ch(rpr, "rPr"))
            ppr = ch(defaults, "pPrDefault")
            if ppr is not None:
                self.doc_ppr = self.parse_ppr(ch(ppr, "pPr"))
        for st in chs(root, "style"):
            sid = st.get(q(W, "styleId")) or ""
            typ = st.get(q(W, "type")) or "paragraph"
            name = wval(ch(st, "name"), "")
            based = wval(ch(st, "basedOn"), None)
            link = wval(ch(st, "link"), None)
            default = st.get(q(W, "default")) in ("1", "true")
            sd = StyleDef(sid=sid, typ=typ, name=name, based=based, link=link,
                          default=default)
            sd.ppr = self.parse_ppr(ch(st, "pPr"))
            sd.rpr = self.parse_rpr(ch(st, "rPr"))
            sd.tblpr = self.parse_tblpr(ch(st, "tblPr"))
            self.styles[sid] = sd
            if default:
                if typ == "paragraph":
                    self.default_para = sid
                elif typ == "character":
                    self.default_char = sid
                elif typ == "table":
                    self.default_table = sid

    def _style_chain(self, sid: Optional[str], typ: str) -> list[StyleDef]:
        out = []
        seen = set()
        cur = self.styles.get(sid) if sid else None
        if cur is None and typ == "paragraph":
            cur = self.styles.get(self.default_para)
        while cur is not None and cur.sid not in seen:
            seen.add(cur.sid)
            out.append(cur)
            cur = self.styles.get(cur.based) if cur.based else None
        return list(reversed(out))

    # ------------------------------------------------------------------
    # Numbering
    # ------------------------------------------------------------------
    def _read_numbering(self):
        root = self._xml("word/numbering.xml")
        if root is None:
            return
        abstracts: dict[int, dict[int, NumLevel]] = {}
        for an in chs(root, "abstractNum"):
            try:
                aid = int(an.get(q(W, "abstractNumId")))
            except (TypeError, ValueError):
                continue
            levels = {}
            for lvl in chs(an, "lvl"):
                try:
                    ilvl = int(lvl.get(q(W, "ilvl")) or 0)
                except ValueError:
                    ilvl = 0
                levels[ilvl] = self._parse_num_level(lvl, ilvl)
            abstracts[aid] = levels
        for num in chs(root, "num"):
            try:
                nid = int(num.get(q(W, "numId")))
            except (TypeError, ValueError):
                continue
            aid_el = ch(num, "abstractNumId")
            try:
                aid = int(wval(aid_el, "0"))
            except ValueError:
                aid = 0
            nd = NumDef(num_id=nid, abstract_id=aid, levels=dict(abstracts.get(aid, {})))
            for ov in chs(num, "lvlOverride"):
                try:
                    ilvl = int(ov.get(q(W, "ilvl")) or 0)
                except ValueError:
                    ilvl = 0
                so = ch(ov, "startOverride")
                if so is not None:
                    try:
                        nd.start_override[ilvl] = int(wval(so, "1"))
                    except ValueError:
                        pass
                lvl = ch(ov, "lvl")
                if lvl is not None:
                    nd.lvl_override[ilvl] = self._parse_num_level(lvl, ilvl)
            self.numbering[nid] = nd

    def _parse_num_level(self, lvl, ilvl: int) -> NumLevel:
        nl = NumLevel(ilvl=ilvl)
        try:
            nl.start = int(wval(ch(lvl, "start"), "1"))
        except ValueError:
            nl.start = 1
        nl.fmt = wval(ch(lvl, "numFmt"), "decimal") or "decimal"
        nl.text = wval(ch(lvl, "lvlText"), "%1.") or ""
        nl.jc = wval(ch(lvl, "lvlJc"), "left") or "left"
        nl.suff = wval(ch(lvl, "suff"), "tab") or "tab"
        nl.ppr = self.parse_ppr(ch(lvl, "pPr"))
        nl.rpr = self.parse_rpr(ch(lvl, "rPr"))
        return nl

    # ------------------------------------------------------------------
    # Footnotes / endnotes
    # ------------------------------------------------------------------
    def _read_notes(self):
        for kind, part in (("footnote", "word/footnotes.xml"),
                           ("endnote", "word/endnotes.xml")):
            root = self._xml(part)
            if root is None:
                continue
            for note in chs(root, kind):
                typ = note.get(q(W, "type"))
                if typ in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                nid = note.get(q(W, "id"))
                if nid is None:
                    continue
                blocks: list = []
                self._parse_blocks(note, blocks)
                if blocks:
                    self.notes[(kind, nid)] = Footnote(blocks=blocks)

    # ------------------------------------------------------------------
    # Paragraph / run property parsing
    # ------------------------------------------------------------------
    def _theme_font(self, key: str) -> Optional[str]:
        if not key:
            return None
        if key.startswith("major"):
            return self.theme_fonts.get("major")
        return self.theme_fonts.get("minor")

    def _theme_color(self, name: str, shade: Optional[str], tint: Optional[str]):
        if name not in self.theme_colors:
            return None
        value = self.theme_colors[name]
        rgb = hex_to_rgb(value)
        if rgb is None:
            return None
        if shade:
            try:
                f = int(shade, 16) / 255.0
                rgb = tuple(round(c * f) for c in rgb)
            except ValueError:
                pass
        if tint:
            try:
                f = int(tint, 16) / 255.0
                rgb = tuple(round(c + (255 - c) * f) for c in rgb)
            except ValueError:
                pass
        return "%02X%02X%02X" % rgb

    def parse_rpr(self, e) -> dict:
        d: dict = {}
        if e is None:
            return d
        rf = ch(e, "rFonts")
        if rf is not None:
            name = None
            for attr in ("ascii", "hAnsi", "cs"):
                v = rf.get(q(W, attr))
                if v:
                    name = v
                    break
            if name is None:
                for attr in ("asciiTheme", "hAnsiTheme", "csTheme", "eastAsiaTheme"):
                    v = rf.get(q(W, attr))
                    if v:
                        name = self._theme_font(v)
                        break
            if name:
                d["font_name"] = name
        b = ch(e, "b")
        if b is not None:
            d["bold"] = onoff(b)
        i = ch(e, "i")
        if i is not None:
            d["italic"] = onoff(i)
        u = ch(e, "u")
        if u is not None:
            uv = wval(u, "single")
            d["underline"] = UNDERLINE.get(uv, "single") if uv != "none" else None
        st = ch(e, "strike")
        if st is not None:
            d["strike"] = onoff(st)
        dst = ch(e, "dstrike")
        if dst is not None and onoff(dst):
            d["strike"] = True
        if ch(e, "outline") is not None:
            d["outline"] = onoff(ch(e, "outline"))
        if ch(e, "shadow") is not None:
            d["shadow"] = onoff(ch(e, "shadow"))
        if ch(e, "emboss") is not None:
            d["emboss"] = onoff(ch(e, "emboss"))
        if ch(e, "imprint") is not None:
            d["imprint"] = onoff(ch(e, "imprint"))
        if ch(e, "caps") is not None:
            d["caps"] = onoff(ch(e, "caps"))
        if ch(e, "smallCaps") is not None:
            d["smallcaps"] = onoff(ch(e, "smallCaps"))
        if ch(e, "vanish") is not None:
            d["hidden"] = onoff(ch(e, "vanish"))
        sz = ch(e, "sz")
        if sz is not None:
            try:
                d["size"] = int(wval(sz, "24"))
            except ValueError:
                pass
        color = ch(e, "color")
        if color is not None:
            value = color.get(q(W, "val"))
            tc = color.get(q(W, "themeColor"))
            ts = color.get(q(W, "themeShade"))
            tt = color.get(q(W, "themeTint"))
            if tc:
                value = self._theme_color(tc, ts, tt) or value
            if value and value.lower() != "auto":
                d["color"] = value
            elif value and value.lower() == "auto":
                d["color"] = "auto"
        hl = ch(e, "highlight")
        if hl is not None:
            hv = wval(hl, "none")
            d["highlight"] = HIGHLIGHT.get(hv) if hv not in (None, "none") else None
        shd = ch(e, "shd")
        if shd is not None:
            fill = shd.get(q(W, "fill"))
            if fill and fill.lower() != "auto":
                d["shading"] = fill
                d["shading_pattern"] = 10000
                c = shd.get(q(W, "color"))
                if c and c.lower() != "auto":
                    d["shading_fg"] = c
        va = ch(e, "vertAlign")
        if va is not None:
            vv = wval(va, "")
            if vv == "superscript":
                d["vert"] = "super"
            elif vv == "subscript":
                d["vert"] = "sub"
            elif vv in ("baseline", ""):
                d["vert"] = None
        pos = ch(e, "position")
        if pos is not None:
            try:
                d["offset"] = int(wval(pos, "0"))
            except ValueError:
                pass
        sp = ch(e, "spacing")
        if sp is not None:
            try:
                d["expand_twips"] = int(wval(sp, "0"))
            except ValueError:
                pass
        ww = ch(e, "w")
        if ww is not None:
            try:
                d["scale"] = int(wval(ww, "100"))
            except ValueError:
                pass
        kern = ch(e, "kern")
        if kern is not None:
            try:
                d["kerning"] = int(wval(kern, "0"))
            except ValueError:
                pass
        if ch(e, "rtl") is not None:
            d["rtl"] = onoff(ch(e, "rtl"))
        lang = ch(e, "lang")
        if lang is not None:
            d["lang"] = lang.get(q(W, "val"))
        return d

    def parse_ppr(self, e) -> dict:
        d: dict = {}
        if e is None:
            return d
        jc = ch(e, "jc")
        if jc is not None:
            v = wval(jc, "left")
            d["align"] = {
                "both": "justify", "distribute": "distribute",
                "center": "center", "right": "right", "end": "right",
                "start": "left", "left": "left",
            }.get(v, "left")
        ind = ch(e, "ind")
        if ind is not None:
            def gi(name, default=0):
                try:
                    return int(ind.get(q(W, name), default))
                except (TypeError, ValueError):
                    return default
            left_attr = ind.get(q(W, "left")) if ind.get(q(W, "left")) is not None else ind.get(q(W, "start"))
            right_attr = ind.get(q(W, "right")) if ind.get(q(W, "right")) is not None else ind.get(q(W, "end"))
            if left_attr is not None:
                d["li"] = gi("left", gi("start", 0))
            if right_attr is not None:
                d["ri"] = gi("right", gi("end", 0))
            if ind.get(q(W, "hanging")) is not None:
                d["fi"] = -gi("hanging", 0)
            elif ind.get(q(W, "firstLine")) is not None:
                d["fi"] = gi("firstLine", 0)
        sp = ch(e, "spacing")
        if sp is not None:
            def gi(name, default=None):
                v = sp.get(q(W, name))
                if v is None:
                    return default
                try:
                    return int(v)
                except (TypeError, ValueError):
                    return default
            before = gi("before")
            after = gi("after")
            if before is not None:
                d["sb"] = before
            if after is not None:
                d["sa"] = after
            before_auto = sp.get(q(W, "beforeAutospacing"))
            after_auto = sp.get(q(W, "afterAutospacing"))
            if before_auto is not None:
                d["sb_auto"] = before_auto not in ("0", "false", "off")
            if after_auto is not None:
                d["sa_auto"] = after_auto not in ("0", "false", "off")
            line = sp.get(q(W, "line"))
            rule = sp.get(q(W, "lineRule"))
            if line is not None:
                try:
                    line_i = int(line)
                except ValueError:
                    line_i = 0
                if line_i:
                    if rule in (None, "auto"):
                        d["sl"] = line_i
                        d["slmult"] = 1
                    elif rule == "exact":
                        d["sl"] = -line_i
                        d["slmult"] = 0
                    else:  # atLeast
                        d["sl"] = line_i
                        d["slmult"] = 0
        if ch(e, "keepNext") is not None:
            d["keepn"] = onoff(ch(e, "keepNext"))
        if ch(e, "keepLines") is not None:
            d["keep"] = onoff(ch(e, "keepLines"))
        if ch(e, "pageBreakBefore") is not None:
            d["pagebb"] = onoff(ch(e, "pageBreakBefore"))
        if ch(e, "widowControl") is not None:
            d["widow"] = onoff(ch(e, "widowControl"))
        if ch(e, "bidi") is not None:
            d["rtl"] = onoff(ch(e, "bidi"))
        ol = ch(e, "outlineLvl")
        if ol is not None:
            try:
                d["outline_level"] = int(wval(ol, "0"))
            except ValueError:
                pass
        tabs = ch(e, "tabs")
        if tabs is not None:
            out = []
            for t in chs(tabs, "tab"):
                try:
                    pos = int(t.get(q(W, "pos"), "0"))
                except (TypeError, ValueError):
                    pos = 0
                kind = t.get(q(W, "val")) or "left"
                if kind == "clear":
                    continue
                out.append(TabStop(pos=pos, kind={
                    "left": "left", "center": "center", "right": "right",
                    "decimal": "decimal", "bar": "bar",
                }.get(kind, "left")))
            if out:
                d["tabs"] = out
        bdr = ch(e, "pBdr")
        if bdr is not None:
            bs = BorderSet()
            for side in ("top", "left", "bottom", "right", "between", "bar"):
                b = ch(bdr, side)
                if b is not None:
                    setattr(bs, side, self._border(b))
            d["borders"] = bs
        shd = ch(e, "shd")
        if shd is not None:
            fill = shd.get(q(W, "fill"))
            if fill and fill.lower() not in ("auto", "ffffff"):
                pass
            if fill and fill.lower() != "auto":
                d["shading"] = self.color_id(fill)
                d["shading_pattern"] = 10000
                c = shd.get(q(W, "color"))
                if c and c.lower() != "auto":
                    d["shading_fg"] = self.color_id(c)
        num = ch(e, "numPr")
        if num is not None:
            nid = ch(num, "numId")
            ilvl = ch(num, "ilvl")
            if nid is not None:
                try:
                    d["num_id"] = int(wval(nid, "0"))
                except ValueError:
                    pass
            if ilvl is not None:
                try:
                    d["ilvl"] = int(wval(ilvl, "0"))
                except ValueError:
                    pass
        return d

    def _border(self, e) -> Border:
        v = e.get(q(W, "val"))
        if v in (None, "nil", "none"):
            return Border(style="none", width=0)
        try:
            sz = int(e.get(q(W, "sz")) or 0)
        except ValueError:
            sz = 0
        try:
            space = int(e.get(q(W, "space")) or 0)
        except ValueError:
            space = 0
        value = e.get(q(W, "color"))
        tc = e.get(q(W, "themeColor"))
        if tc:
            value = self._theme_color(tc, e.get(q(W, "themeShade")),
                                      e.get(q(W, "themeTint"))) or value
        color = self.color_id(value) if value and value.lower() != "auto" else 0
        style = BORDER_STYLE.get(v, "single")
        return Border(style=style, width=int(sz * 2.5), color=color,
                      space=space * 20)

    # ------------------------------------------------------------------
    # Run/paragraph construction
    # ------------------------------------------------------------------
    def _apply_rpr(self, delta: dict) -> CharProps:
        cp = CharProps()
        if "font_name" in delta:
            cp.font = self.font_id(delta["font_name"])
        else:
            cp.font = self.doc.default_font
        cp.size = delta.get("size", 24)
        for key in ("bold", "italic", "strike", "outline", "shadow", "emboss",
                    "imprint", "caps", "smallcaps", "hidden", "rtl"):
            if key in delta:
                setattr(cp, key, bool(delta[key]))
        if "underline" in delta:
            cp.underline = delta["underline"]
        if "vert" in delta:
            cp.vert = delta["vert"]
        if "offset" in delta:
            cp.vert = "up" if delta["offset"] > 0 else ("down" if delta["offset"] < 0 else cp.vert)
            cp.vert_offset = abs(delta["offset"])
        cp.expand_twips = delta.get("expand_twips")
        cp.kerning = delta.get("kerning")
        if "color" in delta:
            c = delta["color"]
            cp.color = self.color_id(c) if c and c != "auto" else 0
        if "highlight" in delta:
            h = delta["highlight"]
            cp.highlight = self.color_id(h) if h else None
        if "shading" in delta:
            cp.shading = self.color_id(delta["shading"])
            cp.shading_pattern = delta.get("shading_pattern")
            cp.shading_fg = self.color_id(delta.get("shading_fg")) if delta.get("shading_fg") else None
        if "scale" in delta:
            cp.scale = delta["scale"]
        if "lang" in delta:
            cp.lang = delta["lang"]
        return cp

    def _apply_ppr(self, p: Paragraph, delta: dict):
        for key in ("align", "li", "ri", "fi", "sb", "sa", "sb_auto", "sa_auto",
                    "sl", "slmult", "keep", "keepn", "widow", "pagebb", "rtl",
                    "outline_level"):
            if key in delta:
                setattr(p.props, key, delta[key])
        if "tabs" in delta:
            p.props.tabs = [TabStop(**vars(t)) if not isinstance(t, TabStop) else t
                            for t in delta["tabs"]]
        if "borders" in delta:
            p.props.borders = delta["borders"]
        if "shading" in delta:
            p.props.shading = delta["shading"]
            p.props.shading_pattern = delta.get("shading_pattern")
            p.props.shading_fg = delta.get("shading_fg")

    def _resolve_ppr(self, ppr_elem, style_id: Optional[str]) -> tuple[dict, dict]:
        delta = dict(self.doc_ppr)
        for st in self._style_chain(style_id or self.default_para, "paragraph"):
            delta.update(st.ppr)
        delta.update(self.parse_ppr(ppr_elem))
        # The pPr/rPr paragraph-mark formatting is the default run formatting.
        mark_rpr = {}
        if ppr_elem is not None:
            mark_rpr = self.parse_rpr(ch(ppr_elem, "rPr"))
        return delta, mark_rpr

    def _resolve_rpr(self, rpr_elem, para_style: Optional[str],
                     mark_rpr: dict) -> dict:
        delta = dict(self.doc_rpr)
        for st in self._style_chain(para_style or self.default_para, "paragraph"):
            delta.update(st.rpr)
        delta.update(mark_rpr)
        rstyle = wval(ch(rpr_elem, "rStyle"), None) if rpr_elem is not None else None
        for st in self._style_chain(rstyle, "character"):
            delta.update(st.rpr)
        delta.update(self.parse_rpr(rpr_elem))
        return delta

    # ------------------------------------------------------------------
    # Blocks
    # ------------------------------------------------------------------
    def _parse_blocks(self, parent, sink: list, top_level: bool = False):
        for e in list(parent):
            tag = ln(e.tag)
            if tag == "p":
                target = self.sect.blocks if top_level else sink
                self._parse_paragraph_into(e, target, top_level)
            elif tag == "tbl":
                target = self.sect.blocks if top_level else sink
                target.append(self._parse_table(e))
            elif tag in ("sdt", "sdtContent", "customXml", "smartTag"):
                self._parse_blocks(e, sink, top_level)
            elif tag == "sectPr":
                pass

    def _parse_paragraph_into(self, p_elem, sink: list, top_level: bool = False):
        ppr_elem = ch(p_elem, "pPr")
        pstyle = wval(ch(ppr_elem, "pStyle"), None) if ppr_elem is not None else None
        ppr, mark_rpr = self._resolve_ppr(ppr_elem, pstyle)
        sect = ch(ppr_elem, "sectPr") if ppr_elem is not None else None
        para = Paragraph()
        self._apply_ppr(para, ppr)
        para.props.default_tab = self.default_tab
        para.style_name = self.styles.get(pstyle).name if pstyle in self.styles else None
        # Base run formatting for the paragraph and marker.
        base_rpr = dict(self.doc_rpr)
        for st in self._style_chain(pstyle or self.default_para, "paragraph"):
            base_rpr.update(st.rpr)
        base_rpr.update(mark_rpr)
        base_cp = self._apply_rpr(base_rpr)
        items: list = []
        self._parse_inline_container(p_elem, items, pstyle, mark_rpr, base_cp)
        # List marker and indentation.
        num_id = ppr.get("num_id", 0)
        ilvl = int(ppr.get("ilvl", 0))
        if num_id:
            self._apply_numbering(para, num_id, ilvl, base_cp)
        if items:
            para.items = items
        # Explicit page breaks split the visual paragraph, as in Word.
        segments: list[list] = []
        cur: list = []
        for it in para.items:
            if isinstance(it, BreakItem) and it.kind == "page":
                segments.append(cur)
                cur = []
            else:
                cur.append(it)
        segments.append(cur)
        has_break = len(segments) > 1
        first = True
        for seg in segments:
            if not first:
                sink.append(PageBreak())
            pp = Paragraph(props=para.props.copy(), style_name=para.style_name)
            pp.items = seg
            if first:
                pp.marker = para.marker
                pp.marker_auto_tab = para.marker_auto_tab
                pp.list_info = para.list_info
            else:
                pp.props.fi = 0
            if seg or first and (para.marker or not has_break):
                sink.append(pp)
            first = False
        if sect is not None:
            if self.sect.blocks is sink:
                self._finish_section(sect)

    def _parse_inline_container(self, parent, items: list, pstyle, mark_rpr, base_cp,
                                revision: Optional[str] = None):
        for e in list(parent):
            tag = ln(e.tag)
            if tag == "r":
                self._parse_run(e, items, pstyle, mark_rpr, base_cp, revision)
            elif tag == "hyperlink":
                sub: list = []
                rid = e.get(q(R, "id"))
                anchor = e.get(q(W, "anchor"))
                self._parse_inline_container(e, sub, pstyle, mark_rpr, base_cp, revision)
                if rid and rid in self.rels:
                    target = self.rels[rid][1]
                    if target.startswith("External:"):
                        target = target.split(":", 1)[1]
                    instr = 'HYPERLINK "%s"' % target.replace('"', '')
                elif anchor:
                    instr = 'HYPERLINK \\l "%s"' % anchor.replace('"', '')
                else:
                    instr = ""
                if instr:
                    items.append(FieldItem(instr=instr, items=sub, props=base_cp.copy()))
                else:
                    items.extend(sub)
            elif tag in ("fldSimple",):
                instr = e.get(q(W, "instr")) or ""
                sub: list = []
                self._parse_inline_container(e, sub, pstyle, mark_rpr, base_cp, revision)
                items.append(FieldItem(instr=instr, items=sub, props=base_cp.copy()))
            elif tag in ("ins", "moveTo"):
                self._parse_inline_container(e, items, pstyle, mark_rpr, base_cp, "insert")
            elif tag in ("del", "moveFrom"):
                self._parse_inline_container(e, items, pstyle, mark_rpr, base_cp, "delete")
            elif tag in ("smartTag", "sdt", "sdtContent", "customXml"):
                self._parse_inline_container(e, items, pstyle, mark_rpr, base_cp, revision)
            elif tag == "AlternateContent":
                branch = None
                for sub in e:
                    if ln(sub.tag) in ("Choice", "Fallback"):
                        branch = sub
                        break
                if branch is not None:
                    self._parse_inline_container(branch, items, pstyle, mark_rpr, base_cp, revision)
            elif tag == "bookmarkStart":
                name = e.get(q(W, "name"))
                if name and not name.startswith("_"):
                    items.append(Bookmark(name))
            elif tag == "fldChar":
                self._field_char(e, items, base_cp)
            elif tag == "instrText":
                if self.field_stack:
                    self.field_stack[-1]["instr"] += e.text or ""
            elif tag == "t" and self.field_stack and self.field_stack[-1]["state"] == "instr":
                self.field_stack[-1]["instr"] += e.text or ""

    def _field_char(self, e, items: list, base_cp: CharProps):
        typ = e.get(q(W, "fldCharType"))
        if typ == "begin":
            self.field_stack.append({"instr": "", "result": [], "state": "instr"})
        elif typ == "separate":
            if self.field_stack:
                self.field_stack[-1]["state"] = "result"
        elif typ == "end":
            if self.field_stack:
                f = self.field_stack.pop()
                fi = FieldItem(instr=f["instr"].strip(), items=f["result"],
                               props=base_cp.copy())
                if self.field_stack:
                    self.field_stack[-1]["result"].append(fi)
                else:
                    items.append(fi)

    def _parse_run(self, r, items: list, pstyle, mark_rpr, base_cp,
                   revision: Optional[str] = None):
        rpr_elem = ch(r, "rPr")
        delta = self._resolve_rpr(rpr_elem, pstyle, mark_rpr)
        cp = self._apply_rpr(delta)
        if revision:
            cp.revision = revision
        rev = ch(r, "revision")
        if rev is not None:
            cp.rev_author = None
        # Field results are collected separately.
        target = items
        if self.field_stack and self.field_stack[-1]["state"] == "result":
            target = self.field_stack[-1]["result"]
        for e in list(r):
            tag = ln(e.tag)
            if tag == "t":
                txt = e.text or ""
                if self.field_stack and self.field_stack[-1]["state"] == "instr":
                    self.field_stack[-1]["instr"] += txt
                elif txt:
                    target.append(TextItem(txt, cp.copy()))
            elif tag == "delText":
                if revision == "delete" or True:
                    txt = e.text or ""
                    if txt:
                        dcp = cp.copy()
                        dcp.revision = "delete"
                        target.append(TextItem(txt, dcp))
            elif tag == "tab":
                target.append(TabItem(cp.copy()))
            elif tag == "br":
                btype = e.get(q(W, "type"))
                if btype == "page":
                    self._flush_inline_page_break(target)
                elif btype == "column":
                    target.append(BreakItem("column"))
                else:
                    target.append(BreakItem("line"))
            elif tag == "cr":
                target.append(BreakItem("line"))
            elif tag == "noBreakHyphen":
                target.append(TextItem("\u2011", cp.copy()))
            elif tag == "softHyphen":
                target.append(TextItem("\u00ad", cp.copy()))
            elif tag == "pgNum":
                target.append(FieldItem(instr="PAGE", items=[], props=cp.copy()))
            elif tag == "sym":
                try:
                    code = int(e.get(q(W, "char")) or "0", 16)
                except ValueError:
                    code = 0
                font = e.get(q(W, "font"))
                scp = cp.copy()
                if font:
                    scp.font = self.font_id(font)
                if font and font.lower() in ("symbol", "wingdings", "wingdings 2",
                                             "wingdings 3", "webdings"):
                    ch_text = chr(0xF000 + code) if code < 256 else chr(code)
                else:
                    ch_text = chr(code)
                target.append(TextItem(ch_text, scp))
            elif tag == "footnoteReference":
                self._add_note_ref("footnote", e.get(q(W, "id")), target, cp)
            elif tag == "endnoteReference":
                self._add_note_ref("endnote", e.get(q(W, "id")), target, cp)
            elif tag == "drawing":
                item = self._parse_drawing(e, cp)
                if item is not None:
                    target.append(item)
            elif tag == "pict":
                item = self._parse_vml(e, cp)
                if item is not None:
                    target.append(item)
            elif tag == "AlternateContent":
                branch = None
                for sub in e:
                    if ln(sub.tag) in ("Choice", "Fallback"):
                        branch = sub
                        break
                if branch is not None:
                    for sub in list(branch):
                        st = ln(sub.tag)
                        if st == "drawing":
                            item = self._parse_drawing(sub, cp)
                        elif st == "pict":
                            item = self._parse_vml(sub, cp)
                        else:
                            item = None
                        if item is not None:
                            target.append(item)
            elif tag == "object":
                # Embedded OLE: try the VML/DrawingML fallback inside.
                for sub in e:
                    if ln(sub.tag) in ("pict", "drawing"):
                        item = (self._parse_pict_element(sub, cp)
                                if ln(sub.tag) == "pict"
                                else self._parse_drawing(sub, cp))
                        if item is not None:
                            target.append(item)
            elif tag == "fldChar":
                self._field_char(e, items, cp)
            elif tag == "instrText":
                if self.field_stack:
                    self.field_stack[-1]["instr"] += e.text or ""
            elif tag == "lastRenderedPageBreak":
                pass

    def _flush_inline_page_break(self, target: list):
        # Page breaks are handled by the caller only for top-level paragraphs;
        # inside a run we emit an inline block marker.
        target.append(BreakItem("page"))

    def _parse_pict_element(self, e, cp):
        return self._parse_vml(e, cp)

    def _add_note_ref(self, kind: str, nid: Optional[str], target: list, cp: CharProps):
        if nid is None:
            return
        note = self.notes.get((kind, nid))
        if note is None:
            return
        if not note.number:
            self.note_num += 1
            note.number = self.note_num
            self.doc.footnotes.append(note)
        target.append(FootnoteRef(note, cp.copy()))

    # ------------------------------------------------------------------
    # Numbering markers
    # ------------------------------------------------------------------
    def _apply_numbering(self, para: Paragraph, num_id: int, ilvl: int,
                         base_cp: CharProps):
        nd = self.numbering.get(num_id)
        if nd is None:
            return
        level = nd.lvl_override.get(ilvl) or nd.levels.get(ilvl)
        if level is None and nd.levels:
            level = nd.levels[min(nd.levels)]
        if level is None:
            return
        counters = self.num_counters.setdefault(nd.abstract_id, {})
        if ilvl not in counters:
            start = nd.start_override.get(ilvl, level.start)
            counters[ilvl] = start - 1
        counters[ilvl] += 1
        for k in list(counters):
            if k > ilvl:
                lv = nd.lvl_override.get(k) or nd.levels.get(k)
                counters[k] = (lv.start if lv else 1) - 1
        number = counters[ilvl]
        # Level indentation when the paragraph does not override it.
        if "li" not in level.ppr and level.ppr.get("li"):
            para.props.li = level.ppr["li"]
        if "fi" not in level.ppr and level.ppr.get("fi"):
            para.props.fi = level.ppr["fi"]
        if level.ppr.get("li") and para.props.li == 0:
            para.props.li = level.ppr["li"]
        if level.ppr.get("fi") and para.props.fi == 0:
            para.props.fi = level.ppr["fi"]
        fmt = level.fmt
        if fmt == "none":
            return
        # Build the marker text from lvlText.
        text = level.text or ""
        for i in range(9):
            ph = "%%%d" % (i + 1)
            if ph in text:
                cnt = counters.get(i, 0)
                if i != ilvl:
                    lv = nd.lvl_override.get(i) or nd.levels.get(i)
                    cnt = max(cnt, (lv.start if lv else 1))
                text = text.replace(ph, self._format_num(cnt, self._level_fmt(nd, i)))
        if fmt == "bullet":
            text = self._bullet_text(text)
        cp = self._apply_rpr(level.rpr) if level.rpr else base_cp.copy()
        if "size" not in level.rpr:
            cp.size = base_cp.size
        if "font_name" not in level.rpr:
            cp.font = base_cp.font
        if text:
            para.marker = [TextItem(text, cp)]
            if level.suff == "tab":
                para.marker.append(TabItem(cp.copy()))
        para.marker_auto_tab = False
        para.list_info = {"level": ilvl, "number": number,
                          "nfc": NUMFMT.get(fmt, 0), "follow": 0,
                          "jc": {"left": 0, "center": 1, "right": 2}.get(level.jc, 0)}
        # Word includes the separation as a tab in the run stream for `suff=tab`.
        if level.suff == "space" and para.items:
            if not (para.items and isinstance(para.items[0], TextItem)
                    and para.items[0].text.startswith(" ")):
                para.items.insert(0, TextItem(" ", base_cp.copy()))
        elif level.suff == "tab" and para.items:
            pass
        elif level.suff in ("nothing", "none") and para.items:
            if isinstance(para.items[0], TabItem):
                para.items.pop(0)

    def _level_fmt(self, nd: NumDef, i: int) -> str:
        lv = nd.lvl_override.get(i) or nd.levels.get(i)
        return lv.fmt if lv else "decimal"

    @staticmethod
    def _format_num(n: int, fmt: str) -> str:
        if fmt in ("upperRoman",):
            return _roman(n).upper()
        if fmt in ("lowerRoman",):
            return _roman(n).lower()
        if fmt in ("upperLetter",):
            return _alpha(n).upper()
        if fmt in ("lowerLetter",):
            return _alpha(n).lower()
        if fmt == "ordinal":
            return _ordinal(n)
        if fmt == "cardinalText":
            return _cardinal(n)
        if fmt == "ordinalText":
            return _ordinal_text(n)
        if fmt == "decimalZero":
            return "%02d" % n
        return str(n)

    @staticmethod
    def _bullet_text(text: str) -> str:
        if text in ("*", "o", "\u2022", "\uf0b7", ""):
            return "\u00b7" if text in ("*", "o") else "\u2022"
        # Symbol/Wingdings private-use bullet.
        if len(text) == 1 and 0xF000 <= ord(text) <= 0xF0FF:
            return "\u2022"
        return text

    # ------------------------------------------------------------------
    # Tables
    # ------------------------------------------------------------------
    def parse_tblpr(self, e) -> dict:
        d: dict = {}
        if e is None:
            return d
        ind = ch(e, "tblInd")
        if ind is not None:
            d["tblInd"] = twips(ind, 0)
        jc = ch(e, "jc")
        if jc is not None:
            d["jc"] = wval(jc, "left")
        b = ch(e, "tblBorders")
        if b is not None:
            bs = {}
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                be = ch(b, side)
                if be is not None:
                    bs[side] = self._border(be)
            d["borders"] = bs
        mar = ch(e, "tblCellMar")
        if mar is not None:
            pad = {}
            for side in ("top", "left", "bottom", "right"):
                m = ch(mar, side)
                if m is not None:
                    pad[side] = twips(m, 0)
            d["cellmar"] = pad
        w = ch(e, "tblW")
        if w is not None:
            d["tblW"] = twips(w, 0)
            d["tblWType"] = w.get(q(W, "type"))
        lay = ch(e, "tblLayout")
        if lay is not None:
            d["layout"] = lay.get(q(W, "type"))
        return d

    def _parse_table(self, tbl) -> Table:
        tblpr = dict(self.parse_tblpr(ch(tbl, "tblPr")))
        style_id = wval(ch(ch(tbl, "tblPr"), "tblStyle"), None)
        for st in self._style_chain(style_id or self.default_table, "table"):
            merged = dict(st.tblpr)
            merged.update(tblpr)
            tblpr = merged
        # Default table cell margins from Table Normal.
        normal = self.styles.get(self.default_table)
        if normal and "cellmar" in normal.tblpr:
            base_mar = normal.tblpr["cellmar"]
            mar = dict(base_mar)
            mar.update(tblpr.get("cellmar", {}))
            tblpr["cellmar"] = mar
        cellmar = tblpr.get("cellmar", {"left": 108, "right": 108, "top": 0, "bottom": 0})
        grid = []
        tg = ch(tbl, "tblGrid")
        if tg is not None:
            for gc in chs(tg, "gridCol"):
                grid.append(twips(gc, 0))
        rows: list[Row] = []
        table_borders = tblpr.get("borders", {})
        for tr in chs(tbl, "tr"):
            trpr = ch(tr, "trPr")
            height = 0
            header = False
            if trpr is not None:
                th = ch(trpr, "trHeight")
                if th is not None:
                    height = twips(th, 0)
                    if th.get(q(W, "hRule")) == "exact":
                        height = -height
                if ch(trpr, "tblHeader") is not None:
                    header = onoff(ch(trpr, "tblHeader"))
            row_mar = dict(cellmar)
            ex = ch(tr, "tblPrEx")
            if ex is not None:
                em = ch(ex, "tblCellMar")
                if em is not None:
                    for side in ("top", "left", "bottom", "right"):
                        m = ch(em, side)
                        if m is not None:
                            row_mar[side] = twips(m, row_mar.get(side, 0))
            cells = []
            for tc in chs(tr, "tc"):
                tcpr = ch(tc, "tcPr")
                props: dict = {}
                span = 1
                vmerge = None
                if tcpr is not None:
                    gs = ch(tcpr, "gridSpan")
                    if gs is not None:
                        try:
                            span = max(1, int(wval(gs, "1")))
                        except ValueError:
                            span = 1
                    vm = ch(tcpr, "vMerge")
                    if vm is not None:
                        vmerge = wval(vm, "continue") or "continue"
                    w = ch(tcpr, "tcW")
                    if w is not None:
                        props["_w"] = twips(w, 0)
                    borders = {}
                    tcb = ch(tcpr, "tcBorders")
                    if tcb is not None:
                        for side in ("top", "left", "bottom", "right"):
                            be = ch(tcb, side)
                            if be is not None:
                                borders[side] = self._border(be)
                    for side, b in table_borders.items():
                        if side in borders:
                            continue
                        if side == "insideH":
                            borders.setdefault("top", b)
                            borders.setdefault("bottom", b)
                        elif side == "insideV":
                            borders.setdefault("left", b)
                            borders.setdefault("right", b)
                        else:
                            borders.setdefault(side, b)
                    if borders:
                        props["borders"] = borders
                    shd = ch(tcpr, "shd")
                    if shd is not None:
                        fill = shd.get(q(W, "fill"))
                        if fill and fill.lower() != "auto":
                            props["shading"] = self.color_id(fill)
                            c = shd.get(q(W, "color"))
                            if c and c.lower() != "auto":
                                props["shading_fg"] = self.color_id(c)
                    va = ch(tcpr, "vAlign")
                    if va is not None:
                        props["valign"] = {"top": "top", "center": "middle",
                                           "bottom": "bottom"}.get(wval(va, "top"), "top")
                    tm = ch(tcpr, "tcMar")
                    if tm is not None:
                        pad = {}
                        for side in ("top", "left", "bottom", "right"):
                            m = ch(tm, side)
                            if m is not None:
                                pad[side] = twips(m, 0)
                        if pad:
                            props["padding"] = {("clpad" + side[0]): v for side, v in pad.items()}
                cell = Cell(props=props)
                if span > 1:
                    cell.colspan = span
                if vmerge == "restart":
                    cell.props["vmerge"] = "first"
                elif vmerge == "continue":
                    cell.props["vmerge"] = "cont"
                self._parse_blocks(tc, cell.blocks)
                if not cell.blocks:
                    cell.blocks.append(Paragraph(props=ParaProps()))
                cells.append(cell)
            # width fallback
            for idx, cell in enumerate(cells):
                if "_w" not in cell.props and grid:
                    ci = sum(c.colspan for c in cells[:idx])
                    if ci < len(grid):
                        cell.props["_w"] = sum(grid[ci:ci + cell.colspan])
            row = Row(cells=cells, height=height, header=header)
            row.padding = {
                "trpaddl": row_mar.get("left", 108),
                "trpaddr": row_mar.get("right", 108),
                "trpaddt": row_mar.get("top", 0),
                "trpaddb": row_mar.get("bottom", 0),
            }
            rows.append(row)
        # Vertical merge resolution.
        col_count = max((sum(c.colspan for c in r.cells) for r in rows), default=0)
        for col in range(col_count):
            ri = 0
            while ri < len(rows):
                cell, _ = _cell_at(rows[ri], col)
                if cell is not None and cell.props.get("vmerge") == "first":
                    span = 1
                    rr = ri + 1
                    while rr < len(rows):
                        nxt, _ = _cell_at(rows[rr], col)
                        if nxt is not None and nxt.props.get("vmerge") == "cont":
                            span += 1
                            nxt.skip = True
                            rr += 1
                        else:
                            break
                    cell.rowspan = span
                ri += 1
        width = sum(grid) if grid else max(0, tblpr.get("tblW", 0))
        table = Table(rows=rows, trgaph=cellmar.get("left", 108),
                      trleft=tblpr.get("tblInd", 0) - cellmar.get("left", 108),
                      width=width,
                      col_widths=grid, alignment={
                          "center": "center", "right": "right",
                          "end": "right", "left": "left",
                      }.get(tblpr.get("jc", "left"), "left"))
        table.padding = {
            "trpaddl": cellmar.get("left", 108),
            "trpaddr": cellmar.get("right", 108),
            "trpaddt": cellmar.get("top", 0),
            "trpaddb": cellmar.get("bottom", 0),
        }
        return table

    # ------------------------------------------------------------------
    # Sections and headers/footers
    # ------------------------------------------------------------------
    def _finish_section(self, sectPr):
        s = self.sect
        if sectPr is not None:
            pgsz = ch(sectPr, "pgSz")
            if pgsz is not None:
                try:
                    s.paperw = int(pgsz.get(q(W, "w")) or s.paperw)
                except ValueError:
                    pass
                try:
                    s.paperh = int(pgsz.get(q(W, "h")) or s.paperh)
                except ValueError:
                    pass
                s.landscape = pgsz.get(q(W, "orient")) == "landscape"
            pgmar = ch(sectPr, "pgMar")
            if pgmar is not None:
                def gm(name, default):
                    v = pgmar.get(q(W, name))
                    try:
                        return int(v) if v is not None else default
                    except ValueError:
                        return default
                s.margt = gm("top", s.margt)
                s.margr = gm("right", s.margr)
                s.margb = gm("bottom", s.margb)
                s.margl = gm("left", s.margl)
                s.header_y = gm("header", s.header_y)
                s.footer_y = gm("footer", s.footer_y)
                s.gutter = gm("gutter", s.gutter)
            cols = ch(sectPr, "cols")
            if cols is not None:
                try:
                    s.columns = int(cols.get(q(W, "num")) or 1)
                except ValueError:
                    s.columns = 1
                try:
                    s.column_space = int(cols.get(q(W, "space")) or 720)
                except ValueError:
                    s.column_space = 720
            pgnum = ch(sectPr, "pgNumType")
            if pgnum is not None and pgnum.get(q(W, "start")) is not None:
                try:
                    s.page_start = int(pgnum.get(q(W, "start")))
                except ValueError:
                    pass
            if ch(sectPr, "titlePg") is not None and onoff(ch(sectPr, "titlePg")):
                s.title_page = True
            # headers/footers
            prev = self.doc.sections[-1] if self.doc.sections else None
            hdrs = dict(prev.headers) if prev else {}
            ftrs = dict(prev.footers) if prev else {}
            for ref in chs(sectPr, "headerReference"):
                typ = ref.get(q(W, "type")) or "default"
                rid = ref.get(q(R, "id"))
                if rid:
                    path = self.rels.get(rid, (None, None))[0]
                    if path:
                        blocks = self._parse_header_footer(path)
                        hdrs[typ] = blocks
            for ref in chs(sectPr, "footerReference"):
                typ = ref.get(q(W, "type")) or "default"
                rid = ref.get(q(R, "id"))
                if rid:
                    path = self.rels.get(rid, (None, None))[0]
                    if path:
                        blocks = self._parse_header_footer(path)
                        ftrs[typ] = blocks
            s.headers = hdrs
            s.footers = ftrs
        if s.blocks or not self.doc.sections:
            self.doc.sections.append(s)
        # Start a new section with defaults; its properties are supplied by the
        # next sectPr (or the body-level one).
        self.sect = Section()

    def _parse_header_footer(self, part: str) -> list:
        root = self._xml(part)
        blocks: list = []
        if root is not None:
            self._parse_blocks(root, blocks)
        return blocks

    # ------------------------------------------------------------------
    # Drawings and VML
    # ------------------------------------------------------------------
    def _media(self, rid: str) -> tuple[Optional[bytes], str]:
        target = self.rels.get(rid, (None, None))[0]
        if not target or target not in self.names:
            # header/footer parts have their own rels; try relative lookup
            return None, ""
        ext = target.rsplit(".", 1)[-1].lower()
        mime = {
            "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
            "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff",
            "tiff": "image/tiff", "emf": "image/emf", "wmf": "image/wmf",
            "svg": "image/svg+xml",
        }.get(ext, "image/png")
        try:
            data = self.zip.read(target)
        except KeyError:
            return None, ""
        if ext in ("emf", "wmf", "pict"):
            from .parser import _convert_metafile
            converted = _convert_metafile(data, ext)
            if converted is not None:
                data, mime = converted
        return data, mime

    def _parse_drawing(self, e, cp: CharProps):
        drawing = ch(e, "drawing")
        if drawing is None:
            drawing = e
        for root_tag in ("inline", "anchor"):
            node = drawing.find(q(WP, root_tag))
            if node is None:
                continue
            extent = node.find(q(WP, "extent"))
            w = emu_to_pt(extent.get("cx")) if extent is not None else 72.0
            h = emu_to_pt(extent.get("cy")) if extent is not None else 72.0
            # picture?
            blip = node.find(".//" + q(A, "blip"))
            if blip is not None:
                rid = blip.get(q(R, "embed"))
                data, mime = self._media(rid) if rid else (None, "")
                if data:
                    img = ImageItem(data=data, mime=mime, width_pt=w,
                                    height_pt=h, props=cp.copy())
                    if root_tag == "inline":
                        return img
                    # anchored picture
                    left, top = self._anchor_pos(node)
                    shp = Shape(left=left, top=top, width=int(w * 20),
                                height=int(h * 20), z=0)
                    shp.blocks = [Paragraph(items=[img])]
                    return ShapeItem(shp)
            # text box / shape
            txbx = node.find(".//" + q(WPS, "txbx"))
            if txbx is not None:
                blocks: list = []
                content = txbx.find(q(W, "txbxContent"))
                if content is not None:
                    self._parse_blocks(content, blocks)
                left, top = self._anchor_pos(node)
                shp = Shape(left=left, top=top, width=int(w * 20),
                            height=int(h * 20), z=0)
                shp.blocks = blocks
                spPr = node.find(".//" + q(WPS, "spPr"))
                self._shape_fill_line(spPr, shp)
                return ShapeItem(shp)
        return None

    def _anchor_pos(self, node) -> tuple[int, int]:
        left = top = 0
        ph = node.find(q(WP, "positionH"))
        pv = node.find(q(WP, "positionV"))
        if ph is not None:
            off = ph.find(q(WP, "posOffset"))
            if off is not None and off.text:
                try:
                    left = int(round(emu_to_pt(off.text) * 20))
                except ValueError:
                    left = 0
        if pv is not None:
            off = pv.find(q(WP, "posOffset"))
            if off is not None and off.text:
                try:
                    top = int(round(emu_to_pt(off.text) * 20))
                except ValueError:
                    top = 0
        return left, top

    def _shape_fill_line(self, spPr, shp: Shape):
        if spPr is None:
            return
        fill = spPr.find(q(A, "solidFill"))
        if fill is not None:
            srgb = fill.find(q(A, "srgbClr"))
            if srgb is not None:
                rgb = hex_to_rgb(srgb.get("val"))
                if rgb:
                    shp.fill = rgb
        ln = spPr.find(q(A, "ln"))
        if ln is not None:
            width = ln.get("w")
            if width:
                try:
                    shp.line_width = emu_to_pt(int(width))
                except ValueError:
                    pass
            sf = ln.find(q(A, "solidFill"))
            if sf is not None:
                srgb = sf.find(q(A, "srgbClr"))
                if srgb is not None:
                    rgb = hex_to_rgb(srgb.get("val"))
                    if rgb:
                        shp.line = rgb

    def _parse_vml(self, e, cp: CharProps):
        pict = ch(e, "pict")
        if pict is None:
            pict = e
        shape = None
        for node in pict.iter():
            if ln(node.tag) in ("shape", "rect", "roundrect", "oval", "line"):
                shape = node
                break
        if shape is None:
            return None
        style = shape.get("style") or ""
        vals = _parse_style(style)
        width = _css_len(vals.get("width"), 72.0)
        height = _css_len(vals.get("height"), 72.0)
        imagedata = shape.find(q(V, "imagedata"))
        txbx = shape.find(q(V, "textbox"))
        if imagedata is not None:
            rid = imagedata.get(q(R, "id"))
            data, mime = self._media(rid) if rid else (None, "")
            if data:
                img = ImageItem(data=data, mime=mime, width_pt=width,
                                height_pt=height, props=cp.copy())
                if "position" in vals and vals.get("position") == "absolute":
                    left = _css_len(vals.get("margin-left"), 0.0) * 20
                    top = _css_len(vals.get("margin-top"), 0.0) * 20
                    shp = Shape(left=int(left), top=int(top),
                                width=int(width * 20), height=int(height * 20),
                                z=_zindex(vals.get("z-index")))
                    shp.blocks = [Paragraph(items=[img])]
                    return ShapeItem(shp)
                return img
        if txbx is not None:
            content = txbx.find(q(W, "txbxContent"))
            blocks: list = []
            if content is not None:
                self._parse_blocks(content, blocks)
            left = _css_len(vals.get("margin-left"), 0.0) * 20
            top = _css_len(vals.get("margin-top"), 0.0) * 20
            shp = Shape(left=int(left), top=int(top),
                        width=int(width * 20), height=int(height * 20),
                        z=_zindex(vals.get("z-index")))
            shp.blocks = blocks
            fill = shape.get("fillcolor")
            if fill:
                rgb = _named_color(fill) or hex_to_rgb(fill)
                if rgb:
                    shp.fill = rgb
            line = shape.get("strokecolor")
            if line:
                rgb = _named_color(line) or hex_to_rgb(line)
                if rgb:
                    shp.line = rgb
            sw = shape.get("strokeweight")
            if sw:
                shp.line_width = _css_len(sw, 0.75)
            if ln(shape.tag) in ("roundrect",):
                shp.shape_type = 2
            elif ln(shape.tag) == "oval":
                shp.shape_type = 3
            return ShapeItem(shp)
        return None


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

def _cell_at(row: Row, col: int):
    c = 0
    for cell in row.cells:
        if cell.skip:
            continue
        if c <= col < c + cell.colspan:
            return cell, c
        c += cell.colspan
    return None, c


def _parse_style(style: str) -> dict:
    out = {}
    for part in (style or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            out[k.strip().lower()] = v.strip()
    return out


def _css_len(value, default: float) -> float:
    if not value:
        return default
    value = value.strip()
    m = re.match(r"^(-?[0-9.]+)\s*([a-z%]*)$", value)
    if not m:
        return default
    try:
        n = float(m.group(1))
    except ValueError:
        return default
    unit = m.group(2)
    if unit == "in":
        return n * 72.0
    if unit == "cm":
        return n * 72.0 / 2.54
    if unit == "mm":
        return n * 72.0 / 25.4
    if unit == "pt":
        return n
    if unit == "px":
        return n * 0.75
    if unit == "emu":
        return n / 12700.0
    return n


def _zindex(value) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def _named_color(name: str):
    table = {
        "black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0),
        "green": (0, 128, 0), "blue": (0, 0, 255), "yellow": (255, 255, 0),
        "silver": (192, 192, 192), "gray": (128, 128, 128),
        "maroon": (128, 0, 0), "purple": (128, 0, 128),
        "fuchsia": (255, 0, 255), "lime": (0, 255, 0),
        "olive": (128, 128, 0), "navy": (0, 0, 128), "teal": (0, 128, 128),
        "aqua": (0, 255, 255),
    }
    return table.get((name or "").lower())


def _roman(n: int) -> str:
    if n <= 0:
        return str(n)
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"),
            (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"),
            (5, "v"), (4, "iv"), (1, "i")]
    out = []
    for v, s in vals:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out)


def _alpha(n: int) -> str:
    if n <= 0:
        return str(n)
    out = []
    while n:
        n -= 1
        out.append(chr(ord("a") + n % 26))
        n //= 26
    return "".join(reversed(out))


def _ordinal(n: int) -> str:
    if 10 <= n % 100 <= 20:
        suf = "th"
    else:
        suf = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suf}"


_SMALL = ["zero", "one", "two", "three", "four", "five", "six", "seven",
          "eight", "nine", "ten", "eleven", "twelve", "thirteen", "fourteen",
          "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"]
_TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy",
         "eighty", "ninety"]


def _cardinal(n: int) -> str:
    if n <= 0:
        return str(n)
    if n < 20:
        return _SMALL[n]
    if n < 100:
        return _TENS[n // 10] + ("-" + _SMALL[n % 10] if n % 10 else "")
    if n < 1000:
        rest = n % 100
        s = _SMALL[n // 100] + " hundred"
        if rest:
            s += " " + _cardinal(rest)
        return s
    return str(n)


def _ordinal_text(n: int) -> str:
    words = _cardinal(n)
    mapping = {"one": "first", "two": "second", "three": "third",
               "five": "fifth", "eight": "eighth", "nine": "ninth",
               "twelve": "twelfth"}
    parts = words.split(" ")
    if parts and parts[-1] in mapping:
        parts[-1] = mapping[parts[-1]]
    elif parts and parts[-1].endswith("y"):
        parts[-1] = parts[-1][:-1] + "ieth"
    elif parts:
        parts[-1] += "th"
    return " ".join(parts)
