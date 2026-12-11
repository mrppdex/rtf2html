"""RTF -> document model parser.

The parser follows RTF's stateful group semantics: character and paragraph
properties are scoped by braces, paragraph properties are reset by \\pard, and
destinations such as font/color/style tables and fields are handled separately.
"""
from __future__ import annotations

import re
from typing import Optional

from .lexer import BinData, Control, Group, HexByte, Symbol, Text, parse_groups
from .model import (
    Border, BorderSet, Bookmark, BreakItem, Cell, CharProps, Document, FieldItem,
    Font, Footnote, FootnoteRef, ImageItem, ListDef, ListLevel, PageBreak,
    Paragraph, ParaProps, Row, Shape, ShapeItem, Style, TabItem, TabStop, Table,
    TextItem,
)


# ---------------------------------------------------------------------------
# Encoding helpers
# ---------------------------------------------------------------------------

CHARSET_CODEPAGE = {
    0: 1252, 1: 1252, 2: 1252, 77: 10000, 128: 932, 129: 949, 130: 1361,
    134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258, 177: 1255,
    178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250, 255: 437,
}

CODEPAGE_CODEC = {
    437: "cp437", 850: "cp850", 874: "cp874", 932: "cp932", 936: "gbk",
    949: "cp949", 950: "big5", 10000: "mac_roman", 1250: "cp1250",
    1251: "cp1251", 1252: "cp1252", 1253: "cp1253", 1254: "cp1254",
    1255: "cp1255", 1256: "cp1256", 1257: "cp1257", 1258: "cp1258",
    1361: "johab", 65001: "utf-8",
}

SYMBOL_FONTS = {
    "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings",
    "marlett", "mt extra", "monotype sorts",
}

PUA_TRANSLATION = {
    0xF0B7: "\u2022",  # Symbol bullet
    0xF0A7: "\u00a7",
    0xF0D8: "\u27a2",  # Wingdings arrow
    0xF0FC: "\u2713",
    0xF0FE: "\u2611",
    0xF0A8: "\u25a1",
    0xF0E0: "\u2192",
    0xF0E8: "\u2191",
    0xF0EA: "\u2193",
    0xF0E9: "\u2190",
    0xF06C: "\u25cf",
    0xF06E: "\u25a0",
    0xF075: "\u25c6",
    0xF076: "\u2756",
    0xF0A4: "\u25c4",
    0xF0E0: "\u2192",
    0xF0E1: "\u2190",
}


def _codec(cp: int) -> str:
    return CODEPAGE_CODEC.get(cp, "cp1252")


def _bgr_to_rgb(value: int) -> tuple[int, int, int]:
    return (value & 0xFF, (value >> 8) & 0xFF, (value >> 16) & 0xFF)


# ---------------------------------------------------------------------------
# Destination names
# ---------------------------------------------------------------------------

SKIP_DESTS = {
    "info", "title", "subject", "author", "manager", "company", "operator",
    "category", "keywords", "comment", "doccomm", "hlinkbase", "creatim",
    "revtim", "printim", "buptim", "version", "vern", "generator", "xmlnstbl",
    "themedata", "colorschememapping", "latentstyles", "datastore", "rsidtbl",
    "filetbl", "revtbl", "mmath", "mmathpr", "mmathpara", "object", "objdata",
    "objclass", "objname", "objalias", "objsect", "objitem", "objtopic",
    "result", "xe", "tc", "txe", "rxe", "bkmkstart", "bkmkend", "atnid",
    "atnauthor", "atndate", "atnref", "atntime", "atnicn", "annotation",
    "fldtype", "flddata", "datafield", "formfield", "htmltag", "htmltag0",
    "htmltag1", "mhtmltag", "xmlopen", "fontemb", "fontfile", "file",
    "template", "picprop", "blipuid", "sp", "sn", "sv", "shprslt",
}

DEST_NAMES = SKIP_DESTS | {
    "fonttbl", "colortbl", "stylesheet", "listtable", "listoverridetable",
    "pict", "shp", "shpinst", "shptxt", "header", "headerl", "headerr",
    "headerf", "footer", "footerl", "footerr", "footerf", "footnote",
    "endnote", "field", "fldinst", "fldrslt", "pn", "pntext", "pntxta",
    "pntxtb", "listtext", "listlevel", "leveltext", "levelnumbers",
    "listoverride", "lfolevel", "list", "listname", "listtemplate",
}


# ---------------------------------------------------------------------------
# Parser
# ---------------------------------------------------------------------------

class TableBuilder:
    def __init__(self, trgaph: int = 0, trleft: int = 0):
        self.table = Table(trgaph=trgaph, trleft=trleft)
        self.row = Row()
        self.row_cellxs: list[int] = []
        self.row_cell_props: list[dict] = []
        self.pending_cell_props: dict = {}
        self.cell: Optional[Cell] = None
        self.cellx_props: list[dict] = []
        self.cellxs: list[int] = []
        self.border_side: Optional[str] = None

    def start_row(self):
        self.row = Row()
        self.row_cellxs = []
        self.row_cell_props = []
        self.pending_cell_props = {}
        self.cell = None
        self.cellxs = []
        self.cellx_props = []
        self.border_side = None

    def add_cellx(self, x: int):
        self.cellxs.append(x)
        self.cellx_props.append(self.pending_cell_props)
        self.pending_cell_props = {}
        self.border_side = None

    def ensure_cell(self) -> Cell:
        if self.cell is None:
            idx = len(self.row.cells)
            props = {}
            if idx < len(self.cellx_props):
                props = dict(self.cellx_props[idx])
            if idx < len(self.cellxs):
                props["_x"] = self.cellxs[idx]
                prev = self.cellxs[idx - 1] if idx > 0 else self.table.trleft
                props["_w"] = self.cellxs[idx] - prev
            self.cell = Cell(props=props)
        return self.cell

    def finish_cell(self):
        cell = self.ensure_cell()
        self.row.cells.append(cell)
        if len(self.cellxs) >= len(self.row.cells):
            cell.props.setdefault("_x", self.cellxs[len(self.row.cells) - 1])
            idx = len(self.row.cells) - 1
            prev = self.cellxs[idx - 1] if idx > 0 else self.table.trleft
            cell.props.setdefault("_w", self.cellxs[idx] - prev)
        self.cell = None

    def finish_row(self):
        if self.cell is not None:
            self.finish_cell()
        if self.row.cells:
            self.table.rows.append(self.row)
        self.row = Row()


class Parser:
    def __init__(self):
        self.doc = Document()
        self.char = CharProps()
        self.par = ParaProps()
        self.section_blocks: list = []
        self.current_para: Optional[Paragraph] = None
        self.current_cell: Optional[Cell] = None
        self.table: Optional[TableBuilder] = None
        self.sink: list = self.section_blocks
        self.footnotes: list[Footnote] = []
        self.uc_skip = 0
        self._uc_setting = 1
        self.pending_high_surrogate: Optional[int] = None
        self.border_target = None  # ('par'|'cell', side)
        self.border_sides: list[str] = []
        self.pending_pn: dict = {}
        self.field_stack: list[dict] = []
        self.in_footnote: Optional[Footnote] = None
        self.sect = None  # current Section

    # -- public ----------------------------------------------------------
    def parse(self, data: bytes) -> Document:
        root = parse_groups(data)
        self.sect = self._new_section()
        self.sink = self.sect.blocks
        self.section_blocks = self.sect.blocks
        self.walk(root.children)
        self._flush_para(force=True)
        self._close_table()
        if self.sect.blocks or not self.doc.sections:
            self.doc.sections.append(self.sect)
        if not self.doc.fonts:
            self.doc.fonts.append(Font())
        return self.doc

    def _new_section(self):
        from .model import Section
        return Section()

    # -- text decoding ---------------------------------------------------
    def _cur_font(self) -> Font:
        return self.doc.font(self.char.font)

    def _cur_cpg(self) -> int:
        f = self._cur_font()
        if f.cpg:
            return f.cpg
        if f.charset:
            return CHARSET_CODEPAGE.get(f.charset, self.doc.codepage)
        return self.doc.codepage

    def _is_symbol_font(self) -> bool:
        f = self._cur_font()
        if f.charset == 2:
            return True
        return f.name.strip().lower() in SYMBOL_FONTS

    def _decode_bytes(self, data: bytes) -> str:
        if self._is_symbol_font():
            return "".join(chr(0xF000 + b) for b in data)
        try:
            return data.decode(_codec(self._cur_cpg()), errors="replace")
        except LookupError:
            return data.decode("cp1252", errors="replace")

    def _decode_byte(self, value: int) -> str:
        return self._decode_bytes(bytes([value]))

    # -- content placement ----------------------------------------------
    def _container(self) -> list:
        if self.current_cell is not None:
            return self.current_cell.blocks
        if self.table is not None and self.par.in_table:
            self.current_cell = self.table.ensure_cell()
            return self.current_cell.blocks
        return self.sink

    def _ensure_para(self) -> Paragraph:
        if self.current_para is None:
            p = Paragraph(props=self.par.copy())
            self.current_para = p
            if self.current_cell is None and self.table is not None and self.par.in_table:
                self.current_cell = self.table.ensure_cell()
            if self.current_cell is not None:
                self.current_cell.blocks.append(p)
            else:
                if self.table is not None and not self.par.in_table:
                    self._close_table()
                self.sink.append(p)
        return self.current_para

    def _append_block(self, block):
        if self.current_cell is not None:
            self.current_cell.blocks.append(block)
            return
        if self.table is not None:
            # A non-table block after a table row terminates the table.
            if isinstance(block, Paragraph) and not block.props.in_table:
                self._close_table()
        self.sink.append(block)

    def _flush_para(self, force: bool = False):
        p = self.current_para
        self.current_para = None
        if p is None:
            if force:
                return
            return
        if not p.items and not force:
            # Keep intentionally empty paragraphs created by \par.
            pass
        self._resolve_list(p)

    def _add_text(self, text: str):
        if not text:
            return
        p = self._ensure_para()
        if p.items and isinstance(p.items[-1], TextItem) and p.items[-1].props == self.char:
            p.items[-1].text += text
        else:
            p.items.append(TextItem(text, self.char.copy()))

    def _add_item(self, item):
        self._ensure_para().items.append(item)

    # -- group walking ---------------------------------------------------
    def walk(self, nodes):
        saved_char = self.char.copy()
        saved_par = self.par.copy()
        for node in nodes:
            if isinstance(node, Group):
                self._group(node)
            elif isinstance(node, Control):
                self._control(node)
            elif isinstance(node, Text):
                self._text_node(node.data)
            elif isinstance(node, HexByte):
                self._hex_byte(node.value)
            elif isinstance(node, BinData):
                self._bin_data(node.data)
            elif isinstance(node, Symbol):
                self._symbol(node.char)
        self.char = saved_char
        self.par = saved_par

    def _group(self, group: Group):
        kind, ignorable = self._classify(group)
        if kind is None:
            if ignorable:
                return
            self.walk(group.children)
            return
        handler = getattr(self, "_dest_" + kind, None)
        if handler is not None:
            handler(group)
        else:
            # Known but unhandled destination: skip its contents.
            return

    def _classify(self, group: Group):
        children = group.children
        i = 0
        # Leading ignorable marker.
        if i < len(children) and isinstance(children[i], Symbol) and children[i].char == "*":
            if i + 1 < len(children) and isinstance(children[i + 1], Control):
                name = children[i + 1].name
                if name in DEST_NAMES:
                    return name, True
                return None, True
            return None, True
        if i < len(children) and isinstance(children[i], Control):
            name = children[i].name
            if name in DEST_NAMES:
                return name, False
        return None, False

    # -- token handlers --------------------------------------------------
    def _text_node(self, data: bytes):
        if self.uc_skip:
            text = self._decode_bytes(data)
            if len(text) <= self.uc_skip:
                self.uc_skip -= len(text)
                return
            text = text[self.uc_skip:]
            self.uc_skip = 0
        else:
            text = self._decode_bytes(data)
        if text:
            self._add_text(text)

    def _hex_byte(self, value: int):
        if self.uc_skip:
            self.uc_skip -= 1
            return
        self._add_text(self._decode_byte(value))

    def _bin_data(self, data: bytes):
        # Binary data is only meaningful inside \pict or object groups.
        self._add_text("")

    def _symbol(self, ch: str):
        mapping = {
            "\\": "\\", "{": "{", "}": "}", "~": "\u00a0", "-": "\u00ad",
            "_": "\u2011", "|": "", "*": "",
        }
        if ch in mapping:
            if self.uc_skip and ch not in ("*",):
                self.uc_skip -= 1
                return
            if mapping[ch]:
                self._add_text(mapping[ch])
        else:
            self._add_text(ch)

    def _control(self, c: Control):
        name = c.name
        p = c.param

        # --- destinations that can appear as control words ---------------
        if name == "par":
            if self.current_para is None:
                # Consecutive \par controls produce empty paragraphs.
                self._ensure_para()
            self._flush_para()
            return
        if name == "deff":
            self.doc.default_font = p or 0
            return
        if name == "ansicpg":
            self.doc.codepage = p or 1252
            return
        if name in ("ansi", "mac", "pc", "pca"):
            self.doc.codepage = {"ansi": 1252, "mac": 10000, "pc": 437,
                                 "pca": 850}[name]
            return
        if name == "cs":
            sid = p or 0
            self._apply_char_style(sid)
            return
        if name == "pn":
            self.pending_pn = {}
            self.par.pn = self.pending_pn
            return
        if name.startswith("pn") and name not in ("pntext", "pntxta", "pntxtb"):
            self._pn_control(c)
            return
        if name == "line":
            self._add_item(BreakItem("line"))
            return
        if name == "page":
            self._flush_para()
            self._append_block(PageBreak())
            return
        if name == "sect":
            self._flush_para(force=True)
            self._close_table()
            if self.sect.blocks or not self.doc.sections:
                self.doc.sections.append(self.sect)
            self.sect = self._new_section()
            self.sink = self.sect.blocks
            self.section_blocks = self.sect.blocks
            return
        if name == "sectd":
            # Section properties reset; text already in a fresh section.
            return
        if name == "pard":
            self.par = ParaProps()
            if self.current_para is not None:
                self.current_para.props = self.par.copy()
            return
        if name == "plain":
            self.char = CharProps(font=self.doc.default_font, size=24)
            return
        if name == "uc":
            self.uc_skip = 0
            self._uc_setting = p if p is not None else 1
            return
        if name == "u":
            self._unicode(p)
            return
        if name == "chftn":
            # The visible footnote/endnote number is drawn by the renderer.
            return
        if name == "tab":
            self._add_item(TabItem(self.char.copy()))
            return
        special = {
            "chpgn": "1", "chdate": "\u00a0", "chtime": "\u00a0",
            "chdpa": "\u00a0", "chdpl": "\u00a0",
            "emdash": "\u2014", "endash": "\u2013", "bullet": "\u2022",
            "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c",
            "rdblquote": "\u201d", "emspace": "\u2003", "enspace": "\u2002",
            "qmspace": "\u2005", "zwj": "\u200d", "zwnj": "\u200c",
            "ltrmark": "\u200e", "rtlmark": "\u200f",
        }
        if name in special:
            self._add_text(special[name])
            return
        if name == "cell":
            self._flush_para()
            if self.table is not None:
                self.table.finish_cell()
            self.current_cell = None
            return
        if name == "row":
            self._flush_para()
            if self.table is not None:
                if self.table.row.cells or self.table.cell is not None:
                    self.table.finish_row()
            self.current_cell = None
            return
        if name == "trowd":
            self._start_row()
            return
        if name == "intbl":
            self.par.in_table = True
            return
        if name == "nestcell" or name == "nestrow":
            return
        if name == "lastrow":
            return
        if name == "cellx":
            if self.table is not None and p is not None:
                self.table.add_cellx(p)
            return
        if name == "pagebb":
            self.par.pagebb = True
            return
        if name in ("header", "headerl", "headerr", "headerf",
                    "footer", "footerl", "footerr", "footerf"):
            return

        if self._apply_char_control(c, self.char, self.doc):
            if self.current_para is not None:
                pass
            return
        if self._apply_par_control(c, self.par, self.doc):
            if self.current_para is not None:
                self.current_para.props = self.par.copy()
            return
        if self._apply_section_control(c):
            return
        if self._apply_table_control(c):
            return
        # Unknown control words are ignored, per the RTF specification.

    def _ensure_empty_para_after_par(self):
        # \par ends the current paragraph; further text without \pard continues
        # with the same paragraph properties.
        self.current_para = None

    def _unicode(self, value: Optional[int]):
        if value is None:
            return
        if value < 0:
            value += 65536
        if 0xD800 <= value <= 0xDBFF:
            self.pending_high_surrogate = value
            self.uc_skip = getattr(self, "_uc_setting", 1)
            return
        if 0xDC00 <= value <= 0xDFFF and self.pending_high_surrogate:
            high = self.pending_high_surrogate
            self.pending_high_surrogate = None
            value = 0x10000 + ((high - 0xD800) << 10) + (value - 0xDC00)
        ch = chr(value)
        if ch in "\r\n":
            ch = ""
        if ch:
            self._add_text(ch)
        self.uc_skip = getattr(self, "_uc_setting", 1)

    # -- character properties -------------------------------------------
    def _apply_char_control(self, c: Control, props: CharProps, doc: Document) -> bool:
        n = c.name
        p = c.param
        on = p != 0
        if n == "b":
            props.bold = on
        elif n == "i":
            props.italic = on
        elif n in ("ul", "ul0"):
            props.underline = "single" if n == "ul" else None
        elif n == "ulnone":
            props.underline = None
        elif n == "uld":
            props.underline = "dotted"
        elif n == "uldb":
            props.underline = "double"
        elif n == "uldash":
            props.underline = "dashed"
        elif n == "uldashd":
            props.underline = "dash-dot"
        elif n == "uldashdd":
            props.underline = "dash-dot-dot"
        elif n == "ulth":
            props.underline = "thick"
        elif n == "ulw":
            props.underline = "words"
        elif n == "ulwave":
            props.underline = "wave"
        elif n == "ulhwave":
            props.underline = "heavy-wave"
        elif n == "ulldash":
            props.underline = "long-dash"
        elif n == "ululdbwave":
            props.underline = "double-wave"
        elif n in ("strike", "strike0"):
            props.strike = n == "strike"
        elif n == "striked":
            # Word does not display double strikethrough from RTF.
            props.strike = False
        elif n in ("outl", "outl0"):
            props.outline = n == "outl"
        elif n in ("shad", "shad0"):
            props.shadow = n == "shad"
        elif n in ("embo", "embo0"):
            props.emboss = n == "embo"
        elif n in ("impr", "impr0"):
            props.imprint = n == "impr"
        elif n in ("caps", "caps0"):
            props.caps = n == "caps"
        elif n in ("scaps", "scaps0"):
            props.smallcaps = n == "scaps"
        elif n in ("v", "v0"):
            props.hidden = n == "v"
        elif n == "super":
            props.vert = "super"
        elif n == "sub":
            props.vert = "sub"
        elif n == "nosupersub":
            props.vert = None
        elif n == "up":
            props.vert = "up"
            props.vert_offset = p or 0
        elif n == "dn":
            props.vert = "down"
            props.vert_offset = p or 0
        elif n == "expnd":
            props.expand = p or 0
            props.expand_twips = None
        elif n == "expndtw":
            props.expand_twips = p or 0
            props.expand = 0
        elif n == "kern":
            props.kerning = p
        elif n == "charscalex":
            props.scale = p if p is not None else 100
        elif n == "f":
            props.font = p or 0
        elif n == "fs":
            props.size = p if p is not None else 24
        elif n == "cf":
            props.color = p or 0
        elif n == "highlight":
            props.highlight = p
        elif n == "cb":
            props.shading = p
        elif n == "chshdng":
            props.shading_pattern = p
        elif n == "chcfpat":
            props.shading_fg = p
        elif n in ("rtlch", "ltrch"):
            props.rtl = n == "rtlch"
        elif n == "lang":
            props.lang = self._lang_name(p)
        elif n == "deleted":
            props.revision = "delete"
        elif n == "revised":
            props.revision = "insert"
        elif n == "revauth":
            props.rev_author = p
        elif n == "revdttm":
            props.rev_time = p
        elif n == "outlinelevel":
            props.outline_level = p
        elif n in ("animtext", "fchars", "cpg", "fcharset", "fbias",
                   "hres", "chhres", "dbch", "loch", "hich", "af",
                   "langfe", "langnp", "langfenp", "fname", "falt",
                   "fprq", "fweight", "ftype", "panose",
                   "chcbpat", "chcfpat"):
            return True
        else:
            return False
        return True

    def _lang_name(self, value: Optional[int]) -> Optional[str]:
        if value is None:
            return None
        mapping = {
            1033: "en-US", 2057: "en-GB", 1031: "de-DE", 1036: "fr-FR",
            1040: "it-IT", 1034: "es-ES", 1043: "nl-NL", 1046: "pt-BR",
            1049: "ru-RU", 1045: "pl-PL", 1029: "cs-CZ", 1035: "fi-FI",
            1053: "sv-SE", 1044: "nb-NO", 1030: "da-DK", 1038: "hu-HU",
            1055: "tr-TR", 1037: "he-IL", 1025: "ar-SA", 2052: "zh-CN",
            1041: "ja-JP", 1042: "ko-KR", 1057: "id-ID", 1054: "th-TH",
        }
        return mapping.get(value)

    # -- paragraph properties -------------------------------------------
    def _apply_par_control(self, c: Control, props: ParaProps, doc: Document) -> bool:
        n = c.name
        p = c.param
        if n == "ql":
            props.align = "left"
        elif n == "qc":
            props.align = "center"
        elif n == "qr":
            props.align = "right"
        elif n == "qj":
            props.align = "justify"
        elif n == "qd":
            props.align = "distribute"
        elif n == "li":
            props.li = p or 0
        elif n == "ri":
            props.ri = p or 0
        elif n == "fi":
            props.fi = p or 0
        elif n == "lin":
            props.li = p or 0
        elif n == "rin":
            props.ri = p or 0
        elif n == "sb":
            props.sb = p or 0
        elif n == "sa":
            props.sa = p or 0
        elif n == "sbauto":
            props.sb_auto = (p != 0)
        elif n == "saauto":
            props.sa_auto = (p != 0)
        elif n == "sl":
            props.sl = p
        elif n == "slmult":
            props.slmult = p or 0
        elif n in ("keep", "keep0"):
            props.keep = n == "keep"
        elif n in ("keepn", "keepn0"):
            props.keepn = n == "keepn"
        elif n == "widctlpar":
            props.widow = True
        elif n == "nowidctlpar":
            props.widow = False
        elif n == "pagebb":
            props.pagebb = True
        elif n == "tx":
            props.tabs.append(TabStop(pos=p or 0, kind="left"))
        elif n == "tqc":
            self._pending_tab_kind = "center"
        elif n == "tqr":
            self._pending_tab_kind = "right"
        elif n == "tqdec":
            self._pending_tab_kind = "decimal"
        elif n == "tb":
            props.tabs.append(TabStop(pos=p or 0, kind="bar"))
        elif n in ("tldot", "tlhyph", "tlul", "tlth", "tlminus"):
            leader = {"tldot": "dot", "tlhyph": "hyphen", "tlul": "underscore",
                      "tlth": "heavy", "tlminus": "minus"}[n]
            if props.tabs:
                props.tabs[-1].leader = leader
        elif n == "deftab":
            props.default_tab = p or 720
        elif n in ("brdrt", "brdrb", "brdrl", "brdrr", "brdrbtw", "brdrbar",
                   "box", "brdrbox", "brdrnone", "brdrs", "brdrth", "brdrsh",
                   "brdrdb", "brdrdot", "brdrdash", "brdrdashsm", "brdrhair",
                   "brdrtriple", "brdrw", "brdrcf", "brsp"):
            self._paragraph_border(n, p, props)
        elif n == "shading":
            props.shading_pattern = p
        elif n == "cbpat":
            props.shading = p
        elif n == "cfpat":
            props.shading_fg = p
        elif n == "intbl":
            props.in_table = True
        elif n == "ls":
            props.ls = p
        elif n == "ilvl":
            props.ilvl = p or 0
        elif n == "rtlpar":
            props.rtl = True
        elif n == "ltrpar":
            props.rtl = False
        elif n == "s":
            sid = p or 0
            props.style = sid
            self._apply_para_style(sid)
            if self.current_para is not None:
                self.current_para.style_name = self._style_name(sid)
        elif n == "outlinelevel":
            props.outline_level = p
        elif n in ("hyphpar", "hyphauto"):
            pass
        elif n in ("sect", "sectd", "sbknone", "sbkcol", "sbkpage",
                   "sbkeven", "sbkodd"):
            return False
        elif n in ("frame",):
            return False
        else:
            return False
        # tab kind applies to the most recent \tx
        if n == "tx":
            kind = getattr(self, "_pending_tab_kind", "left")
            props.tabs[-1].kind = kind
            self._pending_tab_kind = "left"
        return True

    def _paragraph_border(self, n: str, p: Optional[int], props: ParaProps):
        # While a table row definition is active, shared border controls
        # (\\brdrs, \\brdrw, ...) belong to the cell being defined.
        if (self.table is not None and self.table.border_side is not None
                and n in ("brdrs", "brdrth", "brdrsh", "brdrdb", "brdrdot",
                          "brdrdash", "brdrdashsm", "brdrhair", "brdrtriple",
                          "brdrnone", "brdrw", "brdrcf", "brsp")):
            self._apply_cell_border(n, p)
            return
        borders = props.borders
        if n in ("brdrt", "brdrb", "brdrl", "brdrr", "brdrbtw", "brdrbar"):
            side = {"brdrt": "top", "brdrb": "bottom", "brdrl": "left",
                    "brdrr": "right", "brdrbtw": "between",
                    "brdrbar": "bar"}[n]
            cur = getattr(borders, side)
            if cur is None or cur.style == "none":
                cur = Border(style="single", width=10)
            setattr(borders, side, cur)
            self.border_target = ("par", side)
            self.border_sides = [side]
            return
        if n in ("box", "brdrbox"):
            for side in ("top", "left", "bottom", "right"):
                setattr(borders, side, Border(style="single", width=10))
            self.border_target = ("par", "all")
            self.border_sides = ["top", "left", "bottom", "right"]
            return
        if n == "brdrnone":
            if self.border_target:
                _, side = self.border_target
                if side == "all":
                    for s in self.border_sides:
                        setattr(borders, s, None)
                else:
                    setattr(borders, side, None)
            return
        style_map = {
            "brdrs": "single", "brdrth": "thick", "brdrsh": "shadow",
            "brdrdb": "double", "brdrdot": "dotted", "brdrdash": "dashed",
            "brdrdashsm": "dashed-small", "brdrhair": "hairline",
            "brdrtriple": "triple",
        }
        if n in style_map:
            for side in self.border_sides:
                b = getattr(borders, side)
                if b is None:
                    b = Border()
                    setattr(borders, side, b)
                b.style = style_map[n]
            return
        if n == "brdrw":
            for side in self.border_sides:
                b = getattr(borders, side)
                if b is None:
                    b = Border()
                    setattr(borders, side, b)
                b.width = p or 0
            return
        if n == "brdrcf":
            for side in self.border_sides:
                b = getattr(borders, side)
                if b is None:
                    b = Border()
                    setattr(borders, side, b)
                b.color = p or 0
            return
        if n == "brsp":
            for side in self.border_sides:
                b = getattr(borders, side)
                if b is None:
                    b = Border()
                    setattr(borders, side, b)
                b.space = p or 0
            return

    def _apply_cell_border(self, n: str, p: Optional[int]):
        t = self.table
        side = t.border_side
        if side is None:
            return
        cell = t.pending_cell_props
        borders = cell.setdefault("borders", {})
        b = borders.get(side) or Border(style="single", width=10)
        borders[side] = b
        style_map = {
            "brdrs": "single", "brdrth": "thick", "brdrsh": "shadow",
            "brdrdb": "double", "brdrdot": "dotted", "brdrdash": "dashed",
            "brdrdashsm": "dashed-small", "brdrhair": "hairline",
            "brdrtriple": "triple",
        }
        if n in style_map:
            b.style = style_map[n]
        elif n == "brdrnone":
            b.style = "none"
        elif n == "brdrw":
            b.width = p or 0
        elif n == "brdrcf":
            b.color = p or 0
        elif n == "brsp":
            b.space = p or 0

    # -- section properties ---------------------------------------------
    def _apply_section_control(self, c: Control) -> bool:
        n = c.name
        p = c.param
        s = self.sect
        if s is None:
            return False
        if n == "paperw":
            s.paperw = p or s.paperw
        elif n == "paperh":
            s.paperh = p or s.paperh
        elif n == "pgwsxn":
            s.paperw = p or s.paperw
        elif n == "pghsxn":
            s.paperh = p or s.paperh
        elif n == "margl":
            s.margl = p or 0
        elif n == "margr":
            s.margr = p or 0
        elif n == "margt":
            s.margt = p or 0
        elif n == "margb":
            s.margb = p or 0
        elif n == "marglsxn":
            s.margl = p or 0
        elif n == "margrsxn":
            s.margr = p or 0
        elif n == "margtsxn":
            s.margt = p or 0
        elif n == "margbsxn":
            s.margb = p or 0
        elif n == "gutter":
            s.gutter = p or 0
        elif n == "headery":
            s.header_y = p or 720
        elif n == "footery":
            s.footer_y = p or 720
        elif n == "lndscpsxn":
            s.landscape = True
        elif n in ("sbknone", "sbkcol", "sbkpage", "sbkeven", "sbkodd"):
            pass
        elif n == "cols":
            s.columns = p or 1
        elif n == "colsx":
            s.column_space = p or 720
        elif n == "pgnstart":
            s.page_start = p
        elif n == "pgnrestart":
            s.page_start = 1
        elif n == "titlepg":
            s.title_page = True
        elif n in ("pgbrdr", "pgbrdrt", "pgbrdrb", "pgbrdrl",
                   "pgbrdrr", "pgbrdrhead", "pgbrdrfoot", "pgbrdrs",
                   "pgbrdrth", "pgbrdrdb", "pgbrdrdot", "pgbrdrdash",
                   "pgbrdrw", "pgbrdrcf", "pgbrsp", "pgp"):
            return True
        elif n in ("sect", "sectd"):
            return False
        else:
            return False
        return True

    # -- table properties -----------------------------------------------
    def _start_row(self):
        if self.table is None:
            self.table = TableBuilder(trgaph=0, trleft=0)
        else:
            if self.table.row.cells or self.table.cell is not None:
                self.table.finish_row()
        trgaph = self.table.table.trgaph
        trleft = self.table.table.trleft
        pad = dict(self.table.table.padding)
        self.table.start_row()
        self.table.table.trgaph = trgaph
        self.table.table.trleft = trleft
        self.table.row.padding = pad
        self.current_cell = None

    def _apply_table_control(self, c: Control) -> bool:
        n = c.name
        p = c.param
        t = self.table
        if t is None:
            return False
        if n == "trgaph":
            t.table.trgaph = p or 0
            return True
        if n == "trleft":
            t.table.trleft = p or 0
            return True
        if n == "trrh":
            t.row.height = p or 0
            return True
        if n in ("trqc", "trql", "trqr"):
            t.row.align = {"trqc": "center", "trql": "left", "trqr": "right"}[n]
            return True
        if n == "trhdr":
            t.row.header = True
            return True
        if n in ("trpaddl", "trpaddr", "trpaddt", "trpaddb"):
            t.row.padding[n] = p or 0
            t.table.padding[n] = p or 0
            return True
        if n in ("trkeep", "trkeepfollow", "trftsWidth", "trwWidth",
                 "trspdl", "trspdr", "trspdt", "trspdb",
                 "trpaddfl", "trpaddfr", "trpaddft", "trpaddfb",
                 "trbrdrt", "trbrdrl", "trbrdrb",
                 "trbrdrr", "trbrdrs", "trbrdrw", "trbrdrcf", "trbrsp"):
            return True
        # cell properties
        cell = t.pending_cell_props
        if n in ("clbrdrt", "clbrdrl", "clbrdrb", "clbrdrr"):
            side = {"clbrdrt": "top", "clbrdrl": "left",
                    "clbrdrb": "bottom", "clbrdrr": "right"}[n]
            cur = cell.get("borders", {}).get(side) or Border(style="single", width=10)
            cell.setdefault("borders", {})[side] = cur
            t.border_side = side
            return True
        if n in ("clbrdrs", "clbrdrth", "clbrdrsh", "clbrdrdb", "clbrdrdot",
                 "clbrdrdash", "clbrdrdashsm", "clbrdrhair", "clbrdrtriple",
                 "clbrdrnone", "clbrdrw", "clbrdrcf", "clbrsp"):
            side = t.border_side
            if side is None:
                return True
            borders = cell.setdefault("borders", {})
            b = borders.get(side) or Border(style="single", width=10)
            borders[side] = b
            style_map = {
                "clbrdrs": "single", "clbrdrth": "thick", "clbrdrsh": "shadow",
                "clbrdrdb": "double", "clbrdrdot": "dotted",
                "clbrdrdash": "dashed", "clbrdrdashsm": "dashed-small",
                "clbrdrhair": "hairline", "clbrdrtriple": "triple",
            }
            if n in style_map:
                b.style = style_map[n]
            elif n == "clbrdrnone":
                b.style = "none"
            elif n == "clbrdrw":
                b.width = p or 0
            elif n == "clbrdrcf":
                b.color = p or 0
            elif n == "clbrsp":
                b.space = p or 0
            return True
        if n == "clcbpat":
            cell["shading"] = p
            return True
        if n == "clcfpat":
            cell["shading_fg"] = p
            return True
        if n == "clshdng":
            cell["shading_pattern"] = p
            return True
        if n in ("clvertalt", "clvertalc", "clvertalb"):
            cell["valign"] = {"clvertalt": "top", "clvertalc": "middle",
                              "clvertalb": "bottom"}[n]
            return True
        if n == "clmgf":
            cell["hmerge"] = "first"
            return True
        if n == "clmrg":
            cell["hmerge"] = "cont"
            return True
        if n == "clvmgf":
            cell["vmerge"] = "first"
            return True
        if n == "clvmrg":
            cell["vmerge"] = "cont"
            return True
        if n.startswith("clpad"):
            cell.setdefault("padding", {})[n] = p or 0
            return True
        if n in ("clftsWidth", "clwWidth", "cltxtbrlv", "cltxlrtb",
                 "clFitText", "clNoWrap", "clcbpatraw"):
            if n == "clwWidth" and p is not None:
                cell["width"] = p
            return True
        return False

    def _close_table(self):
        t = self.table
        if t is None:
            return
        if t.row.cells or t.cell is not None:
            t.finish_row()
        self.table = None
        self.current_cell = None
        if not t.table.rows:
            return
        table = t.table
        self._postprocess_table(table)
        self.sink.append(table)

    def _postprocess_table(self, table: Table):
        # column widths: use the widest row definition
        cellxs = []
        for row in table.rows:
            xs = [c.props.get("_x") for c in row.cells if c.props.get("_x") is not None]
            if len(xs) > len(cellxs):
                cellxs = xs
        if cellxs:
            table.col_widths = []
            prev = table.trleft
            for x in cellxs:
                table.col_widths.append(max(0, x - prev))
                prev = x
            table.width = max(0, cellxs[-1] - table.trleft)
        # horizontal merges
        for row in table.rows:
            i = 0
            while i < len(row.cells):
                cell = row.cells[i]
                if cell.props.get("hmerge") == "first":
                    span = 1
                    while (i + span < len(row.cells)
                           and row.cells[i + span].props.get("hmerge") == "cont"):
                        span += 1
                    cell.colspan = span
                    for j in range(1, span):
                        row.cells[i + j].skip = True
                    i += span
                else:
                    i += 1
        # vertical merges
        for col in range(max((sum(c.colspan for c in r.cells) for r in table.rows), default=0)):
            row_i = 0
            while row_i < len(table.rows):
                row = table.rows[row_i]
                # find the cell at logical column col
                cell, _ = self._cell_at(row, col)
                if cell is not None and cell.props.get("vmerge") == "first":
                    span = 1
                    r = row_i + 1
                    while r < len(table.rows):
                        nxt, _ = self._cell_at(table.rows[r], col)
                        if nxt is not None and nxt.props.get("vmerge") == "cont":
                            span += 1
                            nxt.skip = True
                            r += 1
                        else:
                            break
                    cell.rowspan = span
                row_i += 1

    @staticmethod
    def _cell_at(row: Row, col: int):
        c = 0
        for cell in row.cells:
            if cell.skip:
                continue
            if c <= col < c + cell.colspan:
                return cell, c
            c += cell.colspan
        return None, c

    # -- styles ----------------------------------------------------------
    def _style_name(self, sid: int) -> Optional[str]:
        st = self.doc.styles.get(sid) or self.doc.char_styles.get(sid)
        return st.name if st else None

    def _resolve_style(self, sid: int, kind: str) -> dict:
        table = self.doc.styles if kind == "para" else self.doc.char_styles
        seen = set()
        chain = []
        cur = table.get(sid)
        while cur is not None and cur.sid not in seen:
            seen.add(cur.sid)
            chain.append(cur)
            if cur.based_on is None:
                break
            cur = table.get(cur.based_on)
        char_delta: dict = {}
        par_delta: dict = {}
        for st in reversed(chain):
            char_delta.update(st.char)
            par_delta.update(st.par)
        return {"char": char_delta, "par": par_delta}

    def _apply_para_style(self, sid: int):
        if not sid:
            return
        d = self._resolve_style(sid, "para")
        self._apply_delta_char(d["char"])
        self._apply_delta_par(d["par"])

    def _apply_char_style(self, sid: int):
        if not sid:
            return
        d = self._resolve_style(sid, "char")
        self._apply_delta_char(d["char"])

    def _apply_delta_char(self, delta: dict):
        for k, v in delta.items():
            setattr(self.char, k, v)

    def _apply_delta_par(self, delta: dict):
        for k, v in delta.items():
            if k == "tabs":
                self.par.tabs = [TabStop(**t) if isinstance(t, dict) else t for t in v]
            elif k == "borders":
                try:
                    self.par.borders = BorderSet(**{
                        s: Border(**b) if isinstance(b, dict) else b
                        for s, b in v.items()
                    })
                except Exception:
                    pass
            else:
                setattr(self.par, k, v)

    # -- list resolution -------------------------------------------------
    def _resolve_list(self, para: Paragraph):
        props = para.props
        if props.ls is not None:
            self._resolve_ls(para, props.ls, props.ilvl)
        elif props.pn:
            self._resolve_pn(para)

    def _list_counter(self, key):
        if not hasattr(self, "_counters"):
            self._counters = {}
        return self._counters

    def _resolve_ls(self, para: Paragraph, ls: int, ilvl: int):
        props = para.props
        override = self.doc.list_overrides.get(ls)
        list_id = None
        start_at = {}
        if override:
            list_id = override.get("list_id")
            start_at = override.get("start_at", {})
        # Some producers write \ls values that are list ids directly.
        if list_id is None or list_id not in self.doc.lists:
            list_id = ls if ls in self.doc.lists else (list_id or ls)
        ldef = self.doc.lists.get(list_id)
        if ldef is None:
            return
        level_idx = max(0, min(ilvl, len(ldef.levels) - 1))
        level = ldef.levels[level_idx] if ldef.levels else ListLevel()
        # paragraph indents from the list level when not explicitly set
        changed = False
        if props.li == 0 and getattr(level, "li", 0):
            props.li = level.li
            changed = True
        if props.fi == 0 and getattr(level, "fi", 0):
            props.fi = level.fi
            changed = True
        counters = self._list_counter((list_id, level_idx))
        key = (list_id, level_idx)
        if key not in counters:
            counters[key] = start_at.get(level_idx, level.start) - 1
        # reset deeper levels whenever this level advances
        for k in list(counters):
            if k[0] == list_id and k[1] > level_idx:
                counters[k] = self.doc.lists[list_id].levels[k[1]].start - 1
        counters[key] += 1
        number = counters[key]
        # vertical reset: when this level starts, deeper levels restart
        if not para.marker:
            para.marker = self._build_level_marker(level, number, para)
        para.marker_auto_tab = False
        para.list_info = {
            "level": level_idx,
            "number": number,
            "nfc": level.nfc,
            "follow": level.follow,
            "jc": level.jc,
            "list_id": list_id,
        }

    def _resolve_pn(self, para: Paragraph):
        pn = para.props.pn or {}
        nfc = pn.get("nfc", 0)
        start = pn.get("start", 1)
        key = (pn.get("font"), pn.get("text_a"), pn.get("text_b"), nfc)
        counters = self._list_counter(("pn", key))
        if key not in counters:
            counters[key] = start - 1
        counters[key] += 1
        number = counters[key]
        if not para.marker:
            para.marker = self._build_pn_marker(pn, number, para)
        para.marker_auto_tab = True
        para.list_info = {"level": 0, "number": number, "nfc": nfc,
                          "follow": 1, "jc": 0}

    def _build_level_marker(self, level: ListLevel, number: int, para: Paragraph):
        text = level.text or ""
        num = self._format_number(number, level.nfc)
        if "\x00" in text:
            text = text.replace("\x00", num, 1)
        elif level.nfc == 23:
            pass
        else:
            text = num + text
        follow = level.follow
        if follow == 0:
            text += "\t"
        elif follow == 1:
            text += " "
        cp = CharProps(font=level.font if level.font is not None else self.char.font,
                       size=self.char.size, color=self.char.color)
        items = []
        if text:
            items.append(TextItem(text, cp))
        return items

    def _build_pn_marker(self, pn: dict, number: int, para: Paragraph):
        items: list = []
        cp = CharProps(font=pn.get("font", self.char.font),
                       size=pn.get("size", self.char.size),
                       color=pn.get("color", self.char.color))
        before = pn.get("items_b") or []
        after = pn.get("items_a") or []
        for it in before:
            items.append(TextItem(it, cp.copy()) if isinstance(it, str) else it)
        if pn.get("lvl") != "blt" and number:
            items.append(TextItem(self._format_number(number, pn.get("nfc", 0)), cp.copy()))
            if not after:
                items.append(TextItem(".", cp.copy()))
        for it in after:
            items.append(TextItem(it, cp.copy()) if isinstance(it, str) else it)
        if pn.get("lvl") == "blt" and not before:
            items.append(TextItem("\u00b7", cp.copy()))
        return items

    @staticmethod
    def _format_number(number: int, nfc: int) -> str:
        if nfc in (1, 2):
            s = _roman(number)
            return s.upper() if nfc == 1 else s.lower()
        if nfc in (3, 4):
            s = _alpha(number)
            return s.upper() if nfc == 3 else s.lower()
        if nfc == 5:
            return _ordinal(number)
        if nfc == 6:
            return _cardinal_text(number)
        if nfc == 7:
            return _ordinal_text(number)
        if nfc == 22:
            return f"{number:02d}"
        return str(number)

    # -- destinations ----------------------------------------------------
    def _dest_fonttbl(self, group: Group):
        fonts: dict[int, Font] = {}

        def parse_entry(entry):
            cur = None
            cur_id = 0
            name_parts: list[str] = []
            for node in entry.children if isinstance(entry, Group) else []:
                if isinstance(node, Control):
                    n = node.name
                    if n == "f":
                        if cur is not None:
                            cur.name = "".join(name_parts).strip()
                            fonts[cur_id] = cur
                        cur = Font()
                        cur_id = node.param or 0
                        name_parts = []
                    elif n == "fcharset":
                        if cur:
                            cur.charset = node.param or 0
                    elif n == "cpg":
                        if cur:
                            cur.cpg = node.param
                    elif n == "fprq":
                        if cur:
                            cur.pitch = node.param or 0
                    elif n == "falt":
                        if cur:
                            cur.alt = ""
                    elif n == "fnil":
                        if cur: cur.family = "fnil"
                    elif n == "froman":
                        if cur: cur.family = "froman"
                    elif n == "fswiss":
                        if cur: cur.family = "fswiss"
                    elif n == "fmodern":
                        if cur: cur.family = "fmodern"
                    elif n == "fscript":
                        if cur: cur.family = "fscript"
                    elif n == "fdecor":
                        if cur: cur.family = "fdecor"
                    elif n == "ftech":
                        if cur: cur.family = "ftech"
                    elif n == "fbidi":
                        if cur: cur.family = "fbidi"
                elif isinstance(node, Text):
                    name_parts.append(self._decode_bytes(node.data))
                elif isinstance(node, HexByte):
                    name_parts.append(self._decode_byte(node.value))
            if cur is not None:
                cur.name = "".join(name_parts).strip()
                fonts[cur_id] = cur

        for node in group.children:
            if isinstance(node, Group):
                parse_entry(node)
        if not fonts:
            fonts[0] = Font()
        for f in fonts.values():
            f.name = f.name.strip().rstrip(";").strip()
        if 0 not in fonts:
            fonts[0] = Font(name=fonts[min(fonts)].name)
        self.doc.font_map = dict(fonts)
        self.doc.fonts = [fonts[i] for i in sorted(fonts)]

    def _dest_colortbl(self, group: Group):
        colors: list[Optional[tuple]] = []
        r = g = b = None
        for node in group.children:
            if isinstance(node, Control):
                if node.name == "red":
                    r = node.param
                elif node.name == "green":
                    g = node.param
                elif node.name == "blue":
                    b = node.param
            elif isinstance(node, Text):
                text = node.data.decode("latin-1")
                if ";" in text:
                    for _ in range(text.count(";")):
                        if r is not None and g is not None and b is not None:
                            colors.append((r, g, b))
                        else:
                            colors.append(None)
                        r = g = b = None
        if colors:
            self.doc.colors = colors
        else:
            self.doc.colors = [None]

    def _dest_stylesheet(self, group: Group):
        for node in group.children:
            if isinstance(node, Group):
                self._parse_style_entry(node)

    def _parse_style_entry(self, group: Group):
        sid = None
        kind = "para"
        name_parts: list[str] = []
        char_delta: dict = {}
        par_delta: dict = {}
        based_on = None
        next_style = None
        for node in group.children:
            if isinstance(node, Control):
                n = node.name
                p = node.param
                if n == "s":
                    sid = p or 0
                    kind = "para"
                elif n == "cs":
                    sid = p or 0
                    kind = "char"
                elif n == "sbasedon":
                    based_on = p
                elif n == "snext":
                    next_style = p
                else:
                    tmp_char = self.char.copy()
                    tmp_par = self.par.copy()
                    if self._apply_char_control(node, tmp_char, self.doc):
                        for f in tmp_char.__dataclass_fields__:
                            a = getattr(tmp_char, f)
                            b = getattr(self.char, f)
                            if a != b:
                                char_delta[f] = a
                    elif self._apply_par_control(node, tmp_par, self.doc):
                        for f in tmp_par.__dataclass_fields__:
                            a = getattr(tmp_par, f)
                            b = getattr(self.par, f)
                            if a != b:
                                par_delta[f] = a
            elif isinstance(node, Text):
                name_parts.append(self._decode_bytes(node.data))
            elif isinstance(node, HexByte):
                name_parts.append(self._decode_byte(node.value))
        name = "".join(name_parts).strip().rstrip(";").strip()
        if sid is None:
            return
        st = Style(sid=sid, kind=kind, name=name, based_on=based_on,
                   next_style=next_style, char=char_delta, par=par_delta)
        if kind == "char":
            self.doc.char_styles[sid] = st
        else:
            self.doc.styles[sid] = st

    def _dest_listtable(self, group: Group):
        for node in group.children:
            if isinstance(node, Group):
                self._parse_list_def(node)

    def _parse_list_def(self, group: Group):
        lid = None
        levels: list[ListLevel] = []
        simple = False
        for node in group.children:
            if isinstance(node, Control):
                if node.name == "listtemplateid":
                    lid = node.param
                elif node.name == "listid":
                    lid = node.param
                elif node.name == "listsimple":
                    simple = True
            elif isinstance(node, Group):
                lvl = self._parse_list_level(node)
                if lvl is not None:
                    levels.append(lvl)
        if lid is None:
            lid = len(self.doc.lists)
        self.doc.lists[lid] = ListDef(id=lid, levels=levels, simple=simple)

    def _parse_list_level(self, group: Group) -> Optional[ListLevel]:
        if not any(isinstance(n, Control) and n.name in
                   ("levelnfc", "levelnfcn", "levelstartat", "leveltext")
                   for n in group.children):
            return None
        lvl = ListLevel()
        i = 0
        children = group.children
        while i < len(children):
            node = children[i]
            if isinstance(node, Control):
                n = node.name
                p = node.param
                if n == "levelnfc":
                    lvl.nfc = p or 0
                elif n == "leveljc":
                    lvl.jc = p or 0
                elif n == "levelfollow":
                    lvl.follow = p or 0
                elif n == "levelstartat":
                    lvl.start = p or 1
                elif n == "levelspace":
                    lvl.space = p or 0
                elif n == "levelindent":
                    lvl.indent = p or 0
                elif n == "f":
                    lvl.font = p
            elif isinstance(node, Group):
                first = next((x for x in node.children if isinstance(x, Control)), None)
                if first and first.name == "leveltext":
                    text = self._raw_group_text(node)
                    # The first byte is the length of the level string.
                    if text and ord(text[0]) < 32:
                        text = text[1:]
                    lvl.text = text.rstrip(";")
                elif first and first.name == "levelnumbers":
                    lvl.numbers = self._raw_group_text(node)
            i += 1
        # capture paragraph indent controls that often live at level end
        for node in children:
            if isinstance(node, Control):
                if node.name == "li":
                    lvl.li = node.param or 0
                elif node.name == "fi":
                    lvl.fi = node.param or 0
        return lvl

    def _dest_listoverridetable(self, group: Group):
        index = 0
        for node in group.children:
            if isinstance(node, Group):
                index += 1
                self._parse_list_override(node, index)

    def _parse_list_override(self, group: Group, index: int):
        list_id = None
        start_at: dict = {}
        level = 0
        for node in group.children:
            if isinstance(node, Control):
                if node.name == "listid":
                    list_id = node.param
            elif isinstance(node, Group):
                first = next((x for x in node.children if isinstance(x, Control)), None)
                if first and first.name == "lfolevel":
                    start = None
                    for sub in node.children:
                        if isinstance(sub, Control) and sub.name == "listoverridestartat":
                            if sub.has_param:
                                start = sub.param
                    if start is not None:
                        start_at[level] = start
                    level += 1
        if list_id is not None:
            self.doc.list_overrides[index] = {"list_id": list_id, "start_at": start_at}

    def _dest_pict(self, group: Group):
        self._parse_picture(group)

    def _dest_field(self, group: Group):
        instr = ""
        result_group = None
        for node in group.children:
            if isinstance(node, Group):
                k, _ = self._classify(node)
                if k == "fldinst":
                    instr = self._raw_group_text(node)
                elif k == "fldrslt":
                    result_group = node
        items = []
        blocks = []
        if result_group is not None:
            tmp = self._parse_subblocks(result_group)
            if len(tmp) == 1 and isinstance(tmp[0], Paragraph):
                items = tmp[0].items
            else:
                blocks = tmp
        field = FieldItem(instr=instr.strip(), items=items, blocks=blocks,
                          props=self.char.copy())
        if blocks:
            self._flush_para()
            for b in blocks:
                self._append_block(b)
            return
        self._add_item(field)

    def _dest_fldinst(self, group: Group):
        pass

    def _dest_fldrslt(self, group: Group):
        self.walk(group.children)

    def _dest_footnote(self, group: Group):
        note = Footnote(number=len(self.footnotes) + 1)
        self.footnotes.append(note)
        self.doc.footnotes = self.footnotes
        old_note = self.in_footnote
        self.in_footnote = note
        old_sink = self.sink
        old_para = self.current_para
        self.current_para = None
        self.sink = note.blocks
        self.walk(group.children)
        self._flush_para(force=True)
        self.sink = old_sink
        self.current_para = old_para
        self.in_footnote = old_note
        self._add_item(FootnoteRef(note, self.char.copy()))

    def _dest_endnote(self, group: Group):
        self._dest_footnote(group)

    def _dest_header(self, group: Group):
        self._parse_header_footer(group, "header", "default")

    def _dest_headerl(self, group: Group):
        self._parse_header_footer(group, "header", "default")

    def _dest_headerr(self, group: Group):
        self._parse_header_footer(group, "header", "even")

    def _dest_headerf(self, group: Group):
        self._parse_header_footer(group, "header", "first")

    def _dest_footer(self, group: Group):
        self._parse_header_footer(group, "footer", "default")

    def _dest_footerl(self, group: Group):
        self._parse_header_footer(group, "footer", "default")

    def _dest_footerr(self, group: Group):
        self._parse_header_footer(group, "footer", "even")

    def _dest_footerf(self, group: Group):
        self._parse_header_footer(group, "footer", "first")

    def _parse_header_footer(self, group: Group, kind: str, which: str):
        blocks = self._parse_subblocks(group)
        if kind == "header":
            self.sect.headers[which] = blocks
        else:
            self.sect.footers[which] = blocks

    def _pn_control(self, c: Control):
        pn = self.pending_pn
        n = c.name
        p = c.param
        if n == "pnlvlblt":
            pn["lvl"] = "blt"
        elif n in ("pnlvlbody", "pnlvlcont", "pnlvl", "pnlvlbody"):
            pn["lvl"] = "body"
        elif n == "pndec":
            pn["nfc"] = 0
        elif n == "pnucrm":
            pn["nfc"] = 1
        elif n == "pnlcrm":
            pn["nfc"] = 2
        elif n == "pnucltr":
            pn["nfc"] = 3
        elif n == "pnlcltr":
            pn["nfc"] = 4
        elif n == "pnord":
            pn["nfc"] = 5
        elif n == "pncard":
            pn["nfc"] = 6
        elif n == "pnordt":
            pn["nfc"] = 7
        elif n == "pnstart":
            pn["start"] = p or 1
        elif n == "pnindent":
            pn["indent"] = p or 0
            self.par.fi = -(p or 0)
        elif n == "pnhang":
            pn["hang"] = True
        elif n == "pnf":
            pn["font"] = p
        elif n == "pnfs":
            pn["size"] = p
        elif n == "pncf":
            pn["color"] = p
        elif n in ("pnrestart", "pnprev", "pncnum", "pnbidia", "pnbidib",
                   "pnbidic", "pnisauto", "pnsp", "pnhang"):
            pn[n] = p
        self.par.pn = dict(pn)
        if self.current_para is not None:
            self.current_para.props = self.par.copy()

    def _dest_pn(self, group: Group):
        self.pending_pn = {}
        for node in group.children:
            if isinstance(node, Control):
                stem = node.name
                if stem == "pntxta":
                    pass
                elif stem == "pntxtb":
                    pass
                else:
                    self._pn_control(node)
            elif isinstance(node, Group):
                first = next((x for x in node.children if isinstance(x, Control)), None)
                if first and first.name == "pntxta":
                    self.pending_pn["items_a"] = self._marker_items(node)
                elif first and first.name == "pntxtb":
                    self.pending_pn["items_b"] = self._marker_items(node)
        self.par.pn = dict(self.pending_pn)

    def _dest_pntext(self, group: Group):
        # Legacy marker text: attach to the current paragraph.
        items = self._marker_items(group)
        p = self._ensure_para()
        p.marker = items

    def _dest_listtext(self, group: Group):
        items = self._marker_items(group)
        p = self._ensure_para()
        p.marker = items

    def _dest_pntxta(self, group: Group):
        self.pending_pn["items_a"] = self._marker_items(group)
        self.par.pn = dict(self.pending_pn)
        if self.current_para is not None:
            self.current_para.props = self.par.copy()

    def _dest_pntxtb(self, group: Group):
        self.pending_pn["items_b"] = self._marker_items(group)
        self.par.pn = dict(self.pending_pn)
        if self.current_para is not None:
            self.current_para.props = self.par.copy()

    def _dest_shp(self, group: Group):
        shape = Shape()
        for node in group.children:
            if isinstance(node, Group):
                k, _ = self._classify(node)
                if k == "shpinst":
                    self._parse_shpinst(node, shape)
                elif k == "shptxt":
                    tmp = self._parse_subblocks(node)
                    shape.blocks = tmp
        # Insert a shape anchor paragraph if none exists.
        self._add_item(ShapeItem(shape))

    def _dest_shpinst(self, group: Group):
        pass

    def _dest_shptxt(self, group: Group):
        pass

    def _parse_shpinst(self, group: Group, shape: Shape):
        for node in group.children:
            if isinstance(node, Control):
                n = node.name
                p = node.param or 0
                if n == "shpleft":
                    shape.left = p
                elif n == "shptop":
                    shape.top = p
                elif n == "shpright":
                    shape.width = p - shape.left
                elif n == "shpbottom":
                    shape.height = p - shape.top
                elif n == "shpz":
                    shape.z = p
                elif n == "shpbxpage":
                    shape.anchor = "page"
                elif n == "shpbypage":
                    shape.anchor = "page"
                elif n == "shpwr":
                    shape.wrap = "none" if p == 3 else "square"
            elif isinstance(node, Group):
                k, _ = self._classify(node)
                if k == "sp":
                    self._parse_sp(node, shape)
                elif k == "shptxt":
                    shape.blocks = self._parse_subblocks(node)

    def _parse_sp(self, group: Group, shape: Shape):
        name = ""
        value = ""
        for node in group.children:
            if isinstance(node, Group):
                k, _ = self._classify(node)
                if k == "sn":
                    name = self._raw_group_text(node).strip()
                elif k == "sv":
                    value = self._raw_group_text(node).strip()
        if not name:
            return
        try:
            iv = int(float(value))
        except (TypeError, ValueError):
            iv = None
        if name == "shapeType" and iv is not None:
            shape.shape_type = iv
        elif name == "fillColor" and iv is not None:
            shape.fill = _bgr_to_rgb(iv)
        elif name == "lineColor" and iv is not None:
            shape.line = _bgr_to_rgb(iv)
        elif name == "lineWidth" and iv is not None:
            shape.line_width = iv / 12700.0
        elif name == "fFillOK" and iv == 0:
            shape.fill = None
        elif name == "fLine" and iv == 0:
            shape.line = None
        elif name == "dxTextLeft" and iv is not None:
            shape.pad_l = iv / 12700.0
        elif name == "dxTextRight" and iv is not None:
            shape.pad_r = iv / 12700.0
        elif name == "dyTextTop" and iv is not None:
            shape.pad_t = iv / 12700.0
        elif name == "dyTextBottom" and iv is not None:
            shape.pad_b = iv / 12700.0

    # -- sub-parsing helpers --------------------------------------------
    def _parse_subblocks(self, group: Group) -> list:
        old_sink = self.sink
        old_para = self.current_para
        old_table = self.table
        old_cell = self.current_cell
        self.sink = []
        self.current_para = None
        self.table = None
        self.current_cell = None
        try:
            self.walk(group.children)
            self._flush_para(force=True)
            self._close_table()
            return self.sink
        finally:
            self.sink = old_sink
            self.current_para = old_para
            self.table = old_table
            self.current_cell = old_cell

    def _marker_items(self, group: Group) -> list:
        old_char = self.char.copy()
        items: list = []
        try:
            for node in group.children:
                if isinstance(node, Group):
                    # nested marker groups: parse inline
                    items.extend(self._marker_items(node))
                elif isinstance(node, Control):
                    n = node.name
                    if n == "tab":
                        items.append(TabItem(self.char.copy()))
                    elif n == "par":
                        continue
                    elif n in ("pntxta", "pntxtb", "leveltext", "levelnumbers"):
                        continue
                    else:
                        self._apply_char_control(node, self.char, self.doc)
                elif isinstance(node, Text):
                    items.append(TextItem(self._decode_bytes(node.data), self.char.copy()))
                elif isinstance(node, HexByte):
                    items.append(TextItem(self._decode_byte(node.value), self.char.copy()))
                elif isinstance(node, Symbol):
                    ch = {"~": "\u00a0", "-": "\u00ad", "_": "\u2011",
                          "\\": "\\", "{": "{", "}": "}"}.get(node.char, node.char)
                    if ch:
                        items.append(TextItem(ch, self.char.copy()))
        finally:
            self.char = old_char
        return items

    def _raw_group_text(self, group: Group) -> str:
        parts: list[str] = []
        skip = 0
        for node in group.children:
            if isinstance(node, Text):
                text = self._decode_bytes(node.data)
                if skip:
                    if len(text) <= skip:
                        skip -= len(text)
                        continue
                    text = text[skip:]
                    skip = 0
                parts.append(text)
            elif isinstance(node, HexByte):
                if skip:
                    skip -= 1
                    continue
                parts.append(self._decode_byte(node.value))
            elif isinstance(node, Control):
                if node.name == "uc":
                    # applied to the following \u escape
                    parts.append("")
                elif node.name == "u" and node.param is not None:
                    v = node.param
                    if v < 0:
                        v += 65536
                    parts.append(chr(v))
                    skip = 1
                elif node.name in ("tab",):
                    parts.append("\t")
                elif node.name in ("par", "line"):
                    parts.append("\n")
                elif node.name not in ("*",):
                    parts.append(" ")
            elif isinstance(node, Symbol):
                if node.char == "*":
                    continue
                parts.append({"~": "\u00a0", "-": "\u00ad", "_": "\u2011",
                              "\\": "\\", "{": "{", "}": "}"}.get(node.char, node.char))
            elif isinstance(node, Group):
                parts.append(self._raw_group_text(node))
        return "".join(parts)

    # -- pictures --------------------------------------------------------
    def _parse_picture(self, group: Group):
        kind = None
        picw = pich = None
        picwgoal = pichgoal = None
        scalex = scaley = 100
        crop_l = crop_r = crop_t = crop_b = 0
        hex_parts: list[str] = []
        for node in group.children:
            if isinstance(node, Control):
                n = node.name
                if n in ("pngblip",):
                    kind = "png"
                elif n in ("jpegblip", "jpgblip"):
                    kind = "jpeg"
                elif n in ("emfblip",):
                    kind = "emf"
                elif n in ("wmetafile",):
                    kind = "wmf"
                elif n in ("macpict", "pict"):
                    kind = kind or "pict"
                elif n in ("dibitmap", "wbitmap"):
                    kind = kind or "bmp"
                elif n == "picw":
                    picw = node.param
                elif n == "pich":
                    pich = node.param
                elif n == "picwgoal":
                    picwgoal = node.param
                elif n == "pichgoal":
                    pichgoal = node.param
                elif n == "picscalex":
                    scalex = node.param or 100
                elif n == "picscaley":
                    scaley = node.param or 100
                elif n == "piccropl":
                    crop_l = node.param or 0
                elif n == "piccropr":
                    crop_r = node.param or 0
                elif n == "piccropt":
                    crop_t = node.param or 0
                elif n == "piccropb":
                    crop_b = node.param or 0
            elif isinstance(node, Text):
                hex_parts.append(node.data.decode("latin-1"))
            elif isinstance(node, BinData):
                hex_parts.append(node.data.hex())
        raw = re.sub(r"[^0-9A-Fa-f]", "", "".join(hex_parts))
        if len(raw) % 2:
            raw = raw[:-1]
        try:
            data = bytes.fromhex(raw)
        except ValueError:
            data = b""
        if not data:
            return
        if kind is None:
            if data.startswith(b"\x89PNG"):
                kind = "png"
            elif data.startswith(b"\xff\xd8"):
                kind = "jpeg"
            elif data.startswith(b"\xd7\xcd\xc6\x9a"):
                kind = "wmf"
            else:
                kind = "png"
        mime = {"png": "image/png", "jpeg": "image/jpeg", "wmf": "image/wmf",
                "emf": "image/emf", "pict": "image/pict", "bmp": "image/bmp"}[kind]
        if kind in ("wmf", "emf", "pict"):
            converted = _convert_metafile(data, kind)
            if converted is not None:
                data, mime = converted
                kind = "png"
        # geometry (points)
        if picwgoal is not None:
            w = picwgoal / 20.0
        elif picw is not None:
            w = picw * (0.75 if kind in ("png", "jpeg", "bmp") else 1 / 20.0)
        else:
            w = 72.0
        if pichgoal is not None:
            h = pichgoal / 20.0
        elif pich is not None:
            h = pich * (0.75 if kind in ("png", "jpeg", "bmp") else 1 / 20.0)
        else:
            h = 72.0
        w *= scalex / 100.0
        h *= scaley / 100.0
        item = ImageItem(data=data, mime=mime, width_pt=w, height_pt=h,
                         props=self.char.copy(),
                         crop_l=crop_l / 20.0, crop_r=crop_r / 20.0,
                         crop_t=crop_t / 20.0, crop_b=crop_b / 20.0)
        self._add_item(item)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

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
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


_SMALL = ["zero", "one", "two", "three", "four", "five", "six", "seven",
          "eight", "nine", "ten", "eleven", "twelve", "thirteen", "fourteen",
          "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"]
_TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy",
         "eighty", "ninety"]


def _cardinal_text(n: int) -> str:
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
            s += " " + _cardinal_text(rest)
        return s
    return str(n)


def _ordinal_text(n: int) -> str:
    words = _cardinal_text(n)
    mapping = {"one": "first", "two": "second", "three": "third",
               "five": "fifth", "eight": "eighth", "nine": "ninth",
               "twelve": "twelfth"}
    parts = words.split(" ")
    if parts and parts[-1] in mapping:
        parts[-1] = mapping[parts[-1]]
    elif parts and parts[-1].endswith("y"):
        parts[-1] = parts[-1][:-1] + "ieth"
    elif parts:
        parts[-1] = parts[-1] + "th"
    return " ".join(parts)


def _convert_metafile(data: bytes, kind: str):
    """Best-effort conversion of WMF/EMF/PICT to PNG using ImageMagick."""
    import shutil
    import subprocess
    import tempfile
    import os
    magick = shutil.which("magick") or shutil.which("convert")
    if not magick:
        return None
    suffix = {"wmf": ".wmf", "emf": ".emf", "pict": ".pict"}[kind]
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    out = path + ".png"
    try:
        with open(path, "wb") as fh:
            fh.write(data)
        proc = subprocess.run([magick, path, "-background", "white", "-flatten", out],
                              capture_output=True, timeout=20)
        if proc.returncode == 0 and os.path.exists(out):
            png = open(out, "rb").read()
            return png, "image/png"
    except Exception:
        return None
    finally:
        for p in (path, out):
            try:
                os.unlink(p)
            except OSError:
                pass
    return None
