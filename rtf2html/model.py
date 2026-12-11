"""Document model for the RTF importer.

All internal measurements follow RTF where practical: twips for paragraph
geometry and half-points for font sizes.  The renderer converts to CSS units.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from typing import Optional


# ---------------------------------------------------------------------------
# Character formatting
# ---------------------------------------------------------------------------

@dataclass
class CharProps:
    font: int = 0
    size: int = 24                 # half-points
    bold: bool = False
    italic: bool = False
    underline: Optional[str] = None  # None, 'single', 'double', 'dotted', ...
    strike: bool = False
    outline: bool = False
    shadow: bool = False
    emboss: bool = False
    imprint: bool = False
    caps: bool = False
    smallcaps: bool = False
    hidden: bool = False
    vert: Optional[str] = None     # 'super', 'sub', 'up', 'down'
    vert_offset: int = 0           # half-points for up/down
    expand: int = 0                # quarter-points (legacy \\expnd)
    expand_twips: Optional[int] = None
    kerning: Optional[int] = None  # half-points
    color: int = 0                 # color table index; 0 == auto
    highlight: Optional[int] = None
    shading: Optional[int] = None
    shading_fg: Optional[int] = None
    shading_pattern: Optional[int] = None
    scale: int = 100               # percent
    rtl: bool = False
    lang: Optional[str] = None
    # revision marks
    revision: Optional[str] = None  # 'insert' | 'delete'
    rev_author: Optional[int] = None
    rev_time: Optional[int] = None
    # Word outline level for text (\\outlinelevel)
    outline_level: Optional[int] = None

    def copy(self) -> "CharProps":
        return replace(self)


# ---------------------------------------------------------------------------
# Paragraph formatting
# ---------------------------------------------------------------------------

@dataclass
class Border:
    style: str = "none"  # none, single, thick, double, dotted, dashed, ...
    width: int = 0       # twips
    color: Optional[int] = 0  # color index
    space: int = 0       # twips between border and text


@dataclass
class BorderSet:
    top: Optional[Border] = None
    left: Optional[Border] = None
    bottom: Optional[Border] = None
    right: Optional[Border] = None
    between: Optional[Border] = None
    bar: Optional[Border] = None

    def any(self) -> bool:
        return any(getattr(self, s) is not None and getattr(self, s).style != "none"
                   for s in ("top", "left", "bottom", "right", "between", "bar"))

    def signature(self):
        """Hashable description used to merge adjacent paragraph borders."""
        def b(x):
            if x is None:
                return None
            return (x.style, x.width, x.color, x.space)
        return (b(self.top), b(self.left), b(self.bottom), b(self.right))


@dataclass
class TabStop:
    pos: int = 0        # twips from left text margin
    kind: str = "left"  # left, center, right, decimal, bar
    leader: Optional[str] = None  # dot, hyphen, underscore, ...


@dataclass
class ParaProps:
    align: str = "left"   # left, center, right, justify, distribute
    li: int = 0
    ri: int = 0
    fi: int = 0
    sb: int = 0
    sa: int = 0
    sb_auto: bool = False
    sa_auto: bool = False
    sl: Optional[int] = None       # twips (negative = exact)
    slmult: int = 0
    keep: bool = False
    keepn: bool = False
    widow: bool = True
    pagebb: bool = False
    tabs: list[TabStop] = field(default_factory=list)
    default_tab: int = 720
    borders: BorderSet = field(default_factory=BorderSet)
    shading: Optional[int] = None
    shading_fg: Optional[int] = None
    shading_pattern: Optional[int] = None
    in_table: bool = False
    style: int = 0
    outline_level: Optional[int] = None
    rtl: bool = False
    frame: Optional[dict] = None
    # lists
    ls: Optional[int] = None
    ilvl: int = 0
    pn: Optional[dict] = None      # legacy direct list definition
    # spacing in table cells
    contextual_spacing: bool = False

    def copy(self) -> "ParaProps":
        p = replace(self)
        p.tabs = [replace(t) for t in self.tabs]
        p.borders = BorderSet(
            top=replace(self.borders.top) if self.borders.top else None,
            left=replace(self.borders.left) if self.borders.left else None,
            bottom=replace(self.borders.bottom) if self.borders.bottom else None,
            right=replace(self.borders.right) if self.borders.right else None,
            between=replace(self.borders.between) if self.borders.between else None,
            bar=replace(self.borders.bar) if self.borders.bar else None,
        )
        p.pn = dict(self.pn) if self.pn else None
        p.frame = dict(self.frame) if self.frame else None
        return p


# ---------------------------------------------------------------------------
# Inline content
# ---------------------------------------------------------------------------

@dataclass
class TextItem:
    text: str
    props: CharProps


@dataclass
class TabItem:
    props: CharProps


@dataclass
class BreakItem:
    kind: str = "line"  # line, page, column


@dataclass
class ImageItem:
    data: bytes
    mime: str
    width_pt: float
    height_pt: float
    props: CharProps
    crop_l: float = 0.0
    crop_r: float = 0.0
    crop_t: float = 0.0
    crop_b: float = 0.0


@dataclass
class FieldItem:
    instr: str = ""
    items: list = field(default_factory=list)
    blocks: list = field(default_factory=list)
    props: Optional[CharProps] = None


@dataclass
class FootnoteRef:
    note: "Footnote"
    props: CharProps


@dataclass
class Bookmark:
    name: str


@dataclass
class PageBreak:
    pass


@dataclass
class ShapeItem:
    shape: "Shape"


@dataclass
class Paragraph:
    props: ParaProps = field(default_factory=ParaProps)
    items: list = field(default_factory=list)
    style_name: Optional[str] = None
    # list marker (runs of TextItem/TabItem) and numbering info resolved later
    marker: list = field(default_factory=list)
    marker_auto_tab: bool = False
    list_info: Optional[dict] = None
    footnotes: list = field(default_factory=list)


@dataclass
class Cell:
    blocks: list = field(default_factory=list)
    props: dict = field(default_factory=dict)  # border/shading/valign/...
    colspan: int = 1
    rowspan: int = 1
    skip: bool = False


@dataclass
class Row:
    cells: list[Cell] = field(default_factory=list)
    height: int = 0
    header: bool = False
    align: str = "left"
    padding: dict = field(default_factory=dict)


@dataclass
class Table:
    rows: list[Row] = field(default_factory=list)
    trgaph: int = 0
    trleft: int = 0
    width: int = 0
    col_widths: list[int] = field(default_factory=list)
    alignment: str = "left"
    padding: dict = field(default_factory=dict)


@dataclass
class Shape:
    left: int = 0
    top: int = 0
    width: int = 0
    height: int = 0
    z: int = 0
    fill: Optional[tuple] = None
    line: Optional[tuple] = None
    line_width: float = 0.75
    shape_type: int = 1
    blocks: list = field(default_factory=list)
    pad_l: float = 7.95
    pad_r: float = 7.95
    pad_t: float = 4.35
    pad_b: float = 4.35
    text: str = ""
    anchor: str = "para"
    wrap: str = "none"


@dataclass
class Section:
    paperw: int = 12240
    paperh: int = 15840
    margl: int = 1440
    margr: int = 1440
    margt: int = 1440
    margb: int = 1440
    gutter: int = 0
    header_y: int = 720
    footer_y: int = 720
    landscape: bool = False
    columns: int = 1
    column_space: int = 720
    page_start: Optional[int] = None
    title_page: bool = False
    blocks: list = field(default_factory=list)
    headers: dict = field(default_factory=dict)  # 'default'/'first'/'even' -> blocks
    footers: dict = field(default_factory=dict)


@dataclass
class Footnote:
    number: int = 0
    blocks: list = field(default_factory=list)


@dataclass
class Font:
    name: str = "Times New Roman"
    family: str = "froman"
    charset: int = 0
    cpg: Optional[int] = None
    pitch: int = 0
    alt: str = ""


@dataclass
class Style:
    sid: int = 0
    kind: str = "para"  # para or char
    name: str = ""
    based_on: Optional[int] = None
    next_style: Optional[int] = None
    char: dict = field(default_factory=dict)
    par: dict = field(default_factory=dict)


@dataclass
class ListLevel:
    start: int = 1
    nfc: int = 0
    jc: int = 0
    follow: int = 0
    space: int = 0
    indent: int = 0
    text: str = ""
    numbers: str = ""
    font: Optional[int] = None
    start_at: Optional[int] = None
    li: int = 0
    fi: int = 0


@dataclass
class ListDef:
    id: int = 0
    levels: list[ListLevel] = field(default_factory=list)
    simple: bool = False


@dataclass
class Document:
    fonts: list[Font] = field(default_factory=list)
    font_map: dict[int, Font] = field(default_factory=dict)
    colors: list[Optional[tuple]] = field(default_factory=list)
    styles: dict[int, Style] = field(default_factory=dict)
    char_styles: dict[int, Style] = field(default_factory=dict)
    lists: dict[int, ListDef] = field(default_factory=dict)
    list_overrides: dict[int, dict] = field(default_factory=dict)
    sections: list[Section] = field(default_factory=list)
    footnotes: list[Footnote] = field(default_factory=list)
    default_font: int = 0
    codepage: int = 1252
    generator: str = ""
    title: str = ""
    subject: str = ""
    author: str = ""
    company: str = ""
    keywords: str = ""
    comment: str = ""

    def font(self, idx: int) -> Font:
        if idx in self.font_map:
            return self.font_map[idx]
        if 0 in self.font_map:
            return self.font_map[0]
        if self.fonts:
            return self.fonts[0]
        return Font()

    def color(self, idx: Optional[int]) -> Optional[tuple]:
        if idx is None or idx <= 0:
            return None
        if 0 <= idx < len(self.colors):
            return self.colors[idx]
        return None

    def font_size_pt(self, props: CharProps) -> float:
        return props.size / 2.0
