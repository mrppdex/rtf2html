# word-rtf2html

A standalone **RTF and DOCX → HTML** converter that aims to reproduce
**Microsoft Word for Mac's print-layout rendering** of a document.

It is not a generic "document to semantic HTML" converter.  It models Word's
paragraph, character, table, list, section, field, drawing and page layout
rules and emits a self-contained HTML file with Word-metric CSS, embedded fonts
and page sheets.  RTF and DOCX share the same document model and renderer.

```
python3 -m rtf2html document.docx -o document.html
python3 -m rtf2html document.rtf  -o document.html
```

The output has no external dependencies.  Microsoft Word is **not** required to
run the converter (it is only used by the optional verification harness).

## Why this exists

Word does not render RTF the way a browser renders HTML.  Some examples measured
from Word 16.115.3 on macOS:

- An RTF with no font table opens in Times New Roman 12 pt, with zero paragraph
  spacing, 0.5 in default tab stops and 1 in page margins.
- Word's single line height for Calibri is `1.2207 × font-size`
  (14.65 pt at 12 pt); Chrome's `normal` line height is lower.
- `\slN\slmult1` means `N/240 × Word's single line height`, not a multiple of
  the font size.
- Superscript is 65 % size, raised 33 %; subscript is 65 % size, lowered 14 %.
- A positive `\slN` without `\slmult` means *at least* N, not exact N.
- `\trgaph` is a cell margin; `\trpaddl/\trpaddr` are per-row cell padding.
- Adjacent paragraphs with identical borders are merged into one border box.
- Word cell text starts at the cell's left edge; centered/right text is laid
  out in the cell's content area, which is adjusted by the cell margins.
- Paragraph shading uses the pattern percentage as a solid blend: 20 % shading
  of yellow over black is `#CCCC00`, not pure yellow.
- Word's own HTML export adds `mso-*` properties that browsers ignore; copying
  it verbatim does not reproduce Word's appearance.
- DOCX stores almost the same final formatting as RTF, but through a different
  schema: style inheritance, `docDefaults`, theme fonts/colours, section
  properties at the end of sections, and VML or DrawingML drawings.  The DOCX
  importer resolves all of these into the same model as the RTF importer.

The converter encodes the measured rules directly.  The `probe/` directory
contains the differential test corpus and Word-generated ground truth for both
formats.

## Usage

```bash
# Install (optional; the package also runs from the checkout)
pip install -e .

# Convert (format is detected from the file/package signature)
rtf2html input.docx                 # writes input.html next to the input
rtf2html input.rtf                  # writes input.html next to the input
python3 -m rtf2html input.docx -o out.html
rtf2html input.docx --stdout > out.html
```

Options:

| option | meaning |
| --- | --- |
| `--show-hidden` | show text marked with `\v` (Word hides it by default) |
| `--no-embed-fonts` | do not embed Word document fonts as data URIs |
| `--continuous` | render one continuous document (no page sheets, no pagination) |

The converter uses `fontTools` (when installed) to subset embedded fonts to the
characters in the document.  Without `fontTools` it embeds the full font files,
or leaves system-installed fonts alone.

## Fidelity

The layout is produced by the same rules Word uses, with the browser as the
text layout engine:

- Word's font metrics are used for explicit line heights.
- Page size, margins, header/footer distances and section breaks come from the
  RTF section properties (`\paperw`, `\pgwsxn`, `\margl`, `\marglsxn`, ...).
- Page sheets are paginated at block boundaries using the measured content
  height.  Page breaks (`\page`, `\pagebb`) and sections start new sheets.
- Headers and footers, including `PAGE`/`NUMPAGES` fields, repeat on each sheet.
- Tabs are laid out at runtime against Word's absolute tab stops, including
  center, right and decimal tabs.
- Tables use fixed Word column widths, cell margins, borders, shading, merged
  cells and row heights.
- Lists use Word's list table/overrides or `\pn` definitions, and the literal
  `\listtext`/`\pntext` markers Word writes.
- Inline images are embedded as data URIs.  WMF/EMF/PICT images are converted
  with ImageMagick when available.
- Text boxes and simple shapes are absolutely positioned with Word's geometry.
- DOCX: style inheritance (`docDefaults` → paragraph/character styles →
  direct formatting), theme fonts and theme colours, table styles/cell margins,
  `gridSpan`/`vMerge`, `numPr`/`numbering.xml` (including level overrides),
  fields, hyperlinks, headers/footers, endnotes, VML and DrawingML images,
  text boxes and alternate content.
- Tracked insertions are blue/underlined; tracked deletions are shown inline
  with strikethrough.  (Word's All-Markup balloon view is not reproduced.)

Measured against Word-generated RTF/PDF pairs (word origin differences after
rendering, in points):

| probe | median dx | max dx | median dy | max dy |
| --- | ---: | ---: | ---: | ---: |
| paragraphs/spacing | 0.40 | 1.38 | 0.06 | 0.69 |
| tables (Word-saved RTF) | 0.02 | 0.50 | 0.65 | 0.77 |
| lists (Word-saved RTF) | 0.00 | 0.09 | 0.65 | 0.77 |
| tabs | 0.00 | 0.74 | 0.68 | 0.77 |
| borders/shading | 0.38 | 0.76 | 0.23 | 1.78 |
| merged cells | 0.00 | 0.09 | 0.27 | 0.33 |
| sections (portrait/landscape) | 0.22 | 1.06 | 0.77 | 0.77 |
| headers/footers/page fields | 1.40 | 1.40 | 0.30 | 0.50 |
| styles (Word-saved RTF) | 0.01 | 1.37 | 0.18 | 0.30 |
| 100-paragraph pagination (3 pages) | 0.00 | 0.00 | 0.50 | 0.50 |

DOCX (Word re-saved the same corpus as `.docx` and rendered that file):

| probe | median dx | max dx | median dy | max dy |
| --- | ---: | ---: | ---: | ---: |
| defaults | 0.00 | 0.00 | 0.63 | 0.72 |
| paragraphs/spacing | 0.40 | 1.38 | 0.06 | 0.69 |
| tables | 0.12 | 0.50 | 0.71 | 0.77 |
| lists | 0.00 | 0.09 | 0.65 | 0.77 |
| tabs | 0.00 | 0.74 | 0.68 | 0.77 |
| sections (portrait/landscape) | 0.22 | 1.06 | 0.77 | 0.77 |
| headers/footers/page fields | 0.52 | 1.40 | 0.52 | 0.52 |
| fields/hyperlinks | 0.22 | 3.31 | 0.65 | 1.07 |
| VML image / text box | 0.24 | 1.26 | 0.85 | 0.95 |
| DrawingML inline image | 0.40 | 7.00 | 0.85 | 0.85 |
| Word theme font (Aptos) | 0.00 | 0.00 | — | — |
| 100-paragraph pagination (3 pages) | 1.04 | 1.88 | 0.66 | 1.16 |

The test harness is `tools/word_export.py` (Word → HTML/PDF/RTF/DOCX) and
`tools/measure.py` (word-level position comparison).  See `probe/` for the
corpus.

## Known limitations

- Paragraphs taller than a page are not split at line level; page height grows
  instead for such a paragraph.  Normal paragraphs paginate at Word's
  boundaries (verified against Word page counts).
- DOCX paragraph frames (`w:framePr`), math (OMML), comments, SmartArt,
  charts and drawing canvases are not rendered.
- DOCX headers/footers are reproduced for the default/first variants; Word's
  even-page and title-page switching is not fully modelled.
- Footnote/endnote text is emitted in a note area after the body rather than
  pinned to the page containing the reference.
- Word's track-changes balloon view, revision bars and balloons are not
  reproduced.  Inline insertion/deletion markup is emitted instead.
- Multi-column sections, page borders and page backgrounds are not rendered.
- OLE objects, equations (OMML), charts, SmartArt and drawing canvases are not
  rendered.  Inline pictures and simple text boxes are supported.
- Text wrapping around floating shapes is not implemented; shapes overlay text.
- Missing fonts fall back to the closest generic family.  Word's document
  fonts (Calibri, Cambria, Aptos, ...) are embedded from the Word installation
  when found, so documents normally render with the same glyphs.
- RTF/DOCX features that Word itself ignores are generally ignored as well, but
  malformed/hand-written files can differ from Word's permissive parser.

## Design

```
rtf2html/lexer.py    RTF tokenizer and group tree
rtf2html/parser.py   stateful RTF interpreter -> document model
rtf2html/docx.py     OOXML package/style/theme/drawing -> document model
rtf2html/model.py    paragraphs, runs, tables, lists, sections, fields
rtf2html/render.py   HTML/CSS generator + pagination/tab layout JS
rtf2html/fonts.py    Word font discovery and safe subsetting
rtf2html/cli.py      command line interface
```

`rtf2html/parser.py` implements RTF's stateful group semantics: character and
paragraph properties are scoped by braces, `\pard` resets paragraph properties,
`\plain` resets character properties, destinations (`fonttbl`, `colortbl`,
`stylesheet`, `listtable`, `pict`, `shp`, `field`, headers/footers, footnotes)
are parsed separately, and unknown destination groups are skipped as Word does.

`rtf2html/docx.py` reads the OPC ZIP, resolves relationships, `docDefaults`,
paragraph/character/table style chains, theme fonts/colours, `numbering.xml`,
section `sectPr`/header/footer parts, endnotes/footnotes, fields, and VML or
DrawingML drawings, then emits the same model.  This keeps all measured Word
layout behaviour in one renderer.

## Verification

```bash
# Ground truth: Word opens each probe and saves HTML + PDF
python3 tools/word_export.py probe/rtf probe/out --formats pdf,html

# Normalized Word RTF (useful because Word writes direct formatting resets)
python3 tools/word_export.py probe/rtf probe/wordrtf --formats rtf

# DOCX corpus: Word's own DOCX writer, then Word rendering the DOCX to PDF
python3 tools/word_export.py probe/rtf probe/docx --formats docx
python3 tools/word_export.py probe/docx probe/docx_out --formats pdf

# Convert with this package
python3 - <<'PY'
from pathlib import Path
from rtf2html import convert
for f in Path('probe/rtf').glob('*.rtf'):
    Path('probe/mine', f.stem + '.html').write_text(convert(f))
PY

# Render HTML to PDF with headless Chrome/Brave for comparison
"/Applications/Brave Browser.app/Contents/MacOS/Brave Browser" \
  --headless=new --disable-gpu --no-pdf-header-footer \
  --print-to-pdf=out.pdf "file:///path/to/out.html"
```

The Word HTML export is deliberately **not** the layout oracle: it contains
`mso-*` CSS that browsers do not implement.  Word's PDF export is used for
geometry, and Word's HTML export is used only to cross-check property mapping
(e.g. border widths, highlight colors).
