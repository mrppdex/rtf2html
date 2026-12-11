# Evidence log

Target: **Microsoft Word 16.115.3** (Mac App Store), macOS 27.0.1 (26A434),
`/Applications/Microsoft Word.app`.

## Static evidence (REA)

The RTF vocabulary is present in two shipped components:

1. `MicrosoftRichEdit.framework/Versions/A/MicrosoftRichEdit`
   (universal Mach-O, SHA-256 `65c968b355094f43a536e00d5efcf1a864f7bcff60e8460044965765b6f69dd7`;
   arm64 slice `763bc8139474d87bda135e04cf000e674e2d12f99c38e0166cee840e502f8fc4`).
   REA string evidence:
   - `fonttbl` at `0x26d717` — Evidence `ev_2800c8ce224a57e6f2d48ffa531e7431b1c80ec87815b1d0bf9502f553c8ada0`
   - `listtable` at `0x26d8f0` — Evidence `ev_744225ffcc9b34dc30d2abfc2f24681f6896b5eeb514684d8880a118e4e4eafb`
   - `pntext` at `0x26df3a`, and the writer format string
     `{\pntext\f%d%s\'B7\tab}` at `0x27ce70` — Evidence
     `ev_057281a1a111aa442ddf13a8938c39d7b6fb7fbdd3f071119d904ed0fa08c3ea`
   - The surrounding `0x26d400`–`0x26e600` block is an alphabetical RTF
     control-word table (522 strings: `brdr*`, `cellx`, `cl*`, `leveltext`,
     `listtable`, `pntext`, `shading`, `stylesheet`, ...).
   - `xrefs` to `fonttbl` include `0x1bdee8`, whose decompiled body emits
     `{\\f%d\\%s`, `\\%s%d`, and font-table closing text — an RTF export path.
     Evidence `ev_258a779bb528feb799672d19f48c28594138e256233473045a40a4a49984546c`.

2. `Contents/MacOS/Microsoft Word` (arm64, 89,764,576 bytes). The same RTF
   vocabulary occurs in the Word executable:
   - `fonttbl` at file offset `0x455b7bb`
   - `pntext` at `0x455c6be`
   - `listtable` at `0x455d000`
   - `leveltext` at `0x455d094`

   This identifies the RTF reader/writer control-word vocabulary inside Word
   itself. The exact dispatch routine was not decompiled; its semantics were
   established by runtime observation below.

## Runtime evidence

`tools/word_export.py` drives the installed Word through AppleScript, opening
each probe and using Word's own converters:

- `format PDF` — the geometry oracle for this project.
- `format HTML` — used only to cross-check property mapping; its `mso-*` CSS is
  not browser CSS and is not used as the layout model.
- `format RTF` — produces Word-normalized RTF containing the direct formatting
  resets Word writes into documents. Most verification uses this form because
  it is the same data Word itself reopens.

Corpus (`probe/rtf`): defaults, fonts, character effects, paragraph spacing,
tables, cell margins, merges, borders/shading, lists, tabs, sections, images,
text boxes, styles, fields, revisions, footnotes, headers/footers, long
documents, page breaks.

Measured word-origin deltas (PDF, points) for representative Word-normalized
pairs:

| probe | dx median | dx max | dy median | dy max |
| --- | ---: | ---: | ---: | ---: |
| 03_para | 0.40 | 1.38 | 0.06 | 0.69 |
| 04_table | 0.00 | 0.15 | 0.70 | 0.70 |
| 05_lists | 0.00 | 0.09 | 0.65 | 0.77 |
| 08_tabs | 0.00 | 0.74 | 0.07 | 0.22 |
| 09_sections | 0.22 | 1.06 | 0.02 | 0.02 |
| 24_style_valid | 0.01 | 0.97 | 0.55 | 0.69 |
| 28_header | 1.40 | 1.40 | 0.30 | 0.50 |
| 25_long (3 pages) | 0.00 | 0.00 | 0.50 | 0.50 |

Facts established by these measurements (not inferred from Word's HTML):

- Default font is Times New Roman, default size 12 pt, page Letter, 1 in
  margins, default tab 0.5 in, zero paragraph spacing.
- Calibri single line height is 14.65 pt at 12 pt (hhea
  `(ascent - descent + lineGap) / unitsPerEm = 1.2207`).
- `\slN\slmult1` scales Word's single line height; positive `\slN` without
  `\slmult` is a minimum, negative is exact.
- Superscript 65 % size / 33 % raise; subscript 65 % size / 14 % lower.
- `\trgaph` acts as a cell margin; `\trpaddl/\trpaddr` are row cell padding;
  Word writes `\trleft-216` + `\trpaddl108` for a table that starts 5.4 pt left
  of the margin and has 5.4 pt cell padding.
- Word's RTF writer repeats a row definition (`\trowd`) before the `\row` that
  closes the previous row; the parser defers the close until the next `\trowd`.
- Paragraph shading `\shading2000` + yellow background displays as
  `rgb(204,204,0)` (20 % black over yellow); `\shading10000` is the full
  foreground colour.
- Adjacent paragraphs with the same border set share one outer border box;
  internal borders are suppressed.
- `\page` inside a paragraph starts a new page before the following text.

## What was not established statically

- The full Word RTF import dispatch table and per-keyword handlers were not
  decompiled. Static evidence establishes the vocabulary and the presence of
  the RTF code; layout semantics come from controlled Word runs.
- Word's HTML export does not reflect Word's display exactly (it emits
  `mso-*` properties and approximations such as border widths), so it is not
  used for geometry.
- Fonts shipped only with Word are embedded from the installed app bundle;
  redistribution of those fonts remains subject to the font license.

## DOCX engine evidence

### Static

The DOCX/OOXML vocabulary is present in the shipped application:

- `Contents/MacOS/Microsoft Word` (arm64) contains the strings
  `application/vnd.openxmlformats-officedocument.wordprocessingml.document`,
  `org.openxmlformats.wordprocessingml.document`, and `docx`/`.docx`.
- `Frameworks/mso99.framework/Versions/A/mso99` contains
  `The BrandKit template is not a valid OOXML package.`,
  `wordprocessingml.template`, and `docx` package strings.

These identify the OOXML package handling in Word.  The exact compiled XML
element dispatch is not exposed as plain strings; semantics were established
from Word's rendered output.

### Runtime

`tools/word_export.py --formats docx` re-saves each probe through Word's own
DOCX writer.  The resulting `.docx` was then opened by Word and exported to PDF
(`probe/docx_out`).  The same `.docx` was parsed by `rtf2html.docx` and rendered
through the shared HTML renderer (`probe/docx_mine`).  Comparing word origins
gave:

| probe | dx median | dx max | dy median | dy max |
| --- | ---: | ---: | ---: | ---: |
| 00_minimal | 0.00 | 0.00 | 0.63 | 0.72 |
| 03_para | 0.40 | 1.38 | 0.06 | 0.69 |
| 04_table | 0.02 | 0.50 | 0.65 | 0.77 |
| 05_lists | 0.00 | 0.09 | 0.65 | 0.77 |
| 06_borders | 0.38 | 0.76 | 0.23 | 1.78 |
| 08_tabs | 0.00 | 0.74 | 0.68 | 0.77 |
| 09_sections | 0.22 | 1.06 | 0.77 | 0.77 |
| 10_table_defaults | 0.00 | 0.00 | 0.18 | 0.30 |
| 12_pict | 0.44 | 7.00 | 0.85 | 0.85 |
| 13_textbox | 0.24 | 1.26 | 0.95 | 0.95 |
| 24_style_valid | 0.01 | 0.12 | 0.18 | 0.30 |
| 25_long (3 pages) | 1.04 | 1.88 | 0.66 | 1.16 |
| 29_merge | 0.00 | 0.09 | 0.27 | 0.33 |
| 30_wordbuilt (A4) | 0.28 | 4.06 | 1.24 | 2.87 |
| 34_drawing (DrawingML inline image) | 0.40 | 7.00 | 0.85 | 0.85 |
| 36_borders (generated table borders/shading) | 0.80 | 0.80 | 0.65 | 0.65 |
| 37_theme (Aptos theme font) | 0.00 | 0.00 | — | — |

DOCX facts established from these runs:

- `docDefaults/pPr/spacing` supplies the inherited spacing; a direct
  `<w:spacing w:after="0">` must clear it.
- A section's properties live in the paragraph `sectPr` that ends it, or in the
  body-level `sectPr` for the last section; margins may be expressed as
  `pgMar` and page size as `pgSz` (`pgSz` `w`/`h` are distinct attributes).
- Word's default table position is `tblInd - leftCellMargin`; cell text starts
  at the table's left edge plus the cell's left margin.
- `w:docDefaults/rPr/rFonts asciiTheme="minorHAnsi"` resolves through
  `theme1.xml` to Aptos for the modern default theme (verified in 37_theme).
- Word converts RTF pictures/text boxes to VML (`w:pict/v:shape`) and modern
  inline images to DrawingML; both are handled.
- Word writes list markers through `numbering.xml`; `<w:tab/>` in the paragraph
  run follows the numbering suffix tab, giving two tab advances where Word
  shows two.
- Header `PAGE` fields use `fldChar begin`/`instrText PAGE`/`separate`/result
  runs; the result follows the page number of each cloned page sheet.
