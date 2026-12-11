"""DOCX importer tests using the generated Word corpus."""
from __future__ import annotations

import unittest
from pathlib import Path

from rtf2html import parse_docx
from rtf2html.model import (
    FieldItem, ImageItem, Paragraph, ShapeItem, Table, TextItem,
)

ROOT = Path(__file__).resolve().parents[1] / "probe" / "docx"


def parse(name: str):
    path = ROOT / (name + ".docx")
    if not path.exists():
        raise unittest.SkipTest(f"missing {path}")
    return parse_docx(path)


class DocxTests(unittest.TestCase):
    def test_minimal_defaults(self):
        doc = parse("00_minimal")
        self.assertEqual(len(doc.sections), 1)
        s = doc.sections[0]
        self.assertEqual((s.paperw, s.paperh), (12240, 15840))
        self.assertEqual((s.margl, s.margr, s.margt, s.margb),
                         (1440, 1440, 1440, 1440))
        self.assertEqual(len(s.blocks), 2)
        p = s.blocks[0]
        self.assertEqual(p.items[0].text, "Hello world.")
        self.assertEqual(doc.font(p.items[0].props.font).name, "Times New Roman")
        self.assertEqual(p.items[0].props.size, 24)

    def test_character_runs(self):
        doc = parse("02_chars")
        p = doc.sections[0].blocks[0]
        bold = next(i for i in p.items if isinstance(i, TextItem) and i.text == "bold")
        italic = next(i for i in p.items if isinstance(i, TextItem) and i.text == "italic")
        self.assertTrue(bold.props.bold)
        self.assertTrue(italic.props.italic)

    def test_table(self):
        doc = parse("04_table")
        table = next(b for b in doc.sections[0].blocks if isinstance(b, Table))
        self.assertEqual(len(table.rows), 3)
        self.assertEqual(table.col_widths, [3108, 3000, 3000])
        self.assertEqual(table.trleft, -216)
        self.assertEqual(table.rows[0].cells[0].blocks[0].items[0].text, "Header 1")

    def test_grid_geometry(self):
        doc = parse("29_merge")
        table = next(b for b in doc.sections[0].blocks if isinstance(b, Table))
        self.assertEqual(len(table.rows), 4)
        self.assertEqual([c.props.get("_w") for c in table.rows[1].cells],
                         [3000, 3000, 3000])
        self.assertEqual(table.rows[1].cells[1].blocks[0].items, [])

    def test_lists(self):
        doc = parse("05_lists")
        paragraphs = [b for b in doc.sections[0].blocks if isinstance(b, Paragraph)]
        self.assertTrue(paragraphs[1].marker)
        self.assertEqual(paragraphs[1].marker[0].text, "\u00b7")
        self.assertTrue(paragraphs[3].marker[0].text.startswith("1"))

    def test_sections_and_landscape(self):
        doc = parse("09_sections")
        self.assertEqual(len(doc.sections), 3)
        self.assertEqual(doc.sections[1].margl, 1080)
        self.assertTrue(doc.sections[2].landscape)
        self.assertEqual(doc.sections[2].paperw, 15840)

    def test_headers_and_page_field(self):
        doc = parse("28_header")
        header = doc.sections[0].headers.get("default")
        self.assertTrue(header)
        items = header[0].items
        fields = [i for i in items if isinstance(i, FieldItem)]
        self.assertTrue(any(f.instr.strip().upper().startswith("PAGE") for f in fields))

    def test_image_and_textbox(self):
        doc = parse("12_pict")
        imgs = [i for b in doc.sections[0].blocks if isinstance(b, Paragraph)
                for i in b.items if isinstance(i, ImageItem)]
        self.assertGreaterEqual(len(imgs), 2)
        self.assertAlmostEqual(imgs[0].width_pt, 144.0, places=1)
        doc2 = parse("13_textbox")
        shapes = [i for b in doc2.sections[0].blocks if isinstance(b, Paragraph)
                  for i in b.items if isinstance(i, ShapeItem)]
        self.assertTrue(shapes)
        self.assertTrue(shapes[0].shape.fill)

    def test_theme_font(self):
        doc = parse("37_theme")
        p = doc.sections[0].blocks[0]
        cp = p.items[0].props
        self.assertEqual(doc.font(cp.font).name, "Aptos")
        self.assertEqual(cp.size, 24)

    def test_a4_page(self):
        doc = parse("30_wordbuilt")
        s = doc.sections[0]
        self.assertEqual((s.paperw, s.paperh), (11906, 16838))


if __name__ == "__main__":
    unittest.main()
