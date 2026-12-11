"""Unit tests for the RTF parser and renderer."""
from __future__ import annotations

import unittest

from rtf2html import parse_rtf, render_html
from rtf2html.model import PageBreak, Paragraph, Table


def rtf(body: str) -> bytes:
    return ("{\\rtf1\\ansi\\deff0" + body + "}").encode("latin-1")


class ParserTests(unittest.TestCase):
    def test_minimal_word_defaults(self):
        doc = parse_rtf(rtf(" Hello\\par"))
        self.assertEqual(doc.font(0).name, "Times New Roman")
        para = doc.sections[0].blocks[0]
        self.assertIsInstance(para, Paragraph)
        self.assertEqual(para.items[0].props.size, 24)
        self.assertEqual(doc.sections[0].paperw, 12240)
        self.assertEqual(doc.sections[0].margl, 1440)

    def test_character_scoping(self):
        doc = parse_rtf(rtf("{\\b bold} normal"))
        para = doc.sections[0].blocks[0]
        self.assertTrue(para.items[0].props.bold)
        self.assertFalse(para.items[1].props.bold)

    def test_unicode_and_fallback(self):
        doc = parse_rtf(rtf("\\uc1\\u8364? euro"))
        text = "".join(i.text for i in doc.sections[0].blocks[0].items)
        self.assertIn("\u20ac", text)
        self.assertNotIn("?", text)

    def test_table(self):
        body = (
            "\\trowd\\trgaph108\\trleft0\\cellx3000\\cellx6000"
            "\\pard\\intbl A\\cell B\\cell\\row"
            "\\pard after\\par"
        )
        doc = parse_rtf(rtf(body))
        table = next(b for b in doc.sections[0].blocks if isinstance(b, Table))
        self.assertEqual(len(table.rows), 1)
        self.assertEqual(table.col_widths, [3000, 3000])
        self.assertEqual(
            [i.text for i in table.rows[0].cells[0].blocks[0].items], ["A"]
        )

    def test_page_break(self):
        doc = parse_rtf(rtf("one\\page two\\par"))
        self.assertTrue(any(isinstance(b, PageBreak) for b in doc.sections[0].blocks))

    def test_list_marker(self):
        body = (
            "\\pard\\li720\\fi-360\\pn\\pnlvlbody\\pndec\\pnstart1"
            "{\\pntxta.}\\tab Number one\\par"
        )
        doc = parse_rtf(rtf(body))
        para = doc.sections[0].blocks[0]
        marker = "".join(getattr(i, "text", "") for i in para.marker)
        self.assertIn("1", marker)

    def test_sections_and_landscape(self):
        body = "one\\par\\sect\\sectd\\lndscpsxn\\pgwsxn15840\\pghsxn12240\\marglsxn1080 two\\par"
        doc = parse_rtf(rtf(body))
        self.assertEqual(len(doc.sections), 2)
        self.assertEqual(doc.sections[1].margl, 1080)
        self.assertTrue(doc.sections[1].landscape)
        self.assertEqual(doc.sections[1].paperw, 15840)

    def test_html_is_standalone(self):
        html = render_html(parse_rtf(rtf(" Hello")), embed_fonts=False)
        self.assertIn("<!DOCTYPE html>", html)
        self.assertIn("Hello", html)
        self.assertIn("rtf-page", html)


if __name__ == "__main__":
    unittest.main()
