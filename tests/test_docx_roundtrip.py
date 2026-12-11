import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docx_io import docx_to_model, model_to_docx
from model import DEFAULT_FORMAT, Paragraph, Run


def make_model():
    fmt_red = dict(DEFAULT_FORMAT, bold=True, family="Arial", size=14, color="#FF0000")
    fmt_link = dict(DEFAULT_FORMAT, italic=True, underline=True, family="Georgia", size=16)
    fmt_strike = dict(DEFAULT_FORMAT, strike=True, size=9, color="#00AA55")
    return [
        Paragraph("center", [Run("Hello ", fmt_red), Run("bold red world", fmt_red),
                             Run(" and italic", fmt_link)]),
        Paragraph("left", []),
        Paragraph("right", [Run("Right aligned strikethrough", fmt_strike)]),
    ]


class RoundTripTest(unittest.TestCase):
    def test_model_survives_docx_roundtrip(self):
        model = make_model()
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "test.docx")
            model_to_docx(model, path)
            self.assertTrue(os.path.getsize(path) > 0)
            loaded = docx_to_model(path)

        self.assertEqual(len(loaded), 3)
        p1, p2, p3 = loaded

        self.assertEqual(p1.align, "center")
        self.assertEqual("".join(r.text for r in p1.runs), "Hello bold red world and italic")
        first = p1.runs[0]
        self.assertTrue(first.fmt["bold"])
        self.assertEqual(first.fmt["color"], "#FF0000")
        self.assertEqual(first.fmt["family"], "Arial")
        self.assertEqual(first.fmt["size"], 14)
        italic = p1.runs[2]
        self.assertTrue(italic.fmt["italic"])
        self.assertTrue(italic.fmt["underline"])

        self.assertEqual(p2.align, "left")
        self.assertEqual(p2.runs, [])

        self.assertEqual(p3.align, "right")
        self.assertTrue(p3.runs[0].fmt["strike"])
        self.assertEqual(p3.runs[0].fmt["size"], 9)
        self.assertEqual(p3.runs[0].fmt["color"], "#00AA55")

    def test_defaults_roundtrip(self):
        model = [Paragraph("left", [Run("plain text", dict(DEFAULT_FORMAT))])]
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "plain.docx")
            model_to_docx(model, path)
            loaded = docx_to_model(path)
        self.assertEqual(loaded[0].runs[0].text, "plain text")
        self.assertFalse(loaded[0].runs[0].fmt["bold"])
        self.assertFalse(loaded[0].runs[0].fmt["underline"])
        self.assertEqual(loaded[0].runs[0].fmt["color"], "#000000")


if __name__ == "__main__":
    unittest.main()
