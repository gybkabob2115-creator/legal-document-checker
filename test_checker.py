import tempfile
import unittest
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from checker import check

class CheckerTests(unittest.TestCase):
    def make_doc(self):
        doc = Document()
        section = doc.sections[0]
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(3)
        section.right_margin = section.top_margin = section.bottom_margin = Cm(2)
        style = doc.styles["Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(14)
        fmt = style.paragraph_format
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt.first_line_indent = Cm(1.25)
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        doc.add_paragraph("Synthetic test text.")
        return doc

    def inspect(self, doc):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.docx"
            doc.save(path)
            before = path.read_bytes()
            findings = check(path)
            self.assertEqual(before, path.read_bytes())
            return findings

    def test_compliant(self):
        self.assertEqual(self.inspect(self.make_doc()), [])

    def test_margin_mismatch(self):
        doc = self.make_doc()
        doc.sections[0].left_margin = Cm(1)
        self.assertTrue(any(f["field"] == "left_margin" and f["state"] == "mismatch"
                            for f in self.inspect(doc)))

    def test_font_override(self):
        doc = self.make_doc()
        doc.paragraphs[0].runs[0].font.size = Pt(12)
        self.assertTrue(any(f["field"] == "font_size" and f["actual"] == 12
                            for f in self.inspect(doc)))

    def test_unknown_not_pass(self):
        doc = self.make_doc()
        doc.styles["Normal"].font.size = None
        self.assertTrue(any(f["field"] == "font_size" and f["state"] == "unknown"
                            for f in self.inspect(doc)))

if __name__ == "__main__":
    unittest.main()
