"""Synthetic Word regression case. No external files or model calls."""
import json
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document
from docx.shared import RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from apply_revisions import apply
from validate_output import validate


class WordCase(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.src, self.spec, self.out = [Path(tmp.name) / name for name in
                                         ("source.docx", "changes.json", "result.docx")]
        doc = Document()
        p = doc.add_paragraph()
        p.add_run("调查组在甲村记录了12处古井，在乙村记录了8处古井").font.color.rgb = RGBColor.from_string("FF0000")
        p.add_run("[1]。").font.color.rgb = RGBColor.from_string("008000")
        doc.add_paragraph("调查范围仅限村内。")
        doc.save(self.src)
        spec = {
            "units": [{"paragraph_indexes": [0, 1]}],
            "paragraphs": [{"index": 0, "segments": [
                {"text": "根据调查组的记录，甲村有12处古井，乙村有8处古井"},
                {"text": "[1]。", "color": "preserve"}],
                "requires_comment": True,
                "comment": {"label": "建议保留", "text": "保留原引文序号。", "anchor_text": "[1]。"}}],
            "semantic_review": {"completed": True, "passed": True}
        }
        self.spec.write_text(json.dumps(spec), encoding="utf8")
        original = self.src.read_bytes()
        apply(self.src, self.spec, self.out)
        self.assertEqual(original, self.src.read_bytes())

    def check_output(self):
        return validate(self.src, self.out, self.spec, None, .98, 1.05, None)

    def test_writeback(self):
        result = self.check_output()
        self.assertTrue(result["passed"], result["issues"])
        doc = Document(self.out)
        self.assertEqual(doc.paragraphs[0].text, "根据调查组的记录，甲村有12处古井，乙村有8处古井[1]。")
        self.assertEqual([str(r.font.color.rgb) for r in doc.paragraphs[0].runs if r.text], ["0070C0", "008000"])
        self.assertEqual(len(doc.comments), 1)
        self.assertEqual(doc.paragraphs[1].text, "调查范围仅限村内。")

    def test_context_changed(self):
        doc = Document(self.out)
        doc.paragraphs[1].text = "调查范围包括村外。"
        doc.save(self.out)
        self.assertIn("unlisted_paragraph_changes", self.check_output()["issues"])

    def test_tail_deleted(self):
        doc = Document(self.out)
        tail = doc.paragraphs[1]._p
        tail.getparent().remove(tail)
        doc.save(self.out)
        self.assertIn("unlisted_paragraph_changes", self.check_output()["issues"])


if __name__ == "__main__":
    unittest.main()
