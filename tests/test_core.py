import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from make_samples import build  # noqa: E402
from fileapp.core import compare_documents, convert_to_pdf, extract_text, save_text  # noqa: E402


class CoreTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.a = os.path.join(cls.tmp, "a.docx")
        cls.b = os.path.join(cls.tmp, "b.docx")
        build(cls.a)
        build(cls.b, True)

    def test_extract_text(self):
        text = extract_text(self.a)
        self.assertIn("consultoria jurídica", text)
        self.assertIn("L2C2", text)
        out = os.path.join(self.tmp, "a.txt")
        save_text(text, out)
        with open(out, encoding="utf-8-sig") as fh:
            self.assertIn("maçã", fh.read())

    def test_compare(self):
        report, stats = compare_documents(self.a, self.b)
        self.assertEqual(stats["removidos"], 1)
        self.assertEqual(stats["adicionados"], 1)
        self.assertEqual(stats["alterados"], 3)
        self.assertIn("[-12-] {+24+}", report)

    def test_compare_identical(self):
        _, stats = compare_documents(self.a, self.a)
        self.assertEqual(stats["alterados"] + stats["adicionados"] + stats["removidos"], 0)

    def test_pdf(self):
        out = os.path.join(self.tmp, "a.pdf")
        convert_to_pdf(self.a, out, prefer_word=False)
        with open(out, "rb") as fh:
            self.assertEqual(fh.read(5), b"%PDF-")


if __name__ == "__main__":
    unittest.main()
