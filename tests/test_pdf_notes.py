import os
import re
import sys
import tempfile
import unittest
import zlib
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "scripts"))

from fmb import pdf_notes  # noqa: E402

try:
    import pypdfium2 as pdfium
except ImportError:  # pragma: no cover
    pdfium = None

CREATED = datetime(2026, 12, 4, 9, 30, 0)
LONG = ("Revenue per gigabase is held flat in the base case because the mix shift toward "
        "high-throughput flow cells offsets list-price erosion in the research channel. ")


def sample_doc():
    rows = [["Driver %02d" % i, "%d.%d" % (i, i % 10), "%d%%" % (i % 7),
             ("Note for row %d " % i) + "wrapped text that runs long enough to need two or three lines "
             "inside a narrow column. " * (1 + i % 3)] for i in range(60)]
    return {
        "title": "ILMN Model Build Notes",
        "subtitle": "4 December 2026",
        "author": "Analyst Name",
        "blocks": [
            {"type": "h1", "text": "1. Overview"},
            {"type": "p", "text": LONG * 4},
            {"type": "p", "text": "Italic line one\nline two", "italic": True},
            {"type": "p", "text": "Bold paragraph (with parens) and a \\ backslash.", "bold": True},
            {"type": "h2", "text": "Key inputs"},
            {"type": "bullets", "items": ["First point " + LONG, "Second point", "Third • point"]},
            {"type": "kv", "rows": [["Ticker", "ILMN"], ["Case", LONG], ["Short", None]]},
            {"type": "rule"},
            {"type": "space", "pts": 6},
            {"type": "h1", "text": "2. Unicode and edge cases"},
            {"type": "p", "text": "Greek Δ growth → up, minus − sign, ≥ and ≤ and ≠, "
                                  "café × 2, euro €, emoji \U0001F600 and CJK 中."},
            {"type": "p", "text": "Tab\tseparated   and   spaced    words"},
            {"type": "p", "text": "Over-long token: " + "W" * 140 + " end."},
            {"type": "pagebreak"},
            {"type": "h1", "text": "3. Drivers table"},
            {"type": "table",
             "columns": [{"title": "Driver", "width": 0.2, "align": "left"},
                         {"title": "FY27", "width": 0.1, "align": "right"},
                         {"title": "Growth", "width": 0.1, "align": "right"},
                         {"title": "Comment", "width": 0.6}],
             "rows": rows + [["short row"], ["numbers", 1.5, 2, None]]},
            {"type": "h2", "text": "Closing remarks"},
            {"type": "p", "text": "End of the sample document."},
        ],
    }


def build(doc=None, name="sample.pdf"):
    path = os.path.join(tempfile.gettempdir(), "fmb_pdf_test_" + name)
    info = pdf_notes.write_pdf(path, doc if doc is not None else sample_doc(), CREATED)
    with open(path, "rb") as fh:
        return info, fh.read(), path


class WidthTests(unittest.TestCase):
    def test_known_widths(self):
        w = pdf_notes.text_width
        self.assertEqual(w(" ", 0, 1000), 250)
        self.assertEqual(w("A", 0, 1000), 722)
        self.assertEqual(w("a", 0, 1000), 444)
        self.assertEqual(w("0", 0, 1000), 500)
        self.assertEqual(w("A", 1, 1000), 722)
        self.assertEqual(w("a", 1, 1000), 500)
        self.assertEqual(w("×", 0, 1000), 564)   # multiplication sign
        self.assertEqual(w("•", 0, 1000), 350)   # bullet

    def test_sanitize(self):
        s = pdf_notes.sanitize
        self.assertEqual(s("Δx"), "Delta x")
        self.assertEqual(s("a→b"), "a->b")
        self.assertEqual(s("−5"), "-5")
        self.assertEqual(s("≥ ≤ ≠"), ">= <= !=")
        self.assertEqual(s("×"), "×")
        self.assertEqual(s("\U0001F600"), "?")
        self.assertEqual(s(None), "")
        self.assertEqual(s(3.5), "3.5")
        self.assertEqual(s("a\tb"), "a b")

    def test_wrap_collapses_and_breaks_words(self):
        self.assertEqual(pdf_notes.wrap("a    b", 0, 10, 500), ["a b"])
        lines = pdf_notes.wrap("W" * 80, 0, 10.5, 100)
        self.assertGreater(len(lines), 1)
        for ln in lines:
            self.assertLessEqual(pdf_notes.text_width(ln, 0, 10.5), 100.0001)


class FileStructureTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.info, cls.data, cls.path = build()

    def test_header_trailer_and_counts(self):
        self.assertTrue(self.data.startswith(b"%PDF-1."))
        self.assertTrue(self.data.rstrip().endswith(b"%%EOF"))
        self.assertEqual(self.info["bytes"], len(self.data))
        self.assertGreaterEqual(self.info["pages"], 3)
        m = re.search(rb"/Count (\d+)", self.data)
        self.assertEqual(int(m.group(1)), self.info["pages"])
        self.assertEqual(len(re.findall(rb"/Type /Page /", self.data)), self.info["pages"])

    def test_xref_offsets(self):
        sx = int(re.search(rb"startxref\n(\d+)\n%%EOF", self.data).group(1))
        self.assertTrue(self.data[sx:].startswith(b"xref\n"))
        lines = self.data[sx:].split(b"\n")
        count = int(lines[1].split()[1])
        entries = lines[2:2 + count]
        self.assertTrue(entries[0].startswith(b"0000000000 65535 f"))
        for num, e in enumerate(entries[1:], 1):
            off = int(e[:10])
            self.assertTrue(self.data[off:].startswith(b"%d 0 obj\n" % num), "object %d" % num)
            self.assertTrue(self.data[off:].split(b"endobj", 1)[0].count(b" obj") == 1)

    def test_deterministic(self):
        _, again, _ = build()
        self.assertEqual(self.data, again)

    def test_metadata(self):
        self.assertIn(b"/Title (ILMN Model Build Notes)", self.data)
        self.assertIn(b"/Author (Analyst Name)", self.data)
        self.assertIn(b"/CreationDate (D:20261204093000)", self.data)
        self.assertNotIn(b"/Producer", self.data)
        self.assertNotIn(b"/Creator", self.data)
        self.assertNotIn(b"<x:xmpmeta", self.data)

    def test_forbidden_words(self):
        streams = [zlib.decompress(m.group(1)) for m in
                   re.finditer(rb"stream\n(.*?)\nendstream", self.data, re.S)]
        blob = (self.data + b"\n".join(streams)).lower()
        for word in ("claude", "anthropic", "openpyxl", "python", "reportlab", "generated by",
                     "chatgpt", "gpt-", "llm", "producer"):
            self.assertNotIn(word.encode(), blob, word)


class RobustnessTests(unittest.TestCase):
    def test_degenerate_documents(self):
        docs = [
            {}, {"blocks": []}, {"title": "T", "blocks": [None, 5, {"type": "nope"}, {"type": "p"},
                                                          {"type": "bullets"}, {"type": "kv"},
                                                          {"type": "table"}, {"type": "h1"}]},
            {"blocks": [{"type": "table", "columns": [{"title": "A"}, {"title": "B"}], "rows": []},
                        {"type": "table", "columns": [{"title": "A"}], "rows": [[], [None], [1, 2, 3], "x"]},
                        {"type": "pagebreak"}, {"type": "pagebreak"}]},
        ]
        for i, d in enumerate(docs):
            info, data, _ = build(d, "degenerate%d.pdf" % i)
            self.assertTrue(data.startswith(b"%PDF-1."))
            self.assertGreaterEqual(info["pages"], 1)

    def test_huge_row_splits(self):
        text = " ".join("word%d" % i for i in range(3000))
        info, _, _ = build({"title": "T", "blocks": [
            {"type": "table", "columns": [{"title": "A", "width": 1}], "rows": [[text], ["after"]]}]}, "huge.pdf")
        self.assertGreaterEqual(info["pages"], 2)


@unittest.skipIf(pdfium is None, "pypdfium2 not installed")
class RenderTests(unittest.TestCase):
    def test_text_and_render(self):
        info, _, path = build()
        pdf = pdfium.PdfDocument(path)
        try:
            n = len(pdf)
            self.assertEqual(n, info["pages"])
            texts = [pdf[i].get_textpage().get_text_range() for i in range(n)]
            for i, t in enumerate(texts, 1):
                self.assertIn("Page %d of %d" % (i, n), t)
                self.assertIn("ILMN Model Build Notes", t)
            self.assertIn("Page 1 of %d" % n, texts[0])
            first = texts[0]
            order = ["ILMN Model Build Notes", "4 December 2026", "1. Overview", "Key inputs",
                     "Ticker", "2. Unicode and edge cases"]
            pos = [first.find(s) for s in order]
            self.assertTrue(all(p >= 0 for p in pos), pos)
            self.assertEqual(pos, sorted(pos))
            self.assertIn("Delta growth -> up", first.replace("  ", " "))
            self.assertIn("-> up, minus - sign, >= and <= and !=", first)
            alltext = "\n".join(texts)
            self.assertIn("3. Drivers table", alltext)
            self.assertLess(alltext.find("Driver 00"), alltext.find("Driver 59"))
            self.assertLess(alltext.find("Driver 59"), alltext.find("Closing remarks"))
            self.assertLess(alltext.find("Closing remarks"), alltext.find("End of the sample document."))
            # the table header repeats on every table page
            table_pages = [t for t in texts if "Driver 0" in t or "Driver 5" in t or "Driver 3" in t]
            self.assertGreaterEqual(len(table_pages), 2)
            for t in table_pages:
                self.assertIn("Comment", t)
            out = os.path.join(HERE, "_out")
            os.makedirs(out, exist_ok=True)
            for i in range(min(n, 3)):
                pdf[i].render(scale=1.5).to_pil().save(os.path.join(out, "page%d.png" % (i + 1)))
        finally:
            pdf.close()


if __name__ == "__main__":
    unittest.main()
