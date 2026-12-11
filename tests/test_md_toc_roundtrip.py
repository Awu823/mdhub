"""Round-trip test for the MD TOC page logic (mdkit docx --write-pages).

Covers the riskiest recent code: parsing the MD TOC block and writing estimated
page numbers back into the source .md. A regression here silently corrupts the
user's source file, so these cases must keep passing.
"""
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from mdkit.modules.md_to_docx import parse_md_toc_pages, write_toc_to_md


def _write(path, text):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(text)


class TocRoundTripTest(unittest.TestCase):
    def test_parse_google_style_unordered_list(self):
        lines = [
            "**Table of Contents Page**",
            "",
            "- [**1. Document Purpose and Scope\t1**](#document-purpose-and-scope)",
            "- [**2. Definitions\t2**](#definitions)",
            "  - [3.1 Business Purpose\t2](#business-purpose)",
        ]
        pages = parse_md_toc_pages(lines)
        self.assertEqual(pages["Document Purpose and Scope"],
                         ("1. Document Purpose and Scope", "1"))
        self.assertEqual(pages["Definitions"], ("2. Definitions", "2"))
        self.assertEqual(pages["Business Purpose"], ("3.1 Business Purpose", "2"))

    def test_write_roundtrips_through_parse(self):
        # Mostly-numbered MD: numbering is preserved, unnumbered headings stay
        # unnumbered (no invented counter), and pages round-trip.
        with tempfile.TemporaryDirectory() as d:
            md = Path(d) / "doc.md"
            _write(md, "# 1. Document Purpose and Scope\n\n"
                       "# 2. Definitions\n\n"
                       "## Index of Important Objects\n")
            pages = {
                "Document Purpose and Scope": 1,
                "Definitions": 2,
                "Index of Important Objects": 3,
            }
            self.assertTrue(write_toc_to_md(str(md), pages))
            parsed = parse_md_toc_pages(md.read_text(encoding="utf-8").splitlines())
            self.assertEqual(parsed["Document Purpose and Scope"],
                             ("1. Document Purpose and Scope", "1"))
            self.assertEqual(parsed["Definitions"], ("2. Definitions", "2"))
            self.assertEqual(parsed["Index of Important Objects"],
                             ("Index of Important Objects", "3"))

    def test_unnumbered_headings_get_counters(self):
        # Unnumbered MD: counters are prepended (mirrors _generate_toc_entries).
        with tempfile.TemporaryDirectory() as d:
            md = Path(d) / "doc.md"
            _write(md, "# Purpose\n\n# Definitions\n")
            pages = {"Purpose": 1, "Definitions": 2}
            self.assertTrue(write_toc_to_md(str(md), pages))
            parsed = parse_md_toc_pages(md.read_text(encoding="utf-8").splitlines())
            self.assertEqual(parsed["Purpose"], ("1. Purpose", "1"))
            self.assertEqual(parsed["Definitions"], ("2. Definitions", "2"))


if __name__ == "__main__":
    unittest.main()
