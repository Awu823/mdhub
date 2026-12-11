"""Characterization tests for risky existing logic with no test coverage.

These lock in the current behavior of helper functions that feed the docx
conversion and the --write-pages / clean subcommands. Written test-first:
a failing assertion here reveals a real bug (fix the code), a passing one
confirms the behavior is stable.
"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from mdkit import common
from mdkit.modules.md_clean import clean_text
from mdkit.modules.md_to_docx import (
    detect_body_start,
    estimate_page_numbers,
    parse_md_toc_pages,
    skip_cover_preamble,
)


class DetectBodyStartTest(unittest.TestCase):
    def test_skips_cover_labels_and_returns_first_real_heading(self):
        lines = ["# Document Information", "|A|B|", "# 1. Purpose"]
        self.assertEqual(detect_body_start(lines), 2)

    def test_first_heading_is_body_when_no_cover(self):
        self.assertEqual(detect_body_start(["# 1. Purpose"]), 0)

    def test_returns_none_when_only_cover_labels(self):
        self.assertEqual(detect_body_start(
            ["# Document Information", "# Table of Contents"]), None)

    def test_returns_none_when_no_heading(self):
        self.assertEqual(detect_body_start(["text", "|A|B|"]), None)

    def test_bold_cover_label_is_skipped(self):
        self.assertEqual(detect_body_start(
            ["# **Document Information**", "# 1. Purpose"]), 1)


class SkipCoverPreambleTest(unittest.TestCase):
    def test_skips_cover_table_and_toc_then_returns_body(self):
        lines = ["# Document Information", "# Table of Contents Page",
                 "- [**1. A\t1**](#a)", "# 1. Purpose"]
        self.assertEqual(skip_cover_preamble(lines, 3), 3)

    def test_no_cover_returns_body_start_unchanged(self):
        self.assertEqual(skip_cover_preamble(["# 1. Purpose"], 0), 0)


class TransformAdmonitionsTest(unittest.TestCase):
    def test_obsidian_note_becomes_bold_label_blockquote(self):
        self.assertEqual(common.transform_admonitions("> [!NOTE] Tip\n> body\n"),
                         "> **Tip**\n> body\n")

    def test_pandoc_fence_becomes_bold_label_blockquote(self):
        out = common.transform_admonitions("::: warning Danger\ncontent\n:::\n")
        self.assertIn("> **Danger**", out)
        self.assertIn("> content", out)


class CleanTextTest(unittest.TestCase):
    def test_strips_backslash_escape(self):
        self.assertEqual(clean_text("DS\\_x\n", strip_escapes=True,
                                    strip_anchor=True, strip_pages=True),
                         "DS_x\n")

    def test_strips_heading_anchor(self):
        self.assertEqual(clean_text("# Foo {#foo}\n", strip_escapes=True,
                                    strip_anchor=True, strip_pages=True),
                         "# Foo\n")

    def test_strips_tab_page_number_from_toc(self):
        self.assertEqual(clean_text("- [**1. Title\t3**](#a)\n", strip_escapes=True,
                                    strip_anchor=True, strip_pages=True),
                         "- [**1. Title**](#a)\n")

    def test_keep_escapes_flag_preserves_backslash(self):
        self.assertEqual(clean_text("DS\\_x\n", strip_escapes=False,
                                    strip_anchor=True, strip_pages=True),
                         "DS\\_x\n")


class ParseMdTocPagesBoundaryTest(unittest.TestCase):
    def test_empty(self):
        self.assertEqual(parse_md_toc_pages([]), {})

    def test_entry_without_tab_page_is_skipped(self):
        self.assertEqual(parse_md_toc_pages(["- [**1. No page**](#a)"]), {})

    def test_non_numeric_page_is_skipped(self):
        self.assertEqual(parse_md_toc_pages(["- [**1. A\tX**](#a)"]), {})

    def test_plain_entry_without_list_marker(self):
        pages = parse_md_toc_pages(["[**1. A\t1**](#a)"])
        self.assertEqual(pages["A"], ("1. A", "1"))


class EstimatePageNumbersTest(unittest.TestCase):
    def test_single_heading_is_page_1(self):
        import docx
        d = docx.Document()
        d.add_paragraph("1. Purpose", style="Heading 1")
        pages = estimate_page_numbers(d)
        self.assertEqual(pages["Purpose"], 1)

    def test_heading_after_large_text_is_page_2_or_more(self):
        import docx
        d = docx.Document()
        d.add_paragraph("x" * 20000)  # far more than one page of text
        d.add_paragraph("2. Definitions", style="Heading 1")
        pages = estimate_page_numbers(d)
        self.assertGreaterEqual(pages["Definitions"], 2)


class PdfTocStrippingTest(unittest.TestCase):
    """pdf preprocess must strip TOC link lines so typst gets no dangling
    #link(...) to labels that do not exist (regression for V2.18)."""

    def test_strips_anchor_style_toc_link(self):
        from mdkit.modules import md_to_pdf
        line = "- [**1. Document Purpose and Scope\t1**](#document-purpose-and-scope)\n"
        self.assertEqual(md_to_pdf._TOC_LINE.sub("", line), "")

    def test_strips_heading_style_toc_link(self):
        from mdkit.modules import md_to_pdf
        line = "[1.](#_heading=1) Title\n"
        self.assertEqual(md_to_pdf._TOC_LINE.sub("", line), "")


class TemplateHeading1Test(unittest.TestCase):
    """A template with no Heading1 must be rejected BEFORE any output is written,
    so a bad template never leaves a half-finished .docx behind (regression:
    半成品产物 when the Heading1 check ran after copying the template to out)."""

    def test_no_heading1_template_detected(self):
        import tempfile
        import docx
        from mdkit.modules.md_to_docx import _template_has_heading1
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "tpl.docx"
            doc = docx.Document()
            doc.add_paragraph("No heading here")
            doc.save(str(p))
            self.assertFalse(_template_has_heading1(str(p)))

    def test_with_heading1_template_detected(self):
        import tempfile
        import docx
        from mdkit.modules.md_to_docx import _template_has_heading1
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "tpl.docx"
            doc = docx.Document()
            doc.add_paragraph("1. Purpose", style="Heading 1")
            doc.save(str(p))
            self.assertTrue(_template_has_heading1(str(p)))


if __name__ == "__main__":
    unittest.main()
