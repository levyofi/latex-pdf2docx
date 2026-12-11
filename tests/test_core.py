"""Unit tests for latex-pdf2docx."""

from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]
from docx import Document

from latex_pdf2docx import ConversionConfig, convert_pdf_to_docx, verify_docx
from latex_pdf2docx.equations import extract_display_latex_equations
from latex_pdf2docx.fonts import FontMetrics, map_pdf_font, normalize_pdf_text
from latex_pdf2docx.ooxml import PPR_ORDER, set_page_break_before, suppress_line_numbers


class TestFontsAndOOXML(unittest.TestCase):
    def test_font_mapping_covers_tex_families(self) -> None:
        self.assertEqual(map_pdf_font("VHGXMN+NimbusRomNo9L-Regu"), ("Times New Roman", False, False))
        self.assertEqual(map_pdf_font("AIJGJT+NimbusRomNo9L-Medi"), ("Times New Roman", True, False))
        self.assertEqual(map_pdf_font("RMMDWT+NimbusRomNo9L-ReguItal"), ("Times New Roman", False, True))
        self.assertEqual(map_pdf_font("UTHICM+NimbusRomNo9L-MediItal"), ("Times New Roman", True, True))
        self.assertEqual(map_pdf_font("ABCDE+SFTT1200"), ("Courier New", False, False))
        self.assertEqual(map_pdf_font("ABCDE+LMMono12-Regular"), ("Courier New", False, False))
        self.assertEqual(map_pdf_font("ABCDE+CMMI10"), ("Times New Roman", False, True))
        self.assertEqual(map_pdf_font("ABCDE+Helvetica-Bold"), ("Arial", True, False))

    def test_normalize_ligatures_and_degrees(self) -> None:
        self.assertEqual(normalize_pdf_text("ﬁeld ﬂight 30ˇrC", "NimbusRomNo9L-Regu"), "field flight 30°C")
        self.assertEqual(normalize_pdf_text("1–3◦C", "CMSY10"), "1–3°C")
        self.assertEqual(normalize_pdf_text("a\x00b\x0cc\x1fd", "CMEX10"), "abcd")

    def test_font_metrics_measure_and_wrap(self) -> None:
        m = FontMetrics()
        w_short = m.measure_text_pt("Hello world", "Times New Roman", 12.0)
        w_long = m.measure_text_pt("Hello world " * 10, "Times New Roman", 12.0)
        self.assertGreater(w_short, 40.0)
        self.assertGreater(w_long, w_short * 8)

    def test_ppr_schema_order_enforced(self) -> None:
        doc = Document()
        p = doc.add_paragraph("test")
        # Call in reverse order intentionally
        suppress_line_numbers(p)
        set_page_break_before(p)
        pPr = p._p.pPr
        tags = [c.tag.split("}")[-1] for c in pPr if c.tag.split("}")[-1] in PPR_ORDER]
        self.assertEqual(tags, sorted(tags, key=PPR_ORDER.index))
        self.assertLess(tags.index("pageBreakBefore"), tags.index("suppressLineNumbers"))

    def test_extract_display_latex_equations(self) -> None:
        sample = r"""
        \begin{document}
        % \begin{equation} ignored = 1 \end{equation}
        \begin{equation}\label{eq:one}
          E = mc^2
        \end{equation}
        \[ a^2 + b^2 = c^2 \]
        \end{document}
        """
        with TemporaryDirectory() as td:
            p = Path(td) / "sample.tex"
            p.write_text(sample, encoding="utf-8")
            eqs = extract_display_latex_equations(p)
            self.assertEqual(len(eqs), 2)
            self.assertIn("E = mc^2", eqs[0])
            self.assertIn("a^2 + b^2 = c^2", eqs[1])

    def test_synthetic_pdf_roundtrip(self) -> None:
        """Build a synthetic 2-page PDF with margin line numbers and convert/verify end-to-end."""
        with TemporaryDirectory() as td:
            pdf_p = Path(td) / "synthetic.pdf"
            docx_p = Path(td) / "synthetic.docx"
            doc_pdf = fitz.open()
            ln = 1
            for pg_i in range(2):
                page = doc_pdf.new_page(width=595.28, height=841.89)
                y = 70.0
                for _ in range(10):
                    page.insert_text((35.0, y), str(ln), fontsize=10.9, fontname="tibo")
                    page.insert_text(
                        (56.7, y),
                        f"Sample manuscript line number {ln} with realistic text for testing conversion.",
                        fontsize=12.0,
                        fontname="tiro",
                    )
                    ln += 1
                    y += 28.9
                page.insert_text((294.0, 815.0), str(pg_i + 1), fontsize=12.0, fontname="tiro")
            doc_pdf.save(str(pdf_p))
            doc_pdf.close()

            rep = convert_pdf_to_docx(pdf_p, docx_p, ConversionConfig())
            self.assertEqual(rep.pages, 2)
            self.assertEqual(rep.emitted_visual_lines, 20)

            ver = verify_docx(docx_p, pdf_path=pdf_p)
            self.assertTrue(ver.ok, f"Verification issues: {ver.issues}")
            self.assertEqual(ver.docx_pages, 2)
            self.assertEqual(ver.visual_numbered_lines, 20)
            self.assertTrue(ver.line_numbering_starts_at_one)


if __name__ == "__main__":
    unittest.main()
