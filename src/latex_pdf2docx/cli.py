"""Command-line interface for latex-pdf2docx."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .converter import ConversionConfig, convert_pdf_to_docx
from .verifier import verify_docx


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="latex-pdf2docx",
        description=(
            "Convert a LaTeX-compiled PDF to an exact-layout Word (.docx) file preserving "
            "pages, 1-based line numbers, fonts, paragraph/caption alignments, tables, figures, "
            "and optional native Word OMML display equations."
        ),
    )
    p.add_argument("input_pdf", type=Path, help="Path to the input LaTeX-compiled PDF file")
    p.add_argument(
        "output_docx",
        type=Path,
        nargs="?",
        default=None,
        help="Output .docx path (default: <input_stem>.docx beside input_pdf)",
    )
    p.add_argument(
        "--tex",
        type=Path,
        default=None,
        help="Optional companion .tex source file to extract native Word OMML display equations via Pandoc",
    )
    p.add_argument(
        "--font",
        type=str,
        default="Times New Roman",
        help="Target Word serif body font (default: 'Times New Roman')",
    )
    p.add_argument(
        "--dpi",
        type=int,
        default=300,
        help="Resolution (DPI) for rasterizing embedded vector PDF figures and fallback equations (default: 300)",
    )
    p.add_argument(
        "--no-line-numbers",
        action="store_true",
        help="Disable native Word line numbering even if the source PDF contains margin line numbers",
    )
    p.add_argument(
        "--verify",
        action="store_true",
        help="Run structural OOXML verification against the source PDF after conversion",
    )
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if not args.input_pdf.is_file():
        print(f"Error: input PDF not found: {args.input_pdf}", file=sys.stderr)
        return 2

    if args.tex is not None and not args.tex.is_file():
        print(f"Error: companion .tex file not found: {args.tex}", file=sys.stderr)
        return 2

    out_docx = args.output_docx or args.input_pdf.with_suffix(".docx")
    cfg = ConversionConfig(
        body_font=args.font,
        dpi=args.dpi,
        tex_path=args.tex,
        disable_line_numbers=args.no_line_numbers,
    )

    report = convert_pdf_to_docx(args.input_pdf, out_docx, config=cfg)
    print(f"Converted: {report.pdf_path} -> {report.docx_path}")
    print(f"  Pages:             {report.pages}")
    print(f"  Visual body lines: {report.emitted_visual_lines} (PDF line numbers: {report.pdf_line_numbers})")
    print(f"  Paragraphs:        {report.grouped_paragraphs} ({report.alignment_counts})")
    print(f"  Figures / Tables:  {report.figures_count} figures, {report.tables_count} table parts")
    print(f"  Display equations: {report.equations_omml} native OMML, {report.equations_raster} raster fallback")
    print(f"  Min line margin:   {report.min_line_clearance_pt:.1f} pt | Max page budget: {report.max_page_budget_pt:.1f}/{report.usable_height_pt:.1f} pt")

    if args.verify:
        v = verify_docx(out_docx, pdf_path=args.input_pdf)
        status = "PASS" if v.ok else "FAIL"
        print(f"Verification: {status}")
        print(f"  Fonts: {v.fonts_used} | Schema violations: pPr={v.ppr_order_violations}, rPr={v.rpr_order_violations}")
        for issue in v.issues:
            print(f"  [ISSUE] {issue}", file=sys.stderr)
        if not v.ok:
            return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
