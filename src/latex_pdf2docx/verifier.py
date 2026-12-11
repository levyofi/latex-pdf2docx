"""Structural & OOXML verification of generated DOCX documents against source PDFs."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]
from lxml import etree

from .analyzer import analyze_document
from .ooxml import PPR_ORDER, RPR_ORDER

_NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}
_W = f"{{{_NS['w']}}}"

_FORBIDDEN_TEX_FONT_FRAGMENTS = ("nimbus", "cmmi", "cmsy", "cmex", "cmr10", "sftt", "lmmono", "standardsym", "rsfs")


@dataclass
class VerificationReport:
    ok: bool
    docx_pages: int
    pdf_pages: int | None
    visual_numbered_lines: int
    pdf_line_numbers: int | None
    has_line_numbering: bool
    line_numbering_starts_at_one: bool
    ppr_order_violations: int
    rpr_order_violations: int
    fonts_used: list[str]
    tex_fonts_leaked: list[str]
    tables_count: int
    media_count: int
    omml_equations_count: int
    body_alignments: dict[str, int] = field(default_factory=dict)
    issues: list[str] = field(default_factory=list)


def verify_docx(docx_path: str | Path, pdf_path: str | Path | None = None) -> VerificationReport:
    """Verify OOXML schema compliance, fonts, pages, and line-number alignment."""
    docx_p = Path(docx_path)
    issues: list[str] = []

    with zipfile.ZipFile(docx_p) as z:
        names = z.namelist()
        doc_xml = z.read("word/document.xml")
        settings_xml = z.read("word/settings.xml") if "word/settings.xml" in names else b""

    root = etree.fromstring(doc_xml)

    # Line numbering check
    ln_els = root.xpath("//w:sectPr/w:lnNumType", namespaces=_NS)
    has_ln = len(ln_els) > 0
    ln_starts_at_one = True
    if has_ln:
        start_val = ln_els[0].get(f"{_W}start")
        if start_val is not None and start_val != "0":
            ln_starts_at_one = False
            issues.append(f"lnNumType has w:start={start_val!r} (0-based in Word; omit or set '0' to start at 1)")

    # Check doNotExpandShiftReturn
    if settings_xml:
        st_root = etree.fromstring(settings_xml)
        if st_root.xpath("//w:doNotExpandShiftReturn", namespaces=_NS):
            issues.append("word/settings.xml has doNotExpandShiftReturn enabled (breaks Shift+Enter justification)")

    # OOXML schema child order checks
    ppr_bad = 0
    for pPr in root.xpath("//w:pPr", namespaces=_NS):
        idxs = [PPR_ORDER.index(c.tag.split("}")[-1]) for c in pPr if c.tag.split("}")[-1] in PPR_ORDER]
        if idxs != sorted(idxs):
            ppr_bad += 1
    if ppr_bad:
        issues.append(f"{ppr_bad} <w:pPr> elements violate ECMA-376 child ordering")

    rpr_bad = 0
    for rPr in root.xpath("//w:rPr", namespaces=_NS):
        idxs = [RPR_ORDER.index(c.tag.split("}")[-1]) for c in rPr if c.tag.split("}")[-1] in RPR_ORDER]
        if idxs != sorted(idxs):
            rpr_bad += 1
    if rpr_bad:
        issues.append(f"{rpr_bad} <w:rPr> elements violate ECMA-376 child ordering")

    # Pages & visual numbered lines
    pbs = root.xpath("//w:pageBreakBefore", namespaces=_NS)
    docx_pages = len(pbs) + 1

    body_paras = root.xpath("/w:document/w:body/w:p", namespaces=_NS)
    visual_lines = 0
    jc_counts: dict[str, int] = {}
    for p in body_paras:
        if p.xpath("./w:pPr/w:suppressLineNumbers", namespaces=_NS):
            continue
        brs = p.xpath(".//w:br", namespaces=_NS)
        visual_lines += 1 + len(brs)
        jc = p.find(f"{_W}pPr/{_W}jc")
        val = jc.get(f"{_W}val") if jc is not None else "default"
        jc_counts[val] = jc_counts.get(val, 0) + 1

    # Fonts audit
    fonts_used = sorted(set(root.xpath("//w:rFonts/@w:ascii", namespaces=_NS)))
    tex_leaked = [f for f in fonts_used if any(frag in f.lower() for frag in _FORBIDDEN_TEX_FONT_FRAGMENTS)]
    if tex_leaked:
        issues.append(f"Unmapped TeX fonts leaked into DOCX: {tex_leaked}")

    tables_count = len(root.xpath("/w:document/w:body/w:tbl", namespaces=_NS))
    media_count = sum(1 for n in names if n.startswith("word/media/"))
    omml_count = len(root.xpath("//m:oMathPara", namespaces=_NS))

    # Compare against source PDF if provided
    pdf_pages: int | None = None
    pdf_lns: int | None = None
    if pdf_path is not None:
        pdf = fitz.open(str(pdf_path))
        pdf_pages = len(pdf)
        layout = analyze_document(pdf)
        pdf_lns = layout.total_pdf_line_numbers if layout.has_line_numbers else None
        if docx_pages != pdf_pages:
            issues.append(f"Page count mismatch: DOCX has {docx_pages}, PDF has {pdf_pages}")
        if pdf_lns is not None and has_ln and visual_lines != pdf_lns:
            issues.append(f"Line count mismatch: DOCX has {visual_lines} visual numbered lines, PDF has {pdf_lns}")

    return VerificationReport(
        ok=(len(issues) == 0),
        docx_pages=docx_pages,
        pdf_pages=pdf_pages,
        visual_numbered_lines=visual_lines,
        pdf_line_numbers=pdf_lns,
        has_line_numbering=has_ln,
        line_numbering_starts_at_one=ln_starts_at_one,
        ppr_order_violations=ppr_bad,
        rpr_order_violations=rpr_bad,
        fonts_used=fonts_used,
        tex_fonts_leaked=tex_leaked,
        tables_count=tables_count,
        media_count=media_count,
        omml_equations_count=omml_count,
        body_alignments=jc_counts,
        issues=issues,
    )
