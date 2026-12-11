"""Canonical ECMA-376 OOXML helpers for Microsoft Word compatibility."""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from .fonts import RunSegment

# Canonical ECMA-376 child element order for CT_PPr and CT_RPr
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
]

RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign",
]


def insert_ordered(parent, child, order_list: list[str]) -> None:
    """Insert child element into parent respecting canonical OOXML element sequence."""
    tag_local = child.tag.split("}")[-1]
    target_idx = order_list.index(tag_local) if tag_local in order_list else len(order_list)
    for idx, existing in enumerate(list(parent)):
        ex_local = existing.tag.split("}")[-1]
        ex_idx = order_list.index(ex_local) if ex_local in order_list else len(order_list)
        if ex_idx > target_idx:
            parent.insert(idx, child)
            return
    parent.append(child)


def suppress_line_numbers(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:suppressLineNumbers")) is None:
        insert_ordered(pPr, OxmlElement("w:suppressLineNumbers"), PPR_ORDER)


def set_page_break_before(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:pageBreakBefore")) is None:
        insert_ordered(pPr, OxmlElement("w:pageBreakBefore"), PPR_ORDER)


def set_run_tracking(run, spacing_twips: int = 0, w_scale_pct: int = 100) -> None:
    rPr = run._r.get_or_add_rPr()
    if spacing_twips != 0:
        for old in rPr.findall(qn("w:spacing")):
            rPr.remove(old)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(spacing_twips))
        insert_ordered(rPr, sp, RPR_ORDER)
    if w_scale_pct != 100:
        for old in rPr.findall(qn("w:w")):
            rPr.remove(old)
        w = OxmlElement("w:w")
        w.set(qn("w:val"), str(w_scale_pct))
        insert_ordered(rPr, w, RPR_ORDER)


def apply_run_font(
    run,
    font_name: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    sup: bool = False,
    sub: bool = False,
    spacing_twips: int = 0,
    w_scale_pct: int = 100,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    if sup:
        run.font.superscript = True
    if sub:
        run.font.subscript = True
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        insert_ordered(rPr, rFonts, RPR_ORDER)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    if spacing_twips != 0 or w_scale_pct != 100:
        set_run_tracking(run, spacing_twips=spacing_twips, w_scale_pct=w_scale_pct)


def add_formatted_runs(
    paragraph,
    segments: list[RunSegment],
    font_size_pt: float,
    spacing_twips: int = 0,
    w_scale_pct: int = 100,
) -> None:
    for text, fname, bold, italic, sup, sub in segments:
        if not text:
            continue
        r = paragraph.add_run(text)
        apply_run_font(
            r, fname, font_size_pt, bold, italic,
            sup=sup, sub=sub, spacing_twips=spacing_twips, w_scale_pct=w_scale_pct,
        )


def configure_document(
    doc: Document,
    *,
    page_w_pt: float,
    page_h_pt: float,
    margin_l_pt: float,
    margin_r_pt: float,
    margin_t_pt: float,
    margin_b_pt: float,
    right_align_ind_pt: float,
    body_font: str = "Times New Roman",
    body_size_pt: float = 12.0,
    h1_size_pt: float = 17.2,
    h2_size_pt: float = 14.3,
    enable_line_numbers: bool = False,
    line_number_restart: str = "continuous",
    line_number_distance_twips: int = 220,
    line_number_size_pt: float = 11.0,
    line_number_bold: bool = True,
    enable_footer_page_numbers: bool = True,
) -> None:
    """Configure A4/Letter geometry, styles, 1-based line numbers, footer PAGE field, and compat settings."""
    sec = doc.sections[0]
    sec.page_width = Pt(page_w_pt)
    sec.page_height = Pt(page_h_pt)
    sec.left_margin = Pt(margin_l_pt)
    sec.right_margin = Pt(margin_r_pt)
    sec.top_margin = Pt(margin_t_pt)
    sec.bottom_margin = Pt(margin_b_pt)
    sec.footer_distance = Pt(20.0)
    sec.header_distance = Pt(18.0)

    # Line numbering: omit w:start per [MS-OE376] 2.6.8 (0-based lines-to-skip) so numbering starts at 1
    sectPr = sec._sectPr
    for old in sectPr.findall(qn("w:lnNumType")):
        sectPr.remove(old)
    if enable_line_numbers:
        ln = OxmlElement("w:lnNumType")
        ln.set(qn("w:countBy"), "1")
        ln.set(qn("w:distance"), str(max(120, line_number_distance_twips)))
        ln.set(qn("w:restart"), line_number_restart)
        sectPr.append(ln)

    # Ensure Word justifies lines before Shift+Enter (<w:br/>) inside <w:jc w:val="both"/> paragraphs
    settings_el = doc.settings._element
    compat = settings_el.find(qn("w:compat"))
    if compat is not None:
        for old_dn in compat.findall(qn("w:doNotExpandShiftReturn")):
            compat.remove(old_dn)

    # Normal style
    normal = doc.styles["Normal"]
    normal.font.name = body_font
    normal.font.size = Pt(body_size_pt)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    rPr_n = normal._element.get_or_add_rPr()
    rFonts_n = rPr_n.find(qn("w:rFonts"))
    if rFonts_n is None:
        rFonts_n = OxmlElement("w:rFonts")
        insert_ordered(rPr_n, rFonts_n, RPR_ORDER)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts_n.set(qn(attr), body_font)

    # Heading 1 & Heading 2 styles
    for hname, hsz in [("Heading 1", h1_size_pt), ("Heading 2", h2_size_pt)]:
        hst = doc.styles[hname]
        hst.font.name = body_font
        hst.font.size = Pt(hsz)
        hst.font.bold = True
        hst.font.color.rgb = RGBColor(0, 0, 0)
        hst.paragraph_format.space_before = Pt(0)
        hst.paragraph_format.space_after = Pt(0)
        hst.paragraph_format.keep_with_next = False
        hst.paragraph_format.keep_together = False

    # LineNumber character style
    if enable_line_numbers:
        styles_el = doc.styles._element
        for el in [s for s in styles_el.findall(qn("w:style")) if s.get(qn("w:styleId")) == "LineNumber"]:
            styles_el.remove(el)
        sz_half = int(round(line_number_size_pt * 2))
        b_tag = "<w:b/>" if line_number_bold else ""
        ln_style = parse_xml(
            f'<w:style {nsdecls("w")} w:type="character" w:styleId="LineNumber">'
            f'  <w:name w:val="line number"/>'
            f'  <w:basedOn w:val="DefaultParagraphFont"/>'
            f'  <w:rPr>'
            f'    <w:rFonts w:ascii="{body_font}" w:hAnsi="{body_font}" w:cs="{body_font}"/>'
            f'    {b_tag}'
            f'    <w:color w:val="000000"/>'
            f'    <w:sz w:val="{sz_half}"/>'
            f'    <w:szCs w:val="{sz_half}"/>'
            f'  </w:rPr>'
            f'</w:style>'
        )
        styles_el.append(ln_style)

    # Footer centered PAGE field
    if enable_footer_page_numbers:
        footer = sec.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if right_align_ind_pt > 0:
            fp.paragraph_format.right_indent = Pt(right_align_ind_pt)
        suppress_line_numbers(fp)
        sz_half = int(round(body_size_pt * 2))
        fld = parse_xml(
            f'<w:fldSimple {nsdecls("w")} w:instr="PAGE">'
            f'  <w:r><w:rPr>'
            f'    <w:rFonts w:ascii="{body_font}" w:hAnsi="{body_font}" w:cs="{body_font}"/>'
            f'    <w:color w:val="000000"/>'
            f'    <w:sz w:val="{sz_half}"/><w:szCs w:val="{sz_half}"/>'
            f'  </w:rPr><w:t>1</w:t></w:r>'
            f'</w:fldSimple>'
        )
        fp._p.append(fld)


def set_cell_margins(cell, top: int = 20, bottom: int = 20, left: int = 35, right: int = 35) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    parts = []
    for side, spec in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        if spec is None:
            parts.append(f'<w:{side} w:val="none" w:sz="0" w:space="0" w:color="auto"/>')
        else:
            sz, color = spec
            parts.append(f'<w:{side} w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>')
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}>{"".join(parts)}</w:tcBorders>')
    tcPr.append(tcBorders)


def set_table_borderless(table) -> None:
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(tblBorders)


def set_table_width_and_indent(table, total_pt: float, left_indent_pt: float = 0.0) -> None:
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(round(total_pt * 20))))
    tblW.set(qn("w:type"), "dxa")
    for old_ind in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(old_ind)
    if left_indent_pt > 0:
        tblInd = OxmlElement("w:tblInd")
        tblInd.set(qn("w:w"), str(int(round(left_indent_pt * 20))))
        tblInd.set(qn("w:type"), "dxa")
        tblPr.append(tblInd)
    for old_lay in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old_lay)
    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    tblPr.append(tblLayout)


def add_suppressed_anchor(doc: Document, page_break: bool = False):
    """Insert a 1pt line-number-suppressed anchor paragraph (used before full-page tables)."""
    p = doc.add_paragraph()
    if page_break:
        set_page_break_before(p)
    suppress_line_numbers(p)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(1)
    r = p.add_run("")
    r.font.size = Pt(1)
    return p
