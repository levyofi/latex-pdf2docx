"""Core PDF-to-DOCX reconstruction engine."""

from __future__ import annotations

import copy
import io
import re
from dataclasses import dataclass, field
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Pt

from .analyzer import (
    CaptionBlock,
    DocumentLayout,
    EquationBlock,
    FigureBlock,
    ParagraphBlock,
    TableBlock,
    analyze_document,
    analyze_page,
)
from .equations import extract_omml_equations_from_tex
from .fonts import FontMetrics, RunSegment
from .ooxml import (
    add_formatted_runs,
    add_suppressed_anchor,
    apply_run_font,
    configure_document,
    set_cell_borders,
    set_cell_margins,
    set_page_break_before,
    set_table_borderless,
    set_table_width_and_indent,
    suppress_line_numbers,
)


@dataclass
class ConversionConfig:
    body_font: str = "Times New Roman"
    dpi: int = 300
    tex_path: Path | None = None
    pandoc_bin: str | None = None
    disable_line_numbers: bool = False
    right_margin_buffer_pt: float = 10.7  # Extra invisible right buffer to prevent CoreText wrapping


@dataclass
class ConversionReport:
    pdf_path: Path
    docx_path: Path
    pages: int
    pdf_line_numbers: int
    emitted_visual_lines: int
    grouped_paragraphs: int
    tables_count: int
    figures_count: int
    equations_omml: int
    equations_raster: int
    alignment_counts: dict[str, int] = field(default_factory=dict)
    min_line_clearance_pt: float = 0.0
    max_page_budget_pt: float = 0.0
    usable_height_pt: float = 0.0


def _emit_space_justified_line(
    p,
    runs: list[RunSegment],
    sz: float,
    target_fill_w: float,
    max_safe_w: float,
    metrics: FontMetrics,
) -> float:
    """Justify a mid-paragraph page-end line by expanding only inter-word space runs."""
    measured_w = metrics.measure_segments_pt(runs, sz)
    n_spaces = "".join(r[0] for r in runs).count(" ")

    if measured_w < target_fill_w and n_spaces >= 2:
        extra_pt = min(target_fill_w - measured_w, n_spaces * 3.5)
        sp_twips = int(round((extra_pt / n_spaces) * 20.0))
        est_after = measured_w + n_spaces * (sp_twips / 20.0)
        for text, fname, bold, italic, sup, sub in runs:
            for chunk in re.findall(r" +|[^ ]+", text):
                r = p.add_run(chunk)
                tw = sp_twips if chunk.startswith(" ") else 0
                apply_run_font(r, fname, sz, bold, italic, sup=sup, sub=sub, spacing_twips=tw)
        return est_after

    spacing_twips = 0
    w_scale = 100
    est_after = measured_w
    if measured_w > max_safe_w:
        total_chars = sum(len(r[0]) for r in runs)
        if total_chars > 0:
            needed_shrink = (measured_w - max_safe_w) + 1.0
            spacing_twips = max(-6, -int((needed_shrink * 20.0) / total_chars + 0.99))
            est_after = measured_w + (spacing_twips / 20.0) * total_chars
            if est_after > max_safe_w:
                w_scale = max(90, int((max_safe_w / est_after) * 100) - 1)
                est_after = (measured_w * w_scale / 100.0) + (spacing_twips / 20.0) * total_chars
    add_formatted_runs(p, runs, sz, spacing_twips=spacing_twips, w_scale_pct=w_scale)
    return est_after


def _emit_paragraph_block(
    doc: Document,
    pblk: ParagraphBlock,
    sb_pt: float,
    ls_pt: float,
    need_pb: bool,
    word_usable_w: float,
    metrics: FontMetrics,
) -> float:
    p = doc.add_paragraph(style=pblk.style_name)
    if need_pb:
        set_page_break_before(p)

    p.paragraph_format.space_before = Pt(round(max(0.0, sb_pt), 2))
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(round(ls_pt, 2))
    p.alignment = pblk.alignment

    if pblk.right_indent_pt > 0:
        p.paragraph_format.right_indent = Pt(round(pblk.right_indent_pt, 2))
    if pblk.left_indent_pt > 0.5:
        p.paragraph_format.left_indent = Pt(round(pblk.left_indent_pt, 2))
    if abs(pblk.first_line_indent_pt) > 0.5:
        p.paragraph_format.first_line_indent = Pt(round(pblk.first_line_indent_pt, 2))

    sz = pblk.font_sz
    word_col_w = word_usable_w - pblk.right_indent_pt
    min_clearance = 999.0

    for li, m in enumerate(pblk.lines):
        is_last = (li == len(pblk.lines) - 1)
        if li == 0:
            line_l_ind = max(0.0, pblk.left_indent_pt + pblk.first_line_indent_pt)
        else:
            line_l_ind = max(0.0, pblk.left_indent_pt)

        line_avail = word_col_w - line_l_ind
        max_safe_w = line_avail - 15.5

        if is_last and m.is_flush_r and pblk.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            target_fill = line_avail - 10.5
            est_after = _emit_space_justified_line(p, m.runs, sz, target_fill, max_safe_w, metrics)
            min_clearance = min(min_clearance, line_avail - est_after)
        else:
            measured_w = metrics.measure_segments_pt(m.runs, sz)
            spacing_twips = 0
            w_scale = 100
            est_after = measured_w
            if measured_w > max_safe_w:
                total_chars = sum(len(r[0]) for r in m.runs)
                if total_chars > 0:
                    needed_shrink = (measured_w - max_safe_w) + 1.0
                    spacing_twips = max(-6, -int((needed_shrink * 20.0) / total_chars + 0.99))
                    est_after = measured_w + (spacing_twips / 20.0) * total_chars
                    if est_after > max_safe_w:
                        w_scale = max(90, int((max_safe_w / est_after) * 100) - 1)
                        est_after = (measured_w * w_scale / 100.0) + (spacing_twips / 20.0) * total_chars
            add_formatted_runs(p, m.runs, sz, spacing_twips=spacing_twips, w_scale_pct=w_scale)
            min_clearance = min(min_clearance, line_avail - est_after)

        if not is_last:
            p.add_run().add_break()

    return min_clearance


def _emit_caption(
    doc: Document,
    cap: CaptionBlock,
    col_w_pt: float,
    space_before_pt: float,
    space_after_pt: float,
    right_indent_pt: float,
    metrics: FontMetrics,
    page_break: bool = False,
) -> float:
    font_sz = round(cap.font_size_pt + 0.1, 1) if abs(cap.font_size_pt - 10.9) < 0.2 else cap.font_size_pt
    tw, n_lines = metrics.choose_caption_tracking(cap.segments, font_sz, col_w_pt, target_lines=cap.line_count)
    p = doc.add_paragraph()
    if page_break:
        set_page_break_before(p)
    suppress_line_numbers(p)
    p.alignment = cap.alignment
    p.paragraph_format.space_before = Pt(round(max(0.0, space_before_pt), 2))
    p.paragraph_format.space_after = Pt(round(max(0.0, space_after_pt), 2))
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(round(cap.line_spacing_pt, 2))
    if right_indent_pt > 0:
        p.paragraph_format.right_indent = Pt(round(right_indent_pt, 2))
    add_formatted_runs(p, cap.segments, font_sz, spacing_twips=tw)
    return space_before_pt + n_lines * cap.line_spacing_pt + space_after_pt


def _emit_figure_block(
    doc: Document,
    fblk: FigureBlock,
    layout: DocumentLayout,
    margin_t: float,
    right_align_ind: float,
    need_pb: bool,
    is_first_on_page: bool,
    metrics: FontMetrics,
) -> float:
    if fblk.side_by_side and fblk.caption is not None:
        add_suppressed_anchor(doc, page_break=need_pb)
        tbl = doc.add_table(rows=1, cols=2)
        set_table_borderless(tbl)
        set_table_width_and_indent(tbl, layout.body_text_w, left_indent_pt=0.0)
        gap_pt = 20.0
        w_img_col = min(layout.body_text_w * 0.68, fblk.img_w_pt + gap_pt * 0.5)
        w_cap_col = layout.body_text_w - w_img_col
        c_img, c_cap = (tbl.rows[0].cells[0], tbl.rows[0].cells[1]) if fblk.caption_on_right else (tbl.rows[0].cells[1], tbl.rows[0].cells[0])
        c_img.width = Pt(w_img_col)
        c_cap.width = Pt(w_cap_col)
        set_cell_margins(c_img, top=0, bottom=0, left=0, right=180 if fblk.caption_on_right else 0)
        set_cell_margins(c_cap, top=0, bottom=0, left=200 if fblk.caption_on_right else 0, right=0)

        p_img = c_img.paragraphs[0]
        suppress_line_numbers(p_img)
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_top_sb = max(0.0, fblk.img_y0 - margin_t - 12.0) if is_first_on_page else 12.0
        p_img.paragraph_format.space_before = Pt(round(img_top_sb, 1))
        p_img.paragraph_format.space_after = Pt(0)
        draw_w = min(fblk.img_w_pt, w_img_col - 10.0)
        draw_h = fblk.img_h_pt * (draw_w / fblk.img_w_pt)
        p_img.add_run().add_picture(io.BytesIO(fblk.img_bytes), width=Pt(draw_w), height=Pt(draw_h))

        cap = fblk.caption
        cap_font_sz = round(cap.font_size_pt + 0.1, 1) if abs(cap.font_size_pt - 10.9) < 0.2 else cap.font_size_pt
        tw, n_lines = metrics.choose_caption_tracking(cap.segments, cap_font_sz, w_cap_col - 10.0, target_lines=cap.line_count)
        p_cap = c_cap.paragraphs[0]
        suppress_line_numbers(p_cap)
        p_cap.alignment = cap.alignment
        cap_top_sb = max(0.0, cap.y0 - margin_t - 18.0) if is_first_on_page else 0.0
        p_cap.paragraph_format.space_before = Pt(round(cap_top_sb, 1))
        p_cap.paragraph_format.space_after = Pt(0)
        p_cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_cap.paragraph_format.line_spacing = Pt(round(cap.line_spacing_pt, 2))
        add_formatted_runs(p_cap, cap.segments, cap_font_sz, spacing_twips=tw)
        return max(img_top_sb + draw_h, cap_top_sb + n_lines * cap.line_spacing_pt)

    # Stacked figure + optional caption below
    p_img = doc.add_paragraph()
    if need_pb:
        set_page_break_before(p_img)
    suppress_line_numbers(p_img)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.right_indent = Pt(right_align_ind)
    img_sb = max(4.0, fblk.img_y0 - margin_t - 8.0) if (is_first_on_page and fblk.img_y0 > margin_t + 30.0) else 6.0
    p_img.paragraph_format.space_before = Pt(round(img_sb, 1))
    p_img.paragraph_format.space_after = Pt(0)
    draw_w = min(fblk.img_w_pt, layout.body_text_w)
    draw_h = fblk.img_h_pt * (draw_w / fblk.img_w_pt)
    p_img.add_run().add_picture(io.BytesIO(fblk.img_bytes), width=Pt(draw_w), height=Pt(draw_h))

    est_h = img_sb + draw_h
    if fblk.caption is not None:
        cap_sb = 6.0 if fblk.caption.line_spacing_pt >= 20.0 else 10.0
        est_h += _emit_caption(
            doc, fblk.caption, layout.body_text_w,
            space_before_pt=cap_sb, space_after_pt=8.0,
            right_indent_pt=right_align_ind, metrics=metrics,
        )
    return est_h


def _emit_table_block(
    doc: Document,
    tblk: TableBlock,
    layout: DocumentLayout,
    right_align_ind: float,
    need_pb: bool,
    metrics: FontMetrics,
) -> float:
    est_h = 0.0
    if tblk.caption is not None:
        est_h += _emit_caption(
            doc, tblk.caption, layout.body_text_w,
            space_before_pt=8.0, space_after_pt=8.0,
            right_indent_pt=right_align_ind, metrics=metrics,
            page_break=need_pb,
        )
        need_pb = False
    elif need_pb:
        add_suppressed_anchor(doc, page_break=True)

    # Slightly expand narrow columns by ~2.5% (capped at body_text_w) so Word cell margins never add extra wraps
    raw_total = sum(tblk.col_widths_pt)
    scale = min(1.028, layout.body_text_w / max(raw_total, 1.0))
    col_widths = [round(w * scale, 1) for w in tblk.col_widths_pt]
    total_w = sum(col_widths)
    left_ind = max(0.0, (layout.page_w - total_w) / 2.0 - layout.margin_l)

    font_sz = round(tblk.font_size_pt + 0.1, 1) if abs(tblk.font_size_pt - 10.9) < 0.2 else tblk.font_size_pt
    ls_pt = max(font_sz * 1.15, tblk.line_spacing_pt - 0.2)
    pad_v = tblk.row_pad_v_twips
    pad_h = 30

    tbl = doc.add_table(rows=len(tblk.rows), cols=len(col_widths))
    set_table_borderless(tbl)
    set_table_width_and_indent(tbl, total_w, left_indent_pt=left_ind)

    total_visual_lines = 0
    for ri, row in enumerate(tblk.rows):
        is_last = (ri == len(tblk.rows) - 1)
        if row.kind == "section":
            c0 = tbl.rows[ri].cells[0]
            c0.merge(tbl.rows[ri].cells[len(col_widths) - 1])
            c0.width = Pt(total_w)
            set_cell_margins(c0, top=pad_v, bottom=pad_v, left=pad_h, right=pad_h)
            set_cell_borders(c0, top=(6, "000000"), bottom=(6, "000000"))
            p = c0.paragraphs[0]
            suppress_line_numbers(p)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p.paragraph_format.line_spacing = Pt(round(ls_pt, 2))
            add_formatted_runs(p, row.cells[0], font_sz)
            total_visual_lines += 1
        else:
            top_b = (8, "000000") if row.kind == "header" else None
            bot_b = (8, "000000") if (row.kind == "header" or is_last) else None
            row_max_l = 1
            for ci in range(len(col_widths)):
                cell = tbl.rows[ri].cells[ci]
                cell.width = Pt(col_widths[ci])
                set_cell_margins(cell, top=pad_v, bottom=pad_v, left=pad_h, right=pad_h)
                set_cell_borders(cell, top=top_b, bottom=bot_b)
                p = cell.paragraphs[0]
                suppress_line_numbers(p)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                p.paragraph_format.line_spacing = Pt(round(ls_pt, 2))
                segs = row.cells[ci] if ci < len(row.cells) else []
                add_formatted_runs(p, segs, font_sz)
                if segs:
                    row_max_l = max(row_max_l, metrics.estimate_wrapped_lines(segs, font_sz, col_widths[ci] - 3.0))
            total_visual_lines += row_max_l

    est_h += total_visual_lines * ls_pt + len(tblk.rows) * (2.0 * pad_v / 20.0) + 6.0
    return est_h


def _emit_equation_block(
    doc: Document,
    eblk: EquationBlock,
    layout: DocumentLayout,
    omml_el,
    need_pb: bool,
) -> float:
    if need_pb:
        add_suppressed_anchor(doc, page_break=True)

    tbl = doc.add_table(rows=1, cols=2)
    set_table_borderless(tbl)
    set_table_width_and_indent(tbl, layout.body_text_w, left_indent_pt=0.0)
    w_tag = 44.0 if eblk.tag else 4.0
    w_eq = layout.body_text_w - w_tag
    for ci, w_pt in enumerate([w_eq, w_tag]):
        cell = tbl.rows[0].cells[ci]
        cell.width = Pt(w_pt)
        set_cell_margins(cell, top=16, bottom=16, left=0, right=0)

    c0 = tbl.rows[0].cells[0]
    p0 = c0.paragraphs[0]
    suppress_line_numbers(p0)
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(4)
    p0.paragraph_format.space_after = Pt(4)
    if omml_el is not None:
        p0._p.append(copy.deepcopy(omml_el))
    else:
        eq_w = min(eblk.x1 - eblk.x0 + 6.0, w_eq - 8.0)
        eq_h = (eblk.y1 - eblk.y0 + 6.0) * (eq_w / max(1.0, eblk.x1 - eblk.x0 + 6.0))
        p0.add_run().add_picture(io.BytesIO(eblk.fallback_png), width=Pt(eq_w), height=Pt(eq_h))

    c1 = tbl.rows[0].cells[1]
    p1 = c1.paragraphs[0]
    suppress_line_numbers(p1)
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(4)
    p1.paragraph_format.space_after = Pt(4)
    if eblk.tag:
        r = p1.add_run(eblk.tag)
        apply_run_font(r, "Times New Roman", layout.body_size_pt, False, False)

    return max(36.0, (eblk.y1 - eblk.y0) + 12.0)


def convert_pdf_to_docx(
    pdf_path: str | Path,
    docx_path: str | Path,
    config: ConversionConfig | None = None,
) -> ConversionReport:
    """Convert a LaTeX-compiled PDF into an exact-layout DOCX preserving pages, line numbers,
    fonts, alignments, captions, tables, figures, and optional native Word OMML equations."""
    cfg = config or ConversionConfig()
    pdf_p = Path(pdf_path)
    docx_p = Path(docx_path)

    pdf = fitz.open(str(pdf_p))
    metrics = FontMetrics(body_font=cfg.body_font)
    layout = analyze_document(pdf, disable_line_numbers=cfg.disable_line_numbers)

    # Extract native OMML display equations if companion .tex was supplied
    omml_queue = (
        extract_omml_equations_from_tex(Path(cfg.tex_path), pandoc_bin=cfg.pandoc_bin)
        if cfg.tex_path is not None
        else []
    )
    omml_idx = 0

    margin_r_natural = max(20.0, layout.page_w - layout.right_edge)
    right_buf = min(cfg.right_margin_buffer_pt, max(0.0, margin_r_natural - 24.0))
    margin_r_word = margin_r_natural - right_buf
    margin_t = 48.0
    margin_b = 42.0
    word_usable_w = layout.page_w - layout.margin_l - margin_r_word
    usable_h = layout.page_h - margin_t - margin_b
    max_page_budget = usable_h - 19.5

    doc = Document()
    configure_document(
        doc,
        page_w_pt=layout.page_w,
        page_h_pt=layout.page_h,
        margin_l_pt=layout.margin_l,
        margin_r_pt=margin_r_word,
        margin_t_pt=margin_t,
        margin_b_pt=margin_b,
        right_align_ind_pt=right_buf,
        body_font=cfg.body_font,
        body_size_pt=layout.body_size_pt,
        h1_size_pt=layout.h1_size_pt,
        h2_size_pt=layout.h2_size_pt,
        enable_line_numbers=layout.has_line_numbers,
        line_number_restart=layout.line_number_restart,
        line_number_distance_twips=layout.line_number_distance_twips,
        line_number_size_pt=layout.line_number_size_pt,
        line_number_bold=layout.line_number_bold,
        enable_footer_page_numbers=layout.has_footer_page_numbers,
    )

    emitted_visual_lines = 0
    grouped_paragraphs = 0
    tables_count = 0
    figures_count = 0
    equations_omml = 0
    equations_raster = 0
    align_counts = {"JUSTIFY": 0, "CENTER": 0, "LEFT": 0}
    min_clearance = 999.0
    max_page_budget_used = 0.0

    for pno in range(len(pdf)):
        analysis = analyze_page(
            pdf[pno], pdf, pno, layout,
            body_font=cfg.body_font,
            right_align_ind_pt=right_buf,
            dpi=cfg.dpi,
        )
        need_pb = (pno > 0)
        blocks = analysis.blocks
        if not blocks:
            add_suppressed_anchor(doc, page_break=need_pb)
            continue

        # Precompute vertical heights & paragraph spacing so each page stays strictly <= max_page_budget
        para_sb: dict[int, float] = {}
        para_ls: dict[int, float] = {}
        est_non_para_h = 0.0
        prev_y = margin_t

        for bi, blk in enumerate(blocks):
            if isinstance(blk, ParagraphBlock):
                ls = blk.line_spacing_pt
                if bi == 0:
                    sb = max(0.0, blk.y0 - margin_t - max(0.0, ls - blk.font_sz))
                else:
                    gap = max(0.0, blk.y0 - prev_y)
                    sb = max(0.0, gap - ls)
                para_sb[bi] = sb
                para_ls[bi] = ls
                prev_y = blk.lines[-1].y0
            elif isinstance(blk, FigureBlock):
                if blk.side_by_side and blk.caption:
                    est_non_para_h += max(blk.img_h_pt, blk.caption.line_count * blk.caption.line_spacing_pt) + 30.0
                else:
                    est_non_para_h += blk.img_h_pt + 14.0
                    if blk.caption:
                        est_non_para_h += blk.caption.line_count * blk.caption.line_spacing_pt + 14.0
                prev_y = blk.y1
            elif isinstance(blk, TableBlock):
                est_non_para_h += max(60.0, blk.y1 - blk.y0)
                prev_y = blk.y1
            elif isinstance(blk, EquationBlock):
                est_non_para_h += max(36.0, (blk.y1 - blk.y0) + 12.0)
                prev_y = blk.y1

        para_indices = [bi for bi, b in enumerate(blocks) if isinstance(b, ParagraphBlock)]
        paras_h = sum(para_sb[i] + len(blocks[i].lines) * para_ls[i] for i in para_indices)  # type: ignore[union-attr]
        total_est = est_non_para_h + paras_h

        if total_est > max_page_budget and para_indices:
            excess = total_est - max_page_budget
            tot_sb = sum(para_sb[i] for i in para_indices)
            if tot_sb > 0:
                sc = max(0.0, (tot_sb - excess) / tot_sb)
                for i in para_indices:
                    para_sb[i] *= sc
            paras_h = sum(para_sb[i] + len(blocks[i].lines) * para_ls[i] for i in para_indices)  # type: ignore[union-attr]
            total_est = est_non_para_h + paras_h
            if total_est > max_page_budget:
                excess = total_est - max_page_budget
                tot_l = sum(len(blocks[i].lines) for i in para_indices)  # type: ignore[union-attr]
                delta = (excess / max(1, tot_l)) + 0.05
                for i in para_indices:
                    para_ls[i] = max(layout.body_size_pt * 1.15, para_ls[i] - delta)

        actual_page_h = 0.0
        for bi, blk in enumerate(blocks):
            is_first = (bi == 0)
            if isinstance(blk, ParagraphBlock):
                cl = _emit_paragraph_block(
                    doc, blk, para_sb[bi], para_ls[bi], need_pb, word_usable_w, metrics
                )
                need_pb = False
                min_clearance = min(min_clearance, cl)
                emitted_visual_lines += len(blk.lines)
                grouped_paragraphs += 1
                if blk.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                    align_counts["JUSTIFY"] += 1
                elif blk.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                    align_counts["CENTER"] += 1
                else:
                    align_counts["LEFT"] += 1
                actual_page_h += para_sb[bi] + len(blk.lines) * para_ls[bi]
            elif isinstance(blk, FigureBlock):
                actual_page_h += _emit_figure_block(
                    doc, blk, layout, margin_t, right_buf, need_pb, is_first, metrics
                )
                need_pb = False
                figures_count += 1
            elif isinstance(blk, TableBlock):
                actual_page_h += _emit_table_block(
                    doc, blk, layout, right_buf, need_pb, metrics
                )
                need_pb = False
                tables_count += 1
            elif isinstance(blk, EquationBlock):
                omml_el = None
                if omml_idx < len(omml_queue):
                    omml_el = omml_queue[omml_idx]
                    omml_idx += 1
                    equations_omml += 1
                else:
                    equations_raster += 1
                actual_page_h += _emit_equation_block(doc, blk, layout, omml_el, need_pb)
                need_pb = False

        max_page_budget_used = max(max_page_budget_used, actual_page_h)

    docx_p.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_p))

    return ConversionReport(
        pdf_path=pdf_p,
        docx_path=docx_p,
        pages=len(pdf),
        pdf_line_numbers=layout.total_pdf_line_numbers,
        emitted_visual_lines=emitted_visual_lines,
        grouped_paragraphs=grouped_paragraphs,
        tables_count=tables_count,
        figures_count=figures_count,
        equations_omml=equations_omml,
        equations_raster=equations_raster,
        alignment_counts=align_counts,
        min_line_clearance_pt=round(min_clearance, 1) if min_clearance < 900 else 0.0,
        max_page_budget_pt=round(max_page_budget_used, 1),
        usable_height_pt=round(usable_h, 1),
    )
