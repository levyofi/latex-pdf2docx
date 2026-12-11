"""Automatic geometric and typographic analysis of LaTeX-compiled PDFs.

Detects page dimensions, margins, fonts, line numbers (lineno), footer page numbers,
horizontal-rule tables (booktabs/hline/longtable), raster & vector figures, stacked &
side-by-side captions (with alignment and exact line spacing), display equations, and
multi-line body paragraphs with indents and alignment—without document-specific hardcoding.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .fonts import (
    RunSegment,
    is_math_font,
    map_pdf_font,
    merge_adjacent_segments,
    normalize_pdf_text,
)

_CAPTION_FIG_RE = re.compile(r"^(?:Figure|Fig\.?)\s+[A-Za-z0-9]+(?:\.[A-Za-z0-9]+)?[:.]")
_CAPTION_TBL_RE = re.compile(r"^(?:Table|Tab\.?)\s+[A-Za-z0-9]+(?:\.[A-Za-z0-9]+)?[:.]")
_EQ_TAG_RE = re.compile(r"^\([A-Za-z0-9]+(?:[.\-][A-Za-z0-9]+)?\)$")


@dataclass
class DocumentLayout:
    page_w: float
    page_h: float
    margin_l: float
    right_edge: float
    body_text_w: float
    body_size_pt: float
    h1_size_pt: float
    h2_size_pt: float
    body_pitch_pt: float
    has_line_numbers: bool
    line_number_restart: str  # "continuous" or "newPage"
    line_number_x_cutoff: float
    line_number_size_pt: float
    line_number_bold: bool
    line_number_distance_twips: int
    total_pdf_line_numbers: int
    has_footer_page_numbers: bool
    footer_y_cutoff: float


@dataclass
class LineMeta:
    lineno: int | None
    y0: float
    y1: float
    y_mid: float
    x0: float
    x1: float
    main_sz: float
    runs: list[RunSegment]
    is_center: bool
    is_heading: bool
    is_flush_r: bool


@dataclass
class CaptionBlock:
    y0: float
    y1: float
    x0: float
    x1: float
    segments: list[RunSegment]
    font_size_pt: float
    line_spacing_pt: float
    line_count: int
    alignment: int  # WD_ALIGN_PARAGRAPH


@dataclass
class ParagraphBlock:
    y0: float
    y1: float
    lines: list[LineMeta]
    style_name: str
    font_sz: float
    line_spacing_pt: float
    alignment: int
    left_indent_pt: float
    first_line_indent_pt: float
    right_indent_pt: float


@dataclass
class FigureBlock:
    y0: float
    y1: float
    x0: float
    x1: float
    img_bytes: bytes
    img_w_pt: float
    img_h_pt: float
    caption: CaptionBlock | None = None
    side_by_side: bool = False  # True when caption sits beside figure (e.g., minipage)
    caption_on_right: bool = True
    caption_col_w_pt: float = 0.0
    img_y0: float = 0.0


@dataclass
class TableRowData:
    kind: str  # "header", "section", "data"
    cells: list[list[RunSegment]]  # length == ncols (or 1 for section banner)
    top_rule: bool = False
    bottom_rule: bool = False


@dataclass
class TableBlock:
    y0: float
    y1: float
    x0: float
    x1: float
    col_widths_pt: list[float]
    rows: list[TableRowData]
    font_size_pt: float
    line_spacing_pt: float
    row_pad_v_twips: int
    caption: CaptionBlock | None = None


@dataclass
class EquationBlock:
    y0: float
    y1: float
    x0: float
    x1: float
    tag: str  # e.g. "(1)" or ""
    fallback_png: bytes


PageBlock = ParagraphBlock | FigureBlock | TableBlock | EquationBlock


@dataclass
class PageAnalysis:
    page_index: int  # 0-based
    blocks: list[PageBlock]
    lineno_count: int


# ---------------------------------------------------------------------------
# Low-level span reconstruction helpers
# ---------------------------------------------------------------------------

def spans_to_runs(
    spans: list[dict],
    body_font: str = "Times New Roman",
    force_main_sz: float | None = None,
) -> tuple[list[RunSegment], float, float, float]:
    """Convert raw PDF spans belonging to a single visual line into clean merged runs."""
    valid = [s for s in spans if s.get("text", "") != ""]
    valid.sort(key=lambda s: s["bbox"][0])

    non_space = [s for s in valid if s["text"].strip()]
    if not non_space:
        return [], force_main_sz or 12.0, 0.0, 0.0

    max_sz = max(s["size"] for s in non_space)
    main_spans = [s for s in non_space if s["size"] >= max_sz - 1.5]
    main_sz = force_main_sz if force_main_sz is not None else max(s["size"] for s in main_spans)
    main_ymid = sum(0.5 * (s["bbox"][1] + s["bbox"][3]) for s in main_spans) / len(main_spans)
    line_x0 = min(s["bbox"][0] for s in non_space)
    line_x1 = max(s["bbox"][2] for s in non_space)

    tokens: list[RunSegment] = []
    prev_s: dict | None = None
    for s in valid:
        txt = normalize_pdf_text(s["text"], s["font"])
        if not txt:
            continue
        fname, bold, italic = map_pdf_font(s["font"], body_font=body_font)
        s_ymid = 0.5 * (s["bbox"][1] + s["bbox"][3])
        is_sup = False
        is_sub = False
        if txt.strip() and s["size"] <= main_sz - 1.5:
            if s_ymid < main_ymid - 1.0:
                is_sup = True
            elif s_ymid > main_ymid + 1.0:
                is_sub = True

        if prev_s is not None and txt.strip() and prev_s["text"].strip():
            gap = s["bbox"][0] - prev_s["bbox"][2]
            prev_ends_ws = prev_s["text"][-1].isspace()
            curr_starts_ws = txt[0].isspace()
            if not prev_ends_ws and not curr_starts_ws:
                if is_sup or is_sub:
                    if gap > 2.2:
                        tokens.append((" ", fname, False, False, False, False))
                elif prev_s["is_sup"] or prev_s["is_sub"]:
                    if gap > 1.8 and txt[0] not in ",.;:)]":
                        tokens.append((" ", fname, False, False, False, False))
                else:
                    if gap > 0.14 * main_sz:
                        tokens.append((" ", fname, False, False, False, False))

        tokens.append((txt, fname, bold, italic, is_sup, is_sub))
        prev_s = {"text": txt, "bbox": s["bbox"], "is_sup": is_sup, "is_sub": is_sub}

    return merge_adjacent_segments(tokens), main_sz, line_x0, line_x1


def cluster_spans_into_visual_lines(spans: list[dict], y_tol: float = 5.5) -> list[list[dict]]:
    """Group arbitrary spans into horizontal visual lines, attaching super/subscripts to parent lines."""
    if not spans:
        return []
    # Separate primary-sized spans from tiny super/subscripts first
    sizes = [s["size"] for s in spans if s["text"].strip()]
    if not sizes:
        return []
    med_sz = sorted(sizes)[len(sizes) // 2]

    primary = [s for s in spans if s["size"] >= med_sz - 1.5]
    small = [s for s in spans if s["size"] < med_sz - 1.5]
    if not primary:
        primary, small = spans, []

    primary.sort(key=lambda s: (0.5 * (s["bbox"][1] + s["bbox"][3]), s["bbox"][0]))
    rows: list[dict] = []
    for s in primary:
        ym = 0.5 * (s["bbox"][1] + s["bbox"][3])
        if rows and abs(ym - rows[-1]["ym"]) <= y_tol:
            rows[-1]["spans"].append(s)
            rows[-1]["ym"] = sum(0.5 * (x["bbox"][1] + x["bbox"][3]) for x in rows[-1]["spans"]) / len(rows[-1]["spans"])
        else:
            rows.append({"ym": ym, "spans": [s]})

    for s in small:
        ym = 0.5 * (s["bbox"][1] + s["bbox"][3])
        best = min(rows, key=lambda r: abs(ym - r["ym"]))
        if abs(ym - best["ym"]) <= max(y_tol + 4.5, 9.5):
            best["spans"].append(s)
        else:
            rows.append({"ym": ym, "spans": [s]})

    rows.sort(key=lambda r: r["ym"])
    return [r["spans"] for r in rows]


def _detect_rows_alignment(
    row_bounds: list[tuple[float, float]],
    x_left: float,
    x_right: float,
) -> int:
    if not row_bounds:
        return WD_ALIGN_PARAGRAPH.LEFT
    if len(row_bounds) == 1:
        x0, x1 = row_bounds[0]
        lg = x0 - x_left
        rg = x_right - x1
        if lg > 10.0 and rg > 10.0 and abs(lg - rg) < 6.0:
            return WD_ALIGN_PARAGRAPH.CENTER
        return WD_ALIGN_PARAGRAPH.LEFT

    non_last = row_bounds[:-1]
    flush_count = sum(1 for _, x1 in non_last if x1 >= x_right - 4.5)
    if flush_count >= max(1, int(0.75 * len(non_last))):
        return WD_ALIGN_PARAGRAPH.JUSTIFY
    centered_count = sum(
        1 for x0, x1 in row_bounds
        if (x0 - x_left) > 5.0 and (x_right - x1) > 5.0 and abs((x0 - x_left) - (x_right - x1)) < 6.0
    )
    if centered_count == len(row_bounds):
        return WD_ALIGN_PARAGRAPH.CENTER
    return WD_ALIGN_PARAGRAPH.LEFT


def _join_visual_lines_to_segments(
    visual_lines: list[list[dict]],
    body_font: str,
) -> tuple[list[RunSegment], float, float, list[tuple[float, float]]]:
    """Join multi-line visual rows (e.g. a caption or wrapped table cell) into one continuous run list."""
    all_tokens: list[RunSegment] = []
    y_mids: list[float] = []
    sizes: list[float] = []
    row_bounds: list[tuple[float, float]] = []

    for ri, row_spans in enumerate(visual_lines):
        runs, main_sz, x0, x1 = spans_to_runs(row_spans, body_font=body_font)
        if not runs:
            continue
        ym = sum(0.5 * (s["bbox"][1] + s["bbox"][3]) for s in row_spans if s["text"].strip()) / max(
            1, sum(1 for s in row_spans if s["text"].strip())
        )
        y_mids.append(ym)
        sizes.append(main_sz)
        row_bounds.append((x0, x1))

        if all_tokens:
            prev_txt = all_tokens[-1][0]
            # Preserve hyphenated line breaks cleanly vs normal space join
            if prev_txt.endswith("-") and not prev_txt.endswith(" -"):
                # Keep hyphen for compound words like energy-balance, weather-station
                pass
            else:
                all_tokens.append((" ", body_font, False, False, False, False))
        all_tokens.extend(runs)

    merged = merge_adjacent_segments(all_tokens)
    font_sz = Counter(round(sz, 1) for sz in sizes).most_common(1)[0][0] if sizes else 11.0
    if len(y_mids) >= 2:
        dys = [y_mids[i + 1] - y_mids[i] for i in range(len(y_mids) - 1) if 8.0 <= (y_mids[i + 1] - y_mids[i]) <= 40.0]
        ls_pt = sorted(dys)[len(dys) // 2] if dys else font_sz * 1.25
    else:
        ls_pt = font_sz * 1.25
    return merged, font_sz, ls_pt, row_bounds


# ---------------------------------------------------------------------------
# Document-level analysis
# ---------------------------------------------------------------------------

def analyze_document(pdf: fitz.Document, disable_line_numbers: bool = False) -> DocumentLayout:
    """Inspect all pages of a PDF to infer page size, margins, typography, and line numbering."""
    page_w = float(pdf[0].rect.width)
    page_h = float(pdf[0].rect.height)

    # 1. Detect footer page numbers (centered small numeric line near bottom)
    footer_ys: list[float] = []
    for pno, page in enumerate(pdf):
        d = page.get_text("dict")
        for b in d["blocks"]:
            if b["type"] != 0:
                continue
            for l in b["lines"]:
                txt = "".join(s["text"] for s in l["spans"]).strip()
                y0 = l["bbox"][1]
                x_mid = 0.5 * (l["bbox"][0] + l["bbox"][2])
                if y0 > page_h - 65.0 and abs(x_mid - page_w / 2.0) < 40.0 and re.fullmatch(r"\d+|[ivxlcdm]+", txt, re.I):
                    footer_ys.append(y0)
    has_footer = len(footer_ys) >= max(1, int(0.4 * len(pdf)))
    footer_y_cutoff = (min(footer_ys) - 8.0) if footer_ys else (page_h - 30.0)

    # 2. Detect left-margin line numbers (lineno)
    cand_linenos: list[tuple[int, int, float, float, float, bool]] = []  # (pno, num, x1, y0, size, bold)
    all_body_x0: list[float] = []
    all_body_x1: list[float] = []
    all_body_sz: list[float] = []

    for pno, page in enumerate(pdf):
        d = page.get_text("dict")
        for b in d["blocks"]:
            if b["type"] != 0:
                continue
            for l in b["lines"]:
                if l["bbox"][1] >= footer_y_cutoff:
                    continue
                txt = "".join(s["text"] for s in l["spans"]).strip()
                if not txt:
                    continue
                if l["bbox"][0] < 55.0 and l["bbox"][2] < 55.0 and re.fullmatch(r"\d+", txt):
                    s0 = l["spans"][0]
                    _, is_b, _ = map_pdf_font(s0["font"])
                    cand_linenos.append((pno, int(txt), l["bbox"][2], l["bbox"][1], s0["size"], is_b))
                elif l["bbox"][2] - l["bbox"][0] > 120.0:
                    all_body_x0.append(round(l["bbox"][0], 1))
                    all_body_x1.append(round(l["bbox"][2], 1))
                    for s in l["spans"]:
                        if len(s["text"].strip()) >= 4:
                            all_body_sz.append(round(s["size"], 1))

    # Determine margin_l and right_edge robustly
    if all_body_x0:
        # Most common left margin near the left edge
        x0_counts = Counter(all_body_x0)
        # Filter to plausible left margins (< 30% of page width)
        plausible_x0 = [(x, c) for x, c in x0_counts.items() if 20.0 <= x <= page_w * 0.30]
        margin_l = max(plausible_x0, key=lambda kv: kv[1])[0] if plausible_x0 else 56.7
    else:
        margin_l = 56.7

    if all_body_x1:
        sorted_x1 = sorted(all_body_x1)
        right_edge = sorted_x1[int(0.95 * (len(sorted_x1) - 1))]
    else:
        right_edge = page_w - margin_l
    body_text_w = max(200.0, right_edge - margin_l)

    # Validate candidate line numbers strictly left of margin_l
    valid_lns = [c for c in cand_linenos if c[2] <= margin_l - 3.0]
    valid_lns.sort(key=lambda c: (c[0], c[3]))
    ln_nums = [c[1] for c in valid_lns]

    has_line_numbers = False
    ln_restart = "continuous"
    total_lns = 0
    if not disable_line_numbers and len(ln_nums) >= 5:
        # Check continuous ascending (1..N) or per-page restart (multiple 1s)
        inc_steps = sum(1 for i in range(1, len(ln_nums)) if ln_nums[i] == ln_nums[i - 1] + 1)
        if inc_steps >= 0.85 * (len(ln_nums) - 1):
            has_line_numbers = True
            total_lns = len(ln_nums)
            ones = sum(1 for n in ln_nums if n == 1)
            ln_restart = "newPage" if ones >= max(2, len(pdf) // 2) else "continuous"

    ln_x_cutoff = (margin_l - 4.0) if has_line_numbers else 0.0
    if has_line_numbers:
        ln_max_x1 = max(c[2] for c in valid_lns)
        ln_dist_twips = max(120, int(round((margin_l - ln_max_x1) * 20.0)))
        ln_sz = round(Counter(round(c[4], 1) for c in valid_lns).most_common(1)[0][0], 1)
        ln_bold = sum(1 for c in valid_lns if c[5]) >= len(valid_lns) // 2
    else:
        ln_dist_twips = 220
        ln_sz = 11.0
        ln_bold = True

    # Body font size & heading sizes
    body_size = Counter(all_body_sz).most_common(1)[0][0] if all_body_sz else 12.0
    larger_bold_sizes: Counter[float] = Counter()
    body_dys: list[float] = []

    for pno, page in enumerate(pdf):
        d = page.get_text("dict")
        ys_page: list[float] = []
        for b in d["blocks"]:
            if b["type"] != 0:
                continue
            for l in b["lines"]:
                if l["bbox"][1] >= footer_y_cutoff or l["bbox"][0] < margin_l - 2.0:
                    continue
                s0 = l["spans"][0]
                sz = round(s0["size"], 1)
                _, is_b, _ = map_pdf_font(s0["font"])
                if is_b and sz >= body_size + 1.3:
                    larger_bold_sizes[sz] += 1
                elif abs(sz - body_size) <= 0.5 and (l["bbox"][2] - l["bbox"][0]) > 0.5 * body_text_w:
                    ys_page.append(l["bbox"][1])
        ys_page.sort()
        for i in range(1, len(ys_page)):
            dy = ys_page[i] - ys_page[i - 1]
            if body_size * 0.95 <= dy <= body_size * 2.8:
                body_dys.append(round(dy, 1))

    top_heading_sizes = sorted([sz for sz, cnt in larger_bold_sizes.items() if cnt >= 1], reverse=True)
    h1_size = top_heading_sizes[0] if len(top_heading_sizes) >= 1 else round(body_size * 1.43, 1)
    h2_size = top_heading_sizes[1] if len(top_heading_sizes) >= 2 else round(body_size * 1.19, 1)
    body_pitch = Counter(body_dys).most_common(1)[0][0] if body_dys else round(body_size * 1.25, 1)

    return DocumentLayout(
        page_w=page_w,
        page_h=page_h,
        margin_l=margin_l,
        right_edge=right_edge,
        body_text_w=body_text_w,
        body_size_pt=body_size,
        h1_size_pt=h1_size,
        h2_size_pt=h2_size,
        body_pitch_pt=body_pitch,
        has_line_numbers=has_line_numbers,
        line_number_restart=ln_restart,
        line_number_x_cutoff=ln_x_cutoff,
        line_number_size_pt=ln_sz,
        line_number_bold=ln_bold,
        line_number_distance_twips=ln_dist_twips,
        total_pdf_line_numbers=total_lns,
        has_footer_page_numbers=has_footer,
        footer_y_cutoff=footer_y_cutoff,
    )


# ---------------------------------------------------------------------------
# Per-page special region detectors
# ---------------------------------------------------------------------------

def _rects_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float], pad: float = 0.0) -> bool:
    return not (a[2] + pad < b[0] or b[2] + pad < a[0] or a[3] + pad < b[1] or b[3] + pad < a[1])


def _extract_caption_block(
    spans: list[dict],
    x_left: float,
    x_right: float,
    body_font: str,
) -> CaptionBlock | None:
    if not spans:
        return None
    vlines = cluster_spans_into_visual_lines(spans, y_tol=5.5)
    if not vlines:
        return None
    segments, font_sz, ls_pt, row_bounds = _join_visual_lines_to_segments(vlines, body_font=body_font)
    if not segments:
        return None
    alignment = _detect_rows_alignment(row_bounds, x_left, x_right)
    y0 = min(s["bbox"][1] for s in spans)
    y1 = max(s["bbox"][3] for s in spans)
    x0 = min(s["bbox"][0] for s in spans)
    x1 = max(s["bbox"][2] for s in spans)
    return CaptionBlock(
        y0=y0,
        y1=y1,
        x0=x0,
        x1=x1,
        segments=segments,
        font_size_pt=round(font_sz, 1),
        line_spacing_pt=round(ls_pt, 2),
        line_count=len(row_bounds),
        alignment=alignment,
    )


def _detect_tables(
    page: fitz.Page,
    layout: DocumentLayout,
    lineno_ys: list[float],
    all_text_spans: list[dict],
    body_font: str,
) -> tuple[list[TableBlock], list[tuple[float, float, float, float]]]:
    """Detect horizontal-rule academic tables (booktabs/hline/longtable) and optional captions above them."""
    drawings = page.get_drawings()
    h_rules: list[tuple[float, float, float]] = []  # (y_mid, x0, x1)
    for d in drawings:
        r = d["rect"]
        if r.height <= 2.5 and r.width >= 0.42 * layout.body_text_w and r.y0 < layout.footer_y_cutoff:
            ym = 0.5 * (r.y0 + r.y1)
            h_rules.append((ym, r.x0, r.x1))

    if len(h_rules) < 2:
        return [], []

    # Deduplicate overlapping rules at same y
    h_rules.sort()
    dedup: list[tuple[float, float, float]] = []
    for ym, x0, x1 in h_rules:
        if dedup and abs(ym - dedup[-1][0]) <= 2.0 and abs(x0 - dedup[-1][1]) <= 10.0 and abs(x1 - dedup[-1][2]) <= 10.0:
            dedup[-1] = (0.5 * (dedup[-1][0] + ym), min(dedup[-1][1], x0), max(dedup[-1][2], x1))
        else:
            dedup.append((ym, x0, x1))

    # Group rules sharing similar horizontal span
    clusters: list[list[tuple[float, float, float]]] = []
    for rule in dedup:
        placed = False
        for cl in clusters:
            if abs(rule[1] - cl[0][1]) <= 15.0 and abs(rule[2] - cl[0][2]) <= 15.0:
                cl.append(rule)
                placed = True
                break
        if not placed:
            clusters.append([rule])

    tables: list[TableBlock] = []
    excluded_boxes: list[tuple[float, float, float, float]] = []

    for cl in clusters:
        if len(cl) < 2:
            continue
        cl.sort()
        y_top = cl[0][0]
        y_bot = cl[-1][0]
        tx0 = min(r[1] for r in cl)
        tx1 = max(r[2] for r in cl)
        if y_bot - y_top < 25.0:
            continue

        # Reject vector plots (many non-rule drawings inside the candidate bbox)
        non_rule_drawings = 0
        for d in drawings:
            r = d["rect"]
            if _rects_overlap((r.x0, r.y0, r.x1, r.y1), (tx0, y_top, tx1, y_bot)):
                is_hrule = (r.height <= 2.5 and r.width >= 0.42 * layout.body_text_w)
                is_vrule = (r.width <= 2.5 and r.height >= 15.0)
                if not is_hrule and not is_vrule:
                    non_rule_drawings += 1
        if non_rule_drawings >= 10:
            continue

        # Collect text spans inside the table body
        tbl_spans = [
            s for s in all_text_spans
            if (tx0 - 4.0) <= s["bbox"][0] and s["bbox"][2] <= (tx1 + 8.0)
            and (y_top - 3.0) <= 0.5 * (s["bbox"][1] + s["bbox"][3]) <= (y_bot + 3.0)
        ]
        if not tbl_spans:
            continue

        rule_ys = [r[0] for r in cl]
        # Discover columns from the header band (between rule_ys[0] and rule_ys[1])
        hdr_spans = [
            s for s in tbl_spans
            if (rule_ys[0] - 2.0) <= 0.5 * (s["bbox"][1] + s["bbox"][3]) <= (rule_ys[1] + 2.0)
            and s["text"].strip()
        ]
        hdr_spans.sort(key=lambda s: s["bbox"][0])
        col_groups: list[list[dict]] = []
        for s in hdr_spans:
            if col_groups and (s["bbox"][0] - max(x["bbox"][2] for x in col_groups[-1])) <= 10.0:
                col_groups[-1].append(s)
            else:
                col_groups.append([s])

        if len(col_groups) < 2:
            continue

        col_x0s = [min(s["bbox"][0] for s in cg) for cg in col_groups]
        ncols = len(col_x0s)
        col_widths = [col_x0s[i + 1] - col_x0s[i] for i in range(ncols - 1)] + [max(30.0, tx1 - col_x0s[-1])]

        # Measure table font size and intra-cell line spacing
        tbl_sizes = [round(s["size"], 1) for s in tbl_spans if len(s["text"].strip()) >= 2]
        tbl_font_sz = Counter(tbl_sizes).most_common(1)[0][0] if tbl_sizes else 10.9

        # Parse bands between consecutive horizontal rules
        parsed_rows: list[TableRowData] = []
        intra_dys: list[float] = []

        for bi in range(len(rule_ys) - 1):
            ry0, ry1 = rule_ys[bi], rule_ys[bi + 1]
            band_spans = [
                s for s in tbl_spans
                if (ry0 - 1.5) <= 0.5 * (s["bbox"][1] + s["bbox"][3]) <= (ry1 + 1.5)
                and s["text"].strip()
            ]
            if not band_spans:
                continue

            vlines = cluster_spans_into_visual_lines(band_spans, y_tol=4.5)
            if not vlines:
                continue

            # Header band (band 0)
            if bi == 0:
                hdr_cells: list[list[RunSegment]] = [[] for _ in range(ncols)]
                for vl in vlines:
                    for s in vl:
                        ci = _assign_col(s["bbox"][0], col_x0s)
                        hdr_cells[ci].append(s)  # type: ignore[arg-type]
                hdr_runs: list[list[RunSegment]] = []
                for ci in range(ncols):
                    if hdr_cells[ci]:
                        c_vls = cluster_spans_into_visual_lines(hdr_cells[ci], y_tol=4.5)  # type: ignore[arg-type]
                        segs, _, _, _ = _join_visual_lines_to_segments(c_vls, body_font=body_font)
                        # Make header bold if it was bold or match PDF style
                        hdr_runs.append(segs)
                    else:
                        hdr_runs.append([])
                parsed_rows.append(TableRowData(kind="header", cells=hdr_runs, top_rule=True, bottom_rule=True))
                continue

            # Check if this band is a single full-width section banner row
            if len(vlines) == 1:
                row_x0 = min(s["bbox"][0] for s in vlines[0])
                row_x1 = max(s["bbox"][2] for s in vlines[0])
                # Spans starting in col 0 that cross into col 1 without separate column gaps
                runs_sec, _, _, _ = spans_to_runs(vlines[0], body_font=body_font)
                any_bold = any(r[2] for r in runs_sec)
                has_large_gap = False
                sv = sorted(vlines[0], key=lambda s: s["bbox"][0])
                for k in range(1, len(sv)):
                    if sv[k]["bbox"][0] - sv[k - 1]["bbox"][2] > 14.0:
                        has_large_gap = True
                        break
                if any_bold and not has_large_gap and row_x0 <= col_x0s[0] + 6.0 and row_x1 > col_x0s[1]:
                    parsed_rows.append(TableRowData(kind="section", cells=[runs_sec], top_rule=True, bottom_rule=True))
                    continue

            # Data band: group visual lines into logical table rows
            vl_ymids = [
                sum(0.5 * (s["bbox"][1] + s["bbox"][3]) for s in vl) / len(vl)
                for vl in vlines
            ]
            # Estimate intra-cell wrap spacing vs inter-row pitch inside this band
            band_dys = [vl_ymids[i + 1] - vl_ymids[i] for i in range(len(vl_ymids) - 1)]
            # Smallest cluster of dys (~1.15-1.30 * font_sz) is wrapped lines; larger (>1.37 * font_sz) is new row
            wrap_threshold = tbl_font_sz * 1.35

            logical_row_groups: list[list[list[dict]]] = []
            for vi, vl in enumerate(vlines):
                cols_hit = {_assign_col(s["bbox"][0], col_x0s) for s in vl}
                if not logical_row_groups:
                    logical_row_groups.append([vl])
                    continue
                dy = vl_ymids[vi] - vl_ymids[vi - 1]
                # Start a new row on inter-row vertical gap OR when nearly all columns populate simultaneously
                is_new_row = (dy >= wrap_threshold) or (len(cols_hit) >= max(3, ncols - 1))
                if is_new_row:
                    logical_row_groups.append([vl])
                else:
                    intra_dys.append(dy)
                    logical_row_groups[-1].append(vl)

            for gi, rg in enumerate(logical_row_groups):
                col_buckets: list[list[dict]] = [[] for _ in range(ncols)]
                for vl in rg:
                    for s in vl:
                        ci = _assign_col(s["bbox"][0], col_x0s)
                        col_buckets[ci].append(s)
                row_cells: list[list[RunSegment]] = []
                for ci in range(ncols):
                    if col_buckets[ci]:
                        c_vls = cluster_spans_into_visual_lines(col_buckets[ci], y_tol=4.5)
                        segs, _, _, _ = _join_visual_lines_to_segments(c_vls, body_font=body_font)
                        row_cells.append(segs)
                    else:
                        row_cells.append([])
                parsed_rows.append(
                    TableRowData(
                        kind="data",
                        cells=row_cells,
                        top_rule=(gi == 0),
                        bottom_rule=(gi == len(logical_row_groups) - 1 and bi == len(rule_ys) - 2),
                    )
                )

        if not parsed_rows:
            continue

        tbl_ls = round(sorted(intra_dys)[len(intra_dys) // 2], 2) if intra_dys else round(tbl_font_sz * 1.24, 2)
        # Look for a Table caption directly above y_top (after nearest numbered line above y_top)
        above_ln_ys = [y for y in lineno_ys if y < y_top - 8.0]
        cap_y_min = (max(above_ln_ys) + 12.0) if above_ln_ys else 0.0
        cap_candidates = [
            s for s in all_text_spans
            if cap_y_min <= 0.5 * (s["bbox"][1] + s["bbox"][3]) <= y_top - 4.0
            and s["bbox"][0] >= layout.margin_l - 4.0
        ]
        caption_block: CaptionBlock | None = None
        if cap_candidates:
            # Verify starts with "Table N:"
            cap_vlines = cluster_spans_into_visual_lines(cap_candidates, y_tol=5.5)
            first_line_txt = "".join(s["text"] for s in sorted(cap_vlines[0], key=lambda x: x["bbox"][0])).strip()
            if _CAPTION_TBL_RE.match(first_line_txt):
                caption_block = _extract_caption_block(cap_candidates, layout.margin_l, layout.right_edge, body_font)

        blk_y0 = caption_block.y0 if caption_block else y_top
        tables.append(
            TableBlock(
                y0=blk_y0,
                y1=y_bot,
                x0=tx0,
                x1=tx1,
                col_widths_pt=col_widths,
                rows=parsed_rows,
                font_size_pt=round(tbl_font_sz, 1),
                line_spacing_pt=tbl_ls,
                row_pad_v_twips=18,
                caption=caption_block,
            )
        )
        excluded_boxes.append((0.0, blk_y0 - 4.0, layout.page_w, y_bot + 4.0))

    return tables, excluded_boxes


def _assign_col(x0: float, col_x0s: list[float]) -> int:
    best = 0
    for i, cx in enumerate(col_x0s):
        if x0 >= cx - 5.0:
            best = i
    return best


def _extract_raster_image_bytes(page: fitz.Page, pdf: fitz.Document, bbox: tuple[float, float, float, float], dpi: int) -> bytes:
    """Extract original embedded raster image bytes if clean, otherwise render clip at high DPI."""
    rect = fitz.Rect(bbox)
    for img_info in page.get_images(full=True):
        xref = img_info[0]
        smask = img_info[1]
        for ir in page.get_image_rects(xref):
            if abs(ir.x0 - rect.x0) < 5 and abs(ir.y0 - rect.y0) < 5 and abs(ir.x1 - rect.x1) < 5 and abs(ir.y1 - rect.y1) < 5:
                if smask == 0:
                    extracted = pdf.extract_image(xref)
                    if extracted and extracted.get("image") and extracted.get("ext") in ("png", "jpeg", "jpg"):
                        return extracted["image"]
    pix = page.get_pixmap(clip=rect, dpi=dpi)
    return pix.tobytes("png")


def _detect_figures(
    page: fitz.Page,
    pdf: fitz.Document,
    layout: DocumentLayout,
    lineno_ys: list[float],
    all_text_spans: list[dict],
    table_boxes: list[tuple[float, float, float, float]],
    body_font: str,
    dpi: int = 300,
) -> tuple[list[FigureBlock], list[tuple[float, float, float, float]]]:
    """Detect raster and vector figures along with their stacked or side-by-side captions."""
    d = page.get_text("dict")
    raw_figs: list[tuple[tuple[float, float, float, float], bytes]] = []

    # 1. Raster image blocks
    for b in d["blocks"]:
        if b["type"] != 1:
            continue
        bx = tuple(b["bbox"])
        w = bx[2] - bx[0]
        h = bx[3] - bx[1]
        if w < 50.0 or h < 40.0 or bx[1] >= layout.footer_y_cutoff:
            continue
        if any(_rects_overlap(bx, tb) for tb in table_boxes):
            continue
        img_bytes = _extract_raster_image_bytes(page, pdf, bx, dpi=dpi)
        raw_figs.append((bx, img_bytes))

    # 2. Vector graphics clusters (e.g. embedded PDF plots)
    vec_rects: list[tuple[float, float, float, float]] = []
    for dr in page.get_drawings():
        r = dr["rect"]
        rb = (r.x0, r.y0, r.x1, r.y1)
        if r.y0 >= layout.footer_y_cutoff or (r.width == 0 and r.height == 0):
            continue
        if any(_rects_overlap(rb, tb, pad=3.0) for tb in table_boxes):
            continue
        if any(_rects_overlap(rb, fb[0], pad=5.0) for fb in raw_figs):
            continue
        vec_rects.append(rb)

    # Cluster nearby vector drawing rects
    clusters: list[list[tuple[float, float, float, float]]] = []
    for vr in vec_rects:
        merged_into = []
        for idx, cl in enumerate(clusters):
            # Bounding box of cluster
            cb = (min(x[0] for x in cl), min(x[1] for x in cl), max(x[2] for x in cl), max(x[3] for x in cl))
            if _rects_overlap(vr, cb, pad=28.0):
                merged_into.append(idx)
        if not merged_into:
            clusters.append([vr])
        else:
            first_i = merged_into[0]
            clusters[first_i].append(vr)
            for other_i in reversed(merged_into[1:]):
                clusters[first_i].extend(clusters.pop(other_i))

    # Pre-find y0 of any Figure caption lines so vector plot expansion never swallows a caption
    caption_start_ys: list[float] = []
    for s in all_text_spans:
        if _CAPTION_FIG_RE.match(s["text"].strip()):
            caption_start_ys.append(s["bbox"][1])

    for cl in clusters:
        if len(cl) < 8:
            continue
        cb = [min(x[0] for x in cl), min(x[1] for x in cl), max(x[2] for x in cl), max(x[3] for x in cl)]
        if (cb[2] - cb[0]) < 100.0 or (cb[3] - cb[1]) < 80.0:
            continue
        # Stop bottom expansion strictly above any Figure caption below this vector plot
        caps_below = [cy for cy in caption_start_ys if cy > cb[1] + 40.0]
        cap_ceiling = (min(caps_below) - 4.0) if caps_below else layout.footer_y_cutoff
        # Expand vector plot bbox to capture adjacent small plot axis labels (never caption text)
        for s in all_text_spans:
            sb = s["bbox"]
            sm = 0.5 * (sb[1] + sb[3])
            if sb[3] >= cap_ceiling:
                continue
            if any(abs(sm - ly) <= 10.0 for ly in lineno_ys):
                continue
            if _CAPTION_FIG_RE.match(s["text"].strip()):
                continue
            if s["size"] <= layout.body_size_pt - 2.0 and _rects_overlap(sb, tuple(cb), pad=22.0):
                cb[0] = min(cb[0], sb[0] - 2.0)
                cb[1] = min(cb[1], sb[1] - 2.0)
                cb[2] = max(cb[2], sb[2] + 2.0)
                cb[3] = max(cb[3], sb[3] + 2.0)
        clip = fitz.Rect(cb)
        pix = page.get_pixmap(clip=clip, dpi=dpi)
        raw_figs.append((tuple(cb), pix.tobytes("png")))

    if not raw_figs:
        return [], []

    raw_figs.sort(key=lambda item: item[0][1])
    figures: list[FigureBlock] = []
    excluded_boxes: list[tuple[float, float, float, float]] = []

    for fbox, img_bytes in raw_figs:
        fx0, fy0, fx1, fy1 = fbox
        fw = fx1 - fx0
        fh = fy1 - fy0

        # Find unnumbered text spans that are NOT inside tables or on lineno lines
        def is_unnumbered(s: dict) -> bool:
            sm = 0.5 * (s["bbox"][1] + s["bbox"][3])
            if sm >= layout.footer_y_cutoff:
                return False
            if any(_rects_overlap(s["bbox"], tb) for tb in table_boxes):
                return False
            if any(_rects_overlap(s["bbox"], fbox, pad=-1.0) for _ in [0]):
                return False
            if lineno_ys and any(abs(sm - ly) <= 11.0 for ly in lineno_ys):
                return False
            return True

        # Check for side-by-side caption (right or left of figure)
        side_right = [
            s for s in all_text_spans
            if is_unnumbered(s) and s["bbox"][0] >= fx1 - 5.0
            and s["bbox"][3] >= fy0 - 140.0 and s["bbox"][1] <= fy1 + 140.0
        ]
        side_left = [
            s for s in all_text_spans
            if is_unnumbered(s) and s["bbox"][2] <= fx0 + 5.0 and s["bbox"][0] >= layout.margin_l - 4.0
            and s["bbox"][3] >= fy0 - 140.0 and s["bbox"][1] <= fy1 + 140.0
        ]

        cap_block: CaptionBlock | None = None
        side_by_side = False
        caption_on_right = True
        cap_col_w = layout.body_text_w

        for cand_side, on_right, cx_l, cx_r in [
            (side_right, True, fx1 + 15.0, layout.right_edge),
            (side_left, False, layout.margin_l, fx0 - 15.0),
        ]:
            if cand_side:
                vls = cluster_spans_into_visual_lines(cand_side, y_tol=5.5)
                first_txt = "".join(s["text"] for s in sorted(vls[0], key=lambda x: x["bbox"][0])).strip()
                if _CAPTION_FIG_RE.match(first_txt):
                    real_x0 = min(s["bbox"][0] for s in cand_side)
                    cap_block = _extract_caption_block(cand_side, real_x0, layout.right_edge if on_right else cx_r, body_font)
                    side_by_side = True
                    caption_on_right = on_right
                    cap_col_w = (layout.right_edge - real_x0) if on_right else (cx_r - layout.margin_l)
                    break

        # Otherwise check stacked caption directly below figure
        if cap_block is None:
            below_ln_ys = [y for y in lineno_ys if y > fy1 + 5.0]
            cap_y_max = (min(below_ln_ys) - 10.0) if below_ln_ys else layout.footer_y_cutoff
            below_spans = [
                s for s in all_text_spans
                if is_unnumbered(s)
                and fy1 - 2.0 <= 0.5 * (s["bbox"][1] + s["bbox"][3]) <= cap_y_max
                and s["bbox"][0] >= layout.margin_l - 4.0
            ]
            if below_spans:
                vls = cluster_spans_into_visual_lines(below_spans, y_tol=5.5)
                # Find line starting with "Figure N:"
                start_idx = None
                for vi, vl in enumerate(vls):
                    ltxt = "".join(s["text"] for s in sorted(vl, key=lambda x: x["bbox"][0])).strip()
                    if _CAPTION_FIG_RE.match(ltxt):
                        start_idx = vi
                        break
                if start_idx is not None:
                    cap_spans = [s for vl in vls[start_idx:] for s in vl]
                    cap_block = _extract_caption_block(cap_spans, layout.margin_l, layout.right_edge, body_font)

        blk_y0 = min(fy0, cap_block.y0) if cap_block else fy0
        blk_y1 = max(fy1, cap_block.y1) if cap_block else fy1
        figures.append(
            FigureBlock(
                y0=blk_y0,
                y1=blk_y1,
                x0=fx0,
                x1=fx1,
                img_bytes=img_bytes,
                img_w_pt=fw,
                img_h_pt=fh,
                caption=cap_block,
                side_by_side=side_by_side,
                caption_on_right=caption_on_right,
                caption_col_w_pt=cap_col_w,
                img_y0=fy0,
            )
        )
        excluded_boxes.append((0.0, blk_y0 - 4.0, layout.page_w, blk_y1 + 4.0))

    return figures, excluded_boxes


def _detect_equations(
    page: fitz.Page,
    layout: DocumentLayout,
    lineno_ys: list[float],
    all_text_spans: list[dict],
    excluded_boxes: list[tuple[float, float, float, float]],
    dpi: int = 300,
) -> tuple[list[EquationBlock], list[tuple[float, float, float, float]]]:
    """Detect display equation bands (unnumbered math regions and/or right-aligned equation tags)."""
    orphan_spans: list[dict] = []
    for s in all_text_spans:
        sb = s["bbox"]
        sm = 0.5 * (sb[1] + sb[3])
        if sm >= layout.footer_y_cutoff:
            continue
        if any(_rects_overlap(sb, eb) for eb in excluded_boxes):
            continue
        if layout.has_line_numbers:
            if lineno_ys and min(abs(sm - ly) for ly in lineno_ys) <= 15.0:
                continue
            orphan_spans.append(s)

    if not layout.has_line_numbers:
        # For unnumbered PDFs, detect bands anchored by right-aligned equation tags like "(1)"
        tag_spans = [
            s for s in all_text_spans
            if s["bbox"][1] < layout.footer_y_cutoff
            and not any(_rects_overlap(s["bbox"], eb) for eb in excluded_boxes)
            and s["bbox"][0] >= layout.right_edge - 55.0
            and _EQ_TAG_RE.match(s["text"].strip())
        ]
        for ts in tag_spans:
            ty = 0.5 * (ts["bbox"][1] + ts["bbox"][3])
            for s in all_text_spans:
                sm = 0.5 * (s["bbox"][1] + s["bbox"][3])
                if abs(sm - ty) <= 24.0 and not any(_rects_overlap(s["bbox"], eb) for eb in excluded_boxes):
                    orphan_spans.append(s)

    if not orphan_spans:
        return [], []

    orphan_spans.sort(key=lambda s: s["bbox"][1])
    bands: list[list[dict]] = []
    for s in orphan_spans:
        if bands and s["bbox"][1] - max(x["bbox"][3] for x in bands[-1]) <= 20.0:
            bands[-1].append(s)
        else:
            bands.append([s])

    eq_blocks: list[EquationBlock] = []
    eq_boxes: list[tuple[float, float, float, float]] = []

    for band in bands:
        tag_str = ""
        tag_x0 = layout.right_edge
        has_math = False
        for s in band:
            txt = s["text"].strip()
            if s["bbox"][0] >= layout.right_edge - 60.0 and _EQ_TAG_RE.match(txt):
                tag_str = txt
                tag_x0 = min(tag_x0, s["bbox"][0])
            if is_math_font(s["font"]):
                has_math = True
        if not tag_str and not has_math:
            continue

        y0 = min(s["bbox"][1] for s in band)
        y1 = max(s["bbox"][3] for s in band)
        eq_only = [s for s in band if not (s["bbox"][0] >= layout.right_edge - 60.0 and _EQ_TAG_RE.match(s["text"].strip()))]
        x0 = min(s["bbox"][0] for s in eq_only) if eq_only else layout.margin_l
        x1 = max(s["bbox"][2] for s in eq_only) if eq_only else (tag_x0 - 8.0)

        # Include any fraction bars inside the band
        for dr in page.get_drawings():
            r = dr["rect"]
            if y0 - 6.0 <= r.y0 <= y1 + 6.0 and x0 - 10.0 <= r.x0 and r.x1 <= tag_x0 - 2.0:
                y0 = min(y0, r.y0)
                y1 = max(y1, r.y1)
                x0 = min(x0, r.x0)
                x1 = max(x1, r.x1)

        clip = fitz.Rect(max(0.0, x0 - 3.0), max(0.0, y0 - 3.0), min(tag_x0 - 4.0, x1 + 4.0), min(layout.page_h, y1 + 3.0))
        fallback_png = page.get_pixmap(clip=clip, dpi=dpi).tobytes("png")
        eq_blocks.append(EquationBlock(y0=y0, y1=y1, x0=x0, x1=x1, tag=tag_str, fallback_png=fallback_png))
        eq_boxes.append((0.0, y0 - 4.0, layout.page_w, y1 + 4.0))

    return eq_blocks, eq_boxes


# ---------------------------------------------------------------------------
# Body paragraph grouping
# ---------------------------------------------------------------------------

def _group_lines_to_paragraphs(
    line_metas: list[LineMeta],
    layout: DocumentLayout,
    break_ys: list[float],
    right_align_ind_pt: float,
) -> list[ParagraphBlock]:
    if not line_metas:
        return []

    groups: list[list[LineMeta]] = []
    for i, m in enumerate(line_metas):
        if i == 0:
            groups.append([m])
            continue
        prev = line_metas[i - 1]
        cur_g = groups[-1]
        dy = m.y0 - prev.y0

        # Force break if a figure/table/equation sits vertically between prev and m
        special_between = any(prev.y0 < by < m.y0 for by in break_ys)

        # Merge 2-line centered title or 2-line justified heading
        merge_center = (
            prev.is_center and m.is_center
            and abs(prev.main_sz - m.main_sz) < 0.5
            and (prev.x1 - prev.x0) >= 0.75 * layout.body_text_w
            and dy <= layout.body_pitch_pt + 4.0
        )
        merge_heading = (
            prev.is_heading and m.is_heading
            and abs(prev.main_sz - m.main_sz) < 0.5
            and prev.x1 >= layout.right_edge - 8.0
            and dy <= layout.body_pitch_pt + 10.0
        )
        if not special_between and (merge_center or merge_heading):
            cur_g.append(m)
            continue

        is_hanging_grp = (
            len(cur_g) >= 2
            and cur_g[0].x0 < layout.margin_l + 4.0
            and cur_g[1].x0 > layout.margin_l + 7.0
        )
        new_p = (
            special_between
            or prev.is_center or m.is_center
            or prev.is_heading or m.is_heading
            or not prev.is_flush_r
            or dy > layout.body_pitch_pt + 3.2
            or (is_hanging_grp and m.x0 < layout.margin_l + 4.0)
        )
        if new_p:
            groups.append([m])
        else:
            cur_g.append(m)

    para_blocks: list[ParagraphBlock] = []
    for grp in groups:
        first, last = grp[0], grp[-1]
        if first.main_sz >= layout.h1_size_pt - 0.8:
            style_name = "Heading 1"
            font_sz = layout.h1_size_pt
            ls_pt = layout.body_pitch_pt
        elif first.main_sz >= layout.h2_size_pt - 0.8 and first.is_heading:
            style_name = "Heading 2"
            font_sz = layout.h2_size_pt
            if len(grp) > 1:
                dys = [grp[k].y0 - grp[k - 1].y0 for k in range(1, len(grp))]
                ls_pt = sum(dys) / len(dys)
            else:
                ls_pt = layout.body_pitch_pt
        else:
            style_name = "Normal"
            font_sz = layout.body_size_pt
            if len(grp) >= 2:
                dys = [grp[k].y0 - grp[k - 1].y0 for k in range(1, len(grp))]
                ls_pt = sum(dys) / len(dys)
            else:
                ls_pt = layout.body_pitch_pt

        if first.is_center:
            alignment = WD_ALIGN_PARAGRAPH.CENTER
            right_ind = right_align_ind_pt
        elif any(m.is_flush_r for m in grp):
            alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            right_ind = right_align_ind_pt
        else:
            alignment = WD_ALIGN_PARAGRAPH.LEFT
            right_ind = 0.0

        left_ind = 0.0
        first_line_ind = 0.0
        if not first.is_center:
            x0_first = max(0.0, first.x0 - layout.margin_l)
            if len(grp) == 1:
                if x0_first > 1.5:
                    left_ind = x0_first
            else:
                x0_cont = max(0.0, grp[1].x0 - layout.margin_l)
                if x0_first > 6.0 and x0_cont < 2.0:
                    first_line_ind = x0_first
                elif x0_first < 2.0 and x0_cont > 4.0:
                    left_ind = x0_cont
                    first_line_ind = -x0_cont
                elif x0_first > 4.0 and x0_cont > 4.0:
                    left_ind = x0_cont
                    first_line_ind = x0_first - x0_cont

        para_blocks.append(
            ParagraphBlock(
                y0=first.y0,
                y1=last.y1,
                lines=grp,
                style_name=style_name,
                font_sz=font_sz,
                line_spacing_pt=ls_pt,
                alignment=alignment,
                left_indent_pt=left_ind,
                first_line_indent_pt=first_line_ind,
                right_indent_pt=right_ind,
            )
        )

    return para_blocks


# ---------------------------------------------------------------------------
# Full page analyzer
# ---------------------------------------------------------------------------

def analyze_page(
    page: fitz.Page,
    pdf: fitz.Document,
    page_index: int,
    layout: DocumentLayout,
    body_font: str = "Times New Roman",
    right_align_ind_pt: float = 10.7,
    dpi: int = 300,
) -> PageAnalysis:
    """Analyze a single PDF page into ordered tables, figures, equations, and body paragraphs."""
    d = page.get_text("dict")
    lineno_markers: list[dict] = []
    all_text_spans: list[dict] = []

    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            y_mid = 0.5 * (l["bbox"][1] + l["bbox"][3])
            if y_mid >= layout.footer_y_cutoff:
                continue
            txt_full = "".join(s["text"] for s in l["spans"]).strip()
            if (
                layout.has_line_numbers
                and l["bbox"][2] <= layout.line_number_x_cutoff
                and re.fullmatch(r"\d+", txt_full)
            ):
                lineno_markers.append({
                    "lineno": int(txt_full),
                    "y0": l["bbox"][1],
                    "y1": l["bbox"][3],
                    "y_mid": y_mid,
                    "spans": [],
                })
                continue
            for s in l["spans"]:
                s_ymid = 0.5 * (s["bbox"][1] + s["bbox"][3])
                if s_ymid >= layout.footer_y_cutoff:
                    continue
                if layout.has_line_numbers and s["bbox"][2] <= layout.line_number_x_cutoff and re.fullmatch(r"\d+", s["text"].strip()):
                    continue
                all_text_spans.append(s)

    lineno_markers.sort(key=lambda r: r["y_mid"])
    lineno_ys = [m["y_mid"] for m in lineno_markers]

    # 1. Tables
    tables, tbl_boxes = _detect_tables(page, layout, lineno_ys, all_text_spans, body_font=body_font)

    # 2. Figures (raster + vector) and their captions
    figures, fig_boxes = _detect_figures(
        page, pdf, layout, lineno_ys, all_text_spans, tbl_boxes, body_font=body_font, dpi=dpi
    )

    excluded = tbl_boxes + fig_boxes

    # 3. Display equations
    equations, eq_boxes = _detect_equations(page, layout, lineno_ys, all_text_spans, excluded, dpi=dpi)
    excluded.extend(eq_boxes)

    # 4. Remaining body spans -> numbered lines or clustered visual lines
    body_spans = [
        s for s in all_text_spans
        if not any(_rects_overlap(s["bbox"], eb) for eb in excluded)
    ]

    line_metas: list[LineMeta] = []
    if layout.has_line_numbers:
        if lineno_markers:
            for s in body_spans:
                sm = 0.5 * (s["bbox"][1] + s["bbox"][3])
                best = min(lineno_markers, key=lambda m: abs(sm - m["y_mid"]))
                if abs(sm - best["y_mid"]) <= 16.0:
                    best["spans"].append(s)
            for m in lineno_markers:
                runs, main_sz, x0, x1 = spans_to_runs(m["spans"], body_font=body_font)
                lg = x0 - layout.margin_l
                rg = layout.right_edge - x1
                is_center = (lg > 2.0 and rg > 2.0 and abs(lg - rg) < 4.5 and x0 > layout.margin_l + 1.3)
                is_heading = (main_sz >= layout.h2_size_pt - 0.8 and any(r[2] for r in runs))
                is_flush_r = (not is_center and x1 >= layout.right_edge - 5.5)
                line_metas.append(
                    LineMeta(
                        lineno=m["lineno"],
                        y0=m["y0"],
                        y1=m["y1"],
                        y_mid=m["y_mid"],
                        x0=x0,
                        x1=x1,
                        main_sz=main_sz,
                        runs=runs,
                        is_center=is_center,
                        is_heading=is_heading,
                        is_flush_r=is_flush_r,
                    )
                )
    else:
        vlines = cluster_spans_into_visual_lines(body_spans, y_tol=max(4.5, layout.body_size_pt * 0.45))
        for vl in vlines:
            runs, main_sz, x0, x1 = spans_to_runs(vl, body_font=body_font)
            if not runs:
                continue
            y0 = min(s["bbox"][1] for s in vl)
            y1 = max(s["bbox"][3] for s in vl)
            ym = 0.5 * (y0 + y1)
            lg = x0 - layout.margin_l
            rg = layout.right_edge - x1
            is_center = (lg > 2.0 and rg > 2.0 and abs(lg - rg) < 4.5 and x0 > layout.margin_l + 1.3)
            is_heading = (main_sz >= layout.h2_size_pt - 0.8 and any(r[2] for r in runs))
            is_flush_r = (not is_center and x1 >= layout.right_edge - 5.5)
            line_metas.append(
                LineMeta(
                    lineno=None,
                    y0=y0,
                    y1=y1,
                    y_mid=ym,
                    x0=x0,
                    x1=x1,
                    main_sz=main_sz,
                    runs=runs,
                    is_center=is_center,
                    is_heading=is_heading,
                    is_flush_r=is_flush_r,
                )
            )

    special_break_ys = [blk.y0 for blk in (*tables, *figures, *equations)]
    paragraphs = _group_lines_to_paragraphs(line_metas, layout, special_break_ys, right_align_ind_pt)

    blocks: list[PageBlock] = [*paragraphs, *tables, *figures, *equations]
    blocks.sort(key=lambda b: b.y0)

    return PageAnalysis(
        page_index=page_index,
        blocks=blocks,
        lineno_count=len(lineno_markers) if layout.has_line_numbers else len(line_metas),
    )
