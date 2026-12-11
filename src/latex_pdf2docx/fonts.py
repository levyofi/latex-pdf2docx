"""Cross-platform font discovery, TeX-to-Word font mapping, glyph normalization,
and exact TrueType string width measurement via fontTools."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable, Sequence

from fontTools.ttLib import TTFont

# Segment tuple: (text, font_name, bold, italic, superscript, subscript)
RunSegment = tuple[str, str, bool, bool, bool, bool]

_SEARCH_DIRS = [
    Path("/System/Library/Fonts/Supplemental"),
    Path("/System/Library/Fonts"),
    Path("/Library/Fonts"),
    Path.home() / "Library/Fonts",
    Path("/usr/share/fonts/truetype/msttcorefonts"),
    Path("/usr/share/fonts/truetype/liberation"),
    Path("/usr/share/fonts/truetype/liberation2"),
    Path("/usr/share/fonts/truetype/dejavu"),
    Path("/usr/local/share/fonts"),
    Path("C:/Windows/Fonts"),
]

_FONT_CANDIDATES: dict[tuple[bool, bool], list[str]] = {
    (False, False): [
        "Times New Roman.ttf",
        "times.ttf",
        "LiberationSerif-Regular.ttf",
        "DejaVuSerif.ttf",
    ],
    (True, False): [
        "Times New Roman Bold.ttf",
        "timesbd.ttf",
        "LiberationSerif-Bold.ttf",
        "DejaVuSerif-Bold.ttf",
    ],
    (False, True): [
        "Times New Roman Italic.ttf",
        "timesi.ttf",
        "LiberationSerif-Italic.ttf",
        "DejaVuSerif-Italic.ttf",
    ],
    (True, True): [
        "Times New Roman Bold Italic.ttf",
        "timesbi.ttf",
        "LiberationSerif-BoldItalic.ttf",
        "DejaVuSerif-BoldItalic.ttf",
    ],
}

# Approximate glyph width ratios relative to font size when no TTF is installed
_FALLBACK_CHAR_RATIOS: dict[str, float] = {
    " ": 0.25, "i": 0.28, "l": 0.28, "I": 0.33, "j": 0.28, "t": 0.28,
    "f": 0.33, "r": 0.33, ".": 0.25, ",": 0.25, ":": 0.28, ";": 0.28,
    "!": 0.33, "(": 0.33, ")": 0.33, "[": 0.33, "]": 0.33, "-": 0.33,
    "m": 0.78, "w": 0.72, "M": 0.89, "W": 0.94, "A": 0.72, "B": 0.67,
    "C": 0.67, "D": 0.72, "G": 0.72, "H": 0.72, "K": 0.72, "N": 0.72,
    "O": 0.72, "Q": 0.72, "R": 0.67, "U": 0.72, "V": 0.72, "X": 0.72,
    "Y": 0.72,
}


def find_system_font(bold: bool, italic: bool) -> Path | None:
    """Locate a metric-compatible serif TrueType font on macOS, Linux, or Windows."""
    candidates = _FONT_CANDIDATES[(bold, italic)]
    for d in _SEARCH_DIRS:
        if not d.exists():
            continue
        for name in candidates:
            p = d / name
            if p.is_file():
                return p
    return None


class FontMetrics:
    """Measures exact string advance widths in points using system TrueType fonts."""

    def __init__(self, body_font: str = "Times New Roman") -> None:
        self.body_font = body_font
        self._cmaps: dict[tuple[bool, bool], dict[int, str]] = {}
        self._hmtx: dict[tuple[bool, bool], object] = {}
        self._upm: dict[tuple[bool, bool], int] = {}
        self.loaded_paths: dict[tuple[bool, bool], Path] = {}

        for key in ((False, False), (True, False), (False, True), (True, True)):
            p = find_system_font(*key)
            if p is not None:
                try:
                    tt = TTFont(str(p))
                    self._cmaps[key] = tt.getBestCmap() or {}
                    self._hmtx[key] = tt["hmtx"]
                    self._upm[key] = tt["head"].unitsPerEm
                    self.loaded_paths[key] = p
                except Exception:
                    continue

    def measure_text_pt(
        self,
        text: str,
        font_name: str,
        size_pt: float,
        bold: bool = False,
        italic: bool = False,
        sub_or_sup: bool = False,
    ) -> float:
        """Return rendered advance width in points for a text run."""
        if not text:
            return 0.0
        eff_size = size_pt * (0.65 if sub_or_sup else 1.0)
        if font_name in ("Courier New", "Courier"):
            return len(text) * eff_size * 0.6001

        key = (bold, italic)
        if key not in self._cmaps and (False, False) in self._cmaps:
            key = (False, False)

        if key in self._cmaps:
            cmap = self._cmaps[key]
            hmtx = self._hmtx[key]
            upm = self._upm[key]
            metrics = hmtx.metrics  # type: ignore[attr-defined]
            space_gid = cmap.get(32)
            space_w = metrics[space_gid][0] if (space_gid and space_gid in metrics) else 250
            total = 0
            for ch in text:
                gid = cmap.get(ord(ch))
                if gid is not None and gid in metrics:
                    total += metrics[gid][0]
                elif ch == " ":
                    total += space_w
                else:
                    total += 500
            return (total / upm) * eff_size

        # Graceful heuristic fallback if no TTF is available
        scale = 1.05 if bold else 1.0
        return sum(_FALLBACK_CHAR_RATIOS.get(c, 0.50) for c in text) * eff_size * scale

    def measure_segments_pt(self, segments: Sequence[RunSegment], size_pt: float) -> float:
        return sum(
            self.measure_text_pt(t, fn, size_pt, b, it, sub_or_sup=(sup or sub))
            for t, fn, b, it, sup, sub in segments
        )

    def estimate_wrapped_lines(
        self,
        segments: Sequence[RunSegment],
        size_pt: float,
        col_width_pt: float,
        spacing_twips: int = 0,
    ) -> int:
        """Estimate greedy word-wrapped visual line count for formatted segments."""
        pieces: list[tuple[str, str, bool, bool, bool]] = []
        for text, fname, bold, italic, sup, sub in segments:
            ss = sup or sub
            for part in re.findall(r"\S+|\s+", text):
                pieces.append((part, fname, bold, italic, ss))

        words: list[list[tuple[str, str, bool, bool, bool]]] = []
        cur_word: list[tuple[str, str, bool, bool, bool]] = []
        for piece in pieces:
            if piece[0].isspace():
                if cur_word:
                    words.append(cur_word)
                    cur_word = []
            else:
                cur_word.append(piece)
        if cur_word:
            words.append(cur_word)
        if not words:
            return 1

        space_w = self.measure_text_pt(" ", self.body_font, size_pt, False, False) + (spacing_twips / 20.0)
        lines = 1
        cur_w = 0.0
        for w_parts in words:
            ww = sum(
                self.measure_text_pt(t, fn, size_pt, b, it, ss) + len(t) * (spacing_twips / 20.0)
                for t, fn, b, it, ss in w_parts
            )
            if cur_w > 0 and cur_w + space_w + ww > col_width_pt:
                lines += 1
                cur_w = ww
            else:
                cur_w = (cur_w + space_w + ww) if cur_w > 0 else ww
        return lines

    def choose_caption_tracking(
        self,
        segments: Sequence[RunSegment],
        font_size_pt: float,
        col_width_pt: float,
        target_lines: int,
    ) -> tuple[int, int]:
        """Find minimal tracking (0 to -4 twips) so wrapped line count <= target_lines."""
        for tw in (0, -1, -2, -3, -4):
            n_lines = self.estimate_wrapped_lines(segments, font_size_pt, col_width_pt - 4.0, spacing_twips=tw)
            if n_lines <= target_lines:
                return tw, n_lines
        n_lines = self.estimate_wrapped_lines(segments, font_size_pt, col_width_pt - 4.0, spacing_twips=-4)
        return -4, n_lines


def normalize_pdf_text(text: str, pdf_font: str) -> str:
    """Normalize PDF ligatures, TeX encoding quirks, math degree glyphs, and strip XML-illegal control chars."""
    out = (
        text.replace("\ufb01", "fi")
        .replace("\ufb02", "fl")
        .replace("\ufb00", "ff")
        .replace("\ufb03", "ffi")
        .replace("\ufb04", "ffl")
        .replace("ˇr", "°")
    )
    if "CMSY" in pdf_font or "MSBM" in pdf_font:
        out = out.replace("◦", "°")
    # Strip ASCII control characters illegal in XML 1.0 (keep tab \x09, LF \x0a, CR \x0d)
    out = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", out)
    return out


def map_pdf_font(pdf_font: str, body_font: str = "Times New Roman") -> tuple[str, bool, bool]:
    """Map embedded PDF/TeX font names to installed Word font + (bold, italic)."""
    f = pdf_font.split("+")[-1]
    fl = f.lower()

    # Monospace families
    if any(tok in fl for tok in ("mono", "courier", "cmtt", "sftt", "lmt", "typewriter", "consolas")):
        bold = any(tok in fl for tok in ("bold", "medi", "bx"))
        italic = any(tok in fl for tok in ("ital", "obli", "sl", "ti"))
        return ("Courier New", bold, italic)

    # Sans-serif families
    if any(tok in fl for tok in ("helv", "arial", "nimbussan", "cmss", "sfss", "lmsans", "calibri", "tahoma")):
        bold = any(tok in fl for tok in ("bold", "medi", "bx"))
        italic = any(tok in fl for tok in ("ital", "obli", "slant", "sl"))
        return ("Arial", bold, italic)

    # Bold / italic detection for TeX serif & math fonts
    is_bold = any(tok in fl for tok in ("bold", "medi", "demi", "cmbx", "sfbx", "lmbx", "black"))
    is_italic = any(
        tok in fl
        for tok in ("ital", "obli", "slant", "cmmi", "cmti", "sfti", "sfbi", "cmsl", "cmmib")
    )
    if "sfbi" in fl or "cmbi" in fl or "cmmib" in fl or ("medi" in fl and "ital" in fl):
        is_bold = True
        is_italic = True

    return (body_font, is_bold, is_italic)


def is_math_font(pdf_font: str) -> bool:
    """Return True if the embedded PDF font is a TeX math/symbol font."""
    f = pdf_font.split("+")[-1].lower()
    return any(tok in f for tok in ("cmex", "cmsy", "cmmi", "standardsym", "symbol", "rsfs", "msam", "msbm", "eufm"))


def seg(
    text: str,
    bold: bool = False,
    italic: bool = False,
    sup: bool = False,
    sub: bool = False,
    font: str = "Times New Roman",
) -> RunSegment:
    return (text, font, bold, italic, sup, sub)


def merge_adjacent_segments(segments: Iterable[RunSegment]) -> list[RunSegment]:
    """Merge consecutive segments with identical style and trim leading/trailing whitespace."""
    merged: list[list] = []
    for tok in segments:
        if not tok[0]:
            continue
        if merged and tuple(merged[-1][1:]) == tok[1:]:
            merged[-1][0] += tok[0]
        else:
            merged.append(list(tok))
    while merged and not merged[0][0].strip():
        merged.pop(0)
    if merged:
        merged[0][0] = merged[0][0].lstrip()
    while merged and not merged[-1][0].strip():
        merged.pop()
    if merged:
        merged[-1][0] = merged[-1][0].rstrip()
    return [tuple(m) for m in merged]  # type: ignore[misc]
