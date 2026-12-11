"""Optional native Word OMML display-equation extraction from a companion .tex file via Pandoc."""

from __future__ import annotations

import copy
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

_MATH_NS = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}

# Matches numbered and unnumbered LaTeX display math blocks in document order
_DISPLAY_EQ_RE = re.compile(
    r"\\begin\{(equation\*?|align\*?|gather\*?|multline\*?|flalign\*?)\}(.*?)\\end\{\1\}"
    r"|\\\[(.*?)\\\]"
    r"|\$\$(.*?)\$\$",
    flags=re.DOTALL,
)


def _strip_latex_comments(tex_src: str) -> str:
    cleaned = []
    for line in tex_src.splitlines():
        # Strip unescaped % comments
        m = re.search(r"(?<!\\)%", line)
        cleaned.append(line[: m.start()] if m else line)
    return "\n".join(cleaned)


def extract_display_latex_equations(tex_path: Path) -> list[str]:
    """Extract display equation LaTeX snippets in document order from a .tex file."""
    src = _strip_latex_comments(tex_path.read_text(encoding="utf-8", errors="replace"))
    # Limit to document body if \begin{document} is present
    body_start = src.find(r"\begin{document}")
    if body_start != -1:
        src = src[body_start:]

    equations: list[str] = []
    for m in _DISPLAY_EQ_RE.finditer(src):
        if m.group(1) is not None:
            env = m.group(1)
            inner = m.group(2)
            # Clean labels and common non-standard macros so pandoc parses cleanly
            inner = re.sub(r"\\label\{[^}]*\}", "", inner)
            inner = inner.replace(r"\degree", r"^\circ")
            inner = re.sub(r"\\nonumber\b|\\notag\b", "", inner)
            # Split multi-line align/gather by \\ into separate display equations if numbered
            if env in ("align", "gather", "flalign"):
                parts = [p.strip() for p in re.split(r"\\\\(?:\[[^\]]*\])?", inner) if p.strip()]
                for part in parts:
                    part_clean = part.replace("&", "")
                    equations.append(f"$$\n{part_clean}\n$$")
            else:
                equations.append(f"$$\n{inner.strip()}\n$$")
        elif m.group(3) is not None:
            inner = m.group(3).replace(r"\degree", r"^\circ").strip()
            if inner:
                equations.append(f"$$\n{inner}\n$$")
        elif m.group(4) is not None:
            inner = m.group(4).replace(r"\degree", r"^\circ").strip()
            if inner:
                equations.append(f"$$\n{inner}\n$$")
    return equations


def extract_omml_equations_from_tex(
    tex_path: Path,
    pandoc_bin: str | None = None,
) -> list[etree._Element]:
    """Convert display equations from a .tex file into native Word <m:oMathPara> XML elements.

    Returns an empty list if Pandoc is unavailable or no display equations are found.
    """
    pandoc = pandoc_bin or shutil.which("pandoc")
    if not pandoc:
        return []

    eq_snippets = extract_display_latex_equations(tex_path)
    if not eq_snippets:
        return []

    mini_tex = (
        "\\documentclass{article}\n"
        "\\usepackage{amsmath,amssymb}\n"
        "\\begin{document}\n"
        + "\n\n".join(eq_snippets)
        + "\n\\end{document}\n"
    )

    with tempfile.TemporaryDirectory(prefix="latex_pdf2docx_eq_") as td:
        tmp_tex = Path(td) / "eqs.tex"
        tmp_docx = Path(td) / "eqs.docx"
        tmp_tex.write_text(mini_tex, encoding="utf-8")
        proc = subprocess.run(
            [pandoc, str(tmp_tex), "--from=latex", "--to=docx", "-o", str(tmp_docx)],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode != 0 or not tmp_docx.exists():
            return []

        with zipfile.ZipFile(tmp_docx) as z:
            root = etree.fromstring(z.read("word/document.xml"))
        paras = root.xpath("//m:oMathPara", namespaces=_MATH_NS)
        return [copy.deepcopy(p) for p in paras]
