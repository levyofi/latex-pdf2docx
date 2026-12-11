# latex-pdf2docx

High-fidelity **LaTeX PDF → Microsoft Word (`.docx`)** converter built in Python for scientific manuscripts.

Unlike generic PDF-to-Word converters that emit unmapped TeX font names (`NimbusRomNo9L`, `CMMI10`, `CMSY10`), merge words on justified lines, flatten margin line numbers into body text, or break pagination, `latex-pdf2docx` inspects the compiled PDF's exact geometry and reconstructs an editable Word document that preserves:

- **Exact 1-to-1 pages & 1-based native Word line numbers** (`<w:lnNumType>` with `<w:suppressLineNumbers/>` on figures, captions, tables, and display equations; omits the 0-based `w:start` attribute per Microsoft `[MS-OE376]` §2.6.8 so numbering starts cleanly at Line 1).
- **Metric-matched installed system fonts** (`Times New Roman`, `Courier New`, `Arial`) with `fontTools` TrueType advance-width verification so justified lines never accidentally wrap in Word.
- **Automatic alignment detection & real multi-line paragraphs**:
  - Full-justified (`both`) body paragraphs, numbered lists, references (with hanging indents), and figure/table captions, using Word's native `<w:br/>` justification (`compatibilityMode=14`) plus space-run expansion on mid-paragraph page-end lines.
  - Centered title, author, and affiliation blocks.
  - Left-aligned headings (`Heading 1` / `Heading 2`) and table cells.
- **Exact caption & table spacing**: Preserves double-spaced figure captions (e.g. `27.1 pt`), single-spaced table captions (`13.5 pt`), and horizontal-rule (`booktabs` / `\hline` / `longtable`) native Word tables across page breaks.
- **Raster & vector figures**: Extracts embedded raster images cleanly and renders embedded vector PDF figures at `300 DPI`.
- **Native editable Word OMML equations** (optional `--tex` flag using Pandoc), with automatic `300 DPI` cropped fallback when `.tex` or Pandoc is unavailable.
- **Built-in OOXML structural verifier** (`--verify`) checking page count, line count, fonts, and ECMA-376 `CT_PPr`/`CT_RPr` schema child ordering.

---

## Installation

```bash
pip install -e .
```

Optional (for native editable Word OMML display equations when passing `--tex`):
- Install [Pandoc](https://pandoc.org/) (`brew install pandoc` on macOS).

---

## Usage

### Command Line

```bash
# Convert a LaTeX-compiled PDF directly
latex-pdf2docx main.pdf main_exact.docx --verify

# Also pass the companion .tex file to embed native editable Word OMML display equations
latex-pdf2docx main.pdf main_exact.docx --tex main.tex --verify

# Custom body font or DPI
latex-pdf2docx main.pdf main_exact.docx --tex main.tex --font "Times New Roman" --dpi 300
```

### Python API

```python
from pathlib import Path
from latex_pdf2docx import ConversionConfig, convert_pdf_to_docx, verify_docx

config = ConversionConfig(
    body_font="Times New Roman",
    tex_path=Path("main.tex"),  # optional
    dpi=300,
)
report = convert_pdf_to_docx("main.pdf", "main_exact.docx", config=config)
print(report)

verification = verify_docx("main_exact.docx", pdf_path="main.pdf")
assert verification.ok, verification.issues
```

---

## How It Works

1. **Document Analysis (`analyzer.py`)**: Scans all pages with PyMuPDF (`fitz`) to infer paper dimensions, text margins, body font size, line pitch, heading hierarchy, footer page numbers, and left-margin `lineno` sequences.
2. **Per-Page Region Detection (`analyzer.py`)**: Automatically detects horizontal-rule tables (`booktabs`/`\hline`/`longtable`), raster and vector graphics figures, stacked and side-by-side (`minipage`) captions, and display equation bands.
3. **Paragraph & Alignment Reconstruction (`converter.py`)**: Attaches body spans (with superscripts/subscripts and missing-space recovery) to exact lines, groups lines into real paragraphs with detected `center` / `both` / `left` alignment and first-line or hanging indents, and applies `fontTools` glyph-width clearance guards and per-page vertical budget clamping.
4. **Canonical OOXML Output & Verification (`ooxml.py`, `verifier.py`)**: Inserts all `<w:pPr>` and `<w:rPr>` children in strict ECMA-376 order and validates page/line parity and font hygiene.

---

## Running Tests

```bash
python -m unittest discover -s tests -v
```

## License

MIT License — see [LICENSE](LICENSE).
