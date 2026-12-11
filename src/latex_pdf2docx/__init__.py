"""latex-pdf2docx: High-fidelity LaTeX PDF to DOCX converter."""

from .converter import ConversionConfig, ConversionReport, convert_pdf_to_docx
from .verifier import VerificationReport, verify_docx

__all__ = [
    "ConversionConfig",
    "ConversionReport",
    "VerificationReport",
    "convert_pdf_to_docx",
    "verify_docx",
]

__version__ = "0.1.0"
