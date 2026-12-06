"""
Job description text extractor.

Supports PDF, DOCX, and plain TXT.
Reuses resume parser internals for PDF/DOCX.
"""
from __future__ import annotations

import logging
from pathlib import Path

from app.services.resume_parser import ExtractionError, _extract_pdf, _extract_docx, _clean_text

logger = logging.getLogger(__name__)


def parse_jd(file_bytes: bytes, filename: str) -> str:
    """
    Extract plain text from a job description file.

    Parameters
    ----------
    file_bytes : bytes
        Raw file content.
    filename : str
        Original filename.

    Returns
    -------
    str
        Extracted text.

    Raises
    ------
    ExtractionError
        If the file is unreadable or contains no text.
    """
    if not file_bytes:
        raise ExtractionError("The uploaded job description file is empty.")

    ext = Path(filename).suffix.lower()

    if ext == ".pdf":
        return _extract_pdf(file_bytes)
    elif ext == ".docx":
        return _extract_docx(file_bytes)
    elif ext == ".txt":
        return _extract_txt(file_bytes)
    else:
        raise ExtractionError(
            f"Unsupported job description format '{ext}'. "
            "Please upload a PDF, DOCX, or TXT file."
        )


def _extract_txt(file_bytes: bytes) -> str:
    """Decode a plain text file, trying UTF-8 then latin-1 fallback."""
    for encoding in ("utf-8", "utf-8-sig", "latin-1"):
        try:
            text = file_bytes.decode(encoding).strip()
            if len(text) < 20:
                raise ExtractionError(
                    "The uploaded job description file contains no usable text."
                )
            return _clean_text(text)
        except UnicodeDecodeError:
            continue
    raise ExtractionError(
        "Could not decode the text file. Please ensure it is UTF-8 encoded."
    )
