"""
Resume text extractor.

Supports PDF (PyMuPDF) and DOCX (python-docx).
Raises ExtractionError for unrecoverable failures.
"""
from __future__ import annotations

import io
import logging
from pathlib import Path

logger = logging.getLogger(__name__)


class ExtractionError(Exception):
    """Raised when text cannot be extracted from an uploaded file."""


def parse_resume(file_bytes: bytes, filename: str) -> str:
    """
    Extract plain text from a resume file.

    Parameters
    ----------
    file_bytes : bytes
        Raw file content.
    filename : str
        Original filename (used to determine format).

    Returns
    -------
    str
        Extracted text, stripped of excessive whitespace.

    Raises
    ------
    ExtractionError
        If the file is empty, unreadable, or contains no extractable text.
    """
    if not file_bytes:
        raise ExtractionError("The uploaded resume file is empty.")

    ext = Path(filename).suffix.lower()

    if ext == ".pdf":
        return _extract_pdf(file_bytes)
    elif ext == ".docx":
        return _extract_docx(file_bytes)
    else:
        raise ExtractionError(
            f"Unsupported resume format '{ext}'. Please upload a PDF or DOCX."
        )


def _extract_pdf(file_bytes: bytes) -> str:
    try:
        import fitz  # PyMuPDF
    except ImportError as exc:
        raise ExtractionError("PDF parsing library is not installed.") from exc

    try:
        doc = fitz.open(stream=file_bytes, filetype="pdf")
    except Exception as exc:
        logger.warning("PyMuPDF failed to open PDF: %s", exc)
        raise ExtractionError(
            "We couldn't open this PDF. It may be corrupted. "
            "Please try a different file."
        ) from exc

    pages_text: list[str] = []
    for page in doc:
        pages_text.append(page.get_text("text"))  # type: ignore[arg-type]

    doc.close()
    text = "\n".join(pages_text).strip()

    if not text or len(text) < 50:
        raise ExtractionError(
            "We couldn't extract text from this PDF. "
            "It may be a scanned image-only PDF. "
            "Please upload a text-based PDF or a DOCX file."
        )

    return _clean_text(text)


def _extract_docx(file_bytes: bytes) -> str:
    try:
        from docx import Document
    except ImportError as exc:
        raise ExtractionError("DOCX parsing library is not installed.") from exc

    try:
        doc = Document(io.BytesIO(file_bytes))
    except Exception as exc:
        logger.warning("python-docx failed to open DOCX: %s", exc)
        raise ExtractionError(
            "We couldn't open this DOCX file. It may be corrupted. "
            "Please try a different file."
        ) from exc

    paragraphs: list[str] = []

    # Main body paragraphs
    for para in doc.paragraphs:
        if para.text.strip():
            paragraphs.append(para.text.strip())

    # Also extract text from tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if para.text.strip():
                        paragraphs.append(para.text.strip())

    text = "\n".join(paragraphs).strip()

    if not text or len(text) < 30:
        raise ExtractionError(
            "We couldn't extract any text from this DOCX file. "
            "Please ensure it contains readable text content."
        )

    return _clean_text(text)


def _clean_text(text: str) -> str:
    """Remove excessive blank lines and normalize whitespace."""
    lines = text.splitlines()
    cleaned: list[str] = []
    blank_count = 0
    for line in lines:
        stripped = line.strip()
        if stripped:
            blank_count = 0
            cleaned.append(stripped)
        else:
            blank_count += 1
            if blank_count <= 2:
                cleaned.append("")
    return "\n".join(cleaned).strip()
