"""
Resume text and hyperlink extractor.

Supports PDF (PyMuPDF) and DOCX (python-docx).
Extracts both plain text and clickable hyperlinks (mailto:, https://, etc.)
so URLs behind anchor labels like "LinkedIn", "GitHub", or project titles
are preserved across tailoring.
"""
from __future__ import annotations

import io
import logging
import re
from pathlib import Path

logger = logging.getLogger(__name__)


class ExtractionError(Exception):
    """Raised when text cannot be extracted from an uploaded file."""


def parse_resume(file_bytes: bytes, filename: str) -> str:
    """
    Extract plain text (plus any embedded hyperlink URLs) from a resume file.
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


def extract_resume_links(file_bytes: bytes, filename: str) -> list[tuple[str, str]]:
    """
    Extract deduplicated (anchor_text, url) hyperlinks from a PDF or DOCX resume.
    Returns an empty list on failure or if no hyperlinks are present.
    """
    if not file_bytes:
        return []
    ext = Path(filename).suffix.lower()
    try:
        if ext == ".pdf":
            return _extract_pdf_links(file_bytes)
        if ext == ".docx":
            return _extract_docx_links(file_bytes)
    except Exception as exc:
        logger.warning("Hyperlink extraction failed for %s: %s", filename, exc)
    return []


def _dedupe_links(pairs: list[tuple[str, str]]) -> list[tuple[str, str]]:
    seen: set[tuple[str, str]] = set()
    out: list[tuple[str, str]] = []
    for label, url in pairs:
        clean_url = (url or "").strip()
        if not clean_url:
            continue
        clean_lbl = " ".join((label or "").strip().split())
        key = (clean_lbl.lower(), clean_url.lower())
        if key not in seen:
            seen.add(key)
            out.append((clean_lbl or clean_url, clean_url))
    return out


def _append_links_to_text(text: str, links: list[tuple[str, str]]) -> str:
    """Append hidden/anchor hyperlink URLs not already visible in *text*."""
    if not links:
        return text
    low_text = text.lower()
    extra_lines: list[str] = []
    for label, url in links:
        clean_url = url[7:] if url.lower().startswith("mailto:") else url
        if clean_url.lower() not in low_text:
            extra_lines.append(f"- {label}: {url}")
    if not extra_lines:
        return text
    return f"{text}\n\nEXTRACTED HYPERLINKS (exact URLs from uploaded resume):\n" + "\n".join(extra_lines)


def _extract_pdf_links(file_bytes: bytes) -> list[tuple[str, str]]:
    import fitz

    doc = fitz.open(stream=file_bytes, filetype="pdf")
    found: list[tuple[str, str]] = []
    try:
        for page in doc:
            for link in page.get_links():
                uri = (link.get("uri") or "").strip()
                if not uri:
                    continue
                rect = link.get("from")
                anchor = ""
                if rect is not None:
                    # Try exact rect first so neighboring punctuation/separators aren't clipped in;
                    # fall back to 2pt padded rect only if exact clip yields nothing.
                    anchor = " ".join(page.get_text("text", clip=rect).split())
                    if not anchor:
                        padded = fitz.Rect(rect.x0 - 2, rect.y0 - 2, rect.x1 + 2, rect.y1 + 2)
                        anchor = " ".join(page.get_text("text", clip=padded).split())
                found.append((anchor or uri, uri))
    finally:
        doc.close()
    return _dedupe_links(found)


def _extract_docx_links(file_bytes: bytes) -> list[tuple[str, str]]:
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    _HYPERLINK_INSTR_RE = re.compile(r'HYPERLINK\s+"([^"]+)"', re.IGNORECASE)

    doc = Document(io.BytesIO(file_bytes))
    found: list[tuple[str, str]] = []

    def _scan_part_element(elem, part) -> None:
        if elem is None or part is None:
            return
        # Standard <w:hyperlink r:id="..."> elements
        for hl in elem.findall(f".//{{{W}}}hyperlink"):
            r_id = hl.get(f"{{{R}}}id")
            if not r_id:
                continue
            rel = part.rels.get(r_id)
            if rel is None:
                continue
            if rel.is_external or rel.reltype == RT.HYPERLINK:
                url = (rel.target_ref or "").strip()
                if not url:
                    continue
                anchor = " ".join(
                    (t.text or "") for t in hl.findall(f".//{{{W}}}t")
                ).strip()
                found.append((anchor or url, url))

        # Legacy Word HYPERLINK "..." field codes
        for p in elem.findall(f".//{{{W}}}p"):
            instr_texts = [
                it.text or "" for it in p.findall(f".//{{{W}}}instrText")
            ]
            for instr in instr_texts:
                m = _HYPERLINK_INSTR_RE.search(instr)
                if m:
                    url = m.group(1).strip()
                    if url:
                        found.append((url, url))

    _scan_part_element(doc.element.body, doc.part)
    for sec in doc.sections:
        if sec.header:
            _scan_part_element(sec.header._element, sec.header.part)
        if sec.footer:
            _scan_part_element(sec.footer._element, sec.footer.part)

    return _dedupe_links(found)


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

    cleaned = _clean_text(text)
    try:
        links = _extract_pdf_links(file_bytes)
        cleaned = _append_links_to_text(cleaned, links)
    except Exception:
        pass
    return cleaned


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

    cleaned = _clean_text(text)
    try:
        links = _extract_docx_links(file_bytes)
        cleaned = _append_links_to_text(cleaned, links)
    except Exception:
        pass
    return cleaned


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
