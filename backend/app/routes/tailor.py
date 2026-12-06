"""
POST /api/tailor — main endpoint for resume tailoring.
"""
from __future__ import annotations

import base64
import io
import logging
import os
from typing import Optional

from fastapi import APIRouter, File, Form, HTTPException, UploadFile

from app.models.schemas import TailorResponse
from app.services.ai_service import generate_tailored_application, AIServiceError
from app.services.cover_letter_generator import (
    generate_cover_letter_docx,
    generate_cover_letter_pdf,
)
from app.services.jd_parser import parse_jd
from app.services.resume_generator import (
    generate_resume_docx,
    generate_resume_docx_from_template,
    generate_resume_pdf_one_page,
    generate_resume_text,
)
from app.services.resume_parser import parse_resume, extract_resume_links, ExtractionError
from app.services.style_extractor import (
    extract_style_from_docx,
    extract_style_from_pdf,
    DEFAULT_STYLE,
)
from app.utils.file_utils import sanitize_filename
from app.utils.link_utils import merge_source_links_into_result
from app.utils.validators import (
    validate_file_size,
    validate_jd_input,
    validate_resume_file,
    validate_jd_file,
    validate_template_file,
)

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api", tags=["tailor"])

MAX_BYTES = int(os.environ.get("MAX_FILE_SIZE_MB", "10")) * 1024 * 1024


@router.get("/health")
async def health():
    return {"status": "ok"}


def _validate_and_extract_template_style(template_bytes: bytes, template_ext: str):
    """
    Validate an uploaded custom template (DOCX or PDF) and extract its ResumeStyle.
    Raises HTTPException(422) if the file is unreadable or empty.
    """
    if not template_bytes:
        raise HTTPException(status_code=422, detail="The uploaded template file is empty.")

    if template_ext == "docx":
        try:
            from docx import Document
            doc = Document(io.BytesIO(template_bytes))
            has_content = any(p.text.strip() for p in doc.paragraphs) or any(
                p.text.strip()
                for tbl in doc.tables
                for row in tbl.rows
                for cell in row.cells
                for p in cell.paragraphs
            )
            if not has_content:
                raise HTTPException(
                    status_code=422,
                    detail="The uploaded DOCX template contains no text or layout blocks to format from.",
                )
        except HTTPException:
            raise
        except Exception as exc:
            logger.warning("Invalid DOCX template: %s", exc)
            raise HTTPException(
                status_code=422,
                detail="We couldn't open your DOCX template. It may be corrupted.",
            )
        return extract_style_from_docx(template_bytes)

    if template_ext == "pdf":
        try:
            import fitz
            pdf_doc = fitz.open(stream=template_bytes, filetype="pdf")
            if len(pdf_doc) == 0:
                pdf_doc.close()
                raise HTTPException(status_code=422, detail="The uploaded PDF template has no pages.")
            text = pdf_doc[0].get_text("text").strip()
            pdf_doc.close()
            if len(text) < 20:
                raise HTTPException(
                    status_code=422,
                    detail=(
                        "We couldn't read formatting from this PDF template — it appears to be "
                        "an image-only or scanned PDF. Please upload a text-based PDF or DOCX template."
                    ),
                )
        except HTTPException:
            raise
        except Exception as exc:
            logger.warning("Invalid PDF template: %s", exc)
            raise HTTPException(
                status_code=422,
                detail="We couldn't open your PDF template. It may be corrupted.",
            )
        return extract_style_from_pdf(template_bytes)

    raise HTTPException(
        status_code=400,
        detail="Unsupported template format. Please upload a PDF or DOCX template.",
    )


@router.post("/tailor", response_model=TailorResponse)
async def tailor_resume(
    resume_file: UploadFile = File(..., description="Candidate master resume PDF or DOCX"),
    jd_text: Optional[str] = Form(None, description="Job description as plain text"),
    jd_file: Optional[UploadFile] = File(None, description="Job description PDF/DOCX/TXT"),
    template_mode: str = Form("default", description="Template mode: 'default' or 'custom'"),
    template_file: Optional[UploadFile] = File(None, description="Optional custom template PDF or DOCX"),
):
    """
    Main tailoring endpoint.

    Accepts:
      - resume_file   : Master resume (content source of truth)
      - jd_text/file  : Target job description
      - template_mode : 'default' (app built-in ATS template) or 'custom' (user-uploaded template)
      - template_file : Required when template_mode='custom'; PDF or DOCX formatting template
    """
    # ── Validate inputs ───────────────────────────────────────────────────────
    if not resume_file or not resume_file.filename:
        raise HTTPException(status_code=400, detail="Please upload your resume file.")

    safe_resume_name = sanitize_filename(resume_file.filename)
    validate_resume_file(resume_file, MAX_BYTES)

    mode = (template_mode or "default").strip().lower()
    if mode not in ("default", "custom"):
        raise HTTPException(
            status_code=400,
            detail="Invalid template_mode. Please choose 'default' or 'custom'.",
        )

    template_bytes: Optional[bytes] = None
    template_ext: str = ""
    safe_template_name: str = ""

    if mode == "custom":
        if not template_file or not template_file.filename:
            raise HTTPException(
                status_code=400,
                detail="Please upload a custom template file (PDF or DOCX), or switch to Default Template.",
            )
        safe_template_name = sanitize_filename(template_file.filename)
        validate_template_file(template_file, MAX_BYTES)
        template_bytes = await template_file.read()
        validate_file_size(template_bytes, MAX_BYTES, "Template")
        template_ext = (
            safe_template_name.rsplit(".", 1)[-1].lower()
            if "." in safe_template_name
            else ""
        )

    # JD validation — need text OR file
    jd_file_provided = jd_file is not None and bool(jd_file.filename)
    validate_jd_input(jd_text, jd_file_provided)

    # ── Read resume bytes & extract text ──────────────────────────────────────
    resume_bytes = await resume_file.read()
    validate_file_size(resume_bytes, MAX_BYTES, "Resume")

    try:
        resume_text = parse_resume(resume_bytes, safe_resume_name)
    except ExtractionError as exc:
        raise HTTPException(status_code=422, detail=str(exc))
    except Exception:
        logger.exception("Unexpected resume parse error")
        raise HTTPException(
            status_code=500,
            detail="An error occurred while reading your resume. Please try again.",
        )

    source_links = extract_resume_links(resume_bytes, safe_resume_name)

    # ── Determine active formatting style ─────────────────────────────────────
    # Default mode → strictly use the application's built-in DEFAULT_STYLE.
    # Custom mode  → strictly extract style/layout from the uploaded template_file.
    if mode == "custom" and template_bytes is not None:
        active_style = _validate_and_extract_template_style(template_bytes, template_ext)
        template_used_label = f"Custom: {safe_template_name}"
    else:
        active_style = DEFAULT_STYLE
        template_used_label = "Default Template"

    # ── Extract JD text ───────────────────────────────────────────────────────
    final_jd_text = ""
    if jd_text and jd_text.strip():
        final_jd_text = jd_text.strip()
    elif jd_file_provided:
        jd_bytes = await jd_file.read()
        validate_file_size(jd_bytes, MAX_BYTES, "Job description")
        safe_jd_name = sanitize_filename(jd_file.filename or "jd")
        validate_jd_file(jd_file, MAX_BYTES)
        try:
            final_jd_text = parse_jd(jd_bytes, safe_jd_name)
        except ExtractionError as exc:
            raise HTTPException(status_code=422, detail=str(exc))
        except Exception:
            logger.exception("Unexpected JD parse error")
            raise HTTPException(
                status_code=500,
                detail="An error occurred while reading the job description file.",
            )

    if not final_jd_text:
        raise HTTPException(
            status_code=400,
            detail="No job description content was found. Please paste or upload a job description.",
        )

    # ── Count original master resume pages ────────────────────────────────────
    ext = safe_resume_name.rsplit(".", 1)[-1].lower() if "." in safe_resume_name else ""
    original_page_count = 1
    try:
        if ext == "pdf":
            import fitz as _fitz
            _pdf_doc = _fitz.open(stream=resume_bytes, filetype="pdf")
            original_page_count = max(1, len(_pdf_doc))
            _pdf_doc.close()
            logger.info("Detected PDF page count: %d", original_page_count)
        elif ext == "docx":
            from docx import Document as _DDoc
            from docx.oxml.ns import qn as _qn
            _d = _DDoc(io.BytesIO(resume_bytes))
            _breaks = sum(
                1
                for _p in _d.paragraphs
                for _r in _p.runs
                for _br in _r._r.findall(_qn("w:br"))
                if _br.get(_qn("w:type")) == "page"
            )
            original_page_count = max(1, _breaks + 1)
            logger.info("Detected DOCX heuristic page count: %d", original_page_count)
    except Exception:
        logger.warning("Page count detection failed — assuming 1 page", exc_info=True)
        original_page_count = 1

    # ── Call AI ───────────────────────────────────────────────────────────────
    try:
        result = generate_tailored_application(
            resume_text, final_jd_text, page_count=original_page_count
        )
    except AIServiceError as exc:
        raise HTTPException(status_code=502, detail=str(exc))
    except Exception:
        logger.exception("Unexpected AI service error")
        raise HTTPException(
            status_code=500,
            detail="An unexpected error occurred during AI processing. Please try again.",
        )

    merge_source_links_into_result(result, source_links)

    # ── Generate documents in the chosen template format ONLY ─────────────────
    try:
        if mode == "custom" and template_ext == "docx" and template_bytes is not None:
            resume_docx_bytes = generate_resume_docx_from_template(
                result, template_bytes, source_links=source_links
            )
        else:
            resume_docx_bytes = generate_resume_docx(
                result, style=active_style, source_links=source_links
            )

        resume_pdf_bytes = generate_resume_pdf_one_page(
            result, style=active_style, source_links=source_links
        )
        cl_docx_bytes    = generate_cover_letter_docx(
            result, style=active_style, source_links=source_links
        )
        cl_pdf_bytes     = generate_cover_letter_pdf(
            result, style=active_style, source_links=source_links
        )
        preview_resume   = generate_resume_text(result)
    except Exception:
        logger.exception("Document generation error")
        raise HTTPException(
            status_code=500,
            detail="Document generation failed. Please try again.",
        )

    return TailorResponse(
        resume_docx_b64=base64.b64encode(resume_docx_bytes).decode(),
        resume_pdf_b64=base64.b64encode(resume_pdf_bytes).decode(),
        cover_letter_docx_b64=base64.b64encode(cl_docx_bytes).decode(),
        cover_letter_pdf_b64=base64.b64encode(cl_pdf_bytes).decode(),
        preview_resume=preview_resume,
        preview_cover_letter=result.cover_letter,
        optimization_summary=result.optimization_summary,
        candidate_name=result.candidate.name,
        job_title=result.job.title,
        company=result.job.company,
        template_used=template_used_label,
    )
