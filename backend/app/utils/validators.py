"""
Input validators for uploads and text inputs.
"""
from __future__ import annotations

from fastapi import UploadFile, HTTPException

from app.utils.file_utils import (
    ALLOWED_RESUME_EXTENSIONS,
    ALLOWED_JD_EXTENSIONS,
    get_extension,
)


def validate_resume_file(file: UploadFile, max_bytes: int) -> None:
    """Raise HTTPException if the resume file is invalid."""
    ext = get_extension(file.filename or "")
    if ext not in ALLOWED_RESUME_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported resume file type '{ext}'. "
                "Please upload a PDF or DOCX file."
            ),
        )
    # Size is checked after reading bytes; placeholder for content-length header
    _validate_content_type(file, {"application/pdf", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"})


def validate_jd_file(file: UploadFile, max_bytes: int) -> None:
    """Raise HTTPException if the JD file is invalid."""
    ext = get_extension(file.filename or "")
    if ext not in ALLOWED_JD_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported JD file type '{ext}'. "
                "Please upload a PDF, DOCX, or TXT file."
            ),
        )


def validate_template_file(file: UploadFile, max_bytes: int) -> None:
    """Raise HTTPException if the custom template file is invalid."""
    ext = get_extension(file.filename or "")
    if ext not in ALLOWED_RESUME_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported template file type '{ext}'. "
                "Please upload a PDF or DOCX template file."
            ),
        )
    _validate_content_type(
        file,
        {
            "application/pdf",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        },
    )


def validate_file_size(data: bytes, max_bytes: int, label: str = "File") -> None:
    """Raise HTTPException if file data exceeds max_bytes."""
    if len(data) > max_bytes:
        mb = max_bytes // (1024 * 1024)
        raise HTTPException(
            status_code=413,
            detail=f"{label} exceeds the {mb} MB size limit.",
        )


def validate_jd_input(jd_text: str | None, jd_file_provided: bool) -> None:
    """Raise HTTPException if neither JD text nor JD file was provided."""
    has_text = jd_text and jd_text.strip()
    if not has_text and not jd_file_provided:
        raise HTTPException(
            status_code=400,
            detail="Please provide a job description — either paste it or upload a file.",
        )


def _validate_content_type(file: UploadFile, allowed: set[str]) -> None:
    """Soft content-type check (browsers may send wrong MIME types for DOCX)."""
    ct = (file.content_type or "").split(";")[0].strip()
    # Allow octet-stream as a fallback (common for DOCX on some browsers)
    if ct and ct not in allowed and ct != "application/octet-stream":
        # Log but do not block — extension check is the real gate
        pass
