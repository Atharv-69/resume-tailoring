"""
File utility helpers: temp-file lifecycle, filename sanitization.
"""
from __future__ import annotations

import os
import re
import tempfile
import contextlib
from pathlib import Path


ALLOWED_RESUME_EXTENSIONS = {".pdf", ".docx"}
ALLOWED_JD_EXTENSIONS = {".pdf", ".docx", ".txt"}

# Maximum filename length after sanitization
MAX_FILENAME_LEN = 80


def sanitize_filename(filename: str) -> str:
    """
    Strip directory traversal characters and limit length.
    Returns a safe basename with only alphanumeric, dash, underscore, dot chars.
    """
    # Take only the basename
    name = Path(filename).name
    # Replace any non-safe characters with underscore
    name = re.sub(r"[^\w.\-]", "_", name)
    # Truncate
    if len(name) > MAX_FILENAME_LEN:
        stem = Path(name).stem[:MAX_FILENAME_LEN]
        suffix = Path(name).suffix
        name = stem + suffix
    return name or "upload"


def get_extension(filename: str) -> str:
    """Return lowercase file extension including the dot."""
    return Path(filename).suffix.lower()


@contextlib.contextmanager
def temp_file(suffix: str = "", prefix: str = "art_"):
    """
    Context manager that creates a temp file, yields its path,
    and deletes it afterwards regardless of exceptions.
    """
    fd, path = tempfile.mkstemp(suffix=suffix, prefix=prefix)
    try:
        os.close(fd)
        yield path
    finally:
        try:
            os.unlink(path)
        except FileNotFoundError:
            pass
