"""
Hyperlink extraction, normalization, and rendering helpers for DOCX and PDF.

Ensures clickable links from uploaded PDF/DOCX resumes (LinkedIn, GitHub,
portfolio, email, project/certification URLs) are preserved as real clickable
hyperlinks in all generated PDF and DOCX outputs.
"""
from __future__ import annotations

import copy
import re
from typing import Optional
from xml.sax.saxutils import escape as _xml_escape

# Generic anchor words that should only be auto-linked in contact lines
# (so e.g. "GitHub Actions" in an experience bullet isn't turned into a profile link).
_CONTACT_GENERIC_LABELS = {
    "email", "mail", "linkedin", "github", "gitlab", "portfolio",
    "website", "site", "web", "blog", "profile",
}

_URL_OR_EMAIL_RE = re.compile(
    r"(?P<full_url>https?://[^\s<>()|\"']+)"
    r"|(?P<email>[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})"
    r"|(?P<bare_url>(?:www\.|linkedin\.com/in/|linkedin\.com/pub/|github\.com/|gitlab\.com/)[^\s<>()|\"']+)",
    re.IGNORECASE,
)


def normalize_url(raw: str) -> str:
    """Normalize an extracted URL, bare domain, or email into a valid href."""
    val = (raw or "").strip().rstrip(".,;:")
    if not val:
        return ""
    low = val.lower()
    if low.startswith(("http://", "https://", "mailto:")):
        return val
    if "@" in val and " " not in val and "/" not in val:
        return f"mailto:{val}"
    if val.startswith("//"):
        return f"https:{val}"
    return f"https://{val}"


def display_url_text(raw: str) -> str:
    """Keep clean display text while stripping redundant mailto: prefix if present."""
    val = (raw or "").strip()
    if val.lower().startswith("mailto:"):
        return val[7:]
    return val


def _looks_like_url_or_domain(val: str) -> bool:
    v = (val or "").strip().lower()
    if not v or " " in v:
        return False
    return v.startswith(("http://", "https://", "mailto:", "www.")) or ("." in v)


def merge_source_links_into_result(result, source_links: list[tuple[str, str]]) -> None:
    """
    Backfill or enrich candidate contact fields on TailoredResult using
    exact hyperlinks extracted from the uploaded PDF/DOCX resume.
    """
    if not source_links or not result:
        return

    c = result.candidate
    for label, raw_url in source_links:
        href = normalize_url(raw_url)
        if not href:
            continue
        low_url = href.lower()
        low_lbl = (label or "").strip().lower()

        if low_url.startswith("mailto:"):
            if not c.email:
                c.email = display_url_text(href)
            continue

        if "linkedin.com" in low_url:
            if not c.linkedin:
                c.linkedin = href
            continue

        if "github.com" in low_url and low_url.rstrip("/").count("/") <= 3:
            if not c.github:
                c.github = href
            continue

        if low_lbl in ("portfolio", "website", "personal website", "site", "blog") and not c.portfolio:
            c.portfolio = href


def build_link_maps(
    result,
    source_links: Optional[list[tuple[str, str]]] = None,
) -> tuple[dict[str, str], dict[str, str]]:
    """
    Build (contact_link_map, content_link_map) mapping lowercase anchor labels
    to normalized href URLs.
    """
    contact_map: dict[str, str] = {}
    content_map: dict[str, str] = {}

    for label, raw_url in (source_links or []):
        href = normalize_url(raw_url)
        if not href:
            continue
        clean_lbl = " ".join((label or "").strip().split())
        if not clean_lbl or len(clean_lbl) < 3:
            continue
        low_lbl = clean_lbl.lower()

        # Contact-level label mapping (including generic labels like "LinkedIn", "GitHub")
        if low_lbl in _CONTACT_GENERIC_LABELS or "linkedin.com" in href.lower() or "github.com" in href.lower():
            contact_map.setdefault(low_lbl, href)
            if "linkedin.com" in href.lower():
                contact_map.setdefault("linkedin", href)
            if "github.com" in href.lower() and href.rstrip("/").count("/") <= 3:
                contact_map.setdefault("github", href)
        else:
            contact_map.setdefault(low_lbl, href)

        # Content-level anchor mapping: only specific multi-char labels (project names,
        # "Live Demo", "View Certificate", URLs, etc.), never generic single words like "github".
        if low_lbl not in _CONTACT_GENERIC_LABELS and len(clean_lbl) >= 4:
            content_map.setdefault(low_lbl, href)

    if result and getattr(result, "candidate", None):
        c = result.candidate
        if c.email and "@" in c.email:
            contact_map.setdefault(c.email.strip().lower(), normalize_url(c.email))
        if c.linkedin and _looks_like_url_or_domain(c.linkedin):
            contact_map.setdefault(c.linkedin.strip().lower(), normalize_url(c.linkedin))
        if c.github and _looks_like_url_or_domain(c.github):
            contact_map.setdefault(c.github.strip().lower(), normalize_url(c.github))
        if c.portfolio and _looks_like_url_or_domain(c.portfolio):
            contact_map.setdefault(c.portfolio.strip().lower(), normalize_url(c.portfolio))

    return contact_map, content_map


def split_text_with_links(
    text: str,
    link_map: Optional[dict[str, str]] = None,
) -> list[tuple[str, Optional[str]]]:
    """
    Split *text* into [(segment_text, href_or_None), ...], detecting:
      1. Explicit URLs (https://..., http://..., www...., linkedin.com/..., github.com/...)
      2. Explicit email addresses (mailto:...)
      3. Known anchor phrases from *link_map* (longest match first, boundary-safe)
    """
    if not text:
        return [("", None)]

    # Build a combined regex with explicit URL/email patterns first, then anchor keys.
    anchor_keys = sorted(
        (k for k in (link_map or {}) if k),
        key=len,
        reverse=True,
    )
    anchor_pattern = ""
    if anchor_keys:
        escaped_keys = "|".join(re.escape(k) for k in anchor_keys)
        anchor_pattern = rf"|(?P<anchor>(?<![\w/.]){escaped_keys}(?![\w/]))"

    combined = re.compile(_URL_OR_EMAIL_RE.pattern + anchor_pattern, re.IGNORECASE)

    parts: list[tuple[str, Optional[str]]] = []
    pos = 0
    for m in combined.finditer(text):
        start, end = m.span()
        if start > pos:
            parts.append((text[pos:start], None))

        matched = m.group(0)
        trailing = ""
        if m.lastgroup in ("full_url", "bare_url"):
            while matched and matched[-1] in ".,;:)]}":
                trailing = matched[-1] + trailing
                matched = matched[:-1]

        if m.lastgroup in ("full_url", "bare_url", "email"):
            href = normalize_url(matched)
        else:
            href = (link_map or {}).get(matched.strip().lower())

        if href:
            parts.append((matched, href))
        else:
            parts.append((matched, None))

        if trailing:
            parts.append((trailing, None))

        pos = end

    if pos < len(text):
        parts.append((text[pos:], None))

    return parts or [(text, None)]


def linkify_rl_markup(
    text: str,
    link_map: Optional[dict[str, str]] = None,
    link_hex: str = "#1F3864",
    underline: bool = False,
) -> str:
    """
    Convert *text* into XML-escaped ReportLab Paragraph markup with clickable
    <a href="..."> tags for URLs, emails, and matched anchor labels.
    """
    chunks = split_text_with_links(text, link_map)
    out: list[str] = []
    for seg, href in chunks:
        esc_seg = _xml_escape(seg)
        if href:
            esc_href = _xml_escape(href, {'"': "&quot;", "'": "&apos;"})
            inner = f"<u>{esc_seg}</u>" if underline else esc_seg
            out.append(f'<a href="{esc_href}" color="{link_hex}">{inner}</a>')
        else:
            out.append(esc_seg)
    return "".join(out)


def append_docx_text_with_links(
    p_elem,
    part,
    text: str,
    link_map: Optional[dict[str, str]] = None,
    base_rPr=None,
    font_name: Optional[str] = None,
    font_size_pt: Optional[float] = None,
    bold: bool = False,
    italic: bool = False,
    base_color_rgb: Optional[tuple[int, int, int]] = None,
    link_color_rgb: Optional[tuple[int, int, int]] = None,
    underline_links: bool = True,
) -> None:
    """
    Append text runs and genuine clickable <w:hyperlink r:id="..."> elements
    to a Word w:p XML element *p_elem*.
    """
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from lxml import etree

    W      = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    R_NS   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    XML_NS = "http://www.w3.org/XML/1998/namespace"

    def _build_rPr(is_link: bool):
        if base_rPr is not None:
            rPr = copy.deepcopy(base_rPr)
        else:
            rPr = etree.Element(f"{{{W}}}rPr")
            if font_name:
                rFonts = etree.SubElement(rPr, f"{{{W}}}rFonts")
                rFonts.set(f"{{{W}}}ascii", font_name)
                rFonts.set(f"{{{W}}}hAnsi", font_name)
                rFonts.set(f"{{{W}}}cs", font_name)
            if bold:
                etree.SubElement(rPr, f"{{{W}}}b")
            if italic:
                etree.SubElement(rPr, f"{{{W}}}i")
            if font_size_pt is not None:
                half_pts = str(int(round(font_size_pt * 2)))
                sz = etree.SubElement(rPr, f"{{{W}}}sz")
                sz.set(f"{{{W}}}val", half_pts)
                szCs = etree.SubElement(rPr, f"{{{W}}}szCs")
                szCs.set(f"{{{W}}}val", half_pts)
            if base_color_rgb is not None and not is_link:
                col = etree.SubElement(rPr, f"{{{W}}}color")
                col.set(f"{{{W}}}val", f"{base_color_rgb[0]:02X}{base_color_rgb[1]:02X}{base_color_rgb[2]:02X}")

        if is_link:
            if link_color_rgb is not None:
                for existing in rPr.findall(f"{{{W}}}color"):
                    rPr.remove(existing)
                col = etree.SubElement(rPr, f"{{{W}}}color")
                col.set(f"{{{W}}}val", f"{link_color_rgb[0]:02X}{link_color_rgb[1]:02X}{link_color_rgb[2]:02X}")
            if underline_links and rPr.find(f"{{{W}}}u") is None:
                u = etree.SubElement(rPr, f"{{{W}}}u")
                u.set(f"{{{W}}}val", "single")
        return rPr

    chunks = split_text_with_links(text, link_map)
    for seg, href in chunks:
        if not seg and len(chunks) > 1:
            continue
        r_elem = etree.Element(f"{{{W}}}r")
        rPr = _build_rPr(is_link=bool(href))
        if len(rPr):
            r_elem.append(rPr)

        t_elem = etree.SubElement(r_elem, f"{{{W}}}t")
        t_elem.text = seg if seg is not None else ""
        if seg and (seg != seg.strip()):
            t_elem.set(f"{{{XML_NS}}}space", "preserve")

        if href and part is not None:
            r_id = part.relate_to(href, RT.HYPERLINK, is_external=True)
            hl = etree.SubElement(p_elem, f"{{{W}}}hyperlink")
            hl.set(f"{{{R_NS}}}id", r_id)
            hl.append(r_elem)
        else:
            p_elem.append(r_elem)
