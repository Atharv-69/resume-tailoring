"""
Cover letter document generator.

Produces professional DOCX and PDF cover letters.
When a ResumeStyle is provided the same font family is used so the cover
letter visually matches the tailored resume.
"""
from __future__ import annotations

import io
import logging
from typing import Optional, TYPE_CHECKING

from app.models.schemas import TailoredResult
from app.utils.link_utils import (
    append_docx_text_with_links,
    build_link_maps,
    linkify_rl_markup,
)

if TYPE_CHECKING:
    from app.services.style_extractor import ResumeStyle

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# DOCX Generation
# ─────────────────────────────────────────────────────────────────────────────

def generate_cover_letter_docx(result: TailoredResult,
                                style: Optional["ResumeStyle"] = None,
                                source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """Return a DOCX cover letter as bytes."""
    from app.services.style_extractor import DEFAULT_STYLE
    s = style or DEFAULT_STYLE
    contact_links, content_links = build_link_maps(result, source_links)

    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()

    for section in doc.sections:
        section.top_margin    = Inches(max(0.75, s.margin_top))
        section.bottom_margin = Inches(max(0.75, s.margin_bottom))
        section.left_margin   = Inches(max(0.9,  s.margin_left))
        section.right_margin  = Inches(max(0.9,  s.margin_right))

    candidate = result.candidate
    job = result.job
    cover = result.cover_letter

    def para(text: str, bold: bool = False, size: float = 11.0,
             align=WD_ALIGN_PARAGRAPH.LEFT, space_before: float = 0,
             space_after: float = 4, color=None, font: str = None,
             link_map: Optional[dict[str, str]] = None):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after  = Pt(space_after)
        if link_map is not None:
            append_docx_text_with_links(
                p._p, doc.part, text,
                link_map=link_map,
                font_name=font or s.body_font,
                font_size_pt=size,
                bold=bold,
                base_color_rgb=color,
                link_color_rgb=s.accent_color_rgb,
            )
        else:
            run = p.add_run(text)
            run.font.name = font or s.body_font
            run.font.size = Pt(size)
            run.font.bold = bold
            if color:
                run.font.color.rgb = RGBColor(*color)
        return p

    # ── Candidate header ──────────────────────────────────────────────────────
    para(candidate.name.upper(), bold=True, size=s.name_size * 0.75,
         color=s.accent_color_rgb, space_after=2, font=s.name_font)

    contacts = [
        p for p in [
            candidate.email, candidate.phone, candidate.location,
            candidate.linkedin, candidate.github, candidate.portfolio,
        ] if p
    ]
    if contacts:
        para(" | ".join(contacts), size=s.contact_size,
             color=s.contact_color_rgb, space_after=10, font=s.contact_font,
             link_map=contact_links)

    # ── Divider ───────────────────────────────────────────────────────────────
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after  = Pt(12)
    pPr  = p_div._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "6")
    bot.set(qn("w:space"), "1")
    r, g, b = s.accent_color_rgb
    bot.set(qn("w:color"), f"{r:02X}{g:02X}{b:02X}")
    pBdr.append(bot)
    pPr.append(pBdr)

    # ── Body ──────────────────────────────────────────────────────────────────
    paragraphs = [p.strip() for p in cover.split("\n\n") if p.strip()]
    if not paragraphs:
        paragraphs = [cover.strip()]

    body_sz = max(10.0, s.body_size)
    for i, paragraph_text in enumerate(paragraphs):
        space_after = 8 if i < len(paragraphs) - 1 else 12
        para(paragraph_text, size=body_sz, space_after=space_after, space_before=0,
             link_map=content_links)

    # ── Signature ─────────────────────────────────────────────────────────────
    para("Sincerely,", size=body_sz, space_after=20)
    para(candidate.name, bold=True, size=body_sz, color=s.accent_color_rgb)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# PDF Generation
# ─────────────────────────────────────────────────────────────────────────────

def generate_cover_letter_pdf(result: TailoredResult,
                               style: Optional["ResumeStyle"] = None,
                               source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """Return a PDF cover letter as bytes using ReportLab."""
    from app.services.style_extractor import DEFAULT_STYLE, map_to_rl_font
    s = style or DEFAULT_STYLE
    contact_links, content_links = build_link_maps(result, source_links)
    accent_hex = f"#{s.accent_color_rgb[0]:02x}{s.accent_color_rgb[1]:02x}{s.accent_color_rgb[2]:02x}"

    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors as rl_colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, HRFlowable
    from reportlab.lib.enums import TA_LEFT
    from xml.sax.saxutils import escape as _xml_escape

    def _c(rgb):
        return rl_colors.Color(rgb[0] / 255, rgb[1] / 255, rgb[2] / 255)

    ACCENT = _c(s.accent_color_rgb)
    BODY_C = _c(s.body_color_rgb)
    GRAY   = _c(s.contact_color_rgb)

    name_fn  = map_to_rl_font(s.name_font, bold=True)
    body_fn  = map_to_rl_font(s.body_font)
    body_bfn = map_to_rl_font(s.body_font, bold=True)
    cont_fn  = map_to_rl_font(s.contact_font)

    body_sz = max(10.0, s.body_size)
    name_sz = round(s.name_size * 0.75, 1)

    def _leading(size: float) -> float:
        return max(size * 1.25, size + 4)

    def ps(name, **kw):
        return ParagraphStyle(name, **kw)

    name_style = ps("CLName",
        fontName=name_fn, fontSize=name_sz,
        leading=_leading(name_sz),
        textColor=ACCENT, alignment=TA_LEFT,
        spaceAfter=2, spaceBefore=0)

    contact_style = ps("CLContact",
        fontName=cont_fn, fontSize=s.contact_size,
        leading=_leading(s.contact_size),
        textColor=GRAY, alignment=TA_LEFT,
        spaceAfter=4, spaceBefore=0)

    body_style = ps("CLBody",
        fontName=body_fn, fontSize=body_sz,
        leading=_leading(body_sz),
        textColor=BODY_C, alignment=TA_LEFT,
        spaceAfter=9, spaceBefore=0)

    sig_style = ps("CLSig",
        fontName=body_bfn, fontSize=body_sz,
        leading=_leading(body_sz),
        textColor=ACCENT, alignment=TA_LEFT,
        spaceAfter=4, spaceBefore=18)


    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=letter,
        leftMargin=max(0.9, s.margin_left)   * inch,
        rightMargin=max(0.9, s.margin_right) * inch,
        topMargin=max(0.75, s.margin_top)    * inch,
        bottomMargin=max(0.75, s.margin_bottom) * inch,
    )

    story = []
    c     = result.candidate
    cover = result.cover_letter

    story.append(Paragraph(_xml_escape(c.name.upper() or "CANDIDATE NAME"), name_style))

    contacts = [p for p in [c.email, c.phone, c.location, c.linkedin, c.github, c.portfolio] if p]
    if contacts:
        story.append(Paragraph(
            linkify_rl_markup(" | ".join(contacts), link_map=contact_links, link_hex=accent_hex),
            contact_style,
        ))

    story.append(HRFlowable(
        width="100%", thickness=0.8, color=ACCENT,
        spaceAfter=16, spaceBefore=4, lineCap="square",
    ))

    paragraphs = [p.strip() for p in cover.split("\n\n") if p.strip()]
    if not paragraphs:
        paragraphs = [cover.strip()]

    for p_text in paragraphs:
        story.append(Paragraph(
            linkify_rl_markup(p_text, link_map=content_links, link_hex=accent_hex),
            body_style,
        ))

    story.append(Paragraph("Sincerely,", body_style))
    story.append(Paragraph(_xml_escape(c.name or "Candidate Name"), sig_style))

    doc.build(story)
    return buf.getvalue()
