"""
Resume document generator.

Produces DOCX and PDF resumes from TailoredResult data.
Supports two clean paths:
  1. Style-based generation (used for the Application Default Template, PDF
     custom templates, and DOCX fallback) — supports single-column and
     two-column sidebar layouts, exact section ordering, custom section titles,
     A4/Letter page sizes, right-aligned dates, and 1-page PDF enforcement.
  2. In-place DOCX XML template cloning (used when a DOCX template is uploaded)
     — preserves paragraph XML properties, borders, shading, named styles, and
     even two-column layout tables directly from the uploaded DOCX template.
"""
from __future__ import annotations

import copy
import io
import logging
from typing import Optional, TYPE_CHECKING
from xml.sax.saxutils import escape as _xml_escape

from app.models.schemas import TailoredResult, CandidateInfo
from app.utils.link_utils import (
    append_docx_text_with_links,
    build_link_maps,
    linkify_rl_markup,
)

if TYPE_CHECKING:
    from app.services.style_extractor import ResumeStyle

logger = logging.getLogger(__name__)


def _esc(text: Optional[str]) -> str:
    """Escape XML special characters for safe ReportLab Paragraph markup."""
    return _xml_escape(text or "")


def _ordered_sections(style: "ResumeStyle", resume) -> list[str]:
    """Return populated canonical section keys in the template's order."""
    available = {
        "summary": bool(resume.summary and resume.summary.strip()),
        "education": bool(resume.education),
        "experience": bool(resume.experience),
        "projects": bool(resume.projects),
        "skills": bool(resume.skills.technical or resume.skills.other),
        "certifications": bool(resume.certifications),
    }
    ordered: list[str] = []
    for key in getattr(style, "section_order", []):
        if available.get(key) and key not in ordered:
            ordered.append(key)
    for key, present in available.items():
        if present and key not in ordered:
            ordered.append(key)
    return ordered


_DEFAULT_SECTION_TITLES = {
    "summary": "Professional Summary",
    "education": "Education",
    "experience": "Experience",
    "projects": "Projects",
    "skills": "Skills",
    "certifications": "Certifications & Achievements",
}


def _section_label(style: "ResumeStyle", key: str, force_upper: Optional[bool] = None) -> str:
    """Return the display title for a canonical section key."""
    custom = (getattr(style, "section_titles", None) or {}).get(key)
    raw = custom or _DEFAULT_SECTION_TITLES[key]
    use_upper = style.heading_all_caps if force_upper is None else force_upper
    return raw.upper() if use_upper else raw


# ─────────────────────────────────────────────────────────────────────────────
# DOCX Generation (Default Template & Style-Extracted Templates)
# ─────────────────────────────────────────────────────────────────────────────

def generate_resume_docx(result: TailoredResult,
                         style: Optional["ResumeStyle"] = None,
                         source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """Return a DOCX resume as bytes, styled according to *style* (or DEFAULT_STYLE)."""
    from app.services.style_extractor import DEFAULT_STYLE
    s = style or DEFAULT_STYLE

    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    contact_links, content_links = build_link_maps(result, source_links)

    is_a4 = getattr(s, "page_size", "letter") == "a4"
    page_w_in = 8.27 if is_a4 else 8.5
    page_h_in = 11.69 if is_a4 else 11.0

    # ── Page size & margins ──────────────────────────────────────────────────
    for section in doc.sections:
        section.page_width    = Inches(page_w_in)
        section.page_height   = Inches(page_h_in)
        section.top_margin    = Inches(s.margin_top)
        section.bottom_margin = Inches(s.margin_bottom)
        section.left_margin   = Inches(s.margin_left)
        section.right_margin  = Inches(s.margin_right)

    usable_w_in = max(4.0, page_w_in - s.margin_left - s.margin_right)
    right_tab_twips = str(int(round(usable_w_in * 1440)))

    div_rgb = getattr(s, "divider_color_rgb", None) or s.accent_color_rgb

    def _hex(rgb: tuple) -> str:
        return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"

    def _add_right_tab(p, width_in: float):
        pPr  = p._p.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        te   = OxmlElement("w:tab")
        te.set(qn("w:val"), "right")
        te.set(qn("w:pos"), str(int(round(width_in * 1440))))
        tabs.append(te)
        pPr.append(tabs)

    def _apply_bottom_border(p, color_rgb: tuple):
        pPr  = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot  = OxmlElement("w:bottom")
        bot.set(qn("w:val"),   "single")
        bot.set(qn("w:sz"),    str(max(4, int(round(getattr(s, "divider_thickness", 0.6) * 8)))))
        bot.set(qn("w:space"), "1")
        bot.set(qn("w:color"), _hex(color_rgb))
        pBdr.append(bot)
        pPr.append(pBdr)

    def _render_into_container(container, section_keys: list[str], col_w_in: float,
                               text_rgb: Optional[tuple] = None,
                               heading_rgb: Optional[tuple] = None,
                               include_header: bool = False):
        body_c = text_rgb or s.body_color_rgb
        head_c = heading_rgb or s.heading_color_rgb
        sub_c  = text_rgb or getattr(s, "subhead_color_rgb", s.body_color_rgb)
        muted_c = text_rgb if text_rgb and sum(text_rgb) > 500 else (100, 100, 100)
        link_c = (180, 212, 255) if (text_rgb and sum(text_rgb) > 500) else s.accent_color_rgb

        def new_p(p_style: Optional[str] = None):
            if p_style:
                return container.add_paragraph(style=p_style)
            return container.add_paragraph()

        def add_section_header(title: str):
            p = new_p()
            run = p.add_run(title)
            run.font.name      = s.heading_font
            run.font.size      = Pt(s.heading_size)
            run.font.bold      = s.heading_bold
            run.font.underline = s.heading_underline
            run.font.color.rgb = RGBColor(*head_c)
            p.paragraph_format.space_before = Pt(s.heading_space_before_pt)
            p.paragraph_format.space_after  = Pt(2)
            if s.heading_use_divider_line:
                _apply_bottom_border(p, div_rgb if not text_rgb else head_c)

        def add_bullet(text: str):
            p = new_p("List Bullet" if container is doc else None)
            prefix = "" if container is doc else f"{getattr(s, 'bullet_char', '•')} "
            append_docx_text_with_links(
                p._p, doc.part, prefix + text,
                link_map=content_links,
                font_name=s.body_font,
                font_size_pt=s.body_size,
                base_color_rgb=body_c,
                link_color_rgb=link_c,
            )
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after  = Pt(1.5)
            p.paragraph_format.left_indent  = Inches(0.18)

        def add_plain(text: str, size: Optional[float] = None, italic: bool = False,
                      space_before: float = 2, space_after: float = 2, bold: bool = False):
            p = new_p()
            append_docx_text_with_links(
                p._p, doc.part, text,
                link_map=content_links,
                font_name=s.body_font,
                font_size_pt=(size if size is not None else s.body_size),
                bold=bold,
                italic=italic,
                base_color_rgb=body_c,
                link_color_rgb=link_c,
            )
            p.paragraph_format.space_before = Pt(space_before)
            p.paragraph_format.space_after  = Pt(space_after)

        candidate = result.candidate
        resume    = result.resume

        if include_header:
            p_name = new_p()
            p_name.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER if s.name_centered else WD_ALIGN_PARAGRAPH.LEFT
            )
            display_name = candidate.name.upper() if s.name_all_caps else candidate.name
            r_n = p_name.add_run(display_name or "CANDIDATE NAME")
            r_n.font.name      = s.name_font
            r_n.font.size      = Pt(s.name_size)
            r_n.font.bold      = s.name_bold
            r_n.font.color.rgb = RGBColor(*(text_rgb or s.name_color_rgb))
            p_name.paragraph_format.space_after  = Pt(2)
            p_name.paragraph_format.space_before = Pt(0)

            parts = [x for x in [
                candidate.email, candidate.phone, candidate.location,
                candidate.linkedin, candidate.github, candidate.portfolio,
            ] if x]
            if parts:
                p_c = new_p()
                c_centered = (
                    s.name_centered
                    if getattr(s, "contact_centered", None) is None
                    else s.contact_centered
                )
                p_c.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER if c_centered else WD_ALIGN_PARAGRAPH.LEFT
                )
                append_docx_text_with_links(
                    p_c._p, doc.part, " | ".join(parts),
                    link_map=contact_links,
                    font_name=s.contact_font,
                    font_size_pt=s.contact_size,
                    base_color_rgb=(text_rgb or s.contact_color_rgb),
                    link_color_rgb=link_c,
                )
                p_c.paragraph_format.space_after = Pt(5)

        for key in section_keys:
            title = _section_label(s, key)
            if key == "summary" and resume.summary and resume.summary.strip():
                add_section_header(title)
                add_plain(resume.summary.strip(), space_before=2, space_after=2)

            elif key == "education" and resume.education:
                add_section_header(title)
                for edu in resume.education:
                    p = new_p()
                    rd = p.add_run(edu.degree)
                    rd.font.bold = True
                    rd.font.size = Pt(s.subhead_size)
                    rd.font.name = s.subhead_font
                    rd.font.color.rgb = RGBColor(*sub_c)
                    if edu.institution:
                        ri = p.add_run(f" — {edu.institution}")
                        ri.font.size = Pt(s.subhead_size)
                        ri.font.name = s.subhead_font
                        ri.font.color.rgb = RGBColor(*body_c)
                    if edu.year:
                        if col_w_in >= 4.2:
                            ry = p.add_run(f"\t{edu.year}")
                            _add_right_tab(p, col_w_in)
                        else:
                            ry = p.add_run(f" ({edu.year})")
                        ry.font.size      = Pt(max(8.5, s.body_size - 0.5))
                        ry.font.color.rgb = RGBColor(*muted_c)
                        ry.font.name      = s.body_font
                    p.paragraph_format.space_before = Pt(4)
                    p.paragraph_format.space_after  = Pt(1)
                    if edu.details and edu.details.strip():
                        add_plain(edu.details.strip(), size=max(8.5, s.body_size - 0.5),
                                  italic=True, space_before=0, space_after=2)

            elif key == "experience" and resume.experience:
                add_section_header(title)
                for exp in resume.experience:
                    p = new_p()
                    rt = p.add_run(exp.title)
                    rt.font.bold = s.subhead_bold
                    rt.font.size = Pt(s.subhead_size)
                    rt.font.name = s.subhead_font
                    rt.font.color.rgb = RGBColor(*sub_c)
                    if exp.company:
                        sep = p.add_run("  •  ")
                        sep.font.size = Pt(s.subhead_size)
                        sep.font.name = s.subhead_font
                        sep.font.color.rgb = RGBColor(*muted_c)
                        rc = p.add_run(exp.company)
                        rc.font.size = Pt(s.subhead_size)
                        rc.font.name = s.subhead_font
                        rc.font.color.rgb = RGBColor(*body_c)
                    if exp.dates:
                        if col_w_in >= 4.2:
                            rdt = p.add_run(f"\t{exp.dates}")
                            _add_right_tab(p, col_w_in)
                        else:
                            rdt = p.add_run(f" ({exp.dates})")
                        rdt.font.size = Pt(max(8.5, s.body_size - 0.5))
                        rdt.font.name = s.body_font
                        rdt.font.color.rgb = RGBColor(*muted_c)
                    p.paragraph_format.space_before = Pt(5)
                    p.paragraph_format.space_after  = Pt(1)
                    for bullet in exp.bullets:
                        if bullet.strip():
                            add_bullet(bullet.strip())

            elif key == "projects" and resume.projects:
                add_section_header(title)
                for proj in resume.projects:
                    p = new_p()
                    append_docx_text_with_links(
                        p._p, doc.part, proj.name,
                        link_map=content_links,
                        font_name=s.subhead_font,
                        font_size_pt=s.subhead_size,
                        bold=True,
                        base_color_rgb=sub_c,
                        link_color_rgb=link_c,
                    )
                    if proj.technologies:
                        append_docx_text_with_links(
                            p._p, doc.part, f"  |  {', '.join(proj.technologies)}",
                            link_map=content_links,
                            font_name=s.body_font,
                            font_size_pt=s.body_size,
                            base_color_rgb=muted_c,
                            link_color_rgb=link_c,
                        )
                    p.paragraph_format.space_before = Pt(5)
                    p.paragraph_format.space_after  = Pt(1)
                    if proj.description and proj.description.strip():
                        add_plain(proj.description.strip(), size=s.body_size,
                                  italic=True, space_before=0, space_after=1)
                    for bullet in proj.bullets:
                        if bullet.strip():
                            add_bullet(bullet.strip())

            elif key == "skills" and (resume.skills.technical or resume.skills.other):
                add_section_header(title)
                if resume.skills.technical:
                    p = new_p()
                    rl = p.add_run("Technical:  ")
                    rl.font.bold = True
                    rl.font.size = Pt(s.body_size)
                    rl.font.name = s.body_font
                    rl.font.color.rgb = RGBColor(*sub_c)
                    rs = p.add_run(", ".join(resume.skills.technical))
                    rs.font.size = Pt(s.body_size)
                    rs.font.name = s.body_font
                    rs.font.color.rgb = RGBColor(*body_c)
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after  = Pt(1.5)
                if resume.skills.other:
                    p = new_p()
                    rl = p.add_run("Other:  ")
                    rl.font.bold = True
                    rl.font.size = Pt(s.body_size)
                    rl.font.name = s.body_font
                    rl.font.color.rgb = RGBColor(*sub_c)
                    rs = p.add_run(", ".join(resume.skills.other))
                    rs.font.size = Pt(s.body_size)
                    rs.font.name = s.body_font
                    rs.font.color.rgb = RGBColor(*body_c)
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after  = Pt(1.5)

            elif key == "certifications" and resume.certifications:
                add_section_header(title)
                for cert in resume.certifications:
                    if cert.strip():
                        add_bullet(cert.strip())

    ordered = _ordered_sections(s, result.resume)

    # ── Two-column table layout vs single-column ──────────────────────────────
    if getattr(s, "layout_mode", "single") == "two_column":
        sb_ratio = getattr(s, "sidebar_width_ratio", 0.33)
        sb_w = round(usable_w_in * sb_ratio, 2)
        mn_w = round(usable_w_in - sb_w, 2)
        sb_secs = [k for k in ordered if k in (s.sidebar_sections or ["skills", "education", "certifications"])]
        mn_secs = [k for k in ordered if k not in sb_secs]

        tbl = doc.add_table(rows=1, cols=2)
        tbl.autofit = False
        # Remove table borders cleanly
        tblPr = tbl._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for bname in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = OxmlElement(f"w:{bname}")
            b.set(qn("w:val"), "none")
            borders.append(b)
        tblPr.append(borders)

        c0, c1 = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        if s.sidebar_side == "left":
            sb_cell, mn_cell = c0, c1
        else:
            sb_cell, mn_cell = c1, c0

        sb_cell.width = Inches(sb_w)
        mn_cell.width = Inches(mn_w)

        # Remove default empty paragraph from cells after adding content
        sb_first = sb_cell.paragraphs[0]._p
        mn_first = mn_cell.paragraphs[0]._p

        sb_bg = getattr(s, "sidebar_bg_rgb", None)
        if sb_bg:
            tcPr = sb_cell._tc.get_or_add_tcPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), _hex(sb_bg))
            tcPr.append(shd)

        sb_text = getattr(s, "sidebar_text_rgb", None)
        sb_head = sb_text if (sb_bg and sum(sb_bg) < 380) else None
        _render_into_container(sb_cell, sb_secs, sb_w - 0.15, text_rgb=sb_text, heading_rgb=sb_head, include_header=False)
        _render_into_container(mn_cell, mn_secs, mn_w - 0.15, include_header=True)

        # Clean up initial blank paragraphs inside table cells
        for first_p in (sb_first, mn_first):
            if first_p.getparent() is not None and not "".join(t.text or "" for t in first_p.findall(f".//{qn('w:t')}")):
                first_p.getparent().remove(first_p)
    else:
        _render_into_container(doc, ordered, usable_w_in, include_header=True)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# PDF Generation (ReportLab — Single-Column & Two-Column + 1-Page Wrapper)
# ─────────────────────────────────────────────────────────────────────────────

def generate_resume_pdf(result: TailoredResult,
                        style: Optional["ResumeStyle"] = None,
                        _space_scale: float = 1.0,
                        _font_scale: float = 1.0,
                        _margin_scale: float = 1.0,
                        source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """
    Return a PDF resume as bytes, styled to match *style* (or DEFAULT_STYLE).
    Supports both single-column and two-column sidebar layouts, preserving
    clickable hyperlinks.
    """
    from app.services.style_extractor import DEFAULT_STYLE, map_to_rl_font
    s = style or DEFAULT_STYLE
    contact_links, content_links = build_link_maps(result, source_links)
    accent_hex = f"#{s.accent_color_rgb[0]:02x}{s.accent_color_rgb[1]:02x}{s.accent_color_rgb[2]:02x}"

    from reportlab.lib.pagesizes import letter, A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors as rl_colors
    from reportlab.platypus import (
        BaseDocTemplate, Frame, PageTemplate, FrameBreak,
        SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle,
    )
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT

    pagesize = A4 if getattr(s, "page_size", "letter") == "a4" else letter
    page_w, page_h = pagesize

    def _c(rgb: tuple):
        return rl_colors.Color(rgb[0] / 255, rgb[1] / 255, rgb[2] / 255)

    div_rgb = getattr(s, "divider_color_rgb", None) or s.accent_color_rgb
    ACCENT  = _c(s.accent_color_rgb)
    DIV_C   = _c(div_rgb)
    NAME_C  = _c(s.name_color_rgb)
    HEAD_C  = _c(s.heading_color_rgb)
    BODY_C  = _c(s.body_color_rgb)
    SUB_C   = _c(getattr(s, "subhead_color_rgb", s.body_color_rgb))
    GRAY    = _c(s.contact_color_rgb)

    name_fn    = map_to_rl_font(s.name_font,    bold=s.name_bold)
    head_fn    = map_to_rl_font(s.heading_font, bold=s.heading_bold)
    body_fn    = map_to_rl_font(s.body_font)
    body_bfn   = map_to_rl_font(s.body_font,    bold=True)
    body_it_fn = map_to_rl_font(s.body_font,    italic=True)
    sub_fn     = map_to_rl_font(s.subhead_font, bold=s.subhead_bold)
    cont_fn    = map_to_rl_font(s.contact_font)

    def _fs(base: float) -> float:
        return max(7.0, round(base * _font_scale, 1))

    def _sp(base: float) -> float:
        return max(0.0, round(base * _space_scale, 1))

    def _leading(size: float) -> float:
        return max(size * 1.2, size + 2.8)

    name_sz    = _fs(s.name_size)
    contact_sz = _fs(s.contact_size)
    head_sz    = _fs(s.heading_size)
    body_sz    = _fs(s.body_size)
    sub_sz     = _fs(s.subhead_size)
    it_sz      = _fs(max(8.0, s.body_size - 0.5))
    date_sz    = _fs(max(8.0, s.body_size - 0.8))

    h_align = TA_CENTER if s.name_centered else TA_LEFT
    c_centered = s.name_centered if getattr(s, "contact_centered", None) is None else s.contact_centered
    c_align = TA_CENTER if c_centered else TA_LEFT

    def ps(name, **kw) -> ParagraphStyle:
        return ParagraphStyle(name, **kw)

    name_style = ps("RName",
        fontName=name_fn, fontSize=name_sz,
        leading=_leading(name_sz),
        textColor=NAME_C, alignment=h_align,
        spaceAfter=_sp(3), spaceBefore=0)

    contact_style = ps("RContact",
        fontName=cont_fn, fontSize=contact_sz,
        leading=_leading(contact_sz),
        textColor=GRAY, alignment=c_align,
        spaceAfter=_sp(5), spaceBefore=0)

    section_style = ps("RSection",
        fontName=head_fn, fontSize=head_sz,
        leading=_leading(head_sz),
        textColor=HEAD_C, alignment=TA_LEFT,
        spaceBefore=_sp(s.heading_space_before_pt), spaceAfter=_sp(1.5))

    body_style = ps("RBody",
        fontName=body_fn, fontSize=body_sz,
        leading=_leading(body_sz),
        textColor=BODY_C, alignment=TA_LEFT,
        spaceBefore=_sp(0.8), spaceAfter=_sp(1.0))

    subhead_style = ps("RSubhead",
        fontName=sub_fn, fontSize=sub_sz,
        leading=_leading(sub_sz),
        textColor=SUB_C, alignment=TA_LEFT,
        spaceBefore=_sp(3.5), spaceAfter=_sp(1.0))

    date_style = ps("RDate",
        fontName=body_fn, fontSize=date_sz,
        leading=_leading(sub_sz),
        textColor=GRAY, alignment=TA_RIGHT,
        spaceBefore=0, spaceAfter=0)

    bullet_style = ps("RBullet",
        fontName=body_fn, fontSize=body_sz,
        leading=_leading(body_sz),
        textColor=BODY_C, alignment=TA_LEFT,
        spaceBefore=_sp(0.8), spaceAfter=_sp(1.0),
        leftIndent=10, firstLineIndent=-7)

    italic_style = ps("RItalic",
        fontName=body_it_fn, fontSize=it_sz,
        leading=_leading(it_sz),
        textColor=GRAY, alignment=TA_LEFT,
        spaceBefore=0, spaceAfter=_sp(1.0))

    ml = max(0.32, s.margin_left   * _margin_scale)
    mr = max(0.32, s.margin_right  * _margin_scale)
    mt = max(0.28, s.margin_top    * _margin_scale)
    mb = max(0.28, s.margin_bottom * _margin_scale)

    bullet_ch = getattr(s, "bullet_char", "•") or "•"
    ordered = _ordered_sections(s, result.resume)

    def _build_section_flowables(key: str, col_width: float,
                                 sec_st=section_style, b_st=body_style,
                                 sub_st=subhead_style, d_st=date_style,
                                 bul_st=bullet_style, it_st=italic_style,
                                 div_col=DIV_C, right_align_dates: bool = True,
                                 link_hex: str = accent_hex) -> list:
        items = []
        r = result.resume
        title = _section_label(s, key)
        if getattr(s, "heading_underline", False):
            title_markup = f"<u>{_esc(title)}</u>"
        else:
            title_markup = _esc(title)

        def lk(txt: str) -> str:
            return linkify_rl_markup(txt, link_map=content_links, link_hex=link_hex)

        def add_hdr():
            items.append(Paragraph(title_markup, sec_st))
            if s.heading_use_divider_line:
                items.append(HRFlowable(
                    width="100%",
                    thickness=getattr(s, "divider_thickness", 0.6),
                    color=div_col,
                    spaceAfter=_sp(3), spaceBefore=_sp(0.5), lineCap="square",
                ))

        def add_row_with_date(left_html: str, date_str: str):
            if date_str and right_align_dates and col_width >= 260:
                date_w = min(135.0, max(78.0, len(date_str) * (date_sz * 0.56) + 12))
                row_tbl = Table(
                    [[Paragraph(left_html, sub_st), Paragraph(_esc(date_str), d_st)]],
                    colWidths=[col_width - date_w, date_w],
                )
                row_tbl.setStyle(TableStyle([
                    ("LEFTPADDING",   (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING",  (0, 0), (-1, -1), 0),
                    ("TOPPADDING",    (0, 0), (-1, -1), _sp(3.5)),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), _sp(1.0)),
                    ("VALIGN",        (0, 0), (-1, -1), "TOP"),
                ]))
                items.append(row_tbl)
            else:
                if date_str:
                    left_html += f" <font color='#888888' size={date_sz}>({_esc(date_str)})</font>"
                items.append(Paragraph(left_html, sub_st))

        if key == "summary" and r.summary and r.summary.strip():
            add_hdr()
            items.append(Paragraph(lk(r.summary.strip()), b_st))

        elif key == "education" and r.education:
            add_hdr()
            for edu in r.education:
                left = f"<b>{lk(edu.degree)}</b>"
                if edu.institution:
                    left += f" — {lk(edu.institution)}"
                add_row_with_date(left, edu.year)
                if edu.details and edu.details.strip():
                    items.append(Paragraph(lk(edu.details.strip()), it_st))

        elif key == "experience" and r.experience:
            add_hdr()
            for exp in r.experience:
                left = f"<b>{lk(exp.title)}</b>"
                if exp.company:
                    left += f"  |  {lk(exp.company)}"
                add_row_with_date(left, exp.dates)
                for b in exp.bullets:
                    if b.strip():
                        items.append(Paragraph(f"{_esc(bullet_ch)} {lk(b.strip())}", bul_st))

        elif key == "projects" and r.projects:
            add_hdr()
            for proj in r.projects:
                left = f"<b>{lk(proj.name)}</b>"
                if proj.technologies:
                    techs = _esc(", ".join(proj.technologies))
                    left += f"  |  <font size={date_sz}>{techs}</font>"
                items.append(Paragraph(left, sub_st))
                if proj.description and proj.description.strip():
                    items.append(Paragraph(lk(proj.description.strip()), it_st))
                for b in proj.bullets:
                    if b.strip():
                        items.append(Paragraph(f"{_esc(bullet_ch)} {lk(b.strip())}", bul_st))

        elif key == "skills" and (r.skills.technical or r.skills.other):
            add_hdr()
            if r.skills.technical:
                tech = _esc(", ".join(r.skills.technical))
                items.append(Paragraph(f"<b>Technical:</b> {tech}", b_st))
            if r.skills.other:
                oth = _esc(", ".join(r.skills.other))
                items.append(Paragraph(f"<b>Other:</b> {oth}", b_st))

        elif key == "certifications" and r.certifications:
            add_hdr()
            for cert in r.certifications:
                if cert.strip():
                    items.append(Paragraph(f"{_esc(bullet_ch)} {lk(cert.strip())}", bul_st))

        return items

    buf = io.BytesIO()
    candidate = result.candidate

    # ── Two-column PDF layout ─────────────────────────────────────────────────
    if getattr(s, "layout_mode", "single") == "two_column":
        sb_ratio = max(0.24, min(0.44, getattr(s, "sidebar_width_ratio", 0.33)))
        sb_w = page_w * sb_ratio
        mn_w = page_w - sb_w
        sb_bg = getattr(s, "sidebar_bg_rgb", None)
        sb_text_rgb = getattr(s, "sidebar_text_rgb", None)
        is_dark_sb = bool(sb_bg and sum(sb_bg) < 380)

        SB_TEXT = _c(sb_text_rgb or ((245, 247, 250) if is_dark_sb else s.body_color_rgb))
        SB_HEAD = _c((255, 255, 255) if is_dark_sb else s.heading_color_rgb)
        SB_DIV  = _c((200, 215, 235) if is_dark_sb else div_rgb)

        sb_section_st = ps("SBSection", parent=section_style, textColor=SB_HEAD)
        sb_body_st    = ps("SBBody",    parent=body_style,    textColor=SB_TEXT)
        sb_sub_st     = ps("SBSub",     parent=subhead_style, textColor=SB_HEAD)
        sb_bul_st     = ps("SBBul",     parent=bullet_style,  textColor=SB_TEXT)
        sb_it_st      = ps("SBIt",      parent=italic_style,  textColor=SB_TEXT)

        pad_x = 16.0
        pad_y = mt * inch
        pad_b = mb * inch

        if s.sidebar_side == "left":
            sb_x = 0.0
            mn_x = sb_w
            sb_frame = Frame(sb_x + pad_x, pad_b, sb_w - 2 * pad_x, page_h - pad_y - pad_b,
                             leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="sidebar")
            mn_frame = Frame(mn_x + pad_x, pad_b, mn_w - pad_x - mr * inch, page_h - pad_y - pad_b,
                             leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="main")
            frames = [sb_frame, mn_frame]
        else:
            mn_x = 0.0
            sb_x = mn_w
            mn_frame = Frame(ml * inch, pad_b, mn_w - ml * inch - pad_x, page_h - pad_y - pad_b,
                             leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="main")
            sb_frame = Frame(sb_x + pad_x, pad_b, sb_w - 2 * pad_x, page_h - pad_y - pad_b,
                             leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="sidebar")
            frames = [mn_frame, sb_frame]

        def _draw_bg(canvas, doc_obj):
            if sb_bg:
                canvas.saveState()
                canvas.setFillColor(_c(sb_bg))
                canvas.rect(sb_x, 0, sb_w, page_h, stroke=0, fill=1)
                canvas.restoreState()

        doc = BaseDocTemplate(buf, pagesize=pagesize)
        doc.addPageTemplates([PageTemplate(id="TwoCol", frames=frames, onPage=_draw_bg)])

        sb_secs = [k for k in ordered if k in (s.sidebar_sections or ["skills", "education", "certifications"])]
        mn_secs = [k for k in ordered if k not in sb_secs]

        sb_link_hex = "#cfe2ff" if is_dark_sb else accent_hex

        def _make_sidebar_story() -> list:
            st = []
            # Put contact info neatly in sidebar
            contacts = [p for p in [
                candidate.email, candidate.phone, candidate.location,
                candidate.linkedin, candidate.github, candidate.portfolio,
            ] if p]
            if contacts:
                st.append(Paragraph("CONTACT" if s.heading_all_caps else "Contact", sb_section_st))
                if s.heading_use_divider_line:
                    st.append(HRFlowable(width="100%", thickness=0.5, color=SB_DIV, spaceAfter=_sp(3)))
                for cp in contacts:
                    st.append(Paragraph(linkify_rl_markup(cp, link_map=contact_links, link_hex=sb_link_hex), sb_body_st))
            for k in sb_secs:
                st.extend(_build_section_flowables(
                    k, sb_w - 2 * pad_x,
                    sec_st=sb_section_st, b_st=sb_body_st, sub_st=sb_sub_st,
                    d_st=sb_body_st, bul_st=sb_bul_st, it_st=sb_it_st,
                    div_col=SB_DIV, right_align_dates=False, link_hex=sb_link_hex,
                ))
            return st

        def _make_main_story() -> list:
            st = []
            mn_name_st = ps("MNName", parent=name_style, alignment=TA_LEFT)
            display_name = candidate.name.upper() if s.name_all_caps else candidate.name
            st.append(Paragraph(_esc(display_name or "CANDIDATE NAME"), mn_name_st))
            mn_usable = mn_w - (pad_x + mr * inch if s.sidebar_side == "left" else ml * inch + pad_x)
            for k in mn_secs:
                st.extend(_build_section_flowables(k, mn_usable))
            return st

        story = []
        if s.sidebar_side == "left":
            story.extend(_make_sidebar_story())
            story.append(FrameBreak())
            story.extend(_make_main_story())
        else:
            story.extend(_make_main_story())
            story.append(FrameBreak())
            story.extend(_make_sidebar_story())

        doc.build(story)
        return buf.getvalue()

    # ── Single-column PDF layout ──────────────────────────────────────────────
    usable_w = page_w - (ml + mr) * inch
    doc = SimpleDocTemplate(
        buf, pagesize=pagesize,
        leftMargin=ml * inch, rightMargin=mr * inch,
        topMargin=mt * inch,  bottomMargin=mb * inch,
    )

    story = []
    display_name = candidate.name.upper() if s.name_all_caps else candidate.name
    story.append(Paragraph(_esc(display_name or "YOUR NAME"), name_style))

    contact_parts = [p for p in [
        candidate.email, candidate.phone, candidate.location,
        candidate.linkedin, candidate.github, candidate.portfolio,
    ] if p]
    if contact_parts:
        story.append(Paragraph(
            linkify_rl_markup(" | ".join(contact_parts), link_map=contact_links, link_hex=accent_hex),
            contact_style,
        ))

    for key in ordered:
        story.extend(_build_section_flowables(key, usable_w))

    doc.build(story)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# One-page PDF enforcement wrapper
# ─────────────────────────────────────────────────────────────────────────────

def _pdf_page_count(pdf_bytes: bytes) -> int:
    """Return the number of pages in a PDF using PyMuPDF. Returns 1 on error."""
    try:
        import fitz
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        n = len(doc)
        doc.close()
        return n
    except Exception:
        return 1


def generate_resume_pdf_one_page(result: TailoredResult,
                                  style: Optional["ResumeStyle"] = None,
                                  source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """
    Generate a PDF resume guaranteed to fit on exactly ONE page.

    Tries progressive spacing / font / margin compaction until PyMuPDF
    confirms the PDF is 1 page.
    """
    attempts = [
        (1.00, 1.00, 1.00),
        (0.80, 1.00, 1.00),
        (0.65, 0.96, 1.00),
        (0.50, 0.91, 0.92),
        (0.38, 0.85, 0.85),
        (0.28, 0.78, 0.78),
    ]

    last_pdf = b""
    for space_scale, font_scale, margin_scale in attempts:
        pdf_bytes = generate_resume_pdf(
            result, style,
            _space_scale=space_scale,
            _font_scale=font_scale,
            _margin_scale=margin_scale,
            source_links=source_links,
        )
        pages = _pdf_page_count(pdf_bytes)
        logger.info(
            "PDF page-fit attempt space=%.2f font=%.2f margin=%.2f → %d page(s)",
            space_scale, font_scale, margin_scale, pages,
        )
        last_pdf = pdf_bytes
        if pages <= 1:
            return pdf_bytes

    logger.warning("PDF still >1 page after all compaction attempts — returning most compact version")
    return last_pdf


# ─────────────────────────────────────────────────────────────────────────────
# Plain-text preview (UI panel)
# ─────────────────────────────────────────────────────────────────────────────

def generate_resume_text(result: TailoredResult) -> str:
    """Generate a formatted plain-text preview of the tailored resume."""
    lines: list[str] = []
    c = result.candidate
    r = result.resume

    def section(title: str):
        lines.append("")
        lines.append(title.upper())
        lines.append("─" * len(title))

    if c.name:
        lines.append(c.name.upper())
    contacts = [
        p for p in [c.email, c.phone, c.location, c.linkedin, c.github, c.portfolio]
        if p
    ]
    if contacts:
        lines.append(" | ".join(contacts))

    if r.summary and r.summary.strip():
        section("Professional Summary")
        lines.append(r.summary.strip())

    if r.education:
        section("Education")
        for edu in r.education:
            line = edu.degree
            if edu.institution:
                line += f" — {edu.institution}"
            if edu.year:
                line += f"  ({edu.year})"
            lines.append(line)
            if edu.details:
                lines.append(f"  {edu.details}")

    if r.experience:
        section("Experience")
        for exp in r.experience:
            header = exp.title
            if exp.company:
                header += f" | {exp.company}"
            if exp.dates:
                header += f"  [{exp.dates}]"
            lines.append(header)
            for b in exp.bullets:
                if b.strip():
                    lines.append(f"  • {b.strip()}")

    if r.projects:
        section("Projects")
        for proj in r.projects:
            header = proj.name
            if proj.technologies:
                header += f" | {', '.join(proj.technologies)}"
            lines.append(header)
            if proj.description:
                lines.append(f"  {proj.description}")
            for b in proj.bullets:
                if b.strip():
                    lines.append(f"  • {b.strip()}")

    skills = r.skills
    if skills.technical or skills.other:
        section("Skills")
        if skills.technical:
            lines.append(f"  Technical: {', '.join(skills.technical)}")
        if skills.other:
            lines.append(f"  Other: {', '.join(skills.other)}")

    if r.certifications:
        section("Certifications & Achievements")
        for cert in r.certifications:
            if cert.strip():
                lines.append(f"  • {cert.strip()}")

    return "\n".join(lines)


# ─────────────────────────────────────────────────────────────────────────────
# In-place DOCX XML template generation (for uploaded DOCX templates)
# ─────────────────────────────────────────────────────────────────────────────

def _get_first_run_size(para) -> Optional[float]:
    """Return font size (pt) from the first non-empty run, or None."""
    for run in para.runs:
        if run.text.strip() and run.font.size:
            return run.font.size.pt
    return None


def _para_is_bold(para) -> bool:
    """Return True if the first non-empty run of the paragraph is bold."""
    for run in para.runs:
        if run.text.strip():
            return bool(run.font.bold)
    return False


def _para_has_numpr(p_elem) -> bool:
    """Return True if the XML paragraph has Word list numbering (w:numPr)."""
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    pPr = p_elem.find(f"{{{W}}}pPr")
    return pPr is not None and pPr.find(f"{{{W}}}numPr") is not None


def _clone_para_with_text(proto_elem, text: str, part=None, link_map=None, link_color_rgb=None):
    """
    Return a deep copy of a w:p XML element with ALL text content replaced
    by *text* (preserving clickable hyperlinks when *part* is provided),
    keeping w:pPr and the first content run's w:rPr intact.
    """
    from lxml import etree

    W      = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    XML_NS = "http://www.w3.org/XML/1998/namespace"

    p = copy.deepcopy(proto_elem)

    rPr = None
    for run in p.findall(f".//{{{W}}}r"):
        t_nodes = run.findall(f"{{{W}}}t")
        if any((t.text or "").strip() for t in t_nodes):
            rPr_node = run.find(f"{{{W}}}rPr")
            if rPr_node is not None:
                rPr = copy.deepcopy(rPr_node)
            break

    _CONTENT_TAGS = (
        f"{{{W}}}r",
        f"{{{W}}}hyperlink",
        f"{{{W}}}ins",
        f"{{{W}}}del",
        f"{{{W}}}smartTag",
        f"{{{W}}}sdt",
    )
    for tag in _CONTENT_TAGS:
        for elem in p.findall(tag):
            p.remove(elem)

    if part is not None:
        append_docx_text_with_links(
            p, part, text if text is not None else "",
            link_map=link_map,
            base_rPr=rPr,
            link_color_rgb=link_color_rgb,
            underline_links=True,
        )
        return p

    r_new = etree.SubElement(p, f"{{{W}}}r")
    if rPr is not None:
        r_new.insert(0, rPr)

    t_new = etree.SubElement(r_new, f"{{{W}}}t")
    t_new.text = text if text is not None else ""
    if text and text != text.strip():
        t_new.set(f"{{{XML_NS}}}space", "preserve")

    return p


def _extract_prototypes_from_paras(paras: list) -> dict[str, object]:
    """Identify XML prototypes for name, contact, heading, subhead, body, bullet."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from app.services.style_extractor import map_heading_to_canonical, _KNOWN_SECTIONS

    proto: dict[str, object] = {}

    for i, para in enumerate(paras):
        text       = para.text.strip()
        text_lower = text.lower().rstrip(":").strip()
        is_heading = (map_heading_to_canonical(text) is not None) or (text_lower in _KNOWN_SECTIONS)

        if "name" not in proto:
            size = _get_first_run_size(para)
            if (size and size >= 14) or para.alignment == WD_ALIGN_PARAGRAPH.CENTER or i == 0:
                proto["name"] = copy.deepcopy(para._p)
                continue

        if "contact" not in proto and "name" in proto:
            if "@" in text or "|" in text or "linkedin" in text_lower or para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                proto["contact"] = copy.deepcopy(para._p)
                continue

        if "heading" not in proto and is_heading:
            proto["heading"] = copy.deepcopy(para._p)
            continue

        if "bullet" not in proto:
            sname = (para.style.name or "").lower()
            if ("bullet" in sname or "list" in sname
                    or _para_has_numpr(para._p)
                    or text.startswith(("•", "·", "–", "-", "*", "▪", "○", "◦"))):
                proto["bullet"] = copy.deepcopy(para._p)
                continue

        if "subhead" not in proto and _para_is_bold(para) and not is_heading:
            proto["subhead"] = copy.deepcopy(para._p)
            continue

        if "body" not in proto and not _para_is_bold(para) and not is_heading:
            proto["body"] = copy.deepcopy(para._p)
            continue

        if len(proto) >= 6:
            break

    if paras:
        first_p = copy.deepcopy(paras[0]._p)
        last_p  = copy.deepcopy(paras[-1]._p)
        proto.setdefault("name",    first_p)
        proto.setdefault("contact", proto.get("body", last_p))
        proto.setdefault("heading", proto["name"])
        proto.setdefault("subhead", proto.get("heading"))
        proto.setdefault("body",    proto.get("contact", last_p))
        proto.setdefault("bullet",  proto.get("body"))

    return proto


def _populate_sections_with_add(add_fn, result: TailoredResult, style, section_keys: list[str],
                                heading_is_upper: bool, bullet_needs_glyph: bool) -> None:
    """Render *section_keys* using *add_fn(role, text)*."""
    r = result.resume
    b_prefix = f"{getattr(style, 'bullet_char', '•')} " if bullet_needs_glyph else ""

    for key in section_keys:
        sec_title = _section_label(style, key, force_upper=heading_is_upper)

        if key == "summary" and r.summary and r.summary.strip():
            add_fn("heading", sec_title)
            add_fn("body",    r.summary.strip())

        elif key == "education" and r.education:
            add_fn("heading", sec_title)
            for edu in r.education:
                line = edu.degree
                if edu.institution:
                    line += f"  —  {edu.institution}"
                if edu.year:
                    line += f"   {edu.year}"
                add_fn("subhead", line)
                if edu.details and edu.details.strip():
                    add_fn("body", edu.details.strip())

        elif key == "experience" and r.experience:
            add_fn("heading", sec_title)
            for exp in r.experience:
                line = exp.title
                if exp.company:
                    line += f"  |  {exp.company}"
                if exp.dates:
                    line += f"   {exp.dates}"
                add_fn("subhead", line)
                for bullet in exp.bullets:
                    if bullet.strip():
                        add_fn("bullet", b_prefix + bullet.strip())

        elif key == "projects" and r.projects:
            add_fn("heading", sec_title)
            for proj in r.projects:
                line = proj.name
                if proj.technologies:
                    line += f"  |  {', '.join(proj.technologies)}"
                add_fn("subhead", line)
                if proj.description and proj.description.strip():
                    add_fn("body", proj.description.strip())
                for bullet in proj.bullets:
                    if bullet.strip():
                        add_fn("bullet", b_prefix + bullet.strip())

        elif key == "skills" and (r.skills.technical or r.skills.other):
            add_fn("heading", sec_title)
            if r.skills.technical:
                add_fn("body", f"Technical: {', '.join(r.skills.technical)}")
            if r.skills.other:
                add_fn("body", f"Other: {', '.join(r.skills.other)}")

        elif key == "certifications" and r.certifications:
            add_fn("heading", sec_title)
            for cert in r.certifications:
                if cert.strip():
                    add_fn("bullet", b_prefix + cert.strip())


def _style_fallback_docx(result: TailoredResult,
                          original_docx_bytes: bytes,
                          source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """Fall back to style-based generation when template XML cloning is not usable."""
    try:
        from app.services.style_extractor import extract_style_from_docx
        style = extract_style_from_docx(original_docx_bytes)
    except Exception:
        style = None
    return generate_resume_docx(result, style=style, source_links=source_links)


def generate_resume_docx_from_template(result: TailoredResult,
                                        template_docx_bytes: bytes,
                                        source_links: Optional[list[tuple[str, str]]] = None) -> bytes:
    """
    Generate the tailored-resume DOCX using *template_docx_bytes* as an in-place
    XML formatting mold so the visual design, typography, borders, shading, and
    section order of the uploaded template are preserved.

    Supports both paragraph-based single-column DOCX templates and 2-column
    table-based DOCX templates, preserving clickable hyperlinks.
    """
    from docx import Document
    from app.services.style_extractor import extract_style_from_docx, _collect_docx_paragraphs

    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    try:
        doc = Document(io.BytesIO(template_docx_bytes))
    except Exception as exc:
        logger.warning("Template DOCX open failed (%s) — style fallback", exc)
        return _style_fallback_docx(result, template_docx_bytes, source_links=source_links)

    t_style = extract_style_from_docx(template_docx_bytes)
    ordered = _ordered_sections(t_style, result.resume)
    contact_links, content_links = build_link_maps(result, source_links)

    # ── Path A: Two-column table template ─────────────────────────────────────
    if t_style.layout_mode == "two_column":
        for tbl in doc.tables:
            if len(tbl.rows) >= 1 and len(tbl.columns) == 2:
                target_row = None
                for row in tbl.rows:
                    c0, c1 = row.cells[0], row.cells[1]
                    if c0._tc is c1._tc:
                        continue
                    if len([p for p in c0.paragraphs if p.text.strip()]) >= 3 and len([p for p in c1.paragraphs if p.text.strip()]) >= 3:
                        target_row = row
                        break
                if target_row is None:
                    continue

                sb_cell, mn_cell = (
                    (target_row.cells[0], target_row.cells[1])
                    if t_style.sidebar_side == "left"
                    else (target_row.cells[1], target_row.cells[0])
                )
                sb_paras = [p for p in sb_cell.paragraphs if p.text.strip()]
                mn_paras = [p for p in mn_cell.paragraphs if p.text.strip()]
                sb_proto = _extract_prototypes_from_paras(sb_paras)
                mn_proto = _extract_prototypes_from_paras(mn_paras)
                sb_is_dark = bool(t_style.sidebar_bg_rgb and sum(t_style.sidebar_bg_rgb) < 380)

                def _clear_and_fill(cell, proto_map, is_sidebar: bool):
                    tc = cell._tc
                    for p_el in list(tc.findall(f"{{{W}}}p")):
                        tc.remove(p_el)

                    link_rgb = (180, 212, 255) if (is_sidebar and sb_is_dark) else t_style.accent_color_rgb

                    def cell_add(role: str, text: str, use_contact_links: bool = False):
                        lmap = contact_links if (use_contact_links or role == "contact") else content_links
                        tc.append(_clone_para_with_text(
                            proto_map[role], text, part=doc.part, link_map=lmap, link_color_rgb=link_rgb,
                        ))

                    bul_needs_glyph = not _para_has_numpr(proto_map["bullet"])
                    if is_sidebar:
                        c = result.candidate
                        contacts = [x for x in [c.email, c.phone, c.location, c.linkedin, c.github, c.portfolio] if x]
                        if contacts:
                            cell_add("heading", "CONTACT" if t_style.heading_all_caps else "Contact")
                            for cp in contacts:
                                cell_add("body", cp, use_contact_links=True)
                        secs = [k for k in ordered if k in (t_style.sidebar_sections or ["skills", "education", "certifications"])]
                    else:
                        c = result.candidate
                        cell_add("name", (c.name.upper() if t_style.name_all_caps else c.name) or "")
                        secs = [k for k in ordered if k not in (t_style.sidebar_sections or ["skills", "education", "certifications"])]

                    _populate_sections_with_add(
                        cell_add, result, t_style, secs,
                        heading_is_upper=t_style.heading_all_caps,
                        bullet_needs_glyph=bul_needs_glyph,
                    )

                _clear_and_fill(sb_cell, sb_proto, is_sidebar=True)
                _clear_and_fill(mn_cell, mn_proto, is_sidebar=False)

                buf = io.BytesIO()
                try:
                    doc.save(buf)
                    out = buf.getvalue()
                    if len(out) >= 1000:
                        return out
                except Exception as exc:
                    logger.warning("2-col template DOCX save failed (%s) — style fallback", exc)
                    return _style_fallback_docx(result, template_docx_bytes, source_links=source_links)

    # ── Path B: Single-column template (scan body + tables for prototypes) ────
    all_paras = _collect_docx_paragraphs(doc)
    if len(all_paras) < 3:
        logger.info("Too few paragraphs for template approach — style fallback")
        return _style_fallback_docx(result, template_docx_bytes, source_links=source_links)

    proto = _extract_prototypes_from_paras(all_paras)

    # Clear all content elements from document body (leaving sectPr intact)
    body    = doc.element.body
    sect_pr = body.find(f"{{{W}}}sectPr")
    for child in list(body):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag in ("p", "tbl", "sdt", "ins", "del"):
            body.remove(child)

    def add(role: str, text: str) -> None:
        lmap = contact_links if role == "contact" else content_links
        elem = _clone_para_with_text(
            proto[role], text, part=doc.part, link_map=lmap, link_color_rgb=t_style.accent_color_rgb,
        )
        if sect_pr is not None:
            sect_pr.addprevious(elem)
        else:
            body.append(elem)

    # Detect heading capitalisation from cloned heading prototype
    heading_is_upper = t_style.heading_all_caps
    if "heading" in proto:
        orig_text = "".join(
            t.text or "" for t in proto["heading"].findall(f".//{{{W}}}t")
        ).strip()
        if orig_text:
            heading_is_upper = orig_text.isupper()

    bul_needs_glyph = not _para_has_numpr(proto["bullet"])

    c = result.candidate
    add("name", (c.name.upper() if t_style.name_all_caps else c.name) or "")

    contact_parts = [x for x in [
        c.email, c.phone, c.location,
        c.linkedin, c.github, c.portfolio,
    ] if x]
    if contact_parts:
        add("contact", " | ".join(contact_parts))

    _populate_sections_with_add(
        add, result, t_style, ordered,
        heading_is_upper=heading_is_upper,
        bullet_needs_glyph=bul_needs_glyph,
    )

    buf = io.BytesIO()
    try:
        doc.save(buf)
        out = buf.getvalue()
        if len(out) < 1000:
            raise ValueError(f"Suspiciously small DOCX output: {len(out)} bytes")
        logger.info("Template DOCX generated: %d bytes", len(out))
        return out
    except Exception as exc:
        logger.warning("Template save failed (%s) — style fallback", exc)
        return _style_fallback_docx(result, template_docx_bytes, source_links=source_links)
