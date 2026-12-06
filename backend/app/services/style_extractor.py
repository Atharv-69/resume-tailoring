"""
Resume style extractor.

Reads a DOCX or PDF resume/template and builds a ResumeStyle profile that captures
the visual identity and structural layout of the document (fonts, sizes, colours,
margins, page size, alignment, divider lines, section order/titles, and single- vs
two-column sidebar layout).

The profile is fed back into the document generators so the output matches the
chosen template format.
"""
from __future__ import annotations

import io
import logging
import statistics
from collections import Counter
from dataclasses import dataclass, field
from typing import Optional

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# Canonical section mapping
# ─────────────────────────────────────────────────────────────────────────────

_DEFAULT_SECTION_ORDER = [
    "summary",
    "education",
    "experience",
    "projects",
    "skills",
    "certifications",
]

_CANONICAL_SECTION_MAP: dict[str, str] = {
    # Summary
    "summary": "summary",
    "professional summary": "summary",
    "career summary": "summary",
    "executive summary": "summary",
    "objective": "summary",
    "career objective": "summary",
    "profile": "summary",
    "professional profile": "summary",
    "about": "summary",
    "about me": "summary",
    # Education
    "education": "education",
    "academic background": "education",
    "academic qualifications": "education",
    "educational qualifications": "education",
    "academics": "education",
    # Experience
    "experience": "experience",
    "work experience": "experience",
    "professional experience": "experience",
    "employment": "experience",
    "employment history": "experience",
    "work history": "experience",
    "relevant experience": "experience",
    "internship": "experience",
    "internships": "experience",
    "internship experience": "experience",
    "career history": "experience",
    # Projects
    "projects": "projects",
    "key projects": "projects",
    "technical projects": "projects",
    "selected projects": "projects",
    "academic projects": "projects",
    "personal projects": "projects",
    "relevant projects": "projects",
    # Skills
    "skills": "skills",
    "technical skills": "skills",
    "core competencies": "skills",
    "core skills": "skills",
    "key skills": "skills",
    "skills & technologies": "skills",
    "technologies": "skills",
    "tools & technologies": "skills",
    "tools and technologies": "skills",
    "technical proficiencies": "skills",
    # Certifications / Achievements
    "certifications": "certifications",
    "achievements": "certifications",
    "certifications & achievements": "certifications",
    "certifications and achievements": "certifications",
    "licenses & certifications": "certifications",
    "licenses and certifications": "certifications",
    "awards": "certifications",
    "awards & achievements": "certifications",
    "honors": "certifications",
    "honors & awards": "certifications",
    "certifications & awards": "certifications",
}

_KNOWN_SECTIONS = set(_CANONICAL_SECTION_MAP.keys()) | {
    "languages", "publications", "volunteering", "volunteer",
    "interests", "references", "extracurriculars", "activities",
}

_BULLET_GLYPHS = ("•", "·", "▪", "▫", "◦", "‣", "●", "○", "–", "-", "*", "➢", "➤", "✓")


def map_heading_to_canonical(text: str) -> Optional[str]:
    """Map a heading string to a canonical section key, or None if unknown."""
    clean = " ".join(text.strip().lower().rstrip(":").split())
    if clean in _CANONICAL_SECTION_MAP:
        return _CANONICAL_SECTION_MAP[clean]
    # Substring fallback for headings like "Work & Internship Experience"
    for key, canonical in _CANONICAL_SECTION_MAP.items():
        if key == clean or (len(key) >= 6 and key in clean and len(clean) <= 40):
            return canonical
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Style data-class
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class ResumeStyle:
    """Visual style & layout profile extracted from a template or used as default."""

    # Page geometry
    page_size: str = "letter"  # "letter" | "a4"

    # Name / header line
    name_font: str = "Calibri"
    name_size: float = 21.0
    name_bold: bool = True
    name_color_rgb: tuple = (31, 56, 100)
    name_centered: bool = True
    name_all_caps: bool = False

    # Section headings (EXPERIENCE, EDUCATION, …)
    heading_font: str = "Calibri"
    heading_size: float = 10.5
    heading_bold: bool = True
    heading_color_rgb: tuple = (31, 56, 100)
    heading_all_caps: bool = True
    heading_underline: bool = False
    heading_use_divider_line: bool = True  # horizontal rule below/above heading
    heading_space_before_pt: float = 9.0

    # Body / bullet text
    body_font: str = "Calibri"
    body_size: float = 9.5
    body_color_rgb: tuple = (26, 26, 46)

    # Subheadings (job title + company row)
    subhead_font: str = "Calibri"
    subhead_size: float = 10.0
    subhead_bold: bool = True
    subhead_color_rgb: tuple = (26, 26, 46)

    # Contact line (below name)
    contact_font: str = "Calibri"
    contact_size: float = 9.0
    contact_color_rgb: tuple = (80, 80, 80)
    contact_centered: Optional[bool] = None  # None = follow name_centered

    # Divider & bullet aesthetics
    divider_color_rgb: Optional[tuple] = None  # None = follow accent_color_rgb
    divider_thickness: float = 0.6
    bullet_char: str = "•"

    # Page margins (inches)
    margin_left: float = 0.65
    margin_right: float = 0.65
    margin_top: float = 0.55
    margin_bottom: float = 0.55

    # Primary accent colour (dividers, name, section headers)
    accent_color_rgb: tuple = (31, 56, 100)

    # Structural section order & exact heading titles from template
    section_order: list[str] = field(default_factory=lambda: list(_DEFAULT_SECTION_ORDER))
    section_titles: dict[str, str] = field(default_factory=dict)

    # Multi-column layout metadata (when template uses a sidebar)
    layout_mode: str = "single"  # "single" | "two_column"
    sidebar_side: str = "left"   # "left" | "right"
    sidebar_width_ratio: float = 0.33
    sidebar_bg_rgb: Optional[tuple] = None
    sidebar_text_rgb: Optional[tuple] = None
    sidebar_sections: list[str] = field(default_factory=list)
    main_sections: list[str] = field(default_factory=list)


# Singleton used when Default Template is selected or no style can be extracted
DEFAULT_STYLE = ResumeStyle()


# ─────────────────────────────────────────────────────────────────────────────
# DOCX style extraction
# ─────────────────────────────────────────────────────────────────────────────

def _hex_to_rgb(hex_str: str) -> Optional[tuple[int, int, int]]:
    h = (hex_str or "").strip().lstrip("#")
    if len(h) == 6:
        try:
            return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
        except ValueError:
            return None
    return None


def _para_bottom_border(para) -> tuple[bool, Optional[tuple], float]:
    """Return (has_bottom_border, rgb_color, thickness_pt) for a python-docx paragraph."""
    from docx.oxml.ns import qn
    pPr = para._p.find(qn("w:pPr"))
    if pPr is None:
        return False, None, 0.6
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        return False, None, 0.6
    bot = pBdr.find(qn("w:bottom"))
    if bot is None or bot.get(qn("w:val")) in (None, "none", "nil"):
        return False, None, 0.6
    col = _hex_to_rgb(bot.get(qn("w:color")) or "")
    sz_raw = bot.get(qn("w:sz"))
    try:
        thick = max(0.4, min(2.0, int(sz_raw) / 8.0)) if sz_raw else 0.6
    except ValueError:
        thick = 0.6
    return True, col, thick


def _cell_shading_rgb(cell) -> Optional[tuple[int, int, int]]:
    """Return RGB background fill of a DOCX table cell, if explicitly shaded."""
    from docx.oxml.ns import qn
    tcPr = cell._tc.find(qn("w:tcPr"))
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        return None
    fill = shd.get(qn("w:fill"))
    if not fill or fill.lower() in ("auto", "ffffff"):
        return None
    return _hex_to_rgb(fill)


def _cell_width_inches(cell) -> Optional[float]:
    from docx.oxml.ns import qn
    tcPr = cell._tc.find(qn("w:tcPr"))
    if tcPr is not None:
        tcW = tcPr.find(qn("w:tcW"))
        if tcW is not None:
            w_type = tcW.get(qn("w:type")) or "dxa"
            try:
                val = int(tcW.get(qn("w:w")) or "0")
                if w_type == "dxa" and val > 0:
                    return val / 1440.0
            except ValueError:
                pass
    try:
        if cell.width:
            return cell.width.inches
    except Exception:
        pass
    return None


def _collect_docx_paragraphs(doc) -> list:
    """Collect non-empty paragraphs in document order (body + tables)."""
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    from docx.oxml.ns import qn

    paras = []
    body = doc.element.body
    for child in body:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == "p":
            p = Paragraph(child, doc)
            if p.text.strip():
                paras.append(p)
        elif tag == "tbl":
            tbl = Table(child, doc)
            for row in tbl.rows:
                seen_tcs = set()
                for cell in row.cells:
                    if id(cell._tc) in seen_tcs:
                        continue
                    seen_tcs.add(id(cell._tc))
                    for p in cell.paragraphs:
                        if p.text.strip():
                            paras.append(p)
    # Fallback if body iteration missed anything
    if not paras:
        paras = [p for p in doc.paragraphs if p.text.strip()]
    return paras


def extract_style_from_docx(docx_bytes: bytes) -> ResumeStyle:
    """
    Extract a ResumeStyle from an uploaded DOCX file.
    Supports both paragraph-based and table-based (including 2-column) DOCX templates.
    Falls back gracefully to DEFAULT_STYLE for anything that cannot be inferred.
    """
    try:
        from docx import Document
    except ImportError:
        return ResumeStyle()

    try:
        doc = Document(io.BytesIO(docx_bytes))
    except Exception as exc:
        logger.warning("Style extraction: failed to open DOCX — %s", exc)
        return ResumeStyle()

    style = ResumeStyle()

    # ── Page size & margins ───────────────────────────────────────────────────
    try:
        sec = doc.sections[0]
        if sec.page_width and sec.page_height:
            pw_in = sec.page_width.inches
            ph_in = sec.page_height.inches
            if pw_in < 8.4 and ph_in > 11.3:
                style.page_size = "a4"
        if sec.left_margin:
            style.margin_left   = round(max(0.25, min(1.5, sec.left_margin.inches)), 3)
        if sec.right_margin:
            style.margin_right  = round(max(0.25, min(1.5, sec.right_margin.inches)), 3)
        if sec.top_margin:
            style.margin_top    = round(max(0.25, min(1.5, sec.top_margin.inches)), 3)
        if sec.bottom_margin:
            style.margin_bottom = round(max(0.25, min(1.5, sec.bottom_margin.inches)), 3)
    except Exception:
        pass

    # ── Detect two-column layout table if present ─────────────────────────────
    for tbl in doc.tables:
        if len(tbl.rows) >= 1 and len(tbl.columns) == 2:
            # Find the row with substantial content in both columns
            for row in tbl.rows:
                c0, c1 = row.cells[0], row.cells[1]
                if c0._tc is c1._tc:
                    continue
                p0 = [p for p in c0.paragraphs if p.text.strip()]
                p1 = [p for p in c1.paragraphs if p.text.strip()]
                if len(p0) >= 3 and len(p1) >= 3:
                    w0 = _cell_width_inches(c0) or 3.0
                    w1 = _cell_width_inches(c1) or 4.5
                    total_w = max(1.0, w0 + w1)
                    sh0 = _cell_shading_rgb(c0)
                    sh1 = _cell_shading_rgb(c1)
                    # Determine which column is sidebar (narrower or shaded)
                    if w0 <= w1 * 0.85 or (sh0 and not sh1):
                        sidebar_cell, main_cell = c0, c1
                        style.sidebar_side = "left"
                        style.sidebar_width_ratio = round(max(0.24, min(0.45, w0 / total_w)), 2)
                        style.sidebar_bg_rgb = sh0
                    elif w1 <= w0 * 0.85 or (sh1 and not sh0):
                        sidebar_cell, main_cell = c1, c0
                        style.sidebar_side = "right"
                        style.sidebar_width_ratio = round(max(0.24, min(0.45, w1 / total_w)), 2)
                        style.sidebar_bg_rgb = sh1
                    else:
                        continue

                    style.layout_mode = "two_column"
                    sb_paras = [p for p in sidebar_cell.paragraphs if p.text.strip()]
                    mn_paras = [p for p in main_cell.paragraphs if p.text.strip()]

                    sb_colors = [
                        _describe_para(p)["color"]
                        for p in sb_paras
                        if _describe_para(p)["color"]
                    ]
                    if sb_colors:
                        style.sidebar_text_rgb = Counter(sb_colors).most_common(1)[0][0]

                    for p in sb_paras:
                        canon = map_heading_to_canonical(p.text)
                        if canon and canon not in style.sidebar_sections:
                            style.sidebar_sections.append(canon)
                    for p in mn_paras:
                        canon = map_heading_to_canonical(p.text)
                        if canon and canon not in style.main_sections:
                            style.main_sections.append(canon)
                    break
            if style.layout_mode == "two_column":
                break

    # ── Collect all paragraphs (body + tables) ────────────────────────────────
    all_paras = _collect_docx_paragraphs(doc)
    if not all_paras:
        return style

    para_data = [_describe_para(p) for p in all_paras]

    # ── Detect name paragraph ─────────────────────────────────────────────────
    name_idx = 0
    for i, d in enumerate(para_data[:8]):
        if (d["size"] and d["size"] >= 14) or (d["centered"] and d["bold"]):
            name_idx = i
            break

    nd = para_data[name_idx]
    if nd["font"]:
        style.name_font = nd["font"]
    if nd["size"]:
        style.name_size = min(nd["size"], 36.0)
    style.name_bold = nd["bold"]
    style.name_centered = nd["centered"]
    if nd["color"]:
        style.name_color_rgb = nd["color"]
        style.accent_color_rgb = nd["color"]
    style.name_all_caps = all_paras[name_idx].text.strip().isupper()

    # ── Detect contact paragraph ──────────────────────────────────────────────
    for i, (d, para) in enumerate(zip(para_data[:10], all_paras[:10])):
        if i == name_idx:
            continue
        t = para.text.strip()
        if "@" in t or "|" in t or "linkedin" in t.lower() or "github" in t.lower():
            style.contact_centered = d["centered"]
            if d["font"]:
                style.contact_font = d["font"]
            if d["size"]:
                style.contact_size = d["size"]
            if d["color"]:
                style.contact_color_rgb = d["color"]
            break

    # ── Detect section-heading paragraphs, order & divider borders ────────────
    heading_data = []
    detected_order: list[str] = []
    detected_titles: dict[str, str] = {}
    heading_borders: list[bool] = []
    border_colors: list[tuple] = []
    border_thicknesses: list[float] = []
    heading_underlines: list[bool] = []

    for i, (d, para) in enumerate(zip(para_data, all_paras)):
        if i == name_idx:
            continue
        raw_t = para.text.strip()
        text_lower = raw_t.lower().rstrip(":").strip()
        canon = map_heading_to_canonical(raw_t)
        is_known = canon is not None or text_lower in _KNOWN_SECTIONS
        short_bold = d["bold"] and len(raw_t.split()) <= 4 and (raw_t.isupper() or d["has_border"])
        if is_known or short_bold:
            heading_data.append(d)
            heading_borders.append(d["has_border"])
            heading_underlines.append(d["underline"])
            if d["border_color"]:
                border_colors.append(d["border_color"])
            if d["border_thickness"]:
                border_thicknesses.append(d["border_thickness"])
            if canon and canon not in detected_order:
                detected_order.append(canon)
                detected_titles[canon] = raw_t.rstrip(":").strip()

    if heading_data:
        fonts  = [d["font"]  for d in heading_data if d["font"]]
        sizes  = [d["size"]  for d in heading_data if d["size"]]
        colors = [d["color"] for d in heading_data if d["color"]]
        bolds  = [d["bold"]  for d in heading_data]
        uc_count = sum(
            1 for p in all_paras
            if map_heading_to_canonical(p.text) is not None and p.text.strip().isupper()
        )

        if fonts:
            style.heading_font = Counter(fonts).most_common(1)[0][0]
        if sizes:
            style.heading_size = round(statistics.median(sizes), 1)
        if colors:
            c = Counter(colors).most_common(1)[0][0]
            style.heading_color_rgb = c
            if c not in ((0, 0, 0), (26, 26, 46)):
                style.accent_color_rgb = c
        style.heading_bold = (sum(bolds) >= len(bolds) / 2)
        style.heading_all_caps = (uc_count >= len(detected_order) / 2) if detected_order else False
        style.heading_use_divider_line = any(heading_borders)
        style.heading_underline = sum(heading_underlines) > len(heading_underlines) / 2
        if border_colors:
            style.divider_color_rgb = Counter(border_colors).most_common(1)[0][0]
        if border_thicknesses:
            style.divider_thickness = round(statistics.median(border_thicknesses), 2)

    if detected_order:
        for sec_key in _DEFAULT_SECTION_ORDER:
            if sec_key not in detected_order:
                detected_order.append(sec_key)
        style.section_order = detected_order
        style.section_titles = detected_titles

    # ── Detect body text style & bullet glyph ─────────────────────────────────
    heading_texts = {
        all_paras[i].text.strip()
        for i, d in enumerate(para_data)
        if map_heading_to_canonical(all_paras[i].text) is not None
        or (d["bold"] and len(all_paras[i].text.split()) <= 4)
    }
    body_data = [
        d for i, (d, p) in enumerate(zip(para_data, all_paras))
        if i != name_idx
        and p.text.strip() not in heading_texts
        and not (d["centered"] and i <= 2)
    ]
    if body_data:
        fonts = [d["font"] for d in body_data if d["font"]]
        sizes = [d["size"] for d in body_data if d["size"]]
        b_colors = [d["color"] for d in body_data if d["color"] and not d["bold"]]
        if fonts:
            style.body_font = Counter(fonts).most_common(1)[0][0]
        if sizes:
            style.body_size = round(statistics.median(sizes), 1)
        if b_colors:
            style.body_color_rgb = Counter(b_colors).most_common(1)[0][0]

    for p in all_paras:
        t = p.text.strip()
        if t and t[0] in _BULLET_GLYPHS and len(t) > 2 and t[1] == " ":
            style.bullet_char = t[0]
            break

    # Derive related fields cleanly
    style.subhead_font = style.body_font
    style.subhead_size = round(max(style.body_size, min(style.heading_size, style.body_size + 0.5)), 1)
    if style.contact_font == "Calibri" and style.name_font != "Calibri":
        style.contact_font = style.name_font
    if style.contact_size == 9.0:
        style.contact_size = round(max(8.0, style.body_size - 0.5), 1)

    logger.info(
        "Extracted DOCX style — layout: %s | page: %s | name: %s %.1fpt | "
        "body: %s %.1fpt | heading: %s %.1fpt (divider=%s) | order: %s",
        style.layout_mode, style.page_size,
        style.name_font, style.name_size,
        style.body_font, style.body_size,
        style.heading_font, style.heading_size,
        style.heading_use_divider_line, style.section_order,
    )
    return style


def _describe_para(para) -> dict:
    """Return a dict with font/size/bold/underline/color/centered/border for one paragraph."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    fonts, sizes, bolds, underlines, colors = [], [], [], [], []

    for run in para.runs:
        if not run.text.strip():
            continue
        if run.font.name:
            fonts.append(run.font.name)
        if run.font.size:
            sizes.append(round(run.font.size.pt, 1))
        if run.font.bold is not None:
            bolds.append(run.font.bold)
        if run.font.underline is not None:
            underlines.append(bool(run.font.underline))
        try:
            rgb = run.font.color.rgb
            if rgb is not None:
                colors.append((rgb[0], rgb[1], rgb[2]))
        except Exception:
            pass

    pstyle = para.style
    font = (Counter(fonts).most_common(1)[0][0] if fonts
            else (pstyle.font.name if pstyle and pstyle.font.name else None))
    size = (round(statistics.median(sizes), 1) if sizes
            else (round(pstyle.font.size.pt, 1) if pstyle and pstyle.font.size else None))
    bold = ((sum(bolds) >= len(bolds) / 2) if bolds
            else bool(pstyle.font.bold if pstyle else False))
    underline = (sum(underlines) >= len(underlines) / 2) if underlines else False
    color = Counter(colors).most_common(1)[0][0] if colors else None
    centered = para.alignment == WD_ALIGN_PARAGRAPH.CENTER

    has_border, border_color, border_thickness = _para_bottom_border(para)

    return {
        "font": font,
        "size": size,
        "bold": bold,
        "underline": underline,
        "color": color,
        "centered": centered,
        "has_border": has_border,
        "border_color": border_color,
        "border_thickness": border_thickness,
    }


# ─────────────────────────────────────────────────────────────────────────────
# PDF style & layout extraction (PyMuPDF geometry + drawings + typography)
# ─────────────────────────────────────────────────────────────────────────────

def _int_color_to_rgb(c_int: int) -> tuple[int, int, int]:
    return ((c_int >> 16) & 0xFF, (c_int >> 8) & 0xFF, c_int & 0xFF)


def _float_color_to_rgb(col) -> Optional[tuple[int, int, int]]:
    if not col or len(col) < 3:
        return None
    return (
        max(0, min(255, int(round(col[0] * 255)))),
        max(0, min(255, int(round(col[1] * 255)))),
        max(0, min(255, int(round(col[2] * 255)))),
    )


def _pdf_font_family(font_name: str) -> str:
    fn = (font_name or "").lower()
    if any(k in fn for k in (
        "times", "georgia", "garamond", "palatino", "roman", "serif",
        "cambria", "constantia", "baskerville", "charter", "didot", "cmr",
    )):
        return "Georgia"
    if any(k in fn for k in ("courier", "consolas", "monaco", "menlo", "mono", "cmtt")):
        return "Courier New"
    return "Calibri"


def extract_style_from_pdf(pdf_bytes: bytes) -> ResumeStyle:
    """
    Rich style & layout extraction from a PDF resume/template via PyMuPDF.

    Extracts:
      - Page size (Letter vs A4) and actual margins from bounding boxes
      - Single-column vs two-column sidebar layout (including sidebar side,
        width ratio, background fill colour, and section placement)
      - Name & contact typography, alignment, casing, and colours
      - Section heading typography, casing, colours, horizontal divider lines,
        section order, and exact section titles
      - Body & subheading typography, colours, and bullet glyph
    """
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return ResumeStyle()

    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        if len(doc) == 0:
            doc.close()
            return ResumeStyle()
        page = doc[0]
        pw, ph = float(page.rect.width), float(page.rect.height)
        blocks = page.get_text("dict", flags=0).get("blocks", [])
        try:
            drawings = page.get_drawings()
        except Exception:
            drawings = []
    except Exception as exc:
        logger.warning("PDF style extraction failed: %s", exc)
        return ResumeStyle()

    # Collect line-level records
    lines_info: list[dict] = []
    all_spans: list[dict] = []

    for block in blocks:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            spans = [sp for sp in line.get("spans", []) if sp.get("text", "").strip()]
            if not spans:
                continue
            all_spans.extend(spans)
            line_text = " ".join(sp.get("text", "").strip() for sp in spans).strip()
            if not line_text:
                continue
            x0 = min(sp["bbox"][0] for sp in spans)
            y0 = min(sp["bbox"][1] for sp in spans)
            x1 = max(sp["bbox"][2] for sp in spans)
            y1 = max(sp["bbox"][3] for sp in spans)
            # Dominant span in this line (by character length)
            dom_sp = max(spans, key=lambda s: len(s.get("text", "")))
            fn = dom_sp.get("font", "")
            flags = dom_sp.get("flags", 0)
            is_bold = bool(flags & 16) or any(
                k in fn.lower() for k in ("bold", "heavy", "black", "demi", "semibold", "medi")
            )
            lines_info.append({
                "text": line_text,
                "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                "size": round(float(dom_sp.get("size", 10.0)), 1),
                "font": fn,
                "family": _pdf_font_family(fn),
                "bold": is_bold,
                "color": _int_color_to_rgb(dom_sp.get("color", 0)),
            })

    if not all_spans or not lines_info:
        doc.close()
        return ResumeStyle()

    style = ResumeStyle()

    # ── Page size ─────────────────────────────────────────────────────────────
    if 580 <= pw <= 610 and 825 <= ph <= 855:
        style.page_size = "a4"
    else:
        style.page_size = "letter"

    # ── Vector drawings: detect sidebar rects & horizontal divider lines ──────
    horiz_lines: list[dict] = []
    sidebar_rects: list[dict] = []

    for d in drawings:
        rect = d.get("rect")
        if rect is None:
            continue
        rx0, ry0, rx1, ry1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
        rw = rx1 - rx0
        rh = ry1 - ry0
        fill_rgb = _float_color_to_rgb(d.get("fill"))
        stroke_rgb = _float_color_to_rgb(d.get("color"))

        # Full-height sidebar background rectangle
        if rh > ph * 0.45 and pw * 0.18 <= rw <= pw * 0.48 and fill_rgb:
            if fill_rgb != (255, 255, 255):
                sidebar_rects.append({
                    "x0": rx0, "x1": rx1, "y0": ry0, "y1": ry1,
                    "w": rw, "rgb": fill_rgb,
                })

        # Horizontal divider rule (either stroked line or thin filled bar)
        if rh <= 3.5 and rw >= pw * 0.22:
            line_col = stroke_rgb or fill_rgb
            if line_col and line_col != (255, 255, 255):
                horiz_lines.append({
                    "y": (ry0 + ry1) / 2.0,
                    "x0": rx0, "x1": rx1,
                    "rgb": line_col,
                    "thick": max(0.4, min(2.0, rh if rh >= 0.4 else (d.get("width") or 0.6))),
                })

    # ── Detect two-column layout ──────────────────────────────────────────────
    if sidebar_rects:
        sr = max(sidebar_rects, key=lambda r: (r["y1"] - r["y0"]) * r["w"])
        style.layout_mode = "two_column"
        if (sr["x0"] + sr["x1"]) / 2.0 < pw / 2.0:
            style.sidebar_side = "left"
            split_x = sr["x1"]
            style.sidebar_width_ratio = round(max(0.24, min(0.45, split_x / pw)), 2)
        else:
            style.sidebar_side = "right"
            split_x = sr["x0"]
            style.sidebar_width_ratio = round(max(0.24, min(0.45, (pw - split_x) / pw)), 2)
        style.sidebar_bg_rgb = sr["rgb"]
    else:
        # Geometric 2-column detection without background rectangle
        for cand_ratio in (0.32, 0.36, 0.40, 0.60, 0.64, 0.68):
            split_x = pw * cand_ratio
            left_lines = [ln for ln in lines_info if ln["x1"] <= split_x + 4 and ln["y0"] > ph * 0.14]
            right_lines = [ln for ln in lines_info if ln["x0"] >= split_x - 4 and ln["y0"] > ph * 0.14]
            if len(left_lines) >= 5 and len(right_lines) >= 5:
                # Ensure few lines cross the boundary in the body area
                crossing = [
                    ln for ln in lines_info
                    if ln["y0"] > ph * 0.18 and ln["x0"] < split_x - 10 and ln["x1"] > split_x + 10
                ]
                if len(crossing) <= 2:
                    style.layout_mode = "two_column"
                    if cand_ratio < 0.5:
                        style.sidebar_side = "left"
                        style.sidebar_width_ratio = round(cand_ratio, 2)
                    else:
                        style.sidebar_side = "right"
                        style.sidebar_width_ratio = round(1.0 - cand_ratio, 2)
                    break

    # ── Margins from content bounding boxes ───────────────────────────────────
    # Ignore edge-to-edge sidebar background text if inside shaded sidebar
    non_bg_lines = lines_info
    if style.layout_mode == "single" and non_bg_lines:
        min_x0 = min(ln["x0"] for ln in non_bg_lines)
        max_x1 = max(ln["x1"] for ln in non_bg_lines)
        min_y0 = min(ln["y0"] for ln in non_bg_lines)
        max_y1 = max(ln["y1"] for ln in non_bg_lines)
        style.margin_left   = round(max(0.30, min(1.25, min_x0 / 72.0)), 2)
        style.margin_right  = round(max(0.30, min(1.25, (pw - max_x1) / 72.0)), 2)
        style.margin_top    = round(max(0.30, min(1.25, min_y0 / 72.0)), 2)
        style.margin_bottom = round(max(0.30, min(1.25, (ph - max_y1) / 72.0)), 2)

    # ── Sort lines top-to-bottom ──────────────────────────────────────────────
    lines_sorted = sorted(lines_info, key=lambda ln: (round(ln["y0"], 1), ln["x0"]))

    # ── Name line (largest font near top) ─────────────────────────────────────
    top_candidates = [ln for ln in lines_sorted if ln["y0"] < ph * 0.35] or lines_sorted[:6]
    name_ln = max(top_candidates, key=lambda ln: (ln["size"], -ln["y0"]))
    style.name_size = round(max(13.0, min(36.0, name_ln["size"])), 1)
    style.name_font = name_ln["family"]
    style.name_bold = name_ln["bold"]
    style.name_all_caps = name_ln["text"].isupper()
    name_cx = (name_ln["x0"] + name_ln["x1"]) / 2.0
    style.name_centered = abs(name_cx - pw / 2.0) < 40.0
    if name_ln["color"] not in ((0, 0, 0), (255, 255, 255)):
        style.name_color_rgb = name_ln["color"]
        style.accent_color_rgb = name_ln["color"]

    # ── Contact line ──────────────────────────────────────────────────────────
    for ln in lines_sorted[:10]:
        if ln is name_ln:
            continue
        t = ln["text"]
        if "@" in t or "|" in t or "linkedin" in t.lower() or "github" in t.lower():
            style.contact_font = ln["family"]
            style.contact_size = round(max(7.5, min(12.0, ln["size"])), 1)
            style.contact_color_rgb = ln["color"] if ln["color"] != (255, 255, 255) else (80, 80, 80)
            cx = (ln["x0"] + ln["x1"]) / 2.0
            style.contact_centered = abs(cx - pw / 2.0) < 40.0
            break

    # ── Body font & size ──────────────────────────────────────────────────────
    body_candidates = [
        sp for sp in all_spans
        if len(sp.get("text", "").strip()) >= 12
        and round(sp.get("size", 10), 1) < style.name_size - 1.0
    ] or all_spans
    body_sizes = [round(sp.get("size", 10.0), 1) for sp in body_candidates]
    body_families = [_pdf_font_family(sp.get("font", "")) for sp in body_candidates]
    body_colors = [
        _int_color_to_rgb(sp.get("color", 0))
        for sp in body_candidates
        if _int_color_to_rgb(sp.get("color", 0)) != (255, 255, 255)
    ]

    body_sz = round(statistics.median(body_sizes), 1) if body_sizes else 9.5
    style.body_size = max(8.0, min(12.0, body_sz))
    style.body_font = Counter(body_families).most_common(1)[0][0] if body_families else "Calibri"
    if body_colors:
        style.body_color_rgb = Counter(body_colors).most_common(1)[0][0]

    # ── Section headings, order, and divider detection ────────────────────────
    heading_lines: list[dict] = []
    detected_order: list[str] = []
    detected_titles: dict[str, str] = {}
    sidebar_secs: list[str] = []
    main_secs: list[str] = []

    split_boundary = (
        pw * style.sidebar_width_ratio
        if style.sidebar_side == "left"
        else pw * (1.0 - style.sidebar_width_ratio)
    )

    for ln in lines_sorted:
        if ln is name_ln:
            continue
        canon = map_heading_to_canonical(ln["text"])
        text_lower = ln["text"].strip().lower().rstrip(":").strip()
        is_known = canon is not None or text_lower in _KNOWN_SECTIONS
        if is_known:
            heading_lines.append(ln)
            if canon and canon not in detected_order:
                detected_order.append(canon)
                detected_titles[canon] = ln["text"].strip().rstrip(":").strip()
            if style.layout_mode == "two_column" and canon:
                in_sidebar = (
                    (ln["x0"] + ln["x1"]) / 2.0 < split_boundary
                    if style.sidebar_side == "left"
                    else (ln["x0"] + ln["x1"]) / 2.0 > split_boundary
                )
                if in_sidebar and canon not in sidebar_secs:
                    sidebar_secs.append(canon)
                elif not in_sidebar and canon not in main_secs:
                    main_secs.append(canon)

    if heading_lines:
        h_fonts = [h["family"] for h in heading_lines]
        h_sizes = [h["size"] for h in heading_lines]
        h_colors = [h["color"] for h in heading_lines if h["color"] != (255, 255, 255)]
        h_bolds = [h["bold"] for h in heading_lines]
        h_caps = [h["text"].isupper() for h in heading_lines]

        style.heading_font = Counter(h_fonts).most_common(1)[0][0]
        style.heading_size = round(max(style.body_size, statistics.median(h_sizes)), 1)
        style.heading_bold = sum(h_bolds) >= len(h_bolds) / 2
        style.heading_all_caps = sum(h_caps) >= len(h_caps) / 2
        if h_colors:
            hc = Counter(h_colors).most_common(1)[0][0]
            style.heading_color_rgb = hc
            if hc not in ((0, 0, 0), (26, 26, 46)):
                style.accent_color_rgb = hc

        # Check if horizontal divider lines appear near headings
        near_divs = [
            hl for hl in horiz_lines
            if any(abs(hl["y"] - h["y1"]) <= 12 or abs(hl["y"] - h["y0"]) <= 12 for h in heading_lines)
        ]
        style.heading_use_divider_line = len(near_divs) > 0
        if near_divs:
            style.divider_color_rgb = Counter(d["rgb"] for d in near_divs).most_common(1)[0][0]
            style.divider_thickness = round(statistics.median(d["thick"] for d in near_divs), 2)
    else:
        style.heading_size = round(body_sz + 1.5, 1)

    if detected_order:
        for sec_key in _DEFAULT_SECTION_ORDER:
            if sec_key not in detected_order:
                detected_order.append(sec_key)
        style.section_order = detected_order
        style.section_titles = detected_titles

    # ── Two-column section allocation & sidebar text colour ───────────────────
    if style.layout_mode == "two_column":
        sb_spans = [
            ln for ln in lines_sorted
            if ((ln["x0"] + ln["x1"]) / 2.0 < split_boundary
                if style.sidebar_side == "left"
                else (ln["x0"] + ln["x1"]) / 2.0 > split_boundary)
        ]
        if sb_spans:
            sb_cols = Counter(ln["color"] for ln in sb_spans)
            style.sidebar_text_rgb = sb_cols.most_common(1)[0][0]
        if not sidebar_secs and not main_secs:
            sidebar_secs = ["skills", "education", "certifications"]
            main_secs = ["summary", "experience", "projects"]
        else:
            for k in _DEFAULT_SECTION_ORDER:
                if k not in sidebar_secs and k not in main_secs:
                    if k in ("skills", "education", "certifications"):
                        sidebar_secs.append(k)
                    else:
                        main_secs.append(k)
        style.sidebar_sections = sidebar_secs
        style.main_sections = main_secs

    # ── Subheadings & bullet glyph ────────────────────────────────────────────
    sub_candidates = [
        ln for ln in lines_sorted
        if ln is not name_ln and ln not in heading_lines and ln["bold"]
        and ln["size"] <= style.heading_size + 1.5
    ]
    if sub_candidates:
        style.subhead_size = round(statistics.median(s["size"] for s in sub_candidates), 1)
        style.subhead_font = Counter(s["family"] for s in sub_candidates).most_common(1)[0][0]
        sub_cols = [s["color"] for s in sub_candidates if s["color"] != (255, 255, 255)]
        if sub_cols:
            style.subhead_color_rgb = Counter(sub_cols).most_common(1)[0][0]
    else:
        style.subhead_size = round(style.body_size + 0.5, 1)
        style.subhead_font = style.body_font

    if style.contact_size == 9.0:
        style.contact_size = round(max(7.5, style.body_size - 0.5), 1)

    for ln in lines_sorted:
        t = ln["text"]
        if t and t[0] in _BULLET_GLYPHS and len(t) > 2 and t[1] == " ":
            style.bullet_char = t[0]
            break

    doc.close()
    logger.info(
        "Extracted PDF style — layout: %s | page: %s | margins: %.2f/%.2f/%.2f/%.2f | "
        "name: %s %.1fpt (centered=%s) | body: %s %.1fpt | divider=%s | order=%s",
        style.layout_mode, style.page_size,
        style.margin_left, style.margin_right, style.margin_top, style.margin_bottom,
        style.name_font, style.name_size, style.name_centered,
        style.body_font, style.body_size,
        style.heading_use_divider_line, style.section_order,
    )
    return style


def _pdf_is_serif(font_name: str) -> bool:
    fn = font_name.lower()
    return any(k in fn for k in (
        "times", "georgia", "garamond", "palatino", "roman", "serif",
        "cambria", "constantia", "baskerville", "charter", "didot",
    ))


# ─────────────────────────────────────────────────────────────────────────────
# ReportLab font mapper
# ─────────────────────────────────────────────────────────────────────────────

def map_to_rl_font(font_name: str, bold: bool = False, italic: bool = False) -> str:
    """
    Map an arbitrary font-family name to a built-in ReportLab PDF font.
    ReportLab ships only Helvetica (sans), Times (serif), Courier (mono).
    """
    fn = (font_name or "").lower()

    serif_kw = (
        "times", "georgia", "garamond", "palatino", "roman", "serif",
        "cambria", "constantia", "baskerville", "charter", "didot",
        "book antiqua", "century", "caslon",
    )
    mono_kw = (
        "courier", "consolas", "monaco", "menlo", "monospace",
        "source code", "fira code", "jetbrains", "lucida console",
    )

    if any(k in fn for k in serif_kw):
        if bold and italic: return "Times-BoldItalic"
        if bold:            return "Times-Bold"
        if italic:          return "Times-Italic"
        return "Times-Roman"

    if any(k in fn for k in mono_kw):
        return "Courier-Bold" if bold else "Courier"

    # Default → Helvetica (sans-serif)
    if bold and italic: return "Helvetica-BoldOblique"
    if bold:            return "Helvetica-Bold"
    if italic:          return "Helvetica-Oblique"
    return "Helvetica"
