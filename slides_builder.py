from __future__ import annotations

import random
import re
import tempfile
import uuid
from collections import deque
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor as PptxRGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches as PptxInches
from pptx.util import Pt as PptxPt

SLIDE_W = 13.333
SLIDE_H = 7.5
MIN_SLIDES = 15
MAX_SLIDES = 22

# ---------------------------------------------------------------------------
# 16 ta yuqori kontrastli rang palitrasi (och, to'q, issiq, sovuq, akademik)
# ---------------------------------------------------------------------------
PPT_THEMES: list[dict] = [
    {
        "name": "dark_teal",
        "label": "Zumrad tun",
        "background": "141E2B",
        "surface": "1F2D3D",
        "surface_alt": "27384C",
        "text": "F4F7FB",
        "muted": "9FB3C8",
        "accent": "2DD4BF",
        "accent2": "38BDF8",
        "on_accent": "0F172A",
        "is_dark": True,
    },
    {
        "name": "ocean_blue",
        "label": "Okean moviy",
        "background": "F6F9FE",
        "surface": "E6EEF9",
        "surface_alt": "D6E4F7",
        "text": "162235",
        "muted": "526580",
        "accent": "2563EB",
        "accent2": "0EA5E9",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "royal_purple",
        "label": "Qirollik binafsha",
        "background": "241345",
        "surface": "361E63",
        "surface_alt": "46287D",
        "text": "FFF9F2",
        "muted": "C7B8E6",
        "accent": "FBBF24",
        "accent2": "F472B6",
        "on_accent": "1E1038",
        "is_dark": True,
    },
    {
        "name": "warm_academic",
        "label": "Akademik iliq",
        "background": "F5F1E8",
        "surface": "EAE2D2",
        "surface_alt": "DDD2BE",
        "text": "232F38",
        "muted": "646F77",
        "accent": "B45338",
        "accent2": "3D7A6E",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "forest_emerald",
        "label": "O'rmon yashili",
        "background": "0E2218",
        "surface": "193827",
        "surface_alt": "234C35",
        "text": "EDF7F0",
        "muted": "9DC4AA",
        "accent": "4ADE80",
        "accent2": "FACC15",
        "on_accent": "0B1F14",
        "is_dark": True,
    },
    {
        "name": "sunset_rose",
        "label": "Shafaq atirgul",
        "background": "28172B",
        "surface": "3D2342",
        "surface_alt": "4E2E54",
        "text": "FDF2F4",
        "muted": "D4B4C7",
        "accent": "FB7185",
        "accent2": "FDBA74",
        "on_accent": "240E1D",
        "is_dark": True,
    },
    {
        "name": "sand_coral",
        "label": "Qum va marjon",
        "background": "FCF5ED",
        "surface": "F2E3D2",
        "surface_alt": "E9D4BC",
        "text": "38261E",
        "muted": "7A5E50",
        "accent": "E05A3B",
        "accent2": "D97706",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "midnight_gold",
        "label": "Tungi oltin",
        "background": "11131C",
        "surface": "1C2030",
        "surface_alt": "262B40",
        "text": "F7F3E9",
        "muted": "A8A39A",
        "accent": "EAB308",
        "accent2": "60A5FA",
        "on_accent": "11131C",
        "is_dark": True,
    },
    {
        "name": "nordic_slate",
        "label": "Nordik kulrang",
        "background": "F1F5F9",
        "surface": "E2E8F0",
        "surface_alt": "CBD5E1",
        "text": "0F172A",
        "muted": "475569",
        "accent": "0F4C81",
        "accent2": "0284C7",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "cyber_indigo",
        "label": "Kiber indigo",
        "background": "0B1026",
        "surface": "161E40",
        "surface_alt": "1F2B59",
        "text": "EEF2FF",
        "muted": "94A3B8",
        "accent": "818CF8",
        "accent2": "22D3EE",
        "on_accent": "0B1026",
        "is_dark": True,
    },
    {
        "name": "cherry_blossom",
        "label": "Olcha guli",
        "background": "FFF7F8",
        "surface": "FBE5E9",
        "surface_alt": "F5D0D8",
        "text": "3B1822",
        "muted": "7F4F5C",
        "accent": "D6336C",
        "accent2": "F06595",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "monochrome_ink",
        "label": "Klassik siyoh",
        "background": "FFFFFF",
        "surface": "F3F4F6",
        "surface_alt": "E5E7EB",
        "text": "111827",
        "muted": "6B7280",
        "accent": "1D4ED8",
        "accent2": "111827",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "botanical_sage",
        "label": "Botanik shalfey",
        "background": "F3F7F2",
        "surface": "E1EBE0",
        "surface_alt": "CEDFCE",
        "text": "1D2E22",
        "muted": "546B5A",
        "accent": "2E6F40",
        "accent2": "C26D4A",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "espresso_bronze",
        "label": "Espresso bronza",
        "background": "1E1714",
        "surface": "2E231E",
        "surface_alt": "3D2F28",
        "text": "F8F1EA",
        "muted": "BCA99C",
        "accent": "D98A4E",
        "accent2": "E5B887",
        "on_accent": "1E1714",
        "is_dark": True,
    },
    {
        "name": "arctic_mint",
        "label": "Arktik yalpiz",
        "background": "F0FDFA",
        "surface": "CCFBF1",
        "surface_alt": "B2F5EA",
        "text": "133330",
        "muted": "3D6B66",
        "accent": "0D9488",
        "accent2": "F97316",
        "on_accent": "FFFFFF",
        "is_dark": False,
    },
    {
        "name": "aurora_violet",
        "label": "Aurora binafsha",
        "background": "140F2D",
        "surface": "211A47",
        "surface_alt": "2E245E",
        "text": "F5F3FF",
        "muted": "B8B0D9",
        "accent": "C084FC",
        "accent2": "34D399",
        "on_accent": "140F2D",
        "is_dark": True,
    },
]

# ---------------------------------------------------------------------------
# 6 ta alohida dizayn uslubi (shrift, shakl, sarlavha, muqova, yopilish)
# ---------------------------------------------------------------------------
DESIGN_STYLES: list[dict] = [
    {
        "name": "modern_geometric",
        "label": "Zamonaviy geometrik",
        "heading_font": "Segoe UI",
        "body_font": "Segoe UI",
        "rounded": True,
        "header_style": "accent_bar",
        "cover": "split_hero",
        "closing": "centered",
    },
    {
        "name": "editorial_classic",
        "label": "Klassik akademik",
        "heading_font": "Georgia",
        "body_font": "Segoe UI",
        "rounded": False,
        "header_style": "hairline",
        "cover": "centered_frame",
        "closing": "framed",
    },
    {
        "name": "swiss_minimal",
        "label": "Minimalist shveytsar",
        "heading_font": "Verdana",
        "body_font": "Verdana",
        "rounded": False,
        "header_style": "left_tag",
        "cover": "minimal_swiss",
        "closing": "minimal",
    },
    {
        "name": "tech_futuristic",
        "label": "Texno-futuristik",
        "heading_font": "Tahoma",
        "body_font": "Segoe UI",
        "rounded": True,
        "header_style": "progress_bar",
        "cover": "diagonal_bold",
        "closing": "split",
    },
    {
        "name": "glass_cards",
        "label": "Yumshoq kartalar",
        "heading_font": "Segoe UI",
        "body_font": "Tahoma",
        "rounded": True,
        "header_style": "pill_kicker",
        "cover": "card_mosaic",
        "closing": "centered",
    },
    {
        "name": "executive_corporate",
        "label": "Biznes-korporativ",
        "heading_font": "Georgia",
        "body_font": "Verdana",
        "rounded": False,
        "header_style": "top_stripe",
        "cover": "top_band",
        "closing": "split",
    },
]

# Ketma-ket bir xil dizayn chiqmasligi uchun oxirgi tanlovlarni eslab qolamiz
_RECENT_THEMES: deque[str] = deque(maxlen=4)
_RECENT_STYLES: deque[str] = deque(maxlen=2)

# Markdown tozalash uchun regexlar
_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
_ITALIC_RE = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")
_UNDERSCORE_BOLD_RE = re.compile(r"__(.+?)__")
_UNDERSCORE_ITALIC_RE = re.compile(r"(?<!_)_(?!_)(.+?)(?<!_)_(?!_)")
_INLINE_CODE_RE = re.compile(r"`(.+?)`")
_HEADING_RE = re.compile(r"^#{1,6}\s*(.+)$")
_BULLET_RE = re.compile(r"^[-*•]\s+(.+)$")


def clean_markdown(raw: str) -> tuple[str, bool]:
    """Strip common markdown syntax. Returns (clean_text, is_heading_like)."""
    text = raw.strip()
    is_heading = False

    heading_match = _HEADING_RE.match(text)
    if heading_match:
        text = heading_match.group(1).strip()
        is_heading = True

    bullet_match = _BULLET_RE.match(text)
    if bullet_match:
        text = "• " + bullet_match.group(1).strip()

    text = _BOLD_RE.sub(r"\1", text)
    text = _UNDERSCORE_BOLD_RE.sub(r"\1", text)
    text = _ITALIC_RE.sub(r"\1", text)
    text = _UNDERSCORE_ITALIC_RE.sub(r"\1", text)
    text = _INLINE_CODE_RE.sub(r"\1", text)
    text = text.strip()

    if not is_heading and not text.startswith("•"):
        if text.endswith(":") or len(text) < 60:
            is_heading = True

    return text, is_heading


def ensure_min_slides(slides: list[dict], minimum: int = MIN_SLIDES) -> list[dict]:
    """Agar AI kamroq slayd qaytarsa, mavjud slaydlarni bulletlar bo'yicha
    ikkiga bo'lib, minimal songa yetkazishga harakat qilamiz."""
    if len(slides) >= minimum:
        return slides

    expanded: list[dict] = []
    for slide in slides:
        bullets = [b for b in (slide.get("bullets") or []) if str(b).strip()]
        title = str(slide.get("title") or "").strip()
        if len(bullets) <= 2:
            expanded.append({"title": title, "bullets": bullets})
            continue
        mid = len(bullets) // 2
        expanded.append({"title": title, "bullets": bullets[:mid]})
        cont_title = f"{title} (davomi)" if title else "Davomi"
        expanded.append({"title": cont_title, "bullets": bullets[mid:]})

    return expanded


def _pick_theme_and_style() -> tuple[dict, dict]:
    available_themes = [t for t in PPT_THEMES if t["name"] not in _RECENT_THEMES] or PPT_THEMES
    theme = random.choice(available_themes)
    _RECENT_THEMES.append(theme["name"])

    available_styles = [s for s in DESIGN_STYLES if s["name"] not in _RECENT_STYLES] or DESIGN_STYLES
    style = random.choice(available_styles)
    _RECENT_STYLES.append(style["name"])
    return theme, style


def _ppt_rgb(hex_value: str) -> PptxRGBColor:
    return PptxRGBColor.from_string(hex_value)


def _fit_font_size(text: str, max_chars: int, base_size: int, min_size: int) -> int:
    length = len(text or "")
    if length <= max_chars:
        return base_size
    ratio = (length - max_chars) / max(max_chars, 1)
    scaled = round(base_size - ratio * (base_size - min_size) * 0.9)
    return max(min_size, min(base_size, scaled))


def _set_slide_background(slide, color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _ppt_rgb(color)


def _add_text(
    slide,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    size: int,
    color: str,
    bold: bool = False,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    font_name: str = "Calibri",
    anchor=MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(
        PptxInches(left),
        PptxInches(top),
        PptxInches(width),
        PptxInches(height),
    )
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    frame.margin_left = PptxInches(0.04)
    frame.margin_right = PptxInches(0.04)
    frame.margin_top = PptxInches(0.02)
    frame.margin_bottom = PptxInches(0.02)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = PptxPt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _ppt_rgb(color)
    return box


def _add_shape(
    slide,
    shape_type,
    left: float,
    top: float,
    width: float,
    height: float,
    color: str,
    border_color: str | None = None,
    border_pt: float = 1.0,
):
    shape = slide.shapes.add_shape(
        shape_type,
        PptxInches(left),
        PptxInches(top),
        PptxInches(width),
        PptxInches(height),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = _ppt_rgb(color)
    if border_color:
        shape.line.color.rgb = _ppt_rgb(border_color)
        shape.line.width = PptxPt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def _card_shape(style: dict):
    return MSO_SHAPE.ROUNDED_RECTANGLE if style["rounded"] else MSO_SHAPE.RECTANGLE


def _add_badge(
    slide,
    label: str,
    left: float,
    top: float,
    size_in: float,
    bg_color: str,
    fg_color: str,
    font_size: int = 14,
    font_name: str = "Calibri",
    rounded: bool = True,
):
    shape_type = MSO_SHAPE.OVAL if rounded else MSO_SHAPE.RECTANGLE
    badge = _add_shape(slide, shape_type, left, top, size_in, size_in, bg_color)
    frame = badge.text_frame
    frame.word_wrap = False
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    p = frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = label
    run.font.name = font_name
    run.font.size = PptxPt(font_size)
    run.font.bold = True
    run.font.color.rgb = _ppt_rgb(fg_color)
    return badge


def _add_corner_visual(slide, theme: dict, corner: str = "br") -> None:
    """Slayd burchagiga nozik dekorativ shakl qo'yadi (z-order uchun oldin chaqiriladi)."""
    size = random.uniform(3.8, 5.6)
    offset = size * 0.58
    positions = {
        "br": (SLIDE_W - offset, SLIDE_H - offset),
        "tl": (-offset, -offset),
        "tr": (SLIDE_W - offset, -offset),
        "bl": (-offset, SLIDE_H - offset),
    }
    x, y = positions.get(corner, positions["br"])
    _add_shape(slide, MSO_SHAPE.OVAL, x, y, size, size, theme["surface"])


def _add_header(
    slide,
    theme: dict,
    style: dict,
    title_text: str,
    page_no: int,
    total: int,
    left_x: float = 0.8,
    max_width: float = 11.7,
) -> float:
    """Uslubga mos sarlavha blokini chizadi va kontent boshlanishi kerak bo'lgan Y koordinatani qaytaradi."""
    accent = theme["accent"]
    accent2 = theme["accent2"]
    h_font = style["heading_font"]
    b_font = style["body_font"]
    header_style = style["header_style"]
    title_size = _fit_font_size(title_text, 42, 25, 18)

    if header_style == "top_stripe":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, 0.14, accent)
        _add_text(
            slide,
            f"BO'LIM {page_no - 1:02d}",
            left_x,
            0.28,
            3.0,
            0.3,
            size=10,
            color=accent2,
            bold=True,
            font_name=b_font,
        )
        _add_text(
            slide,
            title_text,
            left_x,
            0.55,
            max_width,
            0.78,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.38, max_width, 0.03, theme["surface_alt"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.38, 1.8, 0.04, accent)
        return 1.68

    if header_style == "hairline":
        _add_text(
            slide,
            title_text,
            left_x,
            0.48,
            max_width,
            0.8,
            size=title_size,
            color=accent,
            bold=True,
            font_name=h_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.32, max_width, 0.02, theme["muted"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.31, 1.4, 0.05, accent2)
        return 1.65

    if header_style == "left_tag":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 0.52, 0.12, 0.72, accent)
        _add_text(
            slide,
            title_text,
            left_x + 0.28,
            0.48,
            max_width - 0.3,
            0.8,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        return 1.58

    if header_style == "progress_bar":
        # Tepada progress bar
        progress = max(0.08, min(1.0, page_no / max(total, 1)))
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, 0.08, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W * progress, 0.08, accent)
        _add_text(
            slide,
            title_text,
            left_x,
            0.46,
            max_width,
            0.8,
            size=title_size,
            color=accent,
            bold=True,
            font_name=h_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.3, 1.5, 0.06, accent2)
        return 1.62

    if header_style == "pill_kicker":
        pill = _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left_x, 0.34, 1.25, 0.32, theme["surface_alt"])
        pf = pill.text_frame
        pf.vertical_anchor = MSO_ANCHOR.MIDDLE
        pp = pf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pr = pp.add_run()
        pr.text = f"#{page_no - 1:02d}"
        pr.font.name = b_font
        pr.font.size = PptxPt(10)
        pr.font.bold = True
        pr.font.color.rgb = _ppt_rgb(accent)
        _add_text(
            slide,
            title_text,
            left_x,
            0.7,
            max_width,
            0.76,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        return 1.68

    # Default: accent_bar
    _add_text(
        slide,
        title_text,
        left_x,
        0.48,
        max_width,
        0.8,
        size=title_size,
        color=accent,
        bold=True,
        font_name=h_font,
    )
    _add_shape(slide, MSO_SHAPE.RECTANGLE, left_x, 1.32, 1.7, 0.06, accent2)
    return 1.65


def _add_footer(
    slide,
    theme: dict,
    style: dict,
    topic: str,
    page_no: int,
    total: int,
    left_x: float = 0.8,
) -> None:
    b_font = style["body_font"]
    _add_text(
        slide,
        topic[:58],
        left_x,
        7.05,
        8.2,
        0.32,
        size=10,
        color=theme["muted"],
        font_name=b_font,
    )
    pill = _add_shape(
        slide,
        _card_shape(style),
        12.05,
        7.02,
        0.85,
        0.32,
        theme["surface"],
    )
    pf = pill.text_frame
    pf.vertical_anchor = MSO_ANCHOR.MIDDLE
    pp = pf.paragraphs[0]
    pp.alignment = PP_ALIGN.CENTER
    pr = pp.add_run()
    pr.text = f"{page_no}/{total}"
    pr.font.name = b_font
    pr.font.size = PptxPt(10)
    pr.font.bold = True
    pr.font.color.rgb = _ppt_rgb(theme["accent"])


# ---------------------------------------------------------------------------
# MUQOVA (COVER) SLAYD DIZAYNLARI (6 xil)
# ---------------------------------------------------------------------------
def _build_cover_slide(presentation, blank_layout, theme: dict, style: dict, title_text: str, topic: str) -> None:
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])

    cover_kind = style["cover"]
    accent = theme["accent"]
    accent2 = theme["accent2"]
    h_font = style["heading_font"]
    b_font = style["body_font"]
    title_size = _fit_font_size(title_text, 34, 36, 24)

    if cover_kind == "split_hero":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 4.4, SLIDE_H, accent)
        _add_shape(slide, MSO_SHAPE.OVAL, 2.8, 4.6, 3.2, 3.2, theme["background"])
        _add_shape(slide, MSO_SHAPE.OVAL, -1.0, -1.0, 2.8, 2.8, accent2)
        _add_text(
            slide,
            "TAQDIMOT",
            0.65,
            3.1,
            3.2,
            0.5,
            size=15,
            color=theme["on_accent"],
            bold=True,
            font_name=b_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.65, 3.65, 1.4, 0.06, theme["on_accent"])
        _add_text(
            slide,
            title_text,
            5.0,
            2.0,
            7.6,
            2.3,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
            anchor=MSO_ANCHOR.BOTTOM,
        )
        _add_text(
            slide,
            f"Mavzu: {topic}",
            5.0,
            4.55,
            7.6,
            0.7,
            size=16,
            color=accent,
            font_name=b_font,
        )
        _add_text(
            slide,
            "Sun'iy intellekt yordamida tayyorlandi",
            5.0,
            6.6,
            7.6,
            0.45,
            size=12,
            color=theme["muted"],
            font_name=b_font,
        )

    elif cover_kind == "centered_frame":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.7, 0.7, SLIDE_W - 1.4, SLIDE_H - 1.4, theme["surface"], border_color=accent, border_pt=1.5)
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.7, 0.7, 1.4, 0.12, accent)
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W - 2.1, SLIDE_H - 0.82, 1.4, 0.12, accent2)
        _add_text(
            slide,
            "AKADEMIK TAQDIMOT",
            1.4,
            1.6,
            SLIDE_W - 2.8,
            0.4,
            size=12,
            color=accent2,
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=b_font,
        )
        _add_text(
            slide,
            title_text,
            1.4,
            2.2,
            SLIDE_W - 2.8,
            2.2,
            size=title_size,
            color=theme["text"],
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=h_font,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W / 2 - 1.2, 4.6, 2.4, 0.05, accent)
        _add_text(
            slide,
            f"Mavzu: {topic}",
            1.6,
            4.9,
            SLIDE_W - 3.2,
            0.7,
            size=16,
            color=accent,
            align=PP_ALIGN.CENTER,
            font_name=b_font,
        )
        _add_text(
            slide,
            "Sun'iy intellekt yordamida tayyorlandi",
            1.6,
            6.1,
            SLIDE_W - 3.2,
            0.4,
            size=11,
            color=theme["muted"],
            align=PP_ALIGN.CENTER,
            font_name=b_font,
        )

    elif cover_kind == "diagonal_bold":
        _add_shape(slide, MSO_SHAPE.PARALLELOGRAM, 8.2, -0.5, 6.2, SLIDE_H + 1.0, accent)
        _add_shape(slide, MSO_SHAPE.PARALLELOGRAM, 9.5, -0.5, 4.5, SLIDE_H + 1.0, accent2)
        _add_shape(slide, MSO_SHAPE.OVAL, 8.7, 2.2, 3.0, 3.0, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 1.5, 1.8, 0.08, accent)
        _add_text(
            slide,
            title_text,
            0.9,
            1.85,
            7.2,
            2.5,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_text(
            slide,
            f"Mavzu: {topic}",
            0.9,
            4.6,
            7.2,
            0.7,
            size=16,
            color=accent2,
            font_name=b_font,
        )
        _add_text(
            slide,
            "Sun'iy intellekt yordamida tayyorlandi",
            0.9,
            6.55,
            7.2,
            0.4,
            size=11,
            color=theme["muted"],
            font_name=b_font,
        )

    elif cover_kind == "minimal_swiss":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 0.85, 0.25, 0.25, accent)
        _add_text(
            slide,
            "TAQDIMOT MATERIALI",
            1.3,
            0.8,
            6.0,
            0.35,
            size=12,
            color=theme["muted"],
            bold=True,
            font_name=b_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 1.35, SLIDE_W - 1.8, 0.03, theme["surface_alt"])
        _add_text(
            slide,
            title_text,
            0.9,
            2.1,
            10.8,
            2.4,
            size=title_size + 2,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 4.75, 2.6, 0.09, accent)
        _add_text(
            slide,
            f"Mavzu: {topic}",
            0.9,
            5.05,
            9.0,
            0.65,
            size=17,
            color=accent,
            font_name=b_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W - 2.2, SLIDE_H - 2.2, 1.4, 1.4, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W - 1.5, SLIDE_H - 1.5, 0.7, 0.7, accent2)

    elif cover_kind == "card_mosaic":
        # O'ng tomonda dekorativ kartalar mozaikasi
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.7, 0.8, 1.9, 2.6, theme["surface"])
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.8, 0.8, 1.8, 1.7, accent)
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.8, 2.7, 1.8, 2.3, theme["surface_alt"])
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 8.7, 3.6, 1.9, 3.1, accent2)
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.8, 5.2, 1.8, 1.5, theme["surface"])
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.85, 1.65, 1.7, 0.36, theme["surface_alt"])
        _add_text(
            slide,
            "TAQDIMOT",
            0.85,
            1.65,
            1.7,
            0.36,
            size=11,
            color=accent,
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=b_font,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_text(
            slide,
            title_text,
            0.85,
            2.25,
            7.4,
            2.4,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_text(
            slide,
            f"Mavzu: {topic}",
            0.85,
            4.85,
            7.4,
            0.7,
            size=16,
            color=accent,
            font_name=b_font,
        )
        _add_text(
            slide,
            "Sun'iy intellekt yordamida tayyorlandi",
            0.85,
            6.55,
            7.4,
            0.4,
            size=11,
            color=theme["muted"],
            font_name=b_font,
        )

    else:  # top_band
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, 1.2, accent)
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 1.2, SLIDE_W, 0.12, accent2)
        _add_shape(slide, MSO_SHAPE.OVAL, SLIDE_W - 3.6, 3.8, 4.6, 4.6, theme["surface"])
        _add_text(
            slide,
            "TAQDIMOT",
            0.9,
            0.35,
            6.0,
            0.5,
            size=15,
            color=theme["on_accent"],
            bold=True,
            font_name=b_font,
        )
        _add_text(
            slide,
            title_text,
            0.9,
            2.1,
            10.5,
            2.3,
            size=title_size,
            color=theme["text"],
            bold=True,
            font_name=h_font,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 4.65, 2.0, 0.07, accent)
        _add_text(
            slide,
            f"Mavzu: {topic}",
            0.9,
            4.95,
            9.5,
            0.7,
            size=16,
            color=accent,
            font_name=b_font,
        )
        _add_text(
            slide,
            "Sun'iy intellekt yordamida tayyorlandi",
            0.9,
            6.55,
            9.5,
            0.4,
            size=11,
            color=theme["muted"],
            font_name=b_font,
        )


# ---------------------------------------------------------------------------
# YOPILISH (CLOSING) SLAYD DIZAYNLARI (4 xil)
# ---------------------------------------------------------------------------
def _build_closing_slide(
    presentation,
    blank_layout,
    theme: dict,
    style: dict,
    topic: str,
    total_slides: int,
) -> None:
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])

    closing_kind = style["closing"]
    accent = theme["accent"]
    accent2 = theme["accent2"]
    h_font = style["heading_font"]
    b_font = style["body_font"]

    if closing_kind == "split":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W - 4.5, 0, 4.5, SLIDE_H, accent)
        _add_shape(slide, MSO_SHAPE.OVAL, SLIDE_W - 5.8, 1.5, 2.8, 2.8, theme["background"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 2.4, 1.6, 0.07, accent2)
        _add_text(
            slide,
            "Diqqatingiz uchun rahmat!",
            0.9,
            2.7,
            7.4,
            1.4,
            size=34,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        _add_text(
            slide,
            f"Mavzu: {topic[:70]}",
            0.9,
            4.2,
            7.4,
            0.6,
            size=15,
            color=theme["muted"],
            font_name=b_font,
        )
        _add_text(
            slide,
            "Savollar?",
            SLIDE_W - 4.0,
            3.3,
            3.5,
            0.8,
            size=26,
            color=theme["on_accent"],
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=h_font,
        )
        _add_footer(slide, theme, style, topic, total_slides, total_slides)

    elif closing_kind == "framed":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 0.9, SLIDE_W - 1.8, SLIDE_H - 2.1, theme["surface"], border_color=accent, border_pt=1.5)
        _add_text(
            slide,
            "E'tiboringiz uchun tashakkur!",
            1.5,
            2.3,
            SLIDE_W - 3.0,
            1.2,
            size=34,
            color=theme["text"],
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=h_font,
        )
        _add_shape(slide, MSO_SHAPE.RECTANGLE, SLIDE_W / 2 - 1.2, 3.7, 2.4, 0.06, accent2)
        _add_text(
            slide,
            topic[:80],
            1.5,
            4.0,
            SLIDE_W - 3.0,
            0.7,
            size=16,
            color=accent,
            align=PP_ALIGN.CENTER,
            font_name=b_font,
        )
        _add_footer(slide, theme, style, topic, total_slides, total_slides)

    elif closing_kind == "minimal":
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.9, 2.6, 0.16, 1.8, accent)
        _add_text(
            slide,
            "Diqqatingiz uchun rahmat!",
            1.35,
            2.6,
            10.5,
            1.1,
            size=36,
            color=theme["text"],
            bold=True,
            font_name=h_font,
        )
        _add_text(
            slide,
            f"Taqdimot mavzusi: {topic[:75]}",
            1.35,
            3.8,
            10.5,
            0.6,
            size=16,
            color=theme["muted"],
            font_name=b_font,
        )
        _add_footer(slide, theme, style, topic, total_slides, total_slides)

    else:  # centered
        _add_corner_visual(slide, theme, corner="br")
        _add_corner_visual(slide, theme, corner="tl")
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 2.1, 2.0, 9.1, 3.3, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 5.4, 2.4, 2.5, 0.07, accent)
        _add_text(
            slide,
            "Diqqatingiz uchun rahmat!",
            2.4,
            2.65,
            8.5,
            1.1,
            size=34,
            color=theme["text"],
            bold=True,
            align=PP_ALIGN.CENTER,
            font_name=h_font,
        )
        _add_text(
            slide,
            "Savol va mulohazalaringiz bo'lsa, marhamat",
            2.4,
            3.95,
            8.5,
            0.6,
            size=16,
            color=accent2,
            align=PP_ALIGN.CENTER,
            font_name=b_font,
        )
        _add_footer(slide, theme, style, topic, total_slides, total_slides)


# ---------------------------------------------------------------------------
# KONTENT SLAYD LAYOUTLARI (15 xil uslub)
# ---------------------------------------------------------------------------

# 1. Raqamli ro'yxat
def _layout_numbered_list(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="br")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    avail_h = 6.8 - start_y
    n = max(len(bullets), 1)
    row_h = min(1.05, avail_h / n)
    text_size = _fit_font_size(" ".join(bullets), 280, 16, 13)

    for idx, text in enumerate(bullets):
        top = start_y + idx * row_h
        _add_badge(
            slide,
            str(idx + 1),
            0.8,
            top + 0.06,
            0.44,
            theme["accent"],
            theme["on_accent"],
            font_size=14,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_text(
            slide,
            text,
            1.45,
            top,
            10.9,
            row_h - 0.06,
            size=text_size,
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 2. Kartalar to'ri (5-6 ta kartada 3x2, 3-4 tada 2x2 — hech qachon sig'may qolmaydi!)
def _layout_card_grid(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="tl")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    cards = bullets[:6]
    cols = 3 if len(cards) >= 5 else 2
    rows = (len(cards) + cols - 1) // cols
    gap_x = 0.35
    gap_y = 0.3
    total_w = 11.73
    card_w = (total_w - gap_x * (cols - 1)) / cols
    avail_h = 6.75 - start_y
    card_h = min(2.2, (avail_h - gap_y * max(rows - 1, 0)) / max(rows, 1))
    font_sz = 13 if cols == 3 else 14

    for i, text in enumerate(cards):
        col, row = i % cols, i // cols
        x = 0.8 + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)
        _add_shape(slide, _card_shape(style), x, y, card_w, card_h, theme["surface"])
        strip_color = theme["accent"] if i % 2 == 0 else theme["accent2"]
        _add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, 0.08, strip_color)
        _add_text(
            slide,
            text,
            x + 0.25,
            y + 0.22,
            card_w - 0.5,
            card_h - 0.35,
            size=_fit_font_size(text, 110, font_sz, 11),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 3. Yon panel
def _layout_split_panel(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    panel_w = 4.2
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, panel_w, SLIDE_H, theme["accent"])
    _add_shape(slide, MSO_SHAPE.OVAL, panel_w - 1.5, SLIDE_H - 1.8, 2.5, 2.5, theme["background"])

    _add_text(
        slide,
        f"0{page_no - 1}" if page_no - 1 < 10 else str(page_no - 1),
        0.55,
        0.65,
        1.5,
        0.5,
        size=18,
        color=theme["on_accent"],
        bold=True,
        font_name=style["body_font"],
    )
    _add_text(
        slide,
        title_text,
        0.55,
        1.8,
        panel_w - 0.9,
        3.5,
        size=_fit_font_size(title_text, 32, 25, 18),
        color=theme["on_accent"],
        bold=True,
        font_name=style["heading_font"],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    right_x = panel_w + 0.6
    n = max(len(bullets), 1)
    row_h = min(1.1, 5.5 / n)
    for i, text in enumerate(bullets):
        y = 0.9 + i * row_h
        _add_shape(slide, MSO_SHAPE.RECTANGLE, right_x, y + 0.16, 0.3, 0.06, theme["accent2"])
        _add_text(
            slide,
            text,
            right_x + 0.5,
            y,
            12.5 - right_x - 0.5,
            row_h - 0.08,
            size=_fit_font_size(text, 120, 15, 12),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total, left_x=right_x)
    return slide


# 4. Katta urg'u (1-2 kalit fikr uchun)
def _layout_big_focus(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="tr")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    for i, text in enumerate(bullets[:2]):
        y = start_y + 0.25 + i * 2.1
        _add_shape(slide, _card_shape(style), 0.8, y, 11.7, 1.75, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, y, 0.12, 1.75, theme["accent"] if i == 0 else theme["accent2"])
        _add_text(
            slide,
            text,
            1.25,
            y + 0.15,
            10.9,
            1.45,
            size=_fit_font_size(text, 110, 21, 15),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 5. Gorizontal vaqt chizig'i
def _layout_timeline_row(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="tr")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    items = bullets[:5]
    n = max(len(items), 1)
    col_w = 11.4 / n
    line_y = start_y + 1.05
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.95, line_y, 11.4, 0.05, theme["accent"])

    for i, text in enumerate(items):
        cx = 0.95 + col_w * i + col_w / 2
        _add_badge(
            slide,
            str(i + 1),
            cx - 0.28,
            line_y - 0.25,
            0.56,
            theme["accent"] if i % 2 == 0 else theme["accent2"],
            theme["on_accent"],
            font_size=15,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_shape(
            slide,
            _card_shape(style),
            cx - col_w / 2 + 0.1,
            line_y + 0.52,
            col_w - 0.2,
            2.95,
            theme["surface"],
        )
        _add_text(
            slide,
            text,
            cx - col_w / 2 + 0.22,
            line_y + 0.68,
            col_w - 0.44,
            2.65,
            size=_fit_font_size(text, 95, 13, 11),
            color=theme["text"],
            align=PP_ALIGN.CENTER,
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 6. Checklist (kartali qatorlar)
def _layout_checklist(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="bl")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    n = max(len(bullets), 1)
    row_h = min(0.98, (6.75 - start_y) / n)
    for i, text in enumerate(bullets):
        top = start_y + i * row_h
        _add_shape(slide, _card_shape(style), 0.8, top, 11.7, row_h - 0.14, theme["surface"])
        _add_badge(
            slide,
            "✓",
            0.98,
            top + (row_h - 0.14 - 0.4) / 2,
            0.4,
            theme["accent"],
            theme["on_accent"],
            font_size=14,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_text(
            slide,
            text,
            1.58,
            top + 0.04,
            10.7,
            row_h - 0.22,
            size=_fit_font_size(text, 120, 15, 12),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 7. Ikki ustunli matn
def _layout_two_column(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    mid = (len(bullets) + 1) // 2
    left_items, right_items = bullets[:mid], bullets[mid:]
    col_w = 5.6
    _add_shape(slide, _card_shape(style), 0.8, start_y, col_w, 6.65 - start_y, theme["surface"])
    _add_shape(slide, _card_shape(style), 6.9, start_y, col_w, 6.65 - start_y, theme["surface"])
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, start_y, col_w, 0.07, theme["accent"])
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 6.9, start_y, col_w, 0.07, theme["accent2"])

    row_h = min(1.25, (6.3 - start_y) / max(mid, 1))
    for i, text in enumerate(left_items):
        y = start_y + 0.25 + i * row_h
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 1.1, y + 0.12, 0.18, 0.18, theme["accent"])
        _add_text(
            slide,
            text,
            1.45,
            y,
            4.75,
            row_h - 0.08,
            size=_fit_font_size(text, 100, 14, 12),
            color=theme["text"],
            font_name=style["body_font"],
        )

    for i, text in enumerate(right_items):
        y = start_y + 0.25 + i * row_h
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 7.2, y + 0.12, 0.18, 0.18, theme["accent2"])
        _add_text(
            slide,
            text,
            7.55,
            y,
            4.75,
            row_h - 0.08,
            size=_fit_font_size(text, 100, 14, 12),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 8. Diagonal aksent (matn bilan ustma-ust tushmaydigan qilib tuzatilgan)
def _layout_diagonal(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_shape(slide, MSO_SHAPE.PARALLELOGRAM, -1.6, 0, 4.4, SLIDE_H, theme["accent"])
    _add_shape(slide, MSO_SHAPE.OVAL, SLIDE_W - 3.8, SLIDE_H - 3.8, 3.2, 3.2, theme["surface"])

    left_x = 3.8
    start_y = _add_header(slide, theme, style, title_text, page_no, total, left_x=left_x, max_width=8.7)

    n = max(len(bullets), 1)
    row_h = min(1.0, (6.75 - start_y) / n)
    for i, text in enumerate(bullets):
        top = start_y + i * row_h
        _add_shape(slide, MSO_SHAPE.OVAL, left_x, top + 0.14, 0.16, 0.16, theme["accent2"])
        _add_text(
            slide,
            text,
            left_x + 0.34,
            top,
            8.4,
            row_h - 0.08,
            size=_fit_font_size(text, 115, 15, 12),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total, left_x=left_x)
    return slide


# 9. Harfli ikonka to'ri
def _layout_icon_grid(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="br")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    items = bullets[:6]
    cols = 3
    rows = (len(items) + cols - 1) // cols
    card_w = 3.68
    gap_x, gap_y = 0.33, 0.3
    avail_h = 6.75 - start_y
    card_h = min(2.25, (avail_h - gap_y * max(rows - 1, 0)) / max(rows, 1))
    letters = "ABCDEF"

    for i, text in enumerate(items):
        col, row = i % cols, i // cols
        x = 0.8 + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)
        _add_shape(slide, _card_shape(style), x, y, card_w, card_h, theme["surface"])
        _add_badge(
            slide,
            letters[i % len(letters)],
            x + 0.24,
            y + 0.22,
            0.48,
            theme["accent"] if i % 2 == 0 else theme["accent2"],
            theme["on_accent"],
            font_size=15,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_text(
            slide,
            text,
            x + 0.24,
            y + 0.8,
            card_w - 0.48,
            card_h - 0.95,
            size=_fit_font_size(text, 95, 13, 11),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 10. Markazlashgan urg'u kartasi
def _layout_quote_highlight(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="tl")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    card_h = 6.65 - start_y
    _add_shape(slide, _card_shape(style), 1.1, start_y + 0.1, 11.1, card_h - 0.2, theme["surface"])
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 1.1, start_y + 0.1, 0.14, card_h - 0.2, theme["accent"])

    n = max(len(bullets), 1)
    row_h = min(0.95, (card_h - 0.7) / n)
    for i, text in enumerate(bullets):
        _add_text(
            slide,
            f"—  {text}",
            1.6,
            start_y + 0.35 + i * row_h,
            10.2,
            row_h - 0.05,
            size=_fit_font_size(text, 120, 16, 12),
            color=theme["text"],
            font_name=style["body_font"],
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 11. YANGI: Zinapoya (Staircase / Progressive steps)
def _layout_staircase(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    items = bullets[:5]
    n = max(len(items), 1)
    row_h = min(0.96, (6.75 - start_y) / n)
    max_indent = 2.2
    step_indent = max_indent / max(n - 1, 1) if n > 1 else 0

    for i, text in enumerate(items):
        x = 0.8 + i * step_indent
        y = start_y + i * row_h
        w = 11.7 - i * step_indent
        _add_shape(slide, _card_shape(style), x, y, w, row_h - 0.14, theme["surface"])
        badge_color = theme["accent"] if i % 2 == 0 else theme["accent2"]
        _add_badge(
            slide,
            f"0{i + 1}",
            x + 0.15,
            y + (row_h - 0.14 - 0.42) / 2,
            0.42,
            badge_color,
            theme["on_accent"],
            font_size=12,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_text(
            slide,
            text,
            x + 0.72,
            y + 0.04,
            w - 0.9,
            row_h - 0.2,
            size=_fit_font_size(text, 110, 14, 11),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 12. YANGI: Bento-grid (Asimmetrik zamonaviy bloklar)
def _layout_bento_grid(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    avail_h = 6.65 - start_y
    left_w = 4.6
    right_x = 5.7
    right_w = 6.8

    # Chap katta asosiy karta
    _add_shape(slide, _card_shape(style), 0.8, start_y, left_w, avail_h, theme["accent"])
    _add_text(
        slide,
        "ASOSIY FIKR",
        1.1,
        start_y + 0.3,
        left_w - 0.6,
        0.35,
        size=11,
        color=theme["on_accent"],
        bold=True,
        font_name=style["body_font"],
    )
    _add_text(
        slide,
        bullets[0],
        1.1,
        start_y + 0.8,
        left_w - 0.6,
        avail_h - 1.1,
        size=_fit_font_size(bullets[0], 110, 19, 14),
        color=theme["on_accent"],
        bold=True,
        font_name=style["heading_font"],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # O'ng tomondagi kichik kartalar
    rest = bullets[1:5] or [bullets[0]]
    n = len(rest)
    gap_y = 0.22
    card_h = (avail_h - gap_y * max(n - 1, 0)) / max(n, 1)
    for i, text in enumerate(rest):
        y = start_y + i * (card_h + gap_y)
        _add_shape(slide, _card_shape(style), right_x, y, right_w, card_h, theme["surface"])
        _add_shape(slide, MSO_SHAPE.RECTANGLE, right_x, y, 0.1, card_h, theme["accent2"])
        _add_text(
            slide,
            text,
            right_x + 0.3,
            y + 0.1,
            right_w - 0.5,
            card_h - 0.2,
            size=_fit_font_size(text, 110, 14, 11),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 13. YANGI: Yuqori xulosa + pastki mini-kartalar (Hub & Spoke)
def _layout_feature_highlight(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    hero_h = 1.45
    _add_shape(slide, _card_shape(style), 0.8, start_y, 11.73, hero_h, theme["surface_alt"])
    _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, start_y, 11.73, 0.08, theme["accent"])
    _add_text(
        slide,
        bullets[0],
        1.1,
        start_y + 0.2,
        11.1,
        hero_h - 0.3,
        size=_fit_font_size(bullets[0], 130, 17, 13),
        color=theme["text"],
        bold=True,
        font_name=style["body_font"],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    sub_items = bullets[1:5]
    if sub_items:
        sub_y = start_y + hero_h + 0.3
        sub_h = 6.65 - sub_y
        cols = len(sub_items)
        gap_x = 0.28
        card_w = (11.73 - gap_x * max(cols - 1, 0)) / cols
        for i, text in enumerate(sub_items):
            x = 0.8 + i * (card_w + gap_x)
            _add_shape(slide, _card_shape(style), x, sub_y, card_w, sub_h, theme["surface"])
            _add_badge(
                slide,
                str(i + 2),
                x + 0.22,
                sub_y + 0.22,
                0.42,
                theme["accent2"],
                theme["on_accent"],
                font_size=13,
                font_name=style["body_font"],
                rounded=style["rounded"],
            )
            _add_text(
                slide,
                text,
                x + 0.22,
                sub_y + 0.78,
                card_w - 0.44,
                sub_h - 0.95,
                size=_fit_font_size(text, 85, 13, 11),
                color=theme["text"],
                font_name=style["body_font"],
            )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 14. YANGI: Vertikal vaqt chizig'i
def _layout_vertical_timeline(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    _add_corner_visual(slide, theme, corner="tr")
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    items = bullets[:5]
    n = max(len(items), 1)
    avail_h = 6.75 - start_y
    row_h = min(1.0, avail_h / n)
    spine_x = 1.15
    _add_shape(slide, MSO_SHAPE.RECTANGLE, spine_x, start_y + 0.15, 0.05, row_h * (n - 1) + 0.2, theme["accent"])

    for i, text in enumerate(items):
        y = start_y + i * row_h
        _add_badge(
            slide,
            str(i + 1),
            spine_x - 0.2,
            y + 0.12,
            0.44,
            theme["accent"] if i % 2 == 0 else theme["accent2"],
            theme["on_accent"],
            font_size=13,
            font_name=style["body_font"],
            rounded=style["rounded"],
        )
        _add_shape(slide, _card_shape(style), 1.85, y, 10.65, row_h - 0.15, theme["surface"])
        _add_text(
            slide,
            text,
            2.1,
            y + 0.04,
            10.15,
            row_h - 0.23,
            size=_fit_font_size(text, 120, 14, 11),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


# 15. YANGI: Almashinuvchi qatorlar (Alternating highlight rows)
def _layout_alternating_rows(presentation, blank_layout, theme, style, title_text, bullets, topic, page_no, total):
    slide = presentation.slides.add_slide(blank_layout)
    _set_slide_background(slide, theme["background"])
    start_y = _add_header(slide, theme, style, title_text, page_no, total)

    n = max(len(bullets), 1)
    row_h = min(0.98, (6.75 - start_y) / n)
    for i, text in enumerate(bullets):
        y = start_y + i * row_h
        bg = theme["surface"] if i % 2 == 0 else theme["surface_alt"]
        _add_shape(slide, _card_shape(style), 0.8, y, 11.73, row_h - 0.12, bg)
        bar_col = theme["accent"] if i % 2 == 0 else theme["accent2"]
        _add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, y, 0.14, row_h - 0.12, bar_col)
        _add_text(
            slide,
            text,
            1.2,
            y + 0.04,
            11.0,
            row_h - 0.2,
            size=_fit_font_size(text, 125, 15, 12),
            color=theme["text"],
            font_name=style["body_font"],
            anchor=MSO_ANCHOR.MIDDLE,
        )

    _add_footer(slide, theme, style, topic, page_no, total)
    return slide


_ROTATING_LAYOUTS = [
    _layout_numbered_list,
    _layout_split_panel,
    _layout_card_grid,
    _layout_bento_grid,
    _layout_timeline_row,
    _layout_checklist,
    _layout_staircase,
    _layout_two_column,
    _layout_feature_highlight,
    _layout_diagonal,
    _layout_icon_grid,
    _layout_vertical_timeline,
    _layout_quote_highlight,
    _layout_alternating_rows,
]


def build_presentation(
    topic: str,
    data: dict,
    output_path: Path | None = None,
) -> tuple[Path, str]:
    """Taqdimot (.pptx) faylini yaratadi. Har safar boshqa rang palitrasi,
    boshqa dizayn uslubi va aralashtirilgan slayd layoutlaridan foydalanadi."""
    theme, style = _pick_theme_and_style()

    presentation = Presentation()
    presentation.slide_width = PptxInches(SLIDE_W)
    presentation.slide_height = PptxInches(SLIDE_H)
    blank_layout = presentation.slide_layouts[6]

    title_text = data.get("title") or topic
    slides_data = data.get("slides") or [{"title": topic, "bullets": [topic]}]
    slides_data = ensure_min_slides(slides_data)
    slides_data = slides_data[:MAX_SLIDES]
    total_slides = len(slides_data) + 2

    # Har bir taqdimot uchun layoutlar tartibini aralashtiramiz
    shuffled_layouts = list(_ROTATING_LAYOUTS)
    random.shuffle(shuffled_layouts)

    # 1. Muqova slaydi
    _build_cover_slide(presentation, blank_layout, theme, style, title_text, topic)

    # 2. Kontent slaydlari
    for idx, slide_info in enumerate(slides_data):
        slide_title, _ = clean_markdown(str(slide_info.get("title") or f"{idx + 1}-qism"))
        bullets = [clean_markdown(str(b))[0] for b in (slide_info.get("bullets") or []) if str(b).strip()]
        bullets = bullets[:5] or [slide_title]

        if len(bullets) <= 2:
            layout_fn = _layout_big_focus
        else:
            layout_fn = shuffled_layouts[idx % len(shuffled_layouts)]

        layout_fn(presentation, blank_layout, theme, style, slide_title, bullets, topic, idx + 2, total_slides)

    # 3. Yopilish slaydi
    _build_closing_slide(presentation, blank_layout, theme, style, topic, total_slides)

    if output_path is None:
        unique_id = uuid.uuid4().hex[:8]
        output_path = Path(tempfile.gettempdir()) / f"slayd_{unique_id}.pptx"

    presentation.save(output_path)
    design_summary = f"{style['label']} • {theme['label']}"
    return output_path, design_summary
