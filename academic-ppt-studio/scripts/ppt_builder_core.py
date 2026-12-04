# -*- coding: utf-8 -*-
"""
Academic Meeting PPT Builder Core Library (V2)

Production OpenXML + DirectWrite + PIL primitives for both:
- Mode A: Group Meeting Progress & Plan Decks (【实验进展】 / 【实验计划】)
- Mode B: Literature Deep-Reading Dual/Three-Voice Decks (【文献汇报】)

Core capabilities:
1. Strict DrawingML font isolation (<a:ea>, <a:latin>, <a:cs>) across 3 voices:
   - "title": Microsoft YaHei (headers, legends, pills, badges)
   - "fact": Chinese=仿宋, Latin/Digits=Times New Roman (#1E293B)
   - "judgement": Chinese=Microsoft YaHei Bold, Latin/Digits=Times New Roman (#B3261E)
2. OpenXML true superscript/subscript injection (`baseline="30000" / "-25000"`)
   supporting `^{...}` / `_{...}` markup and common bio tokens
   (`10^n`, `OD600`, `tRNACUA`, `tRNA^Pyl`) without splitting plain numbers.
3. Transparent 1.0 pt dashed cards (`adj=0.04`) with top-left white-masked
   Legend-Straddling Pills (`▎ Title`) and >= 14.0 pt inner padding enforcement.
4. Aspect-preserving picture fitting (`add_picture_fit`, Path|str|bytes) and ZSTU
   emblem extraction/insertion with exact crop `(0.0, 0.05566, 0.23060, 0.40907)`.
5. Headless PIL (1920x1080 at scale=2.0) + OpenType DirectWrite line-height
   estimator and PyMuPDF compressed PDF synthesis.
"""

from __future__ import annotations

import io
import os
import re
from pathlib import Path
from typing import Iterable, Optional, Union

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.util import Pt

# =============================================================================
# Standard Academic Palette & Constants
# =============================================================================
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

CANVAS_WIDTH_PT = 960.0
CANVAS_HEIGHT_PT = 540.0
SAFE_X_MIN_PT = 40.0
SAFE_X_MAX_PT = 920.0
SAFE_Y_MIN_PT = 95.0
SAFE_Y_MAX_PT = 500.0
ZSTU_LOGO_RECT_PT = (0.0, 0.0, 160.2, 43.0)
ZSTU_LOGO_CROP = (0.0, 0.05566, 0.23060, 0.40907)

# Primary V2 Palette (C_*)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_COVER_NAVY = RGBColor(0x0F, 0x27, 0x44)
C_COVER_CARD2 = RGBColor(0x1E, 0x3A, 0x5F)
C_AMBER = RGBColor(0xF5, 0x9E, 0x0B)
C_AMBER_SOFT = RGBColor(0xFD, 0xE6, 0x8A)
C_CYAN_ACCENT = RGBColor(0x38, 0xBD, 0xF8)

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)         # #1F4E79 Deep Navy
C_BLUE = RGBColor(0x00, 0x70, 0xC0)         # #0070C0 Tech Blue (Core Design)
C_ACCENT_CYAN = RGBColor(0x00, 0xB0, 0xF0)  # #00B0F0 Accent Cyan
C_GREEN = RGBColor(0x05, 0x96, 0x69)        # #059669 Emerald (Breakthrough/OK)
C_ROSE = RGBColor(0xE1, 0x1D, 0x48)         # #E11D48 Rose Red (Pain/Risk)
C_SLATE = RGBColor(0x94, 0xA3, 0xB8)        # #94A3B8 Slate Gray (Neutral)
C_DIVIDER = RGBColor(0xCB, 0xD5, 0xE1)      # #CBD5E1 Subtle Divider

C_TEXT_FACT = RGBColor(0x1E, 0x29, 0x3B)    # #1E293B Dark Slate (Fact Body)
C_TEXT_JUDGE = RGBColor(0xB3, 0x26, 0x1E)   # #B3261E Crimson (Critical Judgement)
C_TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)   # #64748B Muted Gray
C_FOOTER_GRAY = RGBColor(0x94, 0xA3, 0xB8)  # #94A3B8 Footnote Gray
C_BADGE_TEAL = RGBColor(0x20, 0x6A, 0x5D)   # #206A5D Group Mode Badge Teal

C_BG_BLUE_LIGHT = RGBColor(0xDB, 0xEA, 0xFE)
C_BG_BLUE_SOFT = RGBColor(0xEF, 0xF6, 0xFF)
C_BG_GREEN_LIGHT = RGBColor(0xDC, 0xFC, 0xE7)
C_BG_GREEN_SOFT = RGBColor(0xEC, 0xFD, 0xF5)
C_BG_ROSE_SOFT = RGBColor(0xFF, 0xF1, 0xF2)
C_BG_SLATE_SOFT = RGBColor(0xF8, 0xFA, 0xFC)

# Backward-compatible V1 Palette Aliases
COLOR_BORDER_DASHED = C_SLATE
COLOR_BORDER_RED = C_ROSE
COLOR_BORDER_GREEN = C_GREEN
COLOR_PRIMARY_BLUE = C_BLUE
COLOR_ACCENT_BLUE = C_ACCENT_CYAN
COLOR_DARK_NAV = C_NAVY
COLOR_DARK_NAVY = C_NAVY
COLOR_TEXT_MAIN = C_TEXT_FACT
COLOR_TEXT_MUTED = C_TEXT_MUTED
COLOR_TEXT_JUDGE = C_TEXT_JUDGE
COLOR_FOOTER_GRAY = C_FOOTER_GRAY
COLOR_BADGE_TEAL = C_BADGE_TEAL
COLOR_WHITE = C_WHITE
COLOR_NAVY = C_NAVY
COLOR_BLUE = C_BLUE
COLOR_GREEN = C_GREEN
COLOR_ROSE = C_ROSE
COLOR_SLATE = C_SLATE
COLOR_AMBER = C_AMBER

# =============================================================================
# Font Probing & PIL Text Measurement
# =============================================================================
FONTS_DIR = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
FONT_CANDIDATES = {
    ("Microsoft YaHei", False, False): [FONTS_DIR / "msyh.ttc", FONTS_DIR / "simhei.ttf"],
    ("Microsoft YaHei", True, False): [FONTS_DIR / "msyhbd.ttc", FONTS_DIR / "msyh.ttc", FONTS_DIR / "simhei.ttf"],
    ("Microsoft YaHei", False, True): [FONTS_DIR / "msyh.ttc", FONTS_DIR / "simhei.ttf"],
    ("Microsoft YaHei", True, True): [FONTS_DIR / "msyhbd.ttc", FONTS_DIR / "msyh.ttc", FONTS_DIR / "simhei.ttf"],
    ("SimHei", False, False): [FONTS_DIR / "simhei.ttf", FONTS_DIR / "msyh.ttc"],
    ("SimHei", True, False): [FONTS_DIR / "simhei.ttf", FONTS_DIR / "msyhbd.ttc"],
    ("仿宋", False, False): [FONTS_DIR / "simfang.ttf", FONTS_DIR / "msyh.ttc"],
    ("仿宋", True, False): [FONTS_DIR / "simfang.ttf", FONTS_DIR / "msyhbd.ttc"],
    ("仿宋", False, True): [FONTS_DIR / "simfang.ttf", FONTS_DIR / "msyh.ttc"],
    ("仿宋", True, True): [FONTS_DIR / "simfang.ttf", FONTS_DIR / "msyhbd.ttc"],
    ("Times New Roman", False, False): [FONTS_DIR / "times.ttf", FONTS_DIR / "arial.ttf"],
    ("Times New Roman", True, False): [FONTS_DIR / "timesbd.ttf", FONTS_DIR / "times.ttf", FONTS_DIR / "arialbd.ttf"],
    ("Times New Roman", False, True): [FONTS_DIR / "timesi.ttf", FONTS_DIR / "times.ttf", FONTS_DIR / "ariali.ttf"],
    ("Times New Roman", True, True): [FONTS_DIR / "timesbi.ttf", FONTS_DIR / "timesbd.ttf", FONTS_DIR / "times.ttf"],
}

_FONT_CACHE: dict[tuple[str, int, bool, bool], ImageFont.ImageFont] = {}
_NOTDEF_CACHE: dict[int, bytes] = {}


def _resolve_font_path(face: str, bold: bool, italic: bool) -> Optional[Path]:
    candidates = list(FONT_CANDIDATES.get((face, bool(bold), bool(italic)), []))
    candidates.extend(
        [
            FONTS_DIR / "msyh.ttc",
            FONTS_DIR / "simhei.ttf",
            FONTS_DIR / "arial.ttf",
        ]
    )
    # Cross-platform Linux CJK / Serif fallbacks (appended AFTER Windows FONTS_DIR candidates)
    lib_style = "BoldItalic" if (bold and italic) else ("Bold" if bold else ("Italic" if italic else "Regular"))
    linux_serif = [
        Path(f"/usr/share/fonts/truetype/liberation/LiberationSerif-{lib_style}.ttf"),
        Path(f"/usr/share/fonts/truetype/liberation2/LiberationSerif-{lib_style}.ttf"),
        Path(f"/usr/share/fonts/liberation-serif/LiberationSerif-{lib_style}.ttf"),
        Path(f"/usr/share/fonts/liberation/LiberationSerif-{lib_style}.ttf"),
        Path("/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"),
        Path("/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf"),
        Path(f"/usr/share/fonts/truetype/noto/NotoSerif-{lib_style}.ttf"),
        Path("/usr/share/fonts/truetype/noto/NotoSerif-Regular.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"),
    ]
    linux_cjk_sans: list[Path] = []
    if bold:
        linux_cjk_sans.extend(
            [
                Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"),
                Path("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc"),
                Path("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Bold.ttc"),
                Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc"),
                Path("/usr/share/fonts/truetype/noto/NotoSansSC-Bold.otf"),
            ]
        )
    linux_cjk_sans.extend(
        [
            Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
            Path("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc"),
            Path("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc"),
            Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
            Path("/usr/share/fonts/truetype/noto/NotoSansSC-Regular.otf"),
            Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
            Path("/usr/share/fonts/wqy-zenhei/wqy-zenhei.ttc"),
            Path("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"),
            Path("/usr/share/fonts/wqy-microhei/wqy-microhei.ttc"),
            Path("/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf"),
        ]
    )
    linux_cjk_serif = [
        Path("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc" if bold else "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"),
        Path("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"),
        Path("/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/arphic/uming.ttc"),
    ]
    linux_dejavu = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    if face == "Times New Roman":
        candidates.extend(linux_serif)
        candidates.extend(linux_dejavu)
    elif face == "仿宋":
        candidates.extend(linux_cjk_serif)
        candidates.extend(linux_cjk_sans)
        candidates.extend(linux_dejavu)
    else:
        candidates.extend(linux_cjk_sans)
        candidates.extend(linux_cjk_serif)
        candidates.extend(linux_dejavu)

    for p in candidates:
        if p.exists():
            return p
    return None


def get_pil_font(face: str, size_px: int, bold: bool = False, italic: bool = False):
    """Load an OpenType/TrueType PIL font with graceful degradation when files are absent."""
    sz = max(6, int(size_px))
    key = (face, sz, bool(bold), bool(italic))
    if key not in _FONT_CACHE:
        path = _resolve_font_path(face, bold, italic)
        if path is not None:
            try:
                _FONT_CACHE[key] = ImageFont.truetype(str(path), sz)
            except OSError:
                _FONT_CACHE[key] = ImageFont.load_default()
        else:
            try:
                _FONT_CACHE[key] = ImageFont.load_default(size=sz)
            except TypeError:
                _FONT_CACHE[key] = ImageFont.load_default()
    return _FONT_CACHE[key]


def has_glyph(font_obj, ch: str) -> bool:
    """Return True if `font_obj` has a non-.notdef glyph for character `ch`."""
    if not hasattr(font_obj, "getmask"):
        return True
    fid = id(font_obj)
    if fid not in _NOTDEF_CACHE:
        try:
            _NOTDEF_CACHE[fid] = bytes(font_obj.getmask("\uffff"))
        except Exception:
            _NOTDEF_CACHE[fid] = b""
    try:
        return bytes(font_obj.getmask(ch)) != _NOTDEF_CACHE[fid]
    except Exception:
        return False


def is_cjk_or_ea_char(ch: str) -> bool:
    """Classify East-Asian / CJK characters and full-width punctuation."""
    cp = ord(ch)
    if (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFE30 <= cp <= 0xFE4F
        or 0xFF00 <= cp <= 0xFFEF
        or 0x3000 <= cp <= 0x303F
    ):
        return True
    if ch in "①②③④⑤⑥⑦⑧⑨⑩℃▎【】「」、“”。，：；！？（）《》·—–":
        return True
    return False


def measure_yahei_pt(text: str, size_pt: float = 10.5, bold: bool = True) -> float:
    """Measure string render width in points using Microsoft YaHei metrics."""
    f = get_pil_font("Microsoft YaHei", int(round(size_pt * 2.0)), bold=bold)
    if hasattr(f, "getlength"):
        return float(f.getlength(text)) / 2.0
    if hasattr(f, "getbbox"):
        bbox = f.getbbox(text)
        return float(bbox[2] - bbox[0]) / 2.0
    return len(text) * size_pt * 0.72


def _strip_rich_markup(text: str) -> str:
    return text.replace("^{", "").replace("_{", "").replace("}", "").replace("^", "")


# =============================================================================
# OpenXML Font Injection & Rich-Text Sub/Superscript Engine
# =============================================================================
def format_run_custom(
    run,
    size_pt: float = 9.2,
    bold: bool = False,
    italic: bool = False,
    color_rgb: Optional[RGBColor] = C_TEXT_FACT,
    voice: str = "fact",  # "title" | "fact" | "judgement"
    baseline: int = 0,    # 30000 = superscript, -25000 = subscript
    is_title: Optional[bool] = None,
):
    """
    Inject strict DrawingML <a:ea>, <a:latin>, and <a:cs> font mappings on a Run.

    Voices:
    - "title" (or is_title=True): Microsoft YaHei across ea/latin/cs
    - "judgement": Microsoft YaHei for ea, Times New Roman for latin/cs
    - "fact": 仿宋 for ea, Times New Roman for latin/cs
    """
    assert "\n" not in run.text and "\r" not in run.text, f"Newline forbidden in run: {run.text!r}"
    if is_title is True:
        voice = "title"
    elif is_title is False and voice not in ("fact", "judgement"):
        voice = "fact"

    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = color_rgb

    if voice == "title":
        run.font.name = "Microsoft YaHei"
        ea_face = "Microsoft YaHei"
        lat_face = "Microsoft YaHei"
    elif voice == "judgement":
        run.font.name = "Microsoft YaHei"
        ea_face = "Microsoft YaHei"
        lat_face = "Times New Roman"
    else:  # "fact"
        run.font.name = "Times New Roman"
        ea_face = "仿宋"
        lat_face = "Times New Roman"

    rPr = run._r.get_or_add_rPr()
    if baseline != 0:
        rPr.set("baseline", str(baseline))
    elif "baseline" in rPr.attrib:
        del rPr.attrib["baseline"]

    for tag_name, typeface in (("ea", ea_face), ("latin", lat_face), ("cs", lat_face)):
        el = rPr.find(f"{A_NS}{tag_name}")
        if el is None:
            rPr.append(parse_xml(f'<a:{tag_name} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{typeface}"/>'))
        else:
            el.set("typeface", typeface)
    return run


def format_run_bilingual(
    run,
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: Optional[RGBColor] = C_TEXT_FACT,
    is_title: bool = False,
    baseline: int = 0,
):
    """Backward-compatible wrapper for V1 bilingual formatting callers."""
    return format_run_custom(
        run,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_rgb=color_rgb,
        voice="title" if is_title else "fact",
        baseline=baseline,
    )


TOKEN_PATTERN = re.compile(
    r"\^\{([^}]+)\}"
    r"|_\{([^}]+)\}"
    r"|(?<!\d)10\^(-?\d+|[nmk](?![A-Za-z0-9_]))"
    r"|tRNA\^Pyl(?![A-Za-z0-9])"
    r"|tRNACUA(?![A-Za-z0-9])"
    r"|OD600(?!\d)"
)


def add_rich_runs(
    p,
    text: str,
    size_pt: float = 9.2,
    bold: bool = False,
    italic: bool = False,
    color_rgb: Optional[RGBColor] = C_TEXT_FACT,
    voice: str = "fact",
):
    """
    Append runs to paragraph `p`, converting generic `^{...}` / `_{...}` markup
    and bio tokens (`10^n`, `OD600`, `tRNACUA`, `tRNA^Pyl`) into OpenXML true
    superscripts/subscripts while leaving plain numbers and decimals intact.
    """
    assert "\n" not in text and "\r" not in text, f"Newline forbidden in text: {text!r}"
    pos = 0
    for m in TOKEN_PATTERN.finditer(text):
        if m.start() > pos:
            r = p.add_run()
            r.text = text[pos : m.start()]
            format_run_custom(r, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)

        tok = m.group(0)
        if m.group(1) is not None:  # ^{...}
            r_sup = p.add_run()
            r_sup.text = m.group(1)
            format_run_custom(r_sup, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=30000)
        elif m.group(2) is not None:  # _{...}
            r_sub = p.add_run()
            r_sub.text = m.group(2)
            format_run_custom(r_sub, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=-25000)
        elif m.group(3) is not None:  # 10^n / 10^6
            r1 = p.add_run()
            r1.text = "10"
            format_run_custom(r1, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)
            r2 = p.add_run()
            r2.text = m.group(3)
            format_run_custom(r2, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=30000)
        elif tok == "tRNA^Pyl":
            r1 = p.add_run()
            r1.text = "tRNA"
            format_run_custom(r1, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)
            r2 = p.add_run()
            r2.text = "Pyl"
            format_run_custom(r2, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=30000)
        elif tok == "tRNACUA":
            r1 = p.add_run()
            r1.text = "tRNA"
            format_run_custom(r1, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)
            r2 = p.add_run()
            r2.text = "CUA"
            format_run_custom(r2, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=-25000)
        elif tok == "OD600":
            r1 = p.add_run()
            r1.text = "OD"
            format_run_custom(r1, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)
            r2 = p.add_run()
            r2.text = "600"
            format_run_custom(r2, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice, baseline=-25000)
        pos = m.end()

    if pos < len(text):
        r = p.add_run()
        r.text = text[pos:]
        format_run_custom(r, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice=voice)


# =============================================================================
# Paragraph & TextBox Builders
# =============================================================================
def add_para(tf, used_flag: list[bool], align=PP_ALIGN.LEFT, line_spacing=1.22, space_before: float = 0.0, space_after: float = 3.0):
    """Allocate the first or subsequent paragraph inside a text frame without newline bugs."""
    if not used_flag[0]:
        p = tf.paragraphs[0]
        used_flag[0] = True
    else:
        p = tf.add_paragraph()
    p.alignment = align
    if line_spacing is not None:
        p.line_spacing = line_spacing
    if space_before:
        p.space_before = Pt(space_before)
    if space_after:
        p.space_after = Pt(space_after)
    return p


def add_fact_line(
    tf,
    used_flag: list[bool],
    lead: str,
    body: str,
    size_pt: float = 9.2,
    lead_color: RGBColor = C_NAVY,
    body_color: RGBColor = C_TEXT_FACT,
    line_spacing: float = 1.24,
    space_after: float = 5.0,
    space_before: float = 0.0,
):
    """Append an objective data / fact paragraph (仿宋 + Times New Roman) with rich super/subscripts."""
    p = add_para(tf, used_flag, line_spacing=line_spacing, space_before=space_before, space_after=space_after)
    if lead:
        add_rich_runs(p, lead, size_pt=size_pt, bold=True, color_rgb=lead_color, voice="fact")
    if body:
        add_rich_runs(p, body, size_pt=size_pt, bold=False, color_rgb=body_color, voice="fact")
    return p


def add_bullet_line(
    tf,
    used_flag: list[bool],
    lead: str,
    body: str,
    size_pt: float = 9.5,
    lead_color: RGBColor = C_NAVY,
    body_color: RGBColor = C_TEXT_FACT,
    line_spacing: float = 1.20,
    space_after: float = 3.0,
    space_before: float = 0.0,
):
    """Append a group-meeting bullet line (仿宋 + Times New Roman) with rich super/subscripts."""
    return add_fact_line(
        tf,
        used_flag,
        lead=lead,
        body=body,
        size_pt=size_pt,
        lead_color=lead_color,
        body_color=body_color,
        line_spacing=line_spacing,
        space_after=space_after,
        space_before=space_before,
    )


def add_judge_line(
    tf,
    used_flag: list[bool],
    lead: str,
    body: str,
    size_pt: float = 9.2,
    color_rgb: RGBColor = C_TEXT_JUDGE,
    line_spacing: float = 1.24,
    space_after: float = 0.0,
    space_before: float = 3.0,
):
    """Append a crimson critical-judgement paragraph (Microsoft YaHei Bold + Times New Roman)."""
    p = add_para(tf, used_flag, line_spacing=line_spacing, space_before=space_before, space_after=space_after)
    if lead:
        add_rich_runs(p, lead, size_pt=size_pt, bold=True, color_rgb=color_rgb, voice="judgement")
    if body:
        add_rich_runs(p, body, size_pt=size_pt, bold=True, color_rgb=color_rgb, voice="judgement")
    return p


def add_subhead(
    tf,
    used_flag: list[bool],
    title_text: str,
    size_pt: float = 10.5,
    color_rgb: RGBColor = C_NAVY,
    space_before: float = 4.0,
    space_after: float = 2.0,
):
    """Append a bold card module sub-heading (Microsoft YaHei)."""
    p = add_para(tf, used_flag, line_spacing=1.15, space_before=space_before, space_after=space_after)
    add_rich_runs(p, title_text, size_pt=size_pt, bold=True, color_rgb=color_rgb, voice="title")
    return p


def add_clean_paragraph(
    tf,
    text: str,
    is_first: bool = False,
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor = C_TEXT_FACT,
    space_before: float = 0.0,
    space_after: float = 3.0,
    line_spacing=1.20,
    align=PP_ALIGN.LEFT,
    is_title: bool = False,
):
    """Backward-compatible single-paragraph helper without newline splitting."""
    p = tf.paragraphs[0] if is_first else tf.add_paragraph()
    p.text = ""
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    add_rich_runs(p, text, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb, voice="title" if is_title else "fact")
    return p


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    word_wrap: bool = True,
    anchor=MSO_ANCHOR.TOP,
    ml: float = 0.0,
    mr: float = 0.0,
    mt: float = 0.0,
    mb: float = 0.0,
    margin_l: Optional[float] = None,
    margin_r: Optional[float] = None,
    margin_t: Optional[float] = None,
    margin_b: Optional[float] = None,
):
    """Create a margin-controlled textbox in point coordinates."""
    tb = slide.shapes.add_textbox(Pt(left), Pt(top), Pt(width), Pt(height))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Pt(margin_l if margin_l is not None else ml)
    tf.margin_right = Pt(margin_r if margin_r is not None else mr)
    tf.margin_top = Pt(margin_t if margin_t is not None else mt)
    tf.margin_bottom = Pt(margin_b if margin_b is not None else mb)
    return tb, tf


# =============================================================================
# Geometry, Legend-Straddling Cards & Visual Primitives
# =============================================================================
def add_dashed_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    border_color: RGBColor = C_SLATE,
    line_width: float = 1.0,
    dashed: bool = True,
    fill_rgb: Optional[RGBColor] = None,
    adj: float = 0.04,
):
    """Draw a rounded card (default: transparent fill, adj=0.04, 1.0 pt DASH border)."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(left), Pt(top), Pt(width), Pt(height))
    if fill_rgb is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    if len(shape.adjustments) > 0:
        shape.adjustments[0] = adj
    shape.line.width = Pt(line_width)
    shape.line.color.rgb = border_color
    if dashed:
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return shape


def add_transparent_dashed_card(
    slide,
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    border_color: RGBColor = C_SLATE,
    is_dashed: bool = True,
):
    """Backward-compatible V1 alias for `add_dashed_card`."""
    return add_dashed_card(slide, left_pt, top_pt, width_pt, height_pt, border_color=border_color, dashed=is_dashed)


def add_card_legend(
    slide,
    card_x: float,
    card_y: float,
    card_w: float,
    title_text: str,
    border_color: RGBColor = C_SLATE,
    size_pt: float = 10.5,
):
    """
    Place an opaque white borderless Legend-Straddling Pill (`▎ title_text`)
    centered vertically on the top dashed border (`top = card_y - 9.5`, `h = 19.0`).
    """
    text_color = C_NAVY if border_color == C_SLATE else border_color
    full_label = f"▎ {title_text}"
    text_w = measure_yahei_pt(_strip_rich_markup(full_label), size_pt=size_pt, bold=True)
    max_w = card_w - 24.0
    assert text_w + 14.0 <= max_w, f"Legend pill too wide ({text_w + 14.0:.1f} > {max_w:.1f}): {full_label}"
    tag_w = min(max_w, text_w + 14.0)
    tag_h = 19.0
    tag_left = card_x + 14.0
    tag_top = card_y - 9.5

    tag = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(tag_left), Pt(tag_top), Pt(tag_w), Pt(tag_h))
    tag.fill.solid()
    tag.fill.fore_color.rgb = C_WHITE
    tag.line.fill.background()
    tf = tag.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Pt(6.0)
    tf.margin_right = Pt(6.0)
    tf.margin_top = Pt(0.0)
    tf.margin_bottom = Pt(0.0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_rich_runs(p, full_label, size_pt=size_pt, bold=True, color_rgb=text_color, voice="title")
    return tag


def add_legend_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title_text: str,
    border_color: RGBColor = C_SLATE,
    legend_size: float = 10.5,
):
    """Draw a 1 pt dashed card together with its top-left straddling legend pill."""
    card = add_dashed_card(slide, left, top, width, height, border_color=border_color)
    tag = add_card_legend(slide, left, top, width, title_text, border_color=border_color, size_pt=legend_size)
    return card, tag


def add_card_with_legend(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title_text: str,
    border_color: RGBColor = C_SLATE,
    padding: float = 14.0,
    legend_size: float = 10.5,
):
    """
    Create a transparent 1 pt dashed card with top-left straddling legend pill
    and an inner body text frame obeying `padding >= 14.0` and `body_top >= top + max(padding, 15.5)`.
    """
    assert padding >= 14.0, f"Card padding must be >= 14.0 pt, got {padding}"
    card, tag = add_legend_card(slide, left, top, width, height, title_text, border_color=border_color, legend_size=legend_size)
    body_top = top + max(padding, 15.5)
    body_h = (top + height - padding) - body_top
    assert body_h > 0, f"Card height {height} too small for padding={padding}"
    tb, tf = add_textbox(slide, left + padding, body_top, width - 2.0 * padding, body_h, word_wrap=True, anchor=MSO_ANCHOR.TOP)
    return card, tag, tb, tf, [False]


def add_straight_line(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_rgb: RGBColor = C_BLUE,
    width_pt: float = 1.2,
    dashed: bool = False,
    arrow_end: bool = False,
):
    """Draw a straight connector line with optional dash and triangle tail arrowhead."""
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    conn.line.width = Pt(width_pt)
    conn.line.color.rgb = color_rgb
    if dashed:
        conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if arrow_end:
        ln = conn.line._get_or_add_ln()
        ln.append(parse_xml('<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="triangle" w="med" len="med"/>'))
    return conn


def add_picture_fit(
    slide,
    img_source: Union[Path, str, bytes, bytearray, io.BytesIO],
    box_l: float,
    box_t: float,
    box_w: float,
    box_h: float,
):
    """
    Insert a picture centered inside `(box_l, box_t, box_w, box_h)` while
    strictly preserving its native pixel aspect ratio (zero stretching).
    Supports filesystem Path/str as well as in-memory bytes/BytesIO blobs.
    """
    if isinstance(img_source, (bytes, bytearray)):
        raw_bytes = bytes(img_source)
        with Image.open(io.BytesIO(raw_bytes)) as im:
            px_w, px_h = im.size
        stream_or_path = io.BytesIO(raw_bytes)
    elif isinstance(img_source, io.BytesIO):
        pos = img_source.tell()
        with Image.open(img_source) as im:
            px_w, px_h = im.size
        img_source.seek(pos)
        stream_or_path = img_source
    else:
        img_path = Path(img_source)
        with Image.open(img_path) as im:
            px_w, px_h = im.size
        stream_or_path = str(img_path)

    ar = px_w / px_h
    if box_w / box_h >= ar:
        h = box_h
        w = h * ar
    else:
        w = box_w
        h = w / ar
    l = box_l + (box_w - w) / 2.0
    t = box_t + (box_h - h) / 2.0
    pic = slide.shapes.add_picture(stream_or_path, Pt(l), Pt(t), Pt(w), Pt(h))
    return pic, l, t, w, h


def add_pill(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    fill_rgb: RGBColor,
    border_rgb: Optional[RGBColor],
    text_rgb: RGBColor,
    size_pt: float = 9.5,
    bold: bool = True,
    voice: str = "title",
    adj: float = 0.45,
):
    """Add a centered rounded-pill label / status badge / KPI chip."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(left), Pt(top), Pt(width), Pt(height))
    if len(sh.adjustments) > 0:
        sh.adjustments[0] = adj
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    if border_rgb is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = border_rgb
        sh.line.width = Pt(1.0)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Pt(4.0)
    tf.margin_right = Pt(4.0)
    tf.margin_top = Pt(0.0)
    tf.margin_bottom = Pt(0.0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, text, size_pt=size_pt, bold=bold, color_rgb=text_rgb, voice=voice)
    return sh


# =============================================================================
# Chrome: ZSTU Emblem, Main Header, Nav Pill, Subtitle, Footer & Page Badge
# =============================================================================
def extract_zstu_logo(pptx_path: Union[Path, str], shape_name: Optional[str] = None) -> bytes:
    """
    Extract raw ZSTU emblem image bytes from Slide 1 of a template/reference PPTX.
    Loads bytes read-only via `io.BytesIO` to avoid file-handle locking issues.
    Matches `shape_name` if supplied, otherwise falls back to `Picture 1`/`图片 9`
    or top-left emblem bounds.
    """
    raw_bytes = Path(pptx_path).read_bytes()
    prs = Presentation(io.BytesIO(raw_bytes))
    if not prs.slides:
        raise RuntimeError(f"Presentation has no slides: {pptx_path}")
    s1 = prs.slides[0]
    if shape_name is not None:
        for sh in s1.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.name == shape_name:
                return sh.image.blob
    else:
        for preferred in ("Picture 1", "图片 9"):
            for sh in s1.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.name == preferred:
                    return sh.image.blob
    for sh in s1.shapes:
        if (
            sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            and sh.left.pt <= 5.0
            and sh.top.pt <= 5.0
            and 130.0 <= sh.width.pt <= 190.0
            and 30.0 <= sh.height.pt <= 60.0
        ):
            return sh.image.blob
    raise RuntimeError(f"Cannot find ZSTU logo picture on Slide 1 of {pptx_path}")


def add_zstu_logo(slide, logo_blob: bytes):
    """Insert the ZSTU emblem at (0, 0, 160.2, 43.0) with mandatory exact crop."""
    pic = slide.shapes.add_picture(io.BytesIO(logo_blob), Pt(0.0), Pt(0.0), Pt(160.2), Pt(43.0))
    pic.crop_left = ZSTU_LOGO_CROP[0]
    pic.crop_right = ZSTU_LOGO_CROP[1]
    pic.crop_top = ZSTU_LOGO_CROP[2]
    pic.crop_bottom = ZSTU_LOGO_CROP[3]
    return pic


def add_centered_page_badge(
    slide,
    page_num: int,
    badge_rgb: RGBColor = C_NAVY,
    left: float = 904.0,
    top: float = 502.0,
    width: float = 28.0,
    height: float = 24.0,
):
    """Add a single-layer rounded page badge with centered Times New Roman bold number."""
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(left), Pt(top), Pt(width), Pt(height))
    if len(badge.adjustments) > 0:
        badge.adjustments[0] = 0.22
    badge.fill.solid()
    badge.fill.fore_color.rgb = badge_rgb
    badge.line.fill.background()

    tf_b = badge.text_frame
    tf_b.word_wrap = False
    tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf_b.margin_left = Pt(0.0)
    tf_b.margin_right = Pt(0.0)
    tf_b.margin_top = Pt(0.0)
    tf_b.margin_bottom = Pt(0.0)
    pb = tf_b.paragraphs[0]
    pb.alignment = PP_ALIGN.CENTER
    rb = pb.add_run()
    rb.text = str(page_num)
    format_run_custom(rb, size_pt=11.0, bold=True, color_rgb=C_WHITE, voice="fact")
    return badge


def add_slide_chrome(
    slide,
    logo_blob: bytes,
    page_num: int,
    subtitle_text: Optional[str] = None,
    footer_text: Optional[str] = None,
    total_pages: int = 13,
    main_title: str = "文献汇报",
    nav_badge_text: Optional[str] = None,
    badge_rgb: RGBColor = C_NAVY,
    show_nav_badge: Optional[bool] = None,
    badge_pos: tuple[float, float, float, float] = (904.0, 502.0, 28.0, 24.0),
):
    """
    Apply V2 pure-white slide chrome:
    - Solid #FFFFFF slide background
    - Top-left ZSTU emblem with exact crop
    - Centered 24.0 pt main section header (`H = 38.5 pt`)
    - Top-right progress pill (`X=808, Y=12, W=120, H=24`; auto-enabled for 文献汇报 or when nav_badge_text given)
    - Lightweight `/ ` + 16.0 pt assertion subtitle (`X=28, Y=51, W=892, H=30, ls=1.15`)
    - Bottom-left 7.5 pt italic footnote (`X=40, Y=513, W=854, H=16`)
    - Single-layer bottom-right page badge (`904, 502, 28x24`)
    """
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = C_WHITE

    add_zstu_logo(slide, logo_blob)

    _, tf_title = add_textbox(slide, 200.0, 8.0, 560.0, 38.5, word_wrap=False, anchor=MSO_ANCHOR.MIDDLE)
    pt = tf_title.paragraphs[0]
    pt.alignment = PP_ALIGN.CENTER
    rt = pt.add_run()
    rt.text = main_title
    format_run_custom(rt, size_pt=24.0, bold=True, color_rgb=C_NAVY, voice="title")

    if show_nav_badge is None:
        show_nav = bool(nav_badge_text) if nav_badge_text is not None else (main_title == "文献汇报")
    else:
        show_nav = bool(show_nav_badge)

    if show_nav:
        if nav_badge_text is None:
            prefix = "文献精读" if main_title == "文献汇报" else main_title
            nav_badge_text = f"{prefix} · {page_num}/{total_pages}"
        add_pill(
            slide,
            left=808.0,
            top=12.0,
            width=120.0,
            height=24.0,
            text=nav_badge_text,
            fill_rgb=C_BG_BLUE_SOFT,
            border_rgb=C_BLUE,
            text_rgb=C_BLUE,
            size_pt=9.5,
            bold=True,
            voice="title",
        )

    if subtitle_text is not None:
        sub_w = measure_yahei_pt(_strip_rich_markup(subtitle_text), size_pt=16.0, bold=True)
        assert sub_w <= 695.0, f"Slide {page_num} subtitle too wide ({sub_w:.1f} pt > 695 pt): {subtitle_text}"
        _, tf_sub = add_textbox(slide, 28.0, 51.0, 892.0, 30.0, word_wrap=False, anchor=MSO_ANCHOR.MIDDLE)
        ps = tf_sub.paragraphs[0]
        ps.alignment = PP_ALIGN.LEFT
        ps.line_spacing = 1.15
        r1 = ps.add_run()
        r1.text = "/ "
        format_run_custom(r1, size_pt=18.0, bold=True, color_rgb=C_BLUE, voice="title")
        add_rich_runs(ps, subtitle_text, size_pt=16.0, bold=True, color_rgb=C_NAVY, voice="title")

    if footer_text:
        _, tf_foot = add_textbox(slide, 40.0, 513.0, 854.0, 16.0, word_wrap=False, anchor=MSO_ANCHOR.MIDDLE)
        pf = tf_foot.paragraphs[0]
        pf.alignment = PP_ALIGN.LEFT
        add_rich_runs(pf, footer_text, size_pt=7.5, bold=False, italic=True, color_rgb=C_FOOTER_GRAY, voice="fact")

    add_centered_page_badge(slide, page_num, badge_rgb=badge_rgb, left=badge_pos[0], top=badge_pos[1], width=badge_pos[2], height=badge_pos[3])


def add_header_and_badge(slide, logo_blob: bytes, main_title: str, subtitle_text: str, page_num: int):
    """Group-mode convenience wrapper: white-canvas header without top-right pill and teal badge."""
    add_slide_chrome(
        slide,
        logo_blob=logo_blob,
        page_num=page_num,
        subtitle_text=subtitle_text,
        footer_text=None,
        main_title=main_title,
        badge_rgb=C_BADGE_TEAL,
        show_nav_badge=False,
        badge_pos=(904.0, 498.0, 28.0, 26.0),
    )


def remove_master_interferences(prs: Presentation) -> list[str]:
    """Remove legacy master interference shapes (e.g., 椭圆 8) if modifying an existing template."""
    removed = []
    if not prs.slide_masters:
        return removed
    master = prs.slide_masters[0]
    for s in list(master.shapes):
        if s.name == "椭圆 8" or ("椭圆" in s.name and s.left.pt > 200 and s.top.pt > 250):
            master.shapes._spTree.remove(s._element)
            removed.append(s.name)
    return removed


def clean_slide_content(slide, whitelist_names: Optional[Iterable[str]] = None):
    """Clean non-whitelisted content shapes from an existing slide."""
    wl = set(whitelist_names or [])
    sp_tree = slide.shapes._spTree
    for s in list(slide.shapes):
        if s.name in wl:
            continue
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE and s.left.pt <= 5.0 and s.top.pt <= 5.0:
            continue
        sp_tree.remove(s._element)


# =============================================================================
# High-Fidelity PIL + OpenType DirectWrite Estimator & PDF Synthesis
# =============================================================================
def color_from_dml(color_obj, default=None):
    """Safely extract `(r, g, b)` tuple from a python-pptx ColorFormat."""
    try:
        if color_obj is not None and color_obj.type == MSO_COLOR_TYPE.RGB and color_obj.rgb is not None:
            rgb = color_obj.rgb
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return default


def draw_dashed_rounded_rect(draw, box, radius: float, outline_rgb, width_px: int = 2, dash_len: int = 10, gap_len: int = 6):
    """Render a dashed rectangle or dashed rounded rectangle onto a PIL ImageDraw canvas."""
    x1, y1, x2, y2 = box
    r = min(radius, max(0.0, (x2 - x1) / 2.0), max(0.0, (y2 - y1) / 2.0))

    def draw_dashed_seg(p1, p2):
        dx, dy = p2[0] - p1[0], p2[1] - p1[1]
        dist = (dx * dx + dy * dy) ** 0.5
        if dist < 1e-3:
            return
        ux, uy = dx / dist, dy / dist
        pos = 0.0
        while pos < dist:
            end = min(dist, pos + dash_len)
            draw.line([(p1[0] + ux * pos, p1[1] + uy * pos), (p1[0] + ux * end, p1[1] + uy * end)], fill=outline_rgb, width=width_px)
            pos += dash_len + gap_len

    if r <= 1.0:
        draw_dashed_seg((x1, y1), (x2, y1))
        draw_dashed_seg((x2, y1), (x2, y2))
        draw_dashed_seg((x2, y2), (x1, y2))
        draw_dashed_seg((x1, y2), (x1, y1))
    else:
        draw_dashed_seg((x1 + r, y1), (x2 - r, y1))
        draw_dashed_seg((x2, y1 + r), (x2, y2 - r))
        draw_dashed_seg((x2 - r, y2), (x1 + r, y2))
        draw_dashed_seg((x1, y2 - r), (x1, y1 + r))
        draw.arc([x1, y1, x1 + 2 * r, y1 + 2 * r], 180, 270, fill=outline_rgb, width=width_px)
        draw.arc([x2 - 2 * r, y1, x2, y1 + 2 * r], 270, 360, fill=outline_rgb, width=width_px)
        draw.arc([x2 - 2 * r, y2 - 2 * r, x2, y2], 0, 90, fill=outline_rgb, width=width_px)
        draw.arc([x1, y2 - 2 * r, x1 + 2 * r, y2], 90, 180, fill=outline_rgb, width=width_px)


def split_run_glyph_segments(text: str, ea_face: str, lat_face: str, size_px: int, bold: bool, italic: bool):
    """Split a run into contiguous glyph-capable font segments matching <a:ea> vs <a:latin>."""
    f_ea = get_pil_font(ea_face, size_px, bold=bold, italic=italic)
    f_lat = get_pil_font(lat_face, size_px, bold=bold, italic=italic)
    segs = []
    cur_f = None
    cur_buf = []
    for ch in text:
        if is_cjk_or_ea_char(ch):
            f = f_ea if has_glyph(f_ea, ch) else f_lat
        else:
            f = f_lat if has_glyph(f_lat, ch) else f_ea
        if cur_f is None or f is cur_f:
            cur_f = f
            cur_buf.append(ch)
        else:
            segs.append(("".join(cur_buf), cur_f))
            cur_f = f
            cur_buf = [ch]
    if cur_buf:
        segs.append(("".join(cur_buf), cur_f))
    return segs


CLOSING_PUNCT = set("。，、；：！？）》】」”%,.)")
OPENING_PUNCT = set("（(【「“")


def tokenize_units_for_wrap(units: list):
    """Group ASCII words/numbers/super-subscripts and bind CJK punctuation to avoid orphaned line starts."""
    tokens = []
    buf = []
    carry = []

    def is_word_unit(u):
        ch, dy = u[0], u[4]
        if dy != 0:
            return True
        if ch.isascii() and (ch.isalnum() or ch in ".,/-+%*"):
            return True
        return False

    for u in units:
        ch = u[0]
        if is_word_unit(u):
            buf.append(u)
        else:
            if buf:
                tokens.append(carry + buf)
                carry = []
                buf = []
            if ch in CLOSING_PUNCT and tokens:
                if carry:
                    tokens[-1].extend(carry)
                    carry = []
                tokens[-1].append(u)
            elif ch in OPENING_PUNCT:
                carry.append(u)
            else:
                tokens.append(carry + [u])
                carry = []
    if buf:
        tokens.append(carry + buf)
        carry = []
    elif carry:
        if tokens:
            tokens[-1].extend(carry)
        else:
            tokens.append(carry)
    return tokens


def layout_and_draw_textframe(
    draw,
    tf,
    box_px: tuple[float, float, float, float],
    scale: float = 2.0,
    check_only: bool = False,
    return_dw: bool = False,
):
    """
    Perform bilingual token wrapping, PIL layout height computation, OpenType
    DirectWrite height estimation, and (unless `check_only=True`) draw onto canvas.
    """
    x1, y1, x2, y2 = box_px
    ml = (tf.margin_left.pt if tf.margin_left else 0.0) * scale
    mr = (tf.margin_right.pt if tf.margin_right else 0.0) * scale
    mt = (tf.margin_top.pt if tf.margin_top else 0.0) * scale
    mb = (tf.margin_bottom.pt if tf.margin_bottom else 0.0) * scale
    ix1, iy1, ix2, iy2 = x1 + ml, y1 + mt, x2 - mr, y2 - mb
    avail_w = max(4.0, ix2 - ix1)
    word_wrap = bool(tf.word_wrap)

    dw_face_ratios = {"Microsoft YaHei": 1.325, "SimHei": 1.325, "Times New Roman": 1.115, "仿宋": 1.005}
    rendered_lines = []
    for p in tf.paragraphs:
        align = p.alignment if p.alignment is not None else PP_ALIGN.LEFT
        ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.2
        sb = (p.space_before.pt if p.space_before else 0.0) * scale
        sa = (p.space_after.pt if p.space_after else 0.0) * scale

        units = []
        max_run_size_px = int(9.2 * scale)
        max_run_dw_px = 9.2 * scale * 1.005
        for r in p.runs:
            sz_pt = r.font.size.pt if r.font.size else 9.2
            sz_px = max(8, int(round(sz_pt * scale)))
            max_run_size_px = max(max_run_size_px, sz_px)
            bold = bool(r.font.bold)
            italic = bool(r.font.italic)
            col = color_from_dml(r.font.color, (30, 41, 59))
            rPr = r._r.find(f"{A_NS}rPr")
            ea_el = rPr.find(f"{A_NS}ea") if rPr is not None else None
            lat_el = rPr.find(f"{A_NS}latin") if rPr is not None else None
            ea_face = ea_el.get("typeface") if ea_el is not None else "仿宋"
            lat_face = lat_el.get("typeface") if lat_el is not None else "Times New Roman"
            bl_raw = int(rPr.get("baseline")) if (rPr is not None and rPr.get("baseline")) else 0
            eff_sz_px = max(7, int(round(sz_px * 0.68))) if bl_raw != 0 else sz_px
            dy_px = -int(round(sz_px * 0.28)) if bl_raw > 0 else (int(round(sz_px * 0.24)) if bl_raw < 0 else 0)

            for seg_str, seg_font in split_run_glyph_segments(r.text, ea_face, lat_face, eff_sz_px, bold, italic):
                is_ascii = bool(seg_str) and all(ord(c) < 128 for c in seg_str)
                seg_face = lat_face if is_ascii else ea_face
                seg_dw_h = sz_pt * scale * dw_face_ratios.get(seg_face, 1.15)
                max_run_dw_px = max(max_run_dw_px, seg_dw_h)
                for ch in seg_str:
                    w = seg_font.getlength(ch) if hasattr(seg_font, "getlength") else sz_px * 0.6
                    units.append((ch, seg_font, col, eff_sz_px, dy_px, w, seg_dw_h))

        if not units:
            line_h = max_run_size_px * ls
            dw_lh = max_run_dw_px * ls
            rendered_lines.append(([], line_h, dw_lh, max_run_size_px, align, sb, sa))
            continue

        tokens = tokenize_units_for_wrap(units)
        lines = []
        cur_line = []
        cur_w = 0.0
        for tok in tokens:
            tw = sum(u[5] for u in tok)
            if word_wrap and cur_line and cur_w + tw > avail_w * 0.992:
                if len(tok) == 1 and tok[0][0] == " ":
                    continue
                lines.append(cur_line)
                cur_line = list(tok)
                cur_w = tw
            else:
                cur_line.extend(tok)
                cur_w += tw
        if cur_line:
            lines.append(cur_line)

        line_h = max_run_size_px * ls
        for li, ln in enumerate(lines):
            dw_lh = max((u[6] for u in ln), default=max_run_dw_px) * ls
            rendered_lines.append((ln, line_h, dw_lh, max_run_size_px, align, sb if li == 0 else 0.0, sa if li == len(lines) - 1 else 0.0))

    total_h = sum(item[1] + item[5] + item[6] for item in rendered_lines)
    dw_total_h = sum(item[2] + item[5] + item[6] for item in rendered_lines)
    if rendered_lines:
        total_h -= rendered_lines[-1][6]
        dw_total_h -= rendered_lines[-1][6]

    overflow_px = max(0.0, total_h - max(1.0, iy2 - iy1))
    dw_overflow_px = max(0.0, dw_total_h - max(1.0, iy2 - iy1))
    if check_only or draw is None:
        if return_dw:
            return total_h / scale, overflow_px / scale, dw_total_h / scale, dw_overflow_px / scale
        return total_h / scale, overflow_px / scale

    anchor = tf.vertical_anchor
    if anchor == MSO_ANCHOR.MIDDLE:
        cy = iy1 + ((iy2 - iy1) - total_h) / 2.0
    elif anchor == MSO_ANCHOR.BOTTOM:
        cy = iy2 - total_h
    else:
        cy = iy1

    for ln, lh, _dw_lh, base_sz, align, sb, sa in rendered_lines:
        cy += sb
        line_w = sum(u[5] for u in ln)
        if align == PP_ALIGN.CENTER:
            cx = ix1 + (avail_w - line_w) / 2.0
        elif align == PP_ALIGN.RIGHT:
            cx = ix2 - line_w
        else:
            cx = ix1

        if ln:
            groups = []
            gf, gc, gdy = ln[0][1], ln[0][2], ln[0][4]
            gtxt = [ln[0][0]]
            for u in ln[1:]:
                if u[1] is gf and u[2] == gc and u[4] == gdy:
                    gtxt.append(u[0])
                else:
                    groups.append(("".join(gtxt), gf, gc, gdy))
                    gf, gc, gdy = u[1], u[2], u[4]
                    gtxt = [u[0]]
            groups.append(("".join(gtxt), gf, gc, gdy))

            gx = cx
            y_draw_base = cy + (lh - base_sz) * 0.25
            for s, fnt, col, dy in groups:
                draw.text((gx, y_draw_base + dy), s, font=fnt, fill=col)
                gx += fnt.getlength(s) if hasattr(fnt, "getlength") else len(s) * base_sz * 0.55
        cy += lh + sa

    if return_dw:
        return total_h / scale, overflow_px / scale, dw_total_h / scale, dw_overflow_px / scale
    return total_h / scale, overflow_px / scale


def render_pptx_to_pngs_and_pdf(
    prs: Union[Presentation, Path, str],
    preview_dir: Union[Path, str],
    out_pdf: Optional[Union[Path, str]] = None,
    scale: float = 2.0,
):
    """
    Render all slides of a Presentation (or .pptx path, read via `io.BytesIO`) to
    PNG previews (`1920x1080` at `scale=2.0`) using PIL + OpenType DirectWrite
    metrics, and optionally synthesize a compressed 960x540 pt PDF via PyMuPDF.

    Returns `(overflow_warnings, fill_stats)` for downstream QA auditing.
    """
    if isinstance(prs, (str, Path)):
        prs_obj = Presentation(io.BytesIO(Path(prs).read_bytes()))
    else:
        prs_obj = prs

    preview_dir_p = Path(preview_dir)
    preview_dir_p.mkdir(parents=True, exist_ok=True)
    out_pdf_p = Path(out_pdf) if out_pdf is not None else None

    slide_w_pt = prs_obj.slide_width.pt if prs_obj.slide_width else CANVAS_WIDTH_PT
    slide_h_pt = prs_obj.slide_height.pt if prs_obj.slide_height else CANVAS_HEIGHT_PT
    w_px = max(1, int(round(slide_w_pt * scale)))
    h_px = max(1, int(round(slide_h_pt * scale)))

    png_paths: list[Path] = []
    overflow_warnings = []
    fill_stats = []

    for s_idx, slide in enumerate(prs_obj.slides, 1):
        img = Image.new("RGB", (w_px, h_px), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        for sh in slide.shapes:
            x1 = sh.left.pt * scale
            y1 = sh.top.pt * scale
            w = sh.width.pt * scale
            h = sh.height.pt * scale
            x2 = x1 + w
            y2 = y1 + h

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                with Image.open(io.BytesIO(sh.image.blob)) as im_raw:
                    im_src = im_raw.convert("RGBA")
                sw, sh_px = im_src.size
                cl = float(sh.crop_left or 0.0)
                cr = float(sh.crop_right or 0.0)
                ct = float(sh.crop_top or 0.0)
                cb = float(sh.crop_bottom or 0.0)
                crop_box = (
                    max(0, min(sw - 1, int(round(cl * sw)))),
                    max(0, min(sh_px - 1, int(round(ct * sh_px)))),
                    max(1, min(sw, int(round((1.0 - cr) * sw)))),
                    max(1, min(sh_px, int(round((1.0 - cb) * sh_px)))),
                )
                im_cropped = im_src.crop(crop_box)
                im_resized = im_cropped.resize((max(1, int(round(w))), max(1, int(round(h)))), Image.Resampling.LANCZOS)
                img.paste(im_resized, (int(round(x1)), int(round(y1))), im_resized)
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.LINE:
                lcol = color_from_dml(sh.line.color, (0, 112, 192))
                lw = max(1, int(round((sh.line.width.pt if sh.line.width else 1.0) * scale)))
                is_dash = sh.line.dash_style == MSO_LINE_DASH_STYLE.DASH
                if is_dash:
                    draw_dashed_rounded_rect(draw, (x1, y1, x2, y2), 0.0, lcol, width_px=lw, dash_len=8, gap_len=5)
                else:
                    draw.line([(x1, y1), (x2, y2)], fill=lcol, width=lw)
                ln_el = sh.line._ln
                if ln_el is not None and ln_el.find(f"{A_NS}tailEnd") is not None:
                    dx, dy = x2 - x1, y2 - y1
                    dist = (dx * dx + dy * dy) ** 0.5
                    if dist > 1e-3:
                        ux, uy = dx / dist, dy / dist
                        px, py = -uy, ux
                        tip = (x2, y2)
                        b1 = (x2 - ux * 5.5 * scale + px * 2.75 * scale, y2 - uy * 5.5 * scale + py * 2.75 * scale)
                        b2 = (x2 - ux * 5.5 * scale - px * 2.75 * scale, y2 - uy * 5.5 * scale - py * 2.75 * scale)
                        draw.polygon([tip, b1, b2], fill=lcol)
                continue

            fill_rgb = None
            try:
                if sh.fill.type == MSO_FILL.SOLID:
                    fill_rgb = color_from_dml(sh.fill.fore_color)
            except Exception:
                fill_rgb = None

            line_rgb = None
            line_w = 0
            is_dash = False
            try:
                if sh.line.fill.type == MSO_FILL.SOLID:
                    line_rgb = color_from_dml(sh.line.color)
                    line_w = max(1, int(round((sh.line.width.pt if sh.line.width else 1.0) * scale)))
                    is_dash = sh.line.dash_style == MSO_LINE_DASH_STYLE.DASH
            except Exception:
                pass

            adj_val = 0.0
            try:
                if hasattr(sh, "adjustments") and len(sh.adjustments) > 0:
                    adj_val = float(sh.adjustments[0])
            except Exception:
                adj_val = 0.0
            radius_px = min(w, h) * adj_val

            if fill_rgb is not None:
                if radius_px > 1.0:
                    draw.rounded_rectangle([x1, y1, x2, y2], radius=radius_px, fill=fill_rgb)
                else:
                    draw.rectangle([x1, y1, x2, y2], fill=fill_rgb)

            if line_rgb is not None:
                if is_dash:
                    draw_dashed_rounded_rect(draw, (x1, y1, x2, y2), radius_px, line_rgb, width_px=line_w)
                elif radius_px > 1.0:
                    draw.rounded_rectangle([x1, y1, x2, y2], radius=radius_px, outline=line_rgb, width=line_w)
                else:
                    draw.rectangle([x1, y1, x2, y2], outline=line_rgb, width=line_w)

            if sh.has_text_frame and any(p.text for p in sh.text_frame.paragraphs):
                req_h, over_pt, dw_req_h, dw_over_pt = layout_and_draw_textframe(
                    draw, sh.text_frame, (x1, y1, x2, y2), scale=scale, check_only=False, return_dw=True
                )
                if over_pt > 2.5 or dw_over_pt > 0.5:
                    txt_prev = " ".join(p.text for p in sh.text_frame.paragraphs)[:40]
                    overflow_warnings.append(
                        (s_idx, sh.name, round(over_pt, 1), round(dw_over_pt, 1), round(req_h, 1), round(dw_req_h, 1), round(sh.height.pt, 1), txt_prev)
                    )
                if sh.text_frame.word_wrap and sh.height.pt >= 40.0 and sh.width.pt >= 150.0:
                    slack = round(sh.height.pt - req_h, 1)
                    dw_slack = round(sh.height.pt - dw_req_h, 1)
                    fill_stats.append((s_idx, sh.name, round(req_h, 1), round(dw_req_h, 1), round(sh.height.pt, 1), slack, dw_slack))

        out_png = preview_dir_p / f"slide_{s_idx:02d}.png"
        img.save(str(out_png), "PNG")
        png_paths.append(out_png)

    if out_pdf_p is not None:
        import fitz

        out_pdf_p.parent.mkdir(parents=True, exist_ok=True)
        doc = fitz.open()
        for p in png_paths:
            page = doc.new_page(width=slide_w_pt, height=slide_h_pt)
            with Image.open(p) as im:
                rgb_im = im.convert("RGB")
                jb = io.BytesIO()
                rgb_im.save(jb, format="JPEG", quality=90, optimize=True, subsampling=0)
            page.insert_image(fitz.Rect(0, 0, slide_w_pt, slide_h_pt), stream=jb.getvalue())
        doc.save(str(out_pdf_p), deflate=True, garbage=4)
        doc.close()

    return overflow_warnings, fill_stats
