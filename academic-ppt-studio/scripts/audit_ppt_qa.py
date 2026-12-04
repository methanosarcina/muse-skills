#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zero-Trust Academic PPT QA Auditor (Multi-Profile CLI)

Supports three workflow profiles (`--profile`):
- `zstu`:    Strict ZSTU pure-white group/literature standard (default, 100% V2 compatible)
- `generic`: Pure-white academic template without ZSTU emblem or lab-specific jargon locks
- `native`:  Preserves user's original slide master/palette/badges; focuses on
             continuous page numbers, 0 newlines, physical sub/superscripts,
             image AR distortion <= 1%, DirectWrite overflow, and --forbidden terms.

Also supports:
- `--check-notes`: Verify non-empty Speaker Notes and gather per-slide char stats
- `--check-de-ai`: Run integrated check_de_ai heuristics as non-blocking alerts
- `--min-fill-ratio` / `--max-bottom-blank`: Warn on under-filled large cards

Safely reads PPTX/PDF into memory via `io.BytesIO(Path.read_bytes())` so locked
files fail cleanly with exit code 2.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
from pathlib import Path
from typing import Any, Optional

from PIL import Image
from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import ppt_builder_core as core  # noqa: E402

A_NS = core.A_NS
C_WHITE = core.C_WHITE
C_NAVY = core.C_NAVY
C_BADGE_TEAL = core.C_BADGE_TEAL
C_TEXT_JUDGE = core.C_TEXT_JUDGE
EXPECTED_LOGO_CROP = core.ZSTU_LOGO_CROP  # (0.0, 0.05566, 0.23060, 0.40907)

# Tokens that should normally carry OpenXML baseline sub/superscript rather than flat text
PLAIN_SUB_SUP_RE = re.compile(
    r"(?:"
    r"\b(?:H2O|CO2|O2|N2|H2|NH3|CH4|CaCl2|NaCl|MgCl2|Al2O3|TiO2|Fe3O4|SiO2|OD600|IC50|EC50)\b"
    r"|(?<![A-Za-z0-9])10\^-?\d+"
    r"|\b(?:Ca2\+|Mg2\+|Fe2\+|Fe3\+|Cu2\+|Zn2\+|Cr3\+)\b"
    r"|(?<![A-Za-z0-9])(?:kg|d|h|min|s|m|cm|mm|L|mol)-1(?![A-Za-z0-9])"
    r"|(?<![A-Za-z0-9])(?:m|cm|mm)-2(?![A-Za-z0-9])"
    r"|(?<![A-Za-z0-9])(?:cm|m)-3(?![A-Za-z0-9])"
    r")"
)


def _add_finding(
    findings: list[dict[str, Any]],
    severity: str,
    code: str,
    slide: Optional[int],
    message: str,
    details: Any = None,
):
    findings.append(
        {
            "severity": severity,
            "code": code,
            "slide": slide,
            "message": message,
            "details": details,
        }
    )


def _detect_mode(prs: Presentation) -> str:
    sample_texts = []
    for sl in list(prs.slides)[:2]:
        for sh in sl.shapes:
            if sh.has_text_frame:
                sample_texts.append(" ".join(p.text for p in sh.text_frame.paragraphs))
    joined = " ".join(sample_texts)
    if "文献精读" in joined or "文献汇报" in joined or "综合评价" in joined:
        return "lit"
    return "group"


def _parse_terms(raw_items: Optional[list[str]], defaults: Optional[list[str]] = None) -> list[str]:
    if raw_items is None:
        return list(defaults or [])
    terms: list[str] = []
    for item in raw_items:
        for part in item.split(","):
            t = part.strip()
            if t and t not in terms:
                terms.append(t)
    return terms


def _is_zstu_logo(sh) -> bool:
    return (
        sh.shape_type == MSO_SHAPE_TYPE.PICTURE
        and abs(sh.left.pt) < 0.5
        and abs(sh.top.pt) < 0.5
        and abs(sh.width.pt - 160.2) < 1.0
        and abs(sh.height.pt - 43.0) < 1.0
    )


def _is_page_badge(sh) -> bool:
    return (
        sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and sh.left.pt >= 895.0
        and sh.top.pt >= 490.0
        and sh.width.pt <= 40.0
        and sh.height.pt <= 35.0
    )


def _is_nav_pill(sh) -> bool:
    return (
        sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and sh.left.pt >= 780.0
        and sh.top.pt <= 25.0
        and sh.width.pt >= 80.0
        and sh.height.pt <= 36.0
    )


def _extract_slide_page_numbers(slide) -> list[int]:
    """Extract candidate page numbers from bottom/badge regions of a slide."""
    nums: list[int] = []
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        is_bottom_or_badge = _is_page_badge(sh) or sh.top.pt >= 470.0
        if not is_bottom_or_badge:
            continue
        txt = " ".join(p.text for p in sh.text_frame.paragraphs).strip()
        if not txt:
            continue
        m_exact = re.fullmatch(r"0*(\d{1,3})", txt)
        if m_exact:
            nums.append(int(m_exact.group(1)))
            continue
        m_slash = re.search(r"(?:^|\s|·)0*(\d{1,3})\s*/\s*\d{1,3}\b", txt)
        if m_slash:
            nums.append(int(m_slash.group(1)))
            continue
        m_tail = re.search(r"(?:^|\s)0*(\d{1,3})\s*$", txt)
        if m_tail:
            nums.append(int(m_tail.group(1)))
    return nums


_NON_PANEL_SUFFIXES = {
    "tpl", "crop", "full", "fig", "png", "jpg", "jpeg", "tif", "tiff", "svg", "pdf",
    "raw", "bg", "new", "old", "rgb", "ed", "hi", "lo", "hires", "lores",
    "main", "supp", "zoom", "left", "right", "top", "bot", "bottom",
    "panel", "slide", "dpi", "tmp", "test", "final", "fixed", "clean", "copy", "wide", "mini",
}
_PANEL_QUALIFIER_KEYWORDS = ("未示", "未展示", "未附图", "略去", "见原文", "not shown", "omitted")
_FIG_WITH_PREFIX_RE = re.compile(
    r"(?:^|[^a-zA-Z0-9])fig(?:ure)?\.?\s*[_-]?(S?\d+)(?:[_-]?(?P<panels>[a-zA-Z](?:\s*[-–~]\s*[a-zA-Z])?|[a-zA-Z]{1,6}))?(?=$|[^a-zA-Z0-9])",
    re.IGNORECASE,
)
_SUPP_FIG_RE = re.compile(
    r"(?:^|[^a-zA-Z0-9])(S\d+)(?:[_-]?(?P<panels>[a-zA-Z](?:\s*[-–~]\s*[a-zA-Z])?|[a-zA-Z]{1,6}))?(?=$|[^a-zA-Z0-9])",
    re.IGNORECASE,
)
_BARE_FID_PANEL_RE = re.compile(
    r"^(?:fig(?:ure)?\.?\s*[_-]?)?(S?\d+)[_-]?(?P<panels>[a-zA-Z](?:\s*[-–~]\s*[a-zA-Z])?|[a-zA-Z]{1,6})$",
    re.IGNORECASE,
)


def _normalize_fig_id(raw_fid: str) -> str:
    fid = raw_fid.strip()
    if fid[:1].lower() == "s":
        return "S" + fid[1:]
    return fid


def _expand_panel_token(token: Optional[str], *, is_filename: bool = False) -> set[str]:
    if not token:
        return set()
    tok = token.strip()
    if not tok:
        return set()
    range_m = re.fullmatch(r"([a-zA-Z])\s*[-–~]\s*([a-zA-Z])", tok)
    if range_m:
        start_c, end_c = range_m.group(1).lower(), range_m.group(2).lower()
        if ord(start_c) <= ord(end_c) and (ord(end_c) - ord(start_c)) <= 12:
            return {chr(code) for code in range(ord(start_c), ord(end_c) + 1)}
        return set()
    if re.fullmatch(r"[a-zA-Z]{1,6}", tok):
        low = tok.lower()
        if low in _NON_PANEL_SUFFIXES:
            return set()
        if len(tok) == 1:
            return {low}
        if is_filename and tok.isupper():
            return set()
        if len(set(low)) == len(low):
            return set(low)
    return set()


def _parse_panel_list_entries(
    raw_entries: Any,
    default_fig_id: Optional[str] = None,
) -> tuple[dict[str, set[str]], list[str]]:
    by_fig: dict[str, set[str]] = {}
    raw_tokens: list[str] = []
    if not raw_entries:
        return by_fig, raw_tokens

    items: list[str] = []
    raw_list = [raw_entries] if isinstance(raw_entries, str) else list(raw_entries)
    for entry in raw_list:
        for part in re.split(r"[,;/、]+", str(entry)):
            s = part.strip()
            if s:
                items.append(s)

    cur_fid = default_fig_id
    for item in items:
        m = _BARE_FID_PANEL_RE.match(item) or _FIG_WITH_PREFIX_RE.search(item) or _SUPP_FIG_RE.search(item)
        if m:
            fid = _normalize_fig_id(m.group(1))
            cur_fid = fid
            panels = _expand_panel_token(m.groupdict().get("panels"), is_filename=False)
            if panels:
                by_fig.setdefault(fid, set()).update(panels)
                continue
        letters = _expand_panel_token(item, is_filename=False)
        if letters and cur_fid:
            by_fig.setdefault(cur_fid, set()).update(letters)
        elif letters:
            by_fig.setdefault("__DEFAULT__", set()).update(letters)
        else:
            raw_tokens.append(item)
    return by_fig, raw_tokens


def _extract_figure_panel_info(
    fig: dict[str, Any],
) -> tuple[Optional[str], set[str], dict[str, set[str]], list[str]]:
    fig_label = str(fig.get("figure") or "").strip()
    raw_file = str(fig.get("file") or fig.get("path") or "").strip()
    stem = re.sub(r"\.(png|jpe?g|tiff?|bmp|webp|svg|pdf)$", "", Path(raw_file).name, flags=re.IGNORECASE) if raw_file else ""

    fig_id: Optional[str] = None
    inferred_shown: set[str] = set()

    for source_txt, is_fn in ((fig_label, False), (stem, True)):
        if not source_txt:
            continue
        m = _FIG_WITH_PREFIX_RE.search(source_txt) or _SUPP_FIG_RE.search(source_txt)
        if m:
            if fig_id is None:
                fig_id = _normalize_fig_id(m.group(1))
            inferred_shown.update(_expand_panel_token(m.groupdict().get("panels"), is_filename=is_fn))

    shown_map, _ = _parse_panel_list_entries(fig.get("shown_panels"), default_fig_id=fig_id)
    for k, vals in shown_map.items():
        if k == "__DEFAULT__":
            inferred_shown.update(vals)
        else:
            if fig_id is None:
                fig_id = k
            if k == fig_id:
                inferred_shown.update(vals)

    omitted_map, raw_omitted = _parse_panel_list_entries(fig.get("omitted_panels"), default_fig_id=fig_id)
    if "__DEFAULT__" in omitted_map and fig_id is not None:
        omitted_map.setdefault(fig_id, set()).update(omitted_map.pop("__DEFAULT__"))

    return fig_id, inferred_shown, omitted_map, raw_omitted


def _find_panel_citations_in_text(stxt: str, fig_id: str) -> list[tuple[str, int, int]]:
    fid_esc = re.escape(fig_id)
    if fig_id.upper().startswith("S"):
        anchor = rf"(?<![A-Za-z0-9])(?:(?:Fig(?:ure)?\.?|图)\s*)?{fid_esc}"
    else:
        anchor = rf"(?<![A-Za-z0-9])(?:Fig(?:ure)?\.?|图)\s*{fid_esc}"
    pat = re.compile(
        rf"{anchor}(?P<panels>[a-zA-Z](?:\s*[-–~,/&、和与]\s*[a-zA-Z])+|[a-zA-Z]{{1,4}})(?![A-Za-z0-9])",
        re.IGNORECASE,
    )
    hits: list[tuple[str, int, int]] = []
    for m in pat.finditer(stxt):
        raw_panels = m.group("panels")
        letters: set[str] = set()
        if re.search(r"[-–~,/&、和与]", raw_panels):
            for seg in re.split(r"[,/&、和与]+", raw_panels):
                letters.update(_expand_panel_token(seg.strip(), is_filename=False))
        else:
            letters.update(_expand_panel_token(raw_panels, is_filename=False))
        for letter in sorted(letters):
            hits.append((letter, m.start(), m.end()))
    return hits


def _has_panel_qualifier(stxt: str, start: int, end: int) -> bool:
    window = stxt[max(0, start - 45) : min(len(stxt), end + 65)].lower()
    return any(kw in window for kw in _PANEL_QUALIFIER_KEYWORDS)


def _check_manifest_figure_panels(
    manifest: dict[str, Any],
    slide_texts: dict[int, str],
    findings: list[dict[str, Any]],
) -> list[tuple[int, str, str]]:
    panel_warnings: list[tuple[int, str, str]] = []
    for sl_meta in manifest.get("slides", []):
        sn = sl_meta.get("slide_number")
        if sn is None:
            continue
        stxt = slide_texts.get(sn, "")
        if not stxt:
            continue

        shown_by_fig: dict[str, set[str]] = {}
        omitted_by_fig: dict[str, set[str]] = {}
        sources_by_fig: dict[str, list[str]] = {}
        raw_omitted_tokens: list[tuple[str, str]] = []

        for fig in sl_meta.get("figures", []):
            src_name = str(fig.get("file") or fig.get("figure") or fig.get("path") or "<figure>").strip()
            fig_id, shown_letters, omitted_map, raw_omitted = _extract_figure_panel_info(fig)
            if fig_id is not None:
                shown_by_fig.setdefault(fig_id, set()).update(shown_letters)
                if src_name not in sources_by_fig.setdefault(fig_id, []):
                    sources_by_fig[fig_id].append(src_name)
            for fid_key, om_set in omitted_map.items():
                if fid_key != "__DEFAULT__":
                    omitted_by_fig.setdefault(fid_key, set()).update(om_set)
                    if src_name not in sources_by_fig.setdefault(fid_key, []):
                        sources_by_fig[fid_key].append(src_name)
            for tok in raw_omitted:
                raw_omitted_tokens.append((tok, src_name))

        all_fids = sorted(set(shown_by_fig.keys()) | set(omitted_by_fig.keys()))
        for fid in all_fids:
            shown = shown_by_fig.get(fid, set())
            omitted = omitted_by_fig.get(fid, set()) - shown
            if not shown and not omitted:
                continue

            occs_by_letter: dict[str, list[tuple[int, int]]] = {}
            for letter, m_start, m_end in _find_panel_citations_in_text(stxt, fid):
                occs_by_letter.setdefault(letter, []).append((m_start, m_end))

            src_desc = ", ".join(sources_by_fig.get(fid, [f"Fig. {fid}"]))
            for letter, occs in sorted(occs_by_letter.items()):
                is_mismatch = (letter in omitted) or (bool(shown) and letter not in shown)
                if not is_mismatch:
                    continue
                if any(_has_panel_qualifier(stxt, s, e) for s, e in occs):
                    continue
                cited_label = f"{fid}{letter}" if fid.upper().startswith("S") else f"Fig. {fid}{letter}"
                shown_str = "".join(sorted(shown)) if shown else "none"
                panel_warnings.append((sn, src_desc, cited_label))
                _add_finding(
                    findings,
                    "MAJOR",
                    "FIGURE_PANEL_MISMATCH",
                    sn,
                    (
                        f"Slide {sn} displays '{src_desc}' (shown_panels={shown_str}, omitted={sorted(omitted)}) "
                        f"but cites '{cited_label}' without explicit qualification (未示/未展示/not shown/omitted)."
                    ),
                )

        for tok, src_name in raw_omitted_tokens:
            tok_pat = re.compile(rf"(?<![A-Za-z0-9]){re.escape(tok)}(?![A-Za-z0-9])")
            matches = list(tok_pat.finditer(stxt))
            if matches and not any(_has_panel_qualifier(stxt, m.start(), m.end()) for m in matches):
                panel_warnings.append((sn, src_name, tok))
                _add_finding(
                    findings,
                    "MAJOR",
                    "FIGURE_PANEL_MISMATCH",
                    sn,
                    f"Slide {sn} displays '{src_name}' and cites omitted panel '{tok}' without explicit qualification.",
                )

    return panel_warnings


def run_audit(
    pptx_path: Path,
    mode: str = "lit",
    profile: str = "zstu",
    pdf_path: Optional[Path] = None,
    manifest_path: Optional[Path] = None,
    expected_slides: Optional[int] = None,
    forbidden_terms: Optional[list[str]] = None,
    required_terms: Optional[list[str]] = None,
    min_dw_slack: float = 7.5,
    max_pdf_mb: float = 12.0,
    check_notes: bool = False,
    check_de_ai_flag: bool = False,
    min_fill_ratio: float = 0.45,
    max_bottom_blank: Optional[float] = None,
) -> dict[str, Any]:
    if profile not in ("zstu", "generic", "native"):
        raise ValueError(f"Unsupported profile: {profile!r} (must be zstu, generic, or native)")

    raw_pptx_bytes = pptx_path.read_bytes()
    prs = Presentation(io.BytesIO(raw_pptx_bytes))
    resolved_mode = _detect_mode(prs) if mode == "auto" else mode

    if profile == "zstu":
        default_forbidden = ["月度", "窗口", "审稿人总评"] if resolved_mode == "lit" else ["月度", "窗口"]
    else:
        default_forbidden = []
    forbidden = _parse_terms(forbidden_terms, default_forbidden)
    required = _parse_terms(required_terms, [])

    findings: list[dict[str, Any]] = []
    total_slides = len(prs.slides)

    # Canvas & Slide Count
    canvas_w = round(prs.slide_width.pt, 2)
    canvas_h = round(prs.slide_height.pt, 2)
    if abs(canvas_w - 960.0) > 0.1 or abs(canvas_h - 540.0) > 0.1:
        _add_finding(
            findings,
            "CRITICAL" if profile != "native" else "MAJOR",
            "CANVAS_MISMATCH",
            None,
            f"Slide canvas should be 960.0x540.0 pt, got {canvas_w}x{canvas_h} pt",
        )

    if expected_slides is not None and total_slides != expected_slides:
        _add_finding(
            findings,
            "CRITICAL",
            "SLIDE_COUNT_MISMATCH",
            None,
            f"Expected {expected_slides} slides, got {total_slides}",
        )

    table_count = 0
    nl_count = 0
    total_runs = 0
    missing_ea_latin = 0
    red_font_violations = 0
    font_size_violations = 0
    logo_exact_ok = 0
    logo_libreoffice_ok = 0
    logo_slides_present = 0
    ar_errors = 0
    card_gap_violations = 0
    safe_zone_violations = 0
    caption_gap_violations = 0
    card_padding_violations = 0
    solid_block_violations = 0
    text_overflow_count = 0
    legacy_chrome_dw_tight_count = 0
    chrome_height_violations = 0
    low_margin_count = 0
    forbidden_hits = 0
    unformatted_sub_sup_count = 0
    low_fill_count = 0

    all_dw_slacks: list[dict[str, Any]] = []
    slide_texts: dict[int, str] = {}
    notes_per_slide: list[dict[str, Any]] = []

    for s_idx, sl in enumerate(prs.slides, 1):
        dashed_cards = []
        non_logo_pics = []
        text_boxes = []
        has_logo_this_slide = False
        has_nav_pill_this_slide = False
        slide_text_parts = []
        slide_main_title = ""

        # Speaker Notes stats (when requested)
        if check_notes:
            note_txt = ""
            if getattr(sl, "has_notes_slide", False) and sl.notes_slide.notes_text_frame is not None:
                note_txt = sl.notes_slide.notes_text_frame.text.strip()
            notes_per_slide.append({"slide": s_idx, "chars": len(note_txt), "has_notes": len(note_txt) > 0})
            if not note_txt:
                _add_finding(
                    findings,
                    "MINOR",
                    "MISSING_SPEAKER_NOTES",
                    s_idx,
                    f"Slide {s_idx} has empty Speaker Notes.",
                )

        # Native continuous page-number validation on Slides 2..N
        if profile == "native" and s_idx >= 2:
            page_nums = _extract_slide_page_numbers(sl)
            if not page_nums:
                _add_finding(
                    findings,
                    "MAJOR",
                    "PAGE_NUMBER_MISSING",
                    s_idx,
                    f"Slide {s_idx} is missing a bottom page number badge/footer index.",
                )
            elif s_idx not in page_nums:
                _add_finding(
                    findings,
                    "MAJOR",
                    "PAGE_NUMBER_DISCONTINUOUS",
                    s_idx,
                    f"Slide {s_idx} expected page number {s_idx}, found {page_nums}.",
                )

        # Pre-pass to detect slide main title text (centered top header)
        for sh in sl.shapes:
            if sh.has_text_frame and sh.top.pt <= 20.0 and 150.0 <= sh.left.pt <= 260.0 and sh.width.pt >= 300.0:
                slide_main_title = " ".join(p.text for p in sh.text_frame.paragraphs).strip()
                break

        for sh in sl.shapes:
            if sh.has_table:
                table_count += 1
                _add_finding(
                    findings,
                    "MINOR" if profile == "native" else "CRITICAL",
                    "NATIVE_TABLE_FORBIDDEN",
                    s_idx,
                    f"Slide {s_idx} contains native Table '{sh.name}'; use aligned shapes/cards instead.",
                )

            if _is_nav_pill(sh):
                has_nav_pill_this_slide = True

            if profile == "zstu" and _is_page_badge(sh):
                try:
                    if sh.fill.type == MSO_FILL.SOLID and sh.fill.fore_color.type == MSO_COLOR_TYPE.RGB:
                        rgb_val = sh.fill.fore_color.rgb
                        if rgb_val not in (C_NAVY, C_BADGE_TEAL):
                            _add_finding(
                                findings,
                                "MINOR",
                                "PAGE_BADGE_COLOR_NONSTANDARD",
                                s_idx,
                                f"Slide {s_idx} page badge color #{rgb_val} differs from #1F4E79 or #206A5D.",
                            )
                except Exception:
                    pass

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if _is_zstu_logo(sh) and profile != "native":
                    has_logo_this_slide = True
                    logo_slides_present += 1
                    crop = (
                        round(float(sh.crop_left or 0.0), 5),
                        round(float(sh.crop_right or 0.0), 5),
                        round(float(sh.crop_top or 0.0), 5),
                        round(float(sh.crop_bottom or 0.0), 5),
                    )
                    if crop == EXPECTED_LOGO_CROP:
                        logo_exact_ok += 1
                    elif crop[:3] == EXPECTED_LOGO_CROP[:3] and 0.40890 <= crop[3] <= 0.40915 or all(
                        abs(crop[k] - EXPECTED_LOGO_CROP[k]) <= 0.0003 for k in range(4)
                    ):
                        logo_libreoffice_ok += 1
                        _add_finding(
                            findings,
                            "INFO",
                            "LOGO_CROP_ROUNDING",
                            s_idx,
                            f"Slide {s_idx} ZSTU logo crop {crop} shows minor LibreOffice rounding vs {EXPECTED_LOGO_CROP}.",
                            details={"crop": crop},
                        )
                    else:
                        _add_finding(
                            findings,
                            "CRITICAL",
                            "LOGO_CROP_MISMATCH",
                            s_idx,
                            f"Slide {s_idx} ZSTU logo crop {crop} != expected {EXPECTED_LOGO_CROP}.",
                            details={"crop": crop},
                        )
                else:
                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        px_w, px_h = im.size
                    cl = float(sh.crop_left or 0.0)
                    cr = float(sh.crop_right or 0.0)
                    ct = float(sh.crop_top or 0.0)
                    cb = float(sh.crop_bottom or 0.0)
                    eff_w = max(1.0, px_w * max(0.01, 1.0 - cl - cr))
                    eff_h = max(1.0, px_h * max(0.01, 1.0 - ct - cb))
                    orig_ar = eff_w / eff_h
                    disp_ar = sh.width.pt / max(0.1, sh.height.pt)
                    rel_err = abs(disp_ar - orig_ar) / orig_ar
                    if rel_err > 0.01:
                        ar_errors += 1
                        _add_finding(
                            findings,
                            "CRITICAL",
                            "IMAGE_ASPECT_DISTORTION",
                            s_idx,
                            f"Slide {s_idx} '{sh.name}' AR distortion {rel_err*100:.2f}% > 1% (orig={orig_ar:.3f}, disp={disp_ar:.3f}).",
                        )
                    # Skip tiny decorative template icons in native mode (e.g. <= 35 pt)
                    if not (profile == "native" and sh.width.pt <= 35.0 and sh.height.pt <= 35.0):
                        non_logo_pics.append((sh.left.pt, sh.top.pt, sh.left.pt + sh.width.pt, sh.top.pt + sh.height.pt, sh.name))

            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and sh.auto_shape_type in (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.RECTANGLE):
                if sh.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
                    try:
                        if sh.line.fill.type == MSO_FILL.SOLID and sh.line.dash_style == MSO_LINE_DASH_STYLE.DASH and sh.width.pt >= 150.0 and sh.height.pt >= 40.0:
                            dashed_cards.append((sh.left.pt, sh.top.pt, sh.left.pt + sh.width.pt, sh.top.pt + sh.height.pt))
                    except Exception:
                        pass
                if profile != "native" and s_idx >= 2 and sh.width.pt >= 160.0 and sh.height.pt >= 45.0:
                    try:
                        if sh.fill.type == MSO_FILL.SOLID and sh.fill.fore_color.type == MSO_COLOR_TYPE.RGB and sh.fill.fore_color.rgb != C_WHITE:
                            solid_block_violations += 1
                            _add_finding(
                                findings,
                                "MAJOR",
                                "SOLID_LARGE_CARD",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' ({sh.width.pt:.1f}x{sh.height.pt:.1f} pt) uses non-white solid fill on content slide.",
                            )
                    except Exception:
                        pass

            if sh.has_text_frame:
                txt_joined = " ".join(p.text for p in sh.text_frame.paragraphs).strip()
                if txt_joined:
                    slide_text_parts.append(txt_joined)
                    text_boxes.append((sh.left.pt, sh.top.pt, sh.left.pt + sh.width.pt, sh.top.pt + sh.height.pt, sh.height.pt, txt_joined[:32]))
                    for term in forbidden:
                        if term in txt_joined:
                            forbidden_hits += 1
                            _add_finding(
                                findings,
                                "MAJOR",
                                "FORBIDDEN_TERM",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' contains forbidden term '{term}': {txt_joined[:50]}",
                            )
                    if profile == "generic" and "窗口" in txt_joined and "窗口" not in forbidden:
                        _add_finding(
                            findings,
                            "INFO",
                            "GENERIC_WINDOW_NOTICE",
                            s_idx,
                            f"Slide {s_idx} '{sh.name}' mentions '窗口'; verify it denotes time/spectral window rather than flow cytometry gating.",
                        )

                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        total_runs += 1
                        if "\n" in r.text or "\r" in r.text:
                            nl_count += 1
                            _add_finding(
                                findings,
                                "CRITICAL",
                                "NEWLINE_IN_RUN",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' contains newline inside run: {r.text[:30]!r}",
                            )
                        rPr = r._r.find(f"{A_NS}rPr")
                        ea_el = rPr.find(f"{A_NS}ea") if rPr is not None else None
                        lat_el = rPr.find(f"{A_NS}latin") if rPr is not None else None
                        if rPr is None or ea_el is None or lat_el is None:
                            missing_ea_latin += 1
                            _add_finding(
                                findings,
                                "MINOR" if profile == "native" else "CRITICAL",
                                "MISSING_EA_LATIN_XML",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' run missing <a:ea> or <a:latin>: {r.text[:25]!r}",
                            )

                        bl_val = rPr.get("baseline") if rPr is not None else None
                        if not bl_val and r.text:
                            m_sub = PLAIN_SUB_SUP_RE.search(r.text)
                            if m_sub:
                                unformatted_sub_sup_count += 1
                                _add_finding(
                                    findings,
                                    "MINOR" if profile == "native" else "INFO",
                                    "UNFORMATTED_SUB_SUP",
                                    s_idx,
                                    f"Slide {s_idx} '{sh.name}' run contains flat token '{m_sub.group(0)}' without OpenXML baseline sub/superscript.",
                                )

                        if r.text.strip() and r.font.size is not None and r.font.size.pt < 7.49:
                            font_size_violations += 1
                            _add_finding(
                                findings,
                                "MAJOR" if (profile == "zstu" and resolved_mode == "lit") else "MINOR",
                                "FONT_SIZE_BELOW_MIN",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' font size {r.font.size.pt:.1f} pt < 7.5 pt floor: {r.text[:25]!r}",
                            )

                        if profile != "native":
                            try:
                                if r.font.color is not None and r.font.color.type == MSO_COLOR_TYPE.RGB and r.font.color.rgb == C_TEXT_JUDGE:
                                    ea_ok = ea_el is not None and ea_el.get("typeface") == "Microsoft YaHei"
                                    lat_ok = lat_el is not None and lat_el.get("typeface") == "Times New Roman"
                                    bold_ok = bool(r.font.bold)
                                    if not (ea_ok and lat_ok and bold_ok):
                                        red_font_violations += 1
                                        _add_finding(
                                            findings,
                                            "CRITICAL" if (profile == "zstu" and resolved_mode == "lit") else "MAJOR",
                                            "RED_VOICE_FONT_VIOLATION",
                                            s_idx,
                                            f"Slide {s_idx} crimson (#B3261E) run must use ea=Microsoft YaHei, latin=Times New Roman, bold=True; got ea={ea_el.get('typeface') if ea_el is not None else None}, latin={lat_el.get('typeface') if lat_el is not None else None}, bold={r.font.bold}",
                                        )
                            except Exception:
                                pass

                if any(p.text for p in sh.text_frame.paragraphs):
                    max_sz = max(
                        (r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size),
                        default=0.0,
                    )
                    if profile != "native":
                        is_main_title_chrome = (
                            sh.top.pt <= 25.0
                            and 22.0 <= max_sz <= 26.0
                            and sh.width.pt >= 150.0
                            and (not sh.text_frame.word_wrap or len(sh.text_frame.paragraphs) == 1)
                        )
                        is_subtitle_chrome = (
                            42.0 <= sh.top.pt <= 75.0
                            and txt_joined.lstrip().startswith("/")
                            and 15.0 <= max_sz <= 19.0
                        )
                        if is_main_title_chrome and sh.height.pt < 38.49:
                            chrome_height_violations += 1
                            _add_finding(
                                findings,
                                "MAJOR" if (profile == "zstu" and resolved_mode == "lit") else "MINOR",
                                "CHROME_HEIGHT_TOO_SMALL",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' main title chrome height {sh.height.pt:.1f} pt < 38.5 pt floor: {txt_joined[:35]}",
                                details={"box_h": round(sh.height.pt, 1), "min_h": 38.5, "chrome_role": "main_title"},
                            )
                        elif is_subtitle_chrome and sh.height.pt < 29.99:
                            chrome_height_violations += 1
                            _add_finding(
                                findings,
                                "MAJOR" if (profile == "zstu" and resolved_mode == "lit") else "MINOR",
                                "CHROME_HEIGHT_TOO_SMALL",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' subtitle chrome height {sh.height.pt:.1f} pt < 30.0 pt floor: {txt_joined[:35]}",
                                details={"box_h": round(sh.height.pt, 1), "min_h": 30.0, "chrome_role": "subtitle"},
                            )

                    box_px = (sh.left.pt * 2.0, sh.top.pt * 2.0, (sh.left.pt + sh.width.pt) * 2.0, (sh.top.pt + sh.height.pt) * 2.0)
                    req_h, over_pt, dw_req_h, dw_over_pt = core.layout_and_draw_textframe(
                        None, sh.text_frame, box_px, scale=2.0, check_only=True, return_dw=True
                    )
                    if over_pt > 2.5 or dw_over_pt > 0.5:
                        is_legacy_group_chrome = (
                            resolved_mode == "group"
                            and not sh.text_frame.word_wrap
                            and over_pt <= 0.1
                            and dw_over_pt <= 6.0
                            and sh.top.pt <= 160.0
                        )
                        if is_legacy_group_chrome:
                            legacy_chrome_dw_tight_count += 1
                            _add_finding(
                                findings,
                                "MINOR",
                                "LEGACY_CHROME_DW_TIGHT",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' legacy single-line chrome height {sh.height.pt:.1f}pt is tight vs DW {dw_req_h:.1f}pt (PIL fits {req_h:.1f}pt): {txt_joined[:35]}",
                                details={"pil_req_h": round(req_h, 1), "dw_req_h": round(dw_req_h, 1), "box_h": round(sh.height.pt, 1)},
                            )
                        else:
                            text_overflow_count += 1
                            sev = "CRITICAL" if (sh.text_frame.word_wrap or over_pt > 2.5) else "MAJOR"
                            _add_finding(
                                findings,
                                sev,
                                "TEXT_OVERFLOW",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' overflow (PIL={over_pt:.1f}pt, DW={dw_over_pt:.1f}pt, box_h={sh.height.pt:.1f}pt): {txt_joined[:35]}",
                                details={"pil_req_h": round(req_h, 1), "dw_req_h": round(dw_req_h, 1), "box_h": round(sh.height.pt, 1)},
                            )
                    if sh.text_frame.word_wrap and sh.height.pt >= 40.0 and sh.width.pt >= 150.0:
                        pil_slack = round(sh.height.pt - req_h, 1)
                        dw_slack = round(sh.height.pt - dw_req_h, 1)
                        fill_ratio = round(dw_req_h / max(1.0, sh.height.pt), 3)
                        item = {
                            "slide": s_idx,
                            "shape": sh.name,
                            "pil_h": round(req_h, 1),
                            "dw_h": round(dw_req_h, 1),
                            "avail_h": round(sh.height.pt, 1),
                            "pil_slack": pil_slack,
                            "dw_slack": dw_slack,
                            "fill_ratio": fill_ratio,
                        }
                        all_dw_slacks.append(item)
                        if dw_slack < min_dw_slack:
                            low_margin_count += 1
                            _add_finding(
                                findings,
                                "MINOR" if profile == "native" else "MAJOR",
                                "LOW_DW_SLACK",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' DirectWrite slack {dw_slack:.1f} pt < {min_dw_slack:.1f} pt.",
                                details=item,
                            )
                        elif sh.height.pt >= 70.0 and (
                            fill_ratio < min_fill_ratio
                            or (max_bottom_blank is not None and dw_slack > max_bottom_blank)
                        ):
                            low_fill_count += 1
                            _add_finding(
                                findings,
                                "INFO",
                                "LOW_CARD_FILL_RATIO",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' has low fill ratio {fill_ratio*100:.1f}% (bottom blank {dw_slack:.1f} pt / {sh.height.pt:.1f} pt).",
                                details=item,
                            )
                        elif dw_slack > 32.0 or (sh.height.pt > 0 and dw_slack / sh.height.pt > 0.36):
                            _add_finding(
                                findings,
                                "INFO",
                                "HIGH_DW_SLACK",
                                s_idx,
                                f"Slide {s_idx} '{sh.name}' has high vertical slack ({dw_slack:.1f} pt / {sh.height.pt:.1f} pt).",
                                details=item,
                            )

        slide_texts[s_idx] = " ".join(slide_text_parts)

        if profile == "zstu" and not has_logo_this_slide:
            _add_finding(
                findings,
                "MAJOR" if resolved_mode == "lit" else "INFO",
                "MISSING_ZSTU_LOGO",
                s_idx,
                f"Slide {s_idx} has no ZSTU emblem at top-left (0, 0, 160.2x43.0 pt).",
            )

        if profile == "zstu" and resolved_mode == "lit" and total_slides >= 10 and s_idx >= 2 and not has_nav_pill_this_slide and slide_main_title == "文献汇报":
            _add_finding(
                findings,
                "INFO",
                "MISSING_NAV_PILL",
                s_idx,
                f"Slide {s_idx} has no top-right progress pill.",
            )

        # Card Gap Check (>= 20.0 pt, tolerance 19.8) — strict on zstu & generic
        if profile != "native":
            for i in range(len(dashed_cards)):
                for j in range(i + 1, len(dashed_cards)):
                    ax1, ay1, ax2, ay2 = dashed_cards[i]
                    bx1, by1, bx2, by2 = dashed_cards[j]
                    y_ov = min(ay2, by2) - max(ay1, by1)
                    x_ov = min(ax2, bx2) - max(ax1, bx1)
                    if y_ov > 2.0:
                        gap_x = max(bx1 - ax2, ax1 - bx2)
                        if gap_x < 19.8:
                            card_gap_violations += 1
                            _add_finding(findings, "MAJOR", "CARD_GAP_TOO_SMALL", s_idx, f"Slide {s_idx} horizontal card gap {gap_x:.2f} pt < 20.0 pt.")
                    if x_ov > 2.0:
                        gap_y = max(by1 - ay2, ay1 - by2)
                        if gap_y < 19.8:
                            card_gap_violations += 1
                            _add_finding(findings, "MAJOR", "CARD_GAP_TOO_SMALL", s_idx, f"Slide {s_idx} vertical card gap {gap_y:.2f} pt < 20.0 pt.")

        # Safe Zone Check on Content Slides (s_idx >= 2) — zstu & generic
        if profile != "native" and s_idx >= 2:
            for sh in sl.shapes:
                top, bot = sh.top.pt, sh.top.pt + sh.height.pt
                left, right = sh.left.pt, sh.left.pt + sh.width.pt
                if bot <= 88.0 or top >= 508.0 or (top >= 496.0 and left >= 895.0 and bot <= 532.0):
                    continue
                is_legend = (
                    16.0 <= sh.height.pt <= 22.0
                    and any(abs((top + sh.height.pt / 2.0) - cy1) <= 2.0 and cx1 - 1.0 <= left and right <= cx2 + 1.0 for (cx1, cy1, cx2, cy2) in dashed_cards)
                )
                if is_legend:
                    continue
                if top < 94.9 or bot > 500.1 or left < 39.9 or right > 920.1:
                    safe_zone_violations += 1
                    _add_finding(
                        findings,
                        "MAJOR",
                        "SAFE_ZONE_VIOLATION",
                        s_idx,
                        f"Slide {s_idx} '{sh.name}' bounds ({left:.1f}, {top:.1f}, {right:.1f}, {bot:.1f}) exceed safe zone X:40-920, Y:95-500.",
                    )

        # Picture-to-Picture and Picture-to-Caption Clearance
        for px1, py1, px2, py2, pname in non_logo_pics:
            for qx1, qy1, qx2, qy2, qname in non_logo_pics:
                if pname == qname:
                    continue
                if min(px2, qx2) - max(px1, qx1) > 20.0 and qy1 >= py2 - 2.0 and qy1 - py2 < 9.9:
                    gap_val = qy1 - py2
                    if profile == "native" and gap_val >= 0.0:
                        _add_finding(
                            findings,
                            "MINOR",
                            "IMAGE_VERTICAL_GAP",
                            s_idx,
                            f"Slide {s_idx} vertical gap between '{pname}' and '{qname}' is {gap_val:.2f} pt (< 10.0 pt).",
                        )
                    else:
                        caption_gap_violations += 1
                        _add_finding(
                            findings,
                            "MAJOR",
                            "IMAGE_VERTICAL_GAP",
                            s_idx,
                            f"Slide {s_idx} vertical gap between '{pname}' and '{qname}' is {gap_val:.2f} pt < 10.0 pt.",
                        )
            for tx1, ty1, tx2, ty2, th, tprev in text_boxes:
                if 16.0 <= th <= 22.0 and any(abs((ty1 + th / 2.0) - cy1) <= 2.0 for (_, cy1, _, _) in dashed_cards):
                    continue
                if min(px2, tx2) - max(px1, tx1) > 20.0 and py2 - 15.0 <= ty1 < py2 + 25.0 and ty1 - py2 < 9.9:
                    gap_val = ty1 - py2
                    if profile == "native" and gap_val >= 0.0:
                        _add_finding(
                            findings,
                            "MINOR",
                            "CAPTION_GAP_TOO_SMALL",
                            s_idx,
                            f"Slide {s_idx} caption '{tprev}' sits {gap_val:.2f} pt (< 10.0 pt) below '{pname}'.",
                        )
                    else:
                        caption_gap_violations += 1
                        _add_finding(
                            findings,
                            "MAJOR",
                            "IMAGE_CAPTION_OVERLAP" if (profile == "native" and gap_val < 0.0) else "CAPTION_GAP_TOO_SMALL",
                            s_idx,
                            f"Slide {s_idx} caption '{tprev}' sits {gap_val:.2f} pt (< 10.0 pt) below '{pname}'.",
                        )

        # Card Inner Padding Check (>= 14.0 pt, tol 13.8; legend clearance >= 3.8 pt) — zstu & generic
        if profile != "native":
            for cx1, cy1, cx2, cy2 in dashed_cards:
                for sh in sl.shapes:
                    st, sb = sh.top.pt, sh.top.pt + sh.height.pt
                    sl_pt, sr_pt = sh.left.pt, sh.left.pt + sh.width.pt
                    if abs(sl_pt - cx1) < 0.5 and abs(st - cy1) < 0.5 and abs(sr_pt - cx2) < 0.5 and abs(sb - cy2) < 0.5:
                        continue
                    is_legend = 16.0 <= sh.height.pt <= 22.0 and abs((st + sh.height.pt / 2.0) - cy1) <= 2.0
                    if is_legend:
                        continue
                    if sl_pt >= cx1 - 0.5 and sr_pt <= cx2 + 0.5 and sb > cy1 + 10.0 and st < cy2 - 0.5:
                        if sh.shape_type == MSO_SHAPE_TYPE.LINE and abs(sh.width.pt) < 0.5:
                            continue
                        lpad = sl_pt - cx1
                        rpad = cx2 - sr_pt
                        bpad = cy2 - sb
                        tclr = st - (cy1 + 9.5)
                        if lpad < 13.8 or rpad < 13.8 or bpad < 13.8 or tclr < 3.8:
                            is_small_callout = sh.has_text_frame and sh.width.pt < 80.0 and sh.height.pt < 26.0
                            if is_small_callout:
                                _add_finding(
                                    findings,
                                    "INFO",
                                    "DIAGRAM_CALLOUT_MARGIN",
                                    s_idx,
                                    f"Slide {s_idx} small diagram label '{sh.name}' has tight margin ({lpad:.1f}, {rpad:.1f}, {bpad:.1f}, {tclr:.1f}) inside card.",
                                )
                            else:
                                card_padding_violations += 1
                                _add_finding(
                                    findings,
                                    "MAJOR",
                                    "CARD_PADDING_VIOLATION",
                                    s_idx,
                                    f"Slide {s_idx} '{sh.name}' card padding (L={lpad:.1f}, R={rpad:.1f}, B={bpad:.1f}, TopClr={tclr:.1f}) violates >=14.0 pt / >=3.8 pt rule.",
                                )

    # Required Terms Check
    full_deck_text = "\n".join(slide_texts.values())
    required_misses = 0
    required_status: dict[str, int] = {}
    for term in required:
        cnt = full_deck_text.count(term)
        required_status[term] = cnt
        if cnt == 0:
            required_misses += 1
            _add_finding(
                findings,
                "MAJOR",
                "REQUIRED_TERM_MISSING",
                None,
                f"Required term '{term}' was not found anywhere in the presentation.",
            )

    # Mode-specific Lit checks (zstu profile only)
    if profile == "zstu" and resolved_mode == "lit" and total_slides >= 2:
        s2_txt = slide_texts.get(2, "")
        if "综合评价" not in s2_txt:
            _add_finding(
                findings,
                "MAJOR" if total_slides >= 10 else "INFO",
                "LIT_SLIDE2_TITLE",
                2,
                "Literature mode Slide 2 should include fixed title/label '综合评价'.",
            )

    # Optional Integrated De-AI Check (non-blocking INFO/WARNING alerts)
    de_ai_summary: Optional[dict[str, Any]] = None
    if check_de_ai_flag:
        import check_de_ai  # noqa: E402

        deai_findings = check_de_ai.check_file(pptx_path, include_notes=check_notes)
        deai_report = check_de_ai.build_report(deai_findings, str(pptx_path))
        de_ai_summary = deai_report["summary"]
        for df in deai_findings:
            slide_m = re.match(r"Slide\s+(\d+)/", df.location)
            sl_num = int(slide_m.group(1)) if slide_m else None
            # In generic/native profiles, ZSTU-specific ERRORs become INFO/MINOR unless explicitly forbidden
            if profile != "zstu" and df.code in ("FORBIDDEN_TERM_YUEDU", "FORBIDDEN_TERM_REVIEWER_SUMMARY", "FORBIDDEN_TERM_FLOW_WINDOW"):
                sev = "INFO"
            else:
                sev = "WARNING" if df.level == "ERROR" else "INFO"
            _add_finding(
                findings,
                sev,
                f"DE_AI_{df.code}",
                sl_num,
                f"[de-ai @ {df.location}] {df.message} (match={df.matched_text!r})",
                details={"matched_text": df.matched_text, "context": df.context},
            )

    # PDF Validation
    pdf_info: Optional[dict[str, Any]] = None
    if pdf_path is not None:
        if not pdf_path.exists():
            _add_finding(findings, "CRITICAL", "PDF_MISSING", None, f"Specified PDF does not exist: {pdf_path}")
        else:
            import fitz

            raw_pdf_bytes = pdf_path.read_bytes()
            pdf_mb = len(raw_pdf_bytes) / (1024.0 * 1024.0)
            doc = fitz.open(stream=raw_pdf_bytes, filetype="pdf")
            page_count = len(doc)
            dim_errors = []
            for p_idx, page in enumerate(doc, 1):
                rect = page.rect
                if abs(rect.width - 960.0) > 1.0 or abs(rect.height - 540.0) > 1.0:
                    dim_errors.append((p_idx, round(rect.width, 2), round(rect.height, 2)))
            doc.close()

            pdf_info = {
                "path": str(pdf_path),
                "size_mb": round(pdf_mb, 3),
                "pages": page_count,
                "dim_errors": dim_errors,
            }
            if page_count != total_slides:
                _add_finding(findings, "CRITICAL", "PDF_PAGE_COUNT_MISMATCH", None, f"PDF pages ({page_count}) != PPTX slides ({total_slides}).")
            if dim_errors:
                _add_finding(findings, "CRITICAL", "PDF_DIM_MISMATCH", None, f"PDF page dimensions deviate from 960x540 pt: {dim_errors}")
            if pdf_mb > max_pdf_mb:
                _add_finding(findings, "CRITICAL", "PDF_TOO_LARGE", None, f"PDF size {pdf_mb:.2f} MB > limit {max_pdf_mb:.2f} MB.")

    # Manifest Consistency Validation
    manifest_info: Optional[dict[str, Any]] = None
    if manifest_path is not None:
        if not manifest_path.exists():
            _add_finding(findings, "CRITICAL", "MANIFEST_MISSING", None, f"Specified manifest does not exist: {manifest_path}")
        else:
            raw_manifest_str = manifest_path.read_text(encoding="utf-8-sig")
            manifest = json.loads(raw_manifest_str)
            m_slides = manifest.get("total_slides")
            if m_slides is not None and m_slides != total_slides:
                _add_finding(findings, "CRITICAL", "MANIFEST_SLIDE_COUNT", None, f"Manifest total_slides ({m_slides}) != PPTX ({total_slides}).")

            manifest_dates = set(re.findall(r"20\d{2}-\d{2}-\d{2}", raw_manifest_str))
            stale_dates = []
            for s_idx, txt in slide_texts.items():
                for dt in re.findall(r"20\d{2}-\d{2}-\d{2}", txt):
                    if dt not in manifest_dates:
                        stale_dates.append((s_idx, dt))
                        _add_finding(findings, "MAJOR", "UNAUTHORIZED_DATE_RESIDUE", s_idx, f"Slide {s_idx} contains date '{dt}' not authorized in manifest.")

            panel_warnings = _check_manifest_figure_panels(manifest, slide_texts, findings)

            manifest_info = {
                "path": str(manifest_path),
                "stale_dates": stale_dates,
                "panel_warnings": panel_warnings,
            }

    critical_count = sum(1 for f in findings if f["severity"] == "CRITICAL")
    major_count = sum(1 for f in findings if f["severity"] == "MAJOR")
    minor_count = sum(1 for f in findings if f["severity"] == "MINOR")
    warning_count = sum(1 for f in findings if f["severity"] == "WARNING")
    info_count = sum(1 for f in findings if f["severity"] == "INFO")

    min_slack_val = min((x["dw_slack"] for x in all_dw_slacks), default=None)
    min_slack_sorted = sorted(all_dw_slacks, key=lambda x: x["dw_slack"])[:8]

    notes_summary: Optional[dict[str, Any]] = None
    if check_notes:
        non_empty = [n["chars"] for n in notes_per_slide if n["has_notes"]]
        notes_summary = {
            "slides_with_notes": len(non_empty),
            "slides_missing_notes": total_slides - len(non_empty),
            "total_chars": sum(non_empty),
            "min_chars": min(non_empty) if non_empty else 0,
            "max_chars": max(non_empty) if non_empty else 0,
            "per_slide": notes_per_slide,
        }

    return {
        "pptx_path": str(pptx_path),
        "profile": profile,
        "mode_requested": mode,
        "mode_resolved": resolved_mode,
        "passed": (critical_count == 0 and major_count == 0),
        "counts": {
            "slides": total_slides,
            "total_runs": total_runs,
            "tables": table_count,
            "newlines_in_runs": nl_count,
            "missing_ea_latin": missing_ea_latin,
            "red_font_violations": red_font_violations,
            "font_size_violations": font_size_violations,
            "logo_exact_crop_ok": logo_exact_ok,
            "logo_libreoffice_crop_ok": logo_libreoffice_ok,
            "logo_slides_present": logo_slides_present,
            "image_ar_violations": ar_errors,
            "card_gap_violations": card_gap_violations,
            "safe_zone_violations": safe_zone_violations,
            "caption_gap_violations": caption_gap_violations,
            "card_padding_violations": card_padding_violations,
            "solid_large_card_violations": solid_block_violations,
            "text_overflow_count": text_overflow_count,
            "legacy_chrome_dw_tight_count": legacy_chrome_dw_tight_count,
            "chrome_height_violations": chrome_height_violations,
            "low_dw_slack_count": low_margin_count,
            "low_card_fill_count": low_fill_count,
            "unformatted_sub_sup_count": unformatted_sub_sup_count,
            "forbidden_term_hits": forbidden_hits,
            "required_term_misses": required_misses,
            "critical": critical_count,
            "major": major_count,
            "minor": minor_count,
            "warning": warning_count,
            "info": info_count,
        },
        "thresholds": {
            "min_dw_slack_pt": min_dw_slack,
            "min_fill_ratio": min_fill_ratio,
            "max_bottom_blank_pt": max_bottom_blank,
            "max_pdf_mb": max_pdf_mb,
            "forbidden_terms": forbidden,
            "required_terms": required,
        },
        "required_terms_hits": required_status,
        "min_dw_slack_observed_pt": min_slack_val,
        "lowest_dw_slack_boxes": min_slack_sorted,
        "notes_summary": notes_summary,
        "de_ai_summary": de_ai_summary,
        "pdf": pdf_info,
        "manifest": manifest_info,
        "findings": findings,
    }


def render_markdown_report(report: dict[str, Any]) -> str:
    c = report["counts"]
    status = "PASS (0 CRITICAL / 0 MAJOR)" if report["passed"] else f"FAIL ({c['critical']} CRITICAL / {c['major']} MAJOR)"
    lines = [
        f"# PPT Zero-Trust QA Audit Report — {status}",
        "",
        f"- **PPTX**: `{report['pptx_path']}`",
        f"- **Profile**: `{report.get('profile', 'zstu')}` | **Mode**: `{report['mode_resolved']}` (requested: `{report['mode_requested']}`)",
        f"- **Slides**: `{c['slides']}` | **Total Runs**: `{c['total_runs']}`",
        f"- **ZSTU Logo Crop Exact**: `{c['logo_exact_crop_ok']}/{c['slides']}` (LibreOffice rounded: `{c['logo_libreoffice_crop_ok']}`)",
        f"- **Tables**: `{c['tables']}` | **Run Newlines**: `{c['newlines_in_runs']}` | **Missing `<a:ea>/<a:latin>`**: `{c['missing_ea_latin']}` | **Unformatted Sub/Sup**: `{c['unformatted_sub_sup_count']}`",
        f"- **Red-Font Violations**: `{c['red_font_violations']}` | **Font Size (<7.5pt) Violations**: `{c['font_size_violations']}` | **Image AR Violations**: `{c['image_ar_violations']}` | **Solid-Fill Violations**: `{c['solid_large_card_violations']}`",
        f"- **Card Gap Violations**: `{c['card_gap_violations']}` | **Safe-Zone Violations**: `{c['safe_zone_violations']}` | **Caption Gap Violations**: `{c['caption_gap_violations']}` | **Card Padding Violations**: `{c['card_padding_violations']}`",
        f"- **Text Overflows**: `{c['text_overflow_count']}` (Legacy Chrome Tight MINOR: `{c['legacy_chrome_dw_tight_count']}`, Chrome Height Floor: `{c['chrome_height_violations']}`) | **Low DW Slack (< {report['thresholds']['min_dw_slack_pt']} pt)**: `{c['low_dw_slack_count']}` | **Min Observed DW Slack**: `{report['min_dw_slack_observed_pt']} pt` | **Low Fill Boxes**: `{c['low_card_fill_count']}`",
        f"- **Forbidden Term Hits**: `{c['forbidden_term_hits']}` ({', '.join(report['thresholds']['forbidden_terms']) or 'none'}) | **Required Term Misses**: `{c['required_term_misses']}` ({report['required_terms_hits']})",
    ]
    if report.get("notes_summary"):
        ns = report["notes_summary"]
        lines.append(
            f"- **Speaker Notes**: `{ns['slides_with_notes']}/{c['slides']}` slides non-empty "
            f"(chars: min={ns['min_chars']}, max={ns['max_chars']}, total={ns['total_chars']})"
        )
    if report.get("de_ai_summary"):
        ds = report["de_ai_summary"]
        lines.append(
            f"- **De-AI Scan**: `errors={ds['errors']}, warnings={ds['warnings']}, total={ds['total']}`"
        )
    if report["pdf"]:
        p = report["pdf"]
        lines.append(f"- **PDF**: `{p['pages']}` pages, `{p['size_mb']:.2f} MB`, dim_errors=`{p['dim_errors']}`")
    lines.append("")
    lines.append("## Findings")
    if not report["findings"]:
        lines.append("- None (0 defects across all checks).")
    else:
        for f in report["findings"]:
            sl = f"Slide {f['slide']}" if f["slide"] is not None else "Deck"
            lines.append(f"- **[{f['severity']}]** `{f['code']}` ({sl}): {f['message']}")
    lines.append("")
    return "\n".join(lines)


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Zero-trust multi-profile OpenXML + DirectWrite QA auditor for academic PPTX decks.")
    parser.add_argument("--pptx", required=True, help="Path to target .pptx file")
    parser.add_argument("--output", required=True, help="Path to write JSON audit report")
    parser.add_argument("--md_output", "--md-output", dest="md_output", required=False, default=None, help="Optional Markdown report path (defaults to <output>.md)")
    parser.add_argument("--profile", choices=["zstu", "generic", "native"], default="zstu", help="Template validation profile (default: zstu)")
    parser.add_argument("--mode", choices=["auto", "lit", "group"], default="lit", help="Audit mode (default: lit)")
    parser.add_argument("--pdf", required=False, default=None, help="Optional companion PDF path for page/size/dimension checks")
    parser.add_argument("--manifest", required=False, default=None, help="Optional manifest JSON path for slide/panel/date consistency")
    parser.add_argument("--expected_slides", "--expected-slides", dest="expected_slides", type=int, required=False, default=None, help="Optional expected exact slide count")
    parser.add_argument("--forbidden", action="append", default=None, help="Forbidden term(s), repeatable or comma-separated (overrides defaults)")
    parser.add_argument("--required", action="append", default=None, help="Required term(s) that must appear in the deck, repeatable or comma-separated")
    parser.add_argument("--min_dw_slack", "--min-dw-slack", dest="min_dw_slack", type=float, default=7.5, help="Minimum DirectWrite slack in pt (default: 7.5)")
    parser.add_argument("--min-fill-ratio", "--min_fill_ratio", dest="min_fill_ratio", type=float, default=0.45, help="Minimum text fill ratio on large wrapped cards before INFO alert (default: 0.45)")
    parser.add_argument("--max-bottom-blank", "--max_bottom_blank", dest="max_bottom_blank", type=float, default=None, help="Optional max bottom blank space in pt before INFO alert")
    parser.add_argument("--max_pdf_mb", "--max-pdf-mb", dest="max_pdf_mb", type=float, default=12.0, help="Maximum allowed companion PDF size in MB (default: 12.0)")
    parser.add_argument("--check-notes", "--check_notes", dest="check_notes", action="store_true", help="Audit Speaker Notes presence and per-slide char counts")
    parser.add_argument("--check-de-ai", "--check_de_ai", dest="check_de_ai", action="store_true", help="Run check_de_ai heuristics as non-blocking alerts")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if CRITICAL or MAJOR issues exist")

    args = parser.parse_args(argv)
    pptx_p = Path(args.pptx)
    out_json = Path(args.output)
    out_md = Path(args.md_output) if args.md_output else out_json.with_suffix(".md")
    pdf_p = Path(args.pdf) if args.pdf else None
    manifest_p = Path(args.manifest) if args.manifest else None

    try:
        report = run_audit(
            pptx_path=pptx_p,
            mode=args.mode,
            profile=args.profile,
            pdf_path=pdf_p,
            manifest_path=manifest_p,
            expected_slides=args.expected_slides,
            forbidden_terms=args.forbidden,
            required_terms=args.required,
            min_dw_slack=args.min_dw_slack,
            max_pdf_mb=args.max_pdf_mb,
            check_notes=args.check_notes,
            check_de_ai_flag=args.check_de_ai,
            min_fill_ratio=args.min_fill_ratio,
            max_bottom_blank=args.max_bottom_blank,
        )
    except PermissionError as exc:
        print(f"[QA LOCKED] PermissionError reading file (likely held open exclusively by PowerPoint): {exc}", file=sys.stderr)
        return 2
    except FileNotFoundError as exc:
        print(f"[QA ERROR] Input file not found: {exc}", file=sys.stderr)
        return 2
    except ValueError as exc:
        print(f"[QA ERROR] {exc}", file=sys.stderr)
        return 2

    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(render_markdown_report(report), encoding="utf-8")

    c = report["counts"]
    status = "PASS" if report["passed"] else "FAIL"
    print(
        f"[QA {status}] profile={report['profile']} mode={report['mode_resolved']} slides={c['slides']} "
        f"CRIT={c['critical']} MAJ={c['major']} MIN={c['minor']} WARN={c['warning']} INFO={c['info']} "
        f"logo={c['logo_exact_crop_ok']}/{c['slides']} min_dw_slack={report['min_dw_slack_observed_pt']}pt "
        f"-> {out_json}"
    )
    if args.strict and not report["passed"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
