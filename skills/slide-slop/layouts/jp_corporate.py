"""Japanese Corporate PPTX layout engine (`jp-corporate`, Owner: M1).

Native, editable 16:9 PowerPoint renderer designed for Japanese enterprise
presentations (company profiles, proposals/ringi, progress reports, data
analysis, incident postmortems, and self-introductions).

Design discipline (Anti-Slop):
- Pure `#FFFFFF` canvas, ZERO top-edge color strips, ZERO two-tone title underlines,
  ZERO gray-box bullet soup, ZERO nested borders (single-layer border rule).
- Theme XML (`theme1.xml`) explicitly locks East Asian font (`BIZ UDPGothic` / `Meiryo`)
  + Latin font (`Arial`) so Windows PowerPoint NEVER falls back to wispy `游ゴシック Light`.
- Every paragraph sets Japanese kinsoku (`eaLnBrk="1" latinLnBrk="0" hangingPunct="1"`)
  and every text run sets `<a:latin>`, `<a:ea>`, `<a:cs>`, `lang="ja-JP"`, and `>= min_font_pt` (11pt).
- Auto-trims transparent padding around PNG logos in memory so square-padded logos
  render at true crisp corporate scale.
- Dual ADR 0001 interface: exports both `build_plan(slide, style) -> ZonePlan` (for `--dry-run`)
  and `render(prs, spec, style) -> list[str]` (returning overflow & `unrendered content` warnings).
"""

from __future__ import annotations

import importlib.util
import io
import json
import math
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

import yaml
from lxml import etree
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

_HERE = Path(__file__).resolve().parent
_SCRIPTS = _HERE.parent / "scripts"
_REPO_ROOT = _HERE.parents[2]
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))

from pptx_adapter import (  # noqa: E402
    ZonePlan,
    estimate_text_overflow,
    find_unrendered_keys,
)

# ---------------------------------------------------------------------------
# Constants & Fallback Defaults
# ---------------------------------------------------------------------------

FALLBACK_PALETTE: dict[str, str] = {
    "background": "#FFFFFF",
    "surface": "#F5F6F7",
    "divider_bg": "#F3F5F7",
    "text": "#25282A",
    "text_sub": "#4A5056",
    "accent": "#9B1C1C",
    "accent_graphic": "#9B1C1C",
    "dark_primary": "#1B2A4A",
    "muted": "#5B6068",
    "border": "#D4D8DA",
    "border_strong": "#25282A",
}

DEFAULT_CUD: dict[str, str] = {
    "ok": "#0072B2",
    "good_alt": "#009E73",
    "warn": "#E69F00",
    "critical": "#D55E00",
    "sky": "#56B4E9",
    "purple": "#CC79A7",
    "black": "#000000",
}

EMU_PER_INCH = 914400.0
BOLD_MARKDOWN_RE = re.compile(r"\*\*(.+?)\*\*")
MANUAL_BULLET_RE = re.compile(r"^\s*(?:•|・|▪|●|◦|\*|-)\s+")
ISO_DATE_RE = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$")
LABEL_BULLET_RE = re.compile(r"^\s*\*\*([^:*：]+?)[：:]\*\*\s*(.+)$")
NUMERIC_UNIT_SPLIT_RE = re.compile(r"^([+\-−▲△±]?[\d,.]+\+?)\s*(.*)$")
NUMERIC_CELL_RE = re.compile(
    r"^[+\-−▲△±]?[\d,]+(?:\.\d+)?\+?(?:\s*(?:%|pt|円|万円|億円|千円|ms|秒|分|時間|件|名|社|人|倍|ヶ月|か月|週|日|営業日|年以上|年|JPY|USD))?"
    r"(?:\s*[（(][+\-−▲△±]?[\d,.]+(?:%|pt|円|万円|ms|分)?[)）])?$"
)
CENTER_BADGE_TOKENS = {
    "◎", "○", "◯", "△", "×", "✕", "高", "中", "低",
    "順調", "注意", "遅延", "済", "完了", "未着手", "進行中", "—", "-",
}
RECOMMEND_KEYWORDS = ("推奨", "提案", "採用", "Hybrid", "◎")


# ---------------------------------------------------------------------------
# Color, Contrast & Theme Resolution
# ---------------------------------------------------------------------------

def _clean_hex(hex_color: str, fallback: str = "#25282A") -> str:
    if not hex_color or not isinstance(hex_color, str):
        return fallback
    h = hex_color.strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6 or not all(c in "0123456789abcdefABCDEF" for c in h):
        return fallback
    return f"#{h.upper()}"


def _hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    h = _clean_hex(hex_color).lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _rgb(hex_color: str) -> RGBColor:
    r, g, b = _hex_to_rgb_tuple(hex_color)
    return RGBColor(r, g, b)


def _blend_hex(hex_a: str, hex_b: str, weight_a: float) -> str:
    ra, ga, ba = _hex_to_rgb_tuple(hex_a)
    rb, gb, bb = _hex_to_rgb_tuple(hex_b)
    w = max(0.0, min(1.0, weight_a))
    return f"#{int(round(ra * w + rb * (1 - w))):02X}{int(round(ga * w + gb * (1 - w))):02X}{int(round(ba * w + bb * (1 - w))):02X}"


def _rel_luminance(hex_color: str) -> float:
    def _c(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4
    r, g, b = _hex_to_rgb_tuple(hex_color)
    return 0.2126 * _c(r) + 0.7152 * _c(g) + 0.0722 * _c(b)


def _contrast_ratio(hex1: str, hex2: str) -> float:
    l1, l2 = _rel_luminance(hex1), _rel_luminance(hex2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _best_text_on(bg_hex: str, dark: str = "#25282A", light: str = "#FFFFFF") -> str:
    return light if _contrast_ratio(bg_hex, light) >= _contrast_ratio(bg_hex, dark) else dark


def _ensure_readable_on_white(hex_color: str, min_ratio: float = 4.5) -> str:
    """Darken an overly bright brand color slightly for text on #FFFFFF to guarantee WCAG AA."""
    c = _clean_hex(hex_color)
    if _contrast_ratio(c, "#FFFFFF") >= min_ratio:
        return c
    for step in range(1, 16):
        cand = _blend_hex("#0A192F", c, step * 0.05)
        if _contrast_ratio(cand, "#FFFFFF") >= min_ratio:
            return cand
    return "#1A365D"


def _resolve_existing_path(raw_path: str | None) -> str | None:
    if not raw_path:
        return None
    p = Path(str(raw_path))
    if p.exists():
        return str(p)
    if not p.is_absolute() and (_REPO_ROOT / p).exists():
        return str(_REPO_ROOT / p)
    return None


def _load_template_profile(brand: dict[str, Any]) -> dict[str, Any]:
    raw_prof = brand.get("template_profile")
    if isinstance(raw_prof, dict):
        return raw_prof
    if isinstance(raw_prof, str) and raw_prof.strip():
        resolved = _resolve_existing_path(raw_prof.strip())
        if resolved:
            try:
                data = json.loads(Path(resolved).read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data
            except Exception:
                return {}

    # Auto-extract on the fly when user directly supplies template_pptx or template_source (.pdf/.potx/.png)
    direct_src = brand.get("template_pptx") or brand.get("template_source")
    resolved_src = _resolve_existing_path(str(direct_src)) if direct_src else None
    et_path = _SCRIPTS / "extract_template.py"
    if resolved_src and et_path.exists():
        try:
            et_spec = importlib.util.spec_from_file_location("slide_extract_template", et_path)
            if et_spec and et_spec.loader:
                et_mod = importlib.util.module_from_spec(et_spec)
                et_spec.loader.exec_module(et_mod)
                req_mode = str(brand.get("template_mode") or "hybrid").strip().lower()
                if req_mode not in ("exact", "hybrid", "tokens_only"):
                    req_mode = "hybrid"
                return et_mod.extract_template(
                    resolved_src,
                    mode=req_mode,
                    out_dir=_REPO_ROOT / ".anti-slop" / "template_assets",
                )
        except Exception:
            return {}
    return {}


def _resolve_theme(spec: dict[str, Any], style: dict[str, Any]) -> dict[str, Any]:
    brand = spec.get("brand") or {}
    tpl_prof = _load_template_profile(brand)
    tpl_mode = str(brand.get("template_mode") or tpl_prof.get("effective_mode") or "").strip().lower()
    if not tpl_mode:
        tpl_mode = "hybrid" if (brand.get("template_pptx") or brand.get("backgrounds") or tpl_prof) else "none"

    pal = FALLBACK_PALETTE.copy()
    pal.update({k: _clean_hex(v) for k, v in (style.get("palette") or {}).items() if isinstance(v, str)})

    # Optional brand_kit_path (e.g. skills/slide-slop/brands/kaopiz.yaml)
    kit_logo_path: str | None = None
    kit_path_raw = brand.get("brand_kit_path")
    if kit_path_raw:
        kp = Path(kit_path_raw)
        if not kp.is_absolute():
            kp = _REPO_ROOT / kp
        if kp.exists():
            kit = yaml.safe_load(kp.read_text(encoding="utf-8")) or {}
            kit_pal = kit.get("palette") or {}
            for k in ("background", "surface", "text", "accent", "muted", "border"):
                if isinstance(kit_pal.get(k), str):
                    pal[k] = _clean_hex(kit_pal[k], pal[k])
            if isinstance(kit_pal.get("blue_accent"), str):
                pal["accent_graphic"] = _clean_hex(kit_pal["blue_accent"], pal["accent"])
            if isinstance(kit_pal.get("bg_dark"), str):
                pal["dark_primary"] = _clean_hex(kit_pal["bg_dark"], pal["dark_primary"])
            if isinstance(kit.get("brand_primary"), str) and not kit_pal.get("accent"):
                pal["accent"] = _clean_hex(kit["brand_primary"], pal["accent"])
            raw_kit_logo = kit.get("logo_path_light_bg") or kit.get("logo_mono_path")
            if raw_kit_logo:
                lp = Path(raw_kit_logo)
                if not lp.is_absolute():
                    lp = _REPO_ROOT / lp
                if lp.exists():
                    kit_logo_path = str(lp)

    brand_pal = brand.get("palette") or {}
    if not kit_path_raw:
        for k, v in brand_pal.items():
            if isinstance(v, str) and k in pal:
                pal[k] = _clean_hex(v, pal[k])

    # Apply template_profile palette first, then explicit spec.brand.palette_override on top (user wins)
    merged_override: dict[str, Any] = {}
    if isinstance(tpl_prof.get("palette_override"), dict):
        merged_override.update(tpl_prof["palette_override"])
    if isinstance(brand.get("palette_override"), dict):
        merged_override.update(brand["palette_override"])

    if merged_override:
        if merged_override.get("primary") and not merged_override.get("accent"):
            pal["accent"] = _clean_hex(merged_override["primary"], pal["accent"])
            pal["accent_graphic"] = _clean_hex(merged_override["primary"], pal["accent_graphic"])
        for k, v in merged_override.items():
            if isinstance(v, str) and (k in pal or k == "accent_secondary"):
                pal[k] = _clean_hex(v, pal.get(k, pal["accent"]))
        if merged_override.get("accent") and not merged_override.get("accent_graphic"):
            pal["accent_graphic"] = pal["accent"]
        if not merged_override.get("dark_primary") and (merged_override.get("accent") or merged_override.get("primary")):
            pal["dark_primary"] = _blend_hex("#0B1626", pal["accent"], 0.62)

    pal.setdefault("accent_secondary", "")

    if pal["accent_graphic"] == FALLBACK_PALETTE["accent_graphic"] and pal["accent"] != FALLBACK_PALETTE["accent"]:
        pal["accent_graphic"] = pal["accent"]

    # Guarantee WCAG AA text accent on white while preserving vivid brand color for circles/bars
    pal["accent_text"] = _ensure_readable_on_white(pal["accent"], min_ratio=4.5)
    pal["accent_soft"] = _blend_hex(pal["accent_graphic"], pal["background"], 0.08)
    pal["accent_tint"] = _blend_hex(pal["accent_graphic"], pal["background"], 0.14)
    pal["header_bg"] = "#F2F4F6"

    cud = DEFAULT_CUD.copy()
    for k, v in (style.get("cud_palette") or {}).items():
        if isinstance(v, str):
            cud[k] = _clean_hex(v, cud.get(k, "#0072B2"))

    lay_defaults = style.get("layout_defaults") or {}
    lay = dict(brand.get("layout") or {})
    margins = lay_defaults.get("margins") or {}

    min_pt = float(max(11, int(brand.get("min_font_pt") or style.get("min_font_pt") or 11)))
    ea_font = brand.get("font_override") or style.get("font_family") or "BIZ UDPGothic"
    latin_font = style.get("latin_font") or "Arial"
    spec_lang = str(spec.get("language") or "").strip().lower()
    lang_map = {"vi": "vi-VN", "en": "en-US", "ja": "ja-JP"}
    lang_tag = lang_map.get(spec_lang) or style.get("language_tag") or "ja-JP"

    raw_logo = brand.get("logo_path") or tpl_prof.get("logo_path") or kit_logo_path
    resolved_logo = _resolve_existing_path(str(raw_logo)) if raw_logo else None
    raw_cover_img = brand.get("cover_image") or tpl_prof.get("cover_image")
    resolved_cover_img = _resolve_existing_path(str(raw_cover_img)) if raw_cover_img else None

    # Resolve master backgrounds (only in exact / hybrid mode; tokens_only stays 100% native!)
    backgrounds: dict[str, Any] = {}
    if tpl_mode in ("exact", "hybrid"):
        if isinstance(tpl_prof.get("backgrounds"), dict):
            backgrounds.update(tpl_prof["backgrounds"])
        if isinstance(brand.get("backgrounds"), dict):
            backgrounds.update(brand["backgrounds"])
        for bg_key in ("cover", "divider", "content", "closing"):
            if backgrounds.get(bg_key):
                resolved_bg = _resolve_existing_path(str(backgrounds[bg_key]))
                backgrounds[bg_key] = resolved_bg or backgrounds[bg_key]

    # Native PPTX master preservation when brand.template_pptx is active in exact / hybrid mode
    has_template_pptx = bool(brand.get("template_pptx")) and tpl_mode in ("exact", "hybrid")
    pptx_master: dict[str, Any] = {
        "enabled": has_template_pptx,
        "layout_map": dict(tpl_prof.get("pptx_layout_map") or {}),
        "safe_zones": dict(tpl_prof.get("safe_zones") or {}),
        "master_has_chrome": bool(tpl_prof.get("master_has_chrome", has_template_pptx)),
        "content_bottom_in": float(tpl_prof.get("content_bottom_in", 0.72)),
        "page_num_color": str(tpl_prof.get("page_num_color") or ""),
        "cover_is_dark": bool(tpl_prof.get("cover_is_dark", False)),
        "divider_is_dark": bool(tpl_prof.get("divider_is_dark", False)),
        "closing_is_dark": bool(tpl_prof.get("closing_is_dark", False)),
    }

    return {
        "palette": pal,
        "cud": cud,
        "font": ea_font,
        "latin_font": latin_font,
        "lang": lang_tag,
        "min_pt": min_pt,
        "x_in": float(lay.get("x_in", margins.get("x_in", 0.60))),
        "top_in": float(lay.get("top_in", margins.get("top_in", 0.36))),
        "footer_in": float(lay.get("footer_in", margins.get("footer_in", 0.42))),
        "title_pt": max(min_pt, float(lay.get("title_pt", lay_defaults.get("title_pt", 24)))),
        "lead_pt": max(min_pt, float(lay_defaults.get("lead_pt", 14))),
        "body_pt": max(min_pt, float(lay.get("body_pt", lay_defaults.get("body_pt", 14)))),
        "table_header_pt": max(min_pt + 1, float(lay_defaults.get("table_header_pt", 13))),
        "table_body_pt": max(min_pt, float(lay_defaults.get("table_body_pt", 12))),
        "footnote_pt": max(min_pt, float(lay_defaults.get("footnote_pt", 11))),
        "footer_pt": max(min_pt, float(lay_defaults.get("footer_pt", 11))),
        "show_header_section": bool(lay_defaults.get("show_header_section", False)),
        "show_footer": bool(lay.get("show_footer", lay_defaults.get("show_footer", True))),
        "show_page_number": bool(brand.get("show_page_number", lay_defaults.get("show_page_number", True))),
        "logo_path": resolved_logo,
        "cover_image": resolved_cover_img,
        "logo_position": brand.get("logo_position") or lay_defaults.get("logo_position") or "bottom_left",
        "logo_height_in": float(brand.get("logo_height_in") or lay_defaults.get("logo_height_in") or 0.30),
        "footer_text": brand.get("footer_text") or "",
        "template_mode": tpl_mode,
        "backgrounds": backgrounds,
        "pptx_master": pptx_master,
    }


# ---------------------------------------------------------------------------
# Theme XML Fix (Eliminate Windows "游ゴシック Light") & Image Auto-Trim
# ---------------------------------------------------------------------------

def _patch_presentation_theme(prs, ea_font: str, latin_font: str) -> None:
    """Fix ppt/theme/theme1.xml majorFont & minorFont so PowerPoint never falls back to 游ゴシック Light."""
    try:
        master = prs.slide_master
        theme_part = None
        for rel in master.part.rels.values():
            if rel.reltype == RT.THEME:
                theme_part = rel.target_part
                break
        if theme_part is None:
            return
        root = etree.fromstring(theme_part.blob)
        for block_tag in ("a:majorFont", "a:minorFont"):
            for blk in root.findall(f".//{qn(block_tag)}"):
                lat = blk.find(qn("a:latin"))
                if lat is not None:
                    lat.set("typeface", latin_font)
                ea = blk.find(qn("a:ea"))
                if ea is not None:
                    ea.set("typeface", ea_font)
                for fnt in blk.findall(qn("a:font")):
                    if fnt.get("script") == "Jpan":
                        fnt.set("typeface", ea_font)
        theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    except Exception:
        pass


def _load_trimmed_image_stream(path: str | Path, trim_alpha: bool = True) -> tuple[io.BytesIO | str, float]:
    """Return (image_stream_or_path, aspect_ratio w/h). Auto-crops transparent padding on PNG logos."""
    p = Path(path)
    try:
        with Image.open(p) as im:
            im_rgba = im.convert("RGBA")
            w, h = im_rgba.size
            if trim_alpha and im.mode in ("RGBA", "LA", "P"):
                alpha = im_rgba.split()[-1]
                bbox = alpha.getbbox()
                if bbox:
                    bw, bh = bbox[2] - bbox[0], bbox[3] - bbox[1]
                    # Trim only when transparent margin eats >12% of width or height
                    if bw > 4 and bh > 4 and (bw < w * 0.88 or bh < h * 0.88):
                        pad = 4
                        crop_box = (
                            max(0, bbox[0] - pad),
                            max(0, bbox[1] - pad),
                            min(w, bbox[2] + pad),
                            min(h, bbox[3] + pad),
                        )
                        cropped = im_rgba.crop(crop_box)
                        buf = io.BytesIO()
                        cropped.save(buf, format="PNG")
                        buf.seek(0)
                        cw, ch = cropped.size
                        return buf, cw / max(1.0, float(ch))
            return str(p), w / max(1.0, float(h))
    except Exception:
        return str(p), 1.0


def _add_cover_cropped_image(slide, left: float, top: float, width: float, height: float, path: str | Path) -> None:
    """Insert an image with exact center-crop (`object-fit: cover`) — preserves original compression when no crop is needed."""
    p = Path(path)
    with Image.open(p) as im:
        iw, ih = im.size
        target_ratio = width / max(0.01, height)
        img_ratio = iw / max(1.0, float(ih))

        # Fast path: aspect ratio already matches target -> pass original file directly (avoids 3-6x PNG bloat)
        if abs(img_ratio - target_ratio) < 0.015:
            slide.shapes.add_picture(str(p), Inches(left), Inches(top), width=Inches(width), height=Inches(height))
            return

        has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
        im_work = im.convert("RGBA") if has_alpha else im.convert("RGB")
        if img_ratio > target_ratio:
            new_w = int(round(ih * target_ratio))
            x0 = max(0, (iw - new_w) // 2)
            cropped = im_work.crop((x0, 0, x0 + new_w, ih))
        else:
            new_h = int(round(iw / target_ratio))
            y0 = max(0, (ih - new_h) // 2)
            cropped = im_work.crop((0, y0, iw, y0 + new_h))

        buf = io.BytesIO()
        if not has_alpha and p.suffix.lower() in (".jpg", ".jpeg"):
            cropped.save(buf, format="JPEG", quality=92, optimize=True)
        else:
            cropped.save(buf, format="PNG", optimize=True)
        buf.seek(0)
        slide.shapes.add_picture(buf, Inches(left), Inches(top), width=Inches(width), height=Inches(height))


# ---------------------------------------------------------------------------
# Japanese Text Capacity & Formatting Helpers
# ---------------------------------------------------------------------------

def _format_jp_date(date_str: str) -> str:
    if not date_str:
        return ""
    s = date_str.strip()
    m = ISO_DATE_RE.match(s)
    if m:
        return f"{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日"
    return s


def _cjk_visual_units(text: str) -> float:
    units = 0.0
    for ch in text:
        units += 1.0 if unicodedata.east_asian_width(ch) in ("F", "W") else 0.54
    return units


def _estimate_lines(text: str, width_in: float, font_pt: float) -> int:
    if not text:
        return 0
    usable_pt = max(24.0, width_in * 72.0 * 0.86)
    units_per_line = max(4.0, usable_pt / max(10.0, font_pt * 1.04))
    return sum(max(1, int(math.ceil(_cjk_visual_units(p) / units_per_line))) for p in text.splitlines())


def _fit_font_pt(
    items: list[str],
    width_in: float,
    height_in: float,
    preferred_pt: float,
    min_pt: float,
    space_after_pt: float = 8.0,
) -> float:
    if not items:
        return max(min_pt, preferred_pt)
    avail_pt = max(24.0, height_in * 72.0 * 0.92)
    pt = max(min_pt, preferred_pt)
    while pt > min_pt + 0.01:
        total_h = 0.0
        for item in items:
            clean = BOLD_MARKDOWN_RE.sub(r"\1", item)
            lines = _estimate_lines(clean, width_in - 0.22, pt)
            total_h += lines * (pt * 1.36) + space_after_pt
        if total_h <= avail_pt:
            return round(pt * 2) / 2.0  # 0.5pt precision steps
        pt = max(min_pt, pt - 0.5)
    return min_pt


def _strip_manual_bullet(text: str) -> str:
    return MANUAL_BULLET_RE.sub("", text).strip()


# ---------------------------------------------------------------------------
# OOXML Low-Level Typography, Kinsoku, Bullets & Single-Layer Borders
# ---------------------------------------------------------------------------

def _set_kinsoku(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("eaLnBrk", "1")
    pPr.set("latinLnBrk", "0")
    pPr.set("hangingPunct", "1")


def _set_run_font(
    run,
    ea_font: str,
    font_pt: float,
    color_hex: str,
    bold: bool = False,
    italic: bool = False,
    min_pt: float = 11.0,
    lang: str = "ja-JP",
    latin_font: str = "Arial",
) -> None:
    pt = max(float(min_pt), float(font_pt))
    run.font.size = Pt(pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color_hex)
    run.font.name = latin_font  # creates <a:latin> in exact ECMA-376 position

    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    rPr.set("altLang", "en-US")
    rPr.set("strike", "noStrike")

    latin = rPr.find(qn("a:latin"))
    if latin is None:
        latin = etree.SubElement(rPr, qn("a:latin"))
    latin.set("typeface", latin_font)

    for tag in ("a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)

    ea = etree.Element(qn("a:ea"))
    ea.set("typeface", ea_font)
    cs = etree.Element(qn("a:cs"))
    cs.set("typeface", ea_font)
    latin.addnext(ea)
    ea.addnext(cs)


def _set_paragraph_no_bullet(paragraph) -> None:
    _set_kinsoku(paragraph)
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buClr", "a:buFont", "a:buChar", "a:buAutoNum", "a:buNone"):
        el = pPr.find(qn(tag))
        if el is not None:
            pPr.remove(el)
    etree.SubElement(pPr, qn("a:buNone"))


def _set_native_bullet(
    paragraph,
    ea_font: str,
    color_hex: str,
    char: str = "・",
    indent_in: float = 0.22,
) -> None:
    _set_kinsoku(paragraph)
    pPr = paragraph._p.get_or_add_pPr()
    emu = int(round(indent_in * EMU_PER_INCH))
    pPr.set("marL", str(emu))
    pPr.set("indent", str(-emu))

    for tag in ("a:buClr", "a:buFont", "a:buChar", "a:buAutoNum", "a:buNone"):
        el = pPr.find(qn(tag))
        if el is not None:
            pPr.remove(el)

    bu_clr = etree.SubElement(pPr, qn("a:buClr"))
    srgb = etree.SubElement(bu_clr, qn("a:srgbClr"))
    srgb.set("val", _clean_hex(color_hex).lstrip("#"))

    bu_font = etree.SubElement(pPr, qn("a:buFont"))
    bu_font.set("typeface", ea_font)

    bu_char = etree.SubElement(pPr, qn("a:buChar"))
    bu_char.set("char", char)


def _configure_tf(
    tf,
    margin_l: float = 0.04,
    margin_r: float = 0.04,
    margin_t: float = 0.02,
    margin_b: float = 0.02,
    anchor: str = "top",
) -> None:
    tf.word_wrap = True
    tf.margin_left = Inches(margin_l)
    tf.margin_right = Inches(margin_r)
    tf.margin_top = Inches(margin_t)
    tf.margin_bottom = Inches(margin_b)
    tf.vertical_anchor = {
        "top": MSO_ANCHOR.TOP,
        "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }.get(anchor, MSO_ANCHOR.TOP)


def _append_rich_runs(
    paragraph,
    text: str,
    theme: dict[str, Any],
    font_pt: float,
    color_hex: str,
    base_bold: bool = False,
) -> None:
    cursor = 0
    for m in BOLD_MARKDOWN_RE.finditer(text):
        if m.start() > cursor:
            r = paragraph.add_run()
            r.text = text[cursor:m.start()]
            _set_run_font(r, theme["font"], font_pt, color_hex, bold=base_bold, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])
        rb = paragraph.add_run()
        rb.text = m.group(1)
        _set_run_font(rb, theme["font"], font_pt, color_hex, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])
        cursor = m.end()
    if cursor < len(text) or not text:
        r = paragraph.add_run()
        r.text = text[cursor:] if text else ""
        _set_run_font(r, theme["font"], font_pt, color_hex, bold=base_bold, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])


def _add_jp_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    theme: dict[str, Any],
    font_pt: float,
    color_hex: str,
    bold: bool = False,
    align: str = "left",
    anchor: str = "top",
    line_spacing: float = 1.22,
    space_after_pt: float = 3.0,
    margin_l: float = 0.03,
    margin_r: float = 0.03,
    margin_t: float = 0.02,
    margin_b: float = 0.02,
):
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    _configure_tf(tf, margin_l=margin_l, margin_r=margin_r, margin_t=margin_t, margin_b=margin_b, anchor=anchor)
    lines = text.splitlines() if text else [""]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align_map.get(align, PP_ALIGN.LEFT)
        p.line_spacing = line_spacing
        if idx < len(lines) - 1:
            p.space_after = Pt(space_after_pt)
        _set_paragraph_no_bullet(p)
        _append_rich_runs(p, line, theme, font_pt, color_hex, base_bold=bold)
    return box


def _strip_shape_shadow(shp) -> None:
    """Eliminate PowerPoint's default <a:effectRef idx='2'> drop shadow on native add_shape() objects."""
    try:
        shp.shadow.inherit = False
        sp = shp._element
        style_el = sp.find(qn("p:style"))
        if style_el is not None:
            eff_ref = style_el.find(qn("a:effectRef"))
            if eff_ref is not None:
                eff_ref.set("idx", "0")
        spPr = sp.find(qn("p:spPr"))
        if spPr is not None and spPr.find(qn("a:effectLst")) is None:
            etree.SubElement(spPr, qn("a:effectLst"))
    except Exception:
        pass


def _add_hline(slide, left: float, top: float, width: float, color_hex: str, thickness_in: float = 0.014) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(thickness_in))
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(color_hex)
    bar.line.fill.background()
    _strip_shape_shadow(bar)


def _add_vline(slide, left: float, top: float, height: float, color_hex: str, thickness_in: float = 0.012) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(thickness_in), Inches(height))
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(color_hex)
    bar.line.fill.background()
    _strip_shape_shadow(bar)


def _add_flat_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str | None = None,
    border_hex: str | None = None,
    border_pt: float = 1.0,
    rounded: bool = False,
):
    shape_kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_kind, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        shp.adjustments[0] = 0.025  # crisp subtle 0.10in corporate corner radius (never pill-like)
    if fill_hex:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill_hex)
    else:
        shp.fill.background()
    if border_hex:
        shp.line.color.rgb = _rgb(border_hex)
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    _strip_shape_shadow(shp)
    return shp


def _add_block_heading(
    slide,
    left: float,
    top: float,
    width: float,
    heading: str,
    theme: dict[str, Any],
    font_pt: float = 14.0,
    color_hex: str | None = None,
) -> float:
    """Clean human Japanese sub-heading (bold charcoal/accent text without repetitive ■ spam)."""
    pal = theme["palette"]
    clean = heading.lstrip("■▪ ").strip()
    _add_jp_textbox(
        slide, left, top, width, 0.34,
        clean, theme, font_pt, color_hex or pal["text"], bold=True,
        margin_l=0.0, margin_t=0.0, margin_b=0.0
    )
    return top + 0.34


def _add_jp_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    bullets: list[str],
    theme: dict[str, Any],
    font_pt: float | None = None,
    color_hex: str | None = None,
    space_after_pt: float = 8.0,
    line_spacing: float = 1.24,
) -> None:
    if not bullets:
        return
    pal = theme["palette"]
    ink = color_hex or pal["text"]
    cleaned = [_strip_manual_bullet(str(b)) for b in bullets if str(b).strip()]
    if not cleaned:
        return

    chosen_pt = _fit_font_pt(cleaned, width, height, font_pt or theme["body_pt"], theme["min_pt"], space_after_pt=space_after_pt)
    # Prevent 1-character orphan wrap (`1文字改行`) on short trailing tails by nudging font down 0.5pt if safe
    if chosen_pt > theme["min_pt"] + 0.49:
        inner_w = max(1.0, width - 0.22)
        usable_pt = max(24.0, inner_w * 72.0 * 0.86)
        units_per_line = max(4.0, usable_pt / max(10.0, chosen_pt * 1.04))
        has_orphan_tail = False
        for item in cleaned:
            plain = BOLD_MARKDOWN_RE.sub(r"\1", item)
            u = _cjk_visual_units(plain)
            if u > units_per_line:
                rem = u % units_per_line
                if 0.01 < rem <= 1.8:
                    has_orphan_tail = True
                    break
        if has_orphan_tail:
            chosen_pt = max(theme["min_pt"], round((chosen_pt - 0.5) * 2) / 2.0)
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    _configure_tf(tf, margin_l=0.02, margin_r=0.04, margin_t=0.02, margin_b=0.02, anchor="top")

    single_item = len(cleaned) == 1
    for idx, item in enumerate(cleaned):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after_pt if idx < len(cleaned) - 1 else 0)
        if item.startswith("■"):
            _set_paragraph_no_bullet(p)
            _append_rich_runs(p, item.lstrip("■ ").strip(), theme, chosen_pt, pal["accent_text"], base_bold=True)
        elif single_item:
            # Authentic JP slide rule: no bullet symbol for a single standalone statement
            _set_paragraph_no_bullet(p)
            _append_rich_runs(p, item, theme, chosen_pt, ink, base_bold=False)
        else:
            _set_native_bullet(p, theme["font"], pal["accent_text"], char="・", indent_in=0.22)
            _append_rich_runs(p, item, theme, chosen_pt, ink, base_bold=False)


def _set_cell_borders(
    cell,
    top: tuple[str, float] | None = None,
    bottom: tuple[str, float] | None = None,
    left: tuple[str, float] | None = None,
    right: tuple[str, float] | None = None,
) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)

    def _mk(tag: str, spec: tuple[str, float] | None):
        ln = etree.Element(qn(tag))
        if spec is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            color_hex, pt_w = spec
            ln.set("w", str(int(round(pt_w * 12700))))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            srgb = etree.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", _clean_hex(color_hex).lstrip("#"))
            prst = etree.SubElement(ln, qn("a:prstDash"))
            prst.set("val", "solid")
        return ln

    for tag, spec in (("a:lnB", bottom), ("a:lnT", top), ("a:lnR", right), ("a:lnL", left)):
        tcPr.insert(0, _mk(tag, spec))


def _add_image_aspect_safe(
    slide,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    img_info: dict[str, Any],
    theme: dict[str, Any],
    center: bool = True,
) -> None:
    pal = theme["palette"]
    path = img_info.get("path", "")
    caption = img_info.get("caption", "")
    fit_mode = (img_info.get("fit") or "contain").lower()
    cap_h = 0.28 if caption else 0.0
    avail_h = max(0.5, max_h - cap_h)

    if path and Path(path).exists():
        if fit_mode == "cover":
            _add_cover_cropped_image(slide, left, top, max_w, avail_h, path)
        else:
            p_obj = Path(path)
            is_logo_asset = bool(img_info.get("is_logo")) or ("logo" in p_obj.stem.lower())
            eff_max_w = max_w * 0.74 if is_logo_asset else max_w
            eff_max_h = avail_h * 0.52 if is_logo_asset else avail_h
            stream, _ = _load_trimmed_image_stream(path, trim_alpha=is_logo_asset)
            pic = slide.shapes.add_picture(stream, Inches(left), Inches(top), height=Inches(eff_max_h))
            if pic.width > Inches(eff_max_w):
                ratio = Inches(eff_max_w) / float(pic.width)
                pic.width = int(round(pic.width * ratio))
                pic.height = int(round(pic.height * ratio))
            if center:
                pic.left = int(round(Inches(left) + (Inches(max_w) - pic.width) / 2.0))
                pic.top = int(round(Inches(top) + (Inches(avail_h) - pic.height) / 2.0))
    else:
        _add_flat_rect(slide, left, top, max_w, avail_h, fill_hex=pal["surface"], border_hex=pal["border"], border_pt=0.75)
        label = caption or (Path(path).name if path else "画像エリア")
        _add_jp_textbox(
            slide, left + 0.12, top + avail_h / 2 - 0.22, max_w - 0.24, 0.44,
            f"【図版・写真】{label}", theme, theme["min_pt"], pal["muted"], align="center", anchor="middle"
        )

    if caption:
        _add_jp_textbox(slide, left, top + avail_h + 0.04, max_w, cap_h, caption, theme, theme["min_pt"], pal["muted"], align="center")


# ---------------------------------------------------------------------------
# Logo Placement & Human-Grade 1-Tier Header / Minimal Footer
# ---------------------------------------------------------------------------

def _draw_trimmed_logo(
    slide,
    logo_path: str | Path,
    left: float,
    top: float,
    target_h: float,
    max_w: float = 2.4,
) -> tuple[float, float]:
    """Draw auto-trimmed PNG logo at exact visual height and return (width_in, height_in)."""
    stream, _ = _load_trimmed_image_stream(logo_path, trim_alpha=True)
    pic = slide.shapes.add_picture(stream, Inches(left), Inches(top), height=Inches(target_h))
    if pic.width > Inches(max_w):
        ratio = Inches(max_w) / float(pic.width)
        pic.width = int(round(pic.width * ratio))
        pic.height = int(round(pic.height * ratio))
    return pic.width / EMU_PER_INCH, pic.height / EMU_PER_INCH


def _draw_logo_in_slot(slide, prs, theme: dict[str, Any], is_cover: bool = False) -> tuple[float, str]:
    """Place trimmed logo in its configured corner; returns (width_in_reserved, position)."""
    logo_path = theme.get("logo_path")
    pos = theme.get("logo_position", "bottom_left")
    if pos == "hidden" or not logo_path or not Path(logo_path).exists():
        return 0.0, "hidden"

    x_in = theme["x_in"]
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    raw_h = float(theme["logo_height_in"])
    target_h = min(0.50, max(0.32, raw_h)) if is_cover else min(0.36, max(0.24, raw_h))
    max_w = 2.0 if is_cover else 1.55

    stream, ratio = _load_trimmed_image_stream(logo_path, trim_alpha=True)
    actual_h = target_h
    actual_w = actual_h * ratio
    if actual_w > max_w:
        actual_w = max_w
        actual_h = actual_w / max(0.2, ratio)

    if pos == "top_right":
        lx, ly = w_in - x_in - actual_w, max(0.26, theme["top_in"] - 0.02)
    elif pos == "top_left":
        lx, ly = x_in, max(0.26, theme["top_in"] - 0.02)
    elif pos == "bottom_right":
        lx, ly = w_in - x_in - actual_w - 0.55, h_in - actual_h - 0.16
    else:  # bottom_left (clean corporate footer default)
        lx, ly = x_in, h_in - actual_h - 0.15

    slide.shapes.add_picture(stream, Inches(lx), Inches(ly), width=Inches(actual_w), height=Inches(actual_h))
    return actual_w + 0.22, pos


def _add_full_bleed_bg(slide, prs, bg_path: str | None) -> bool:
    """Place an official corporate/university master background image full-bleed at z-order 0."""
    resolved = _resolve_existing_path(bg_path)
    if not resolved:
        return False
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    _add_cover_cropped_image(slide, 0.0, 0.0, w_in, h_in, resolved)
    return True


def _draw_content_frame(
    slide,
    prs,
    sl: dict[str, Any],
    meta: dict[str, Any],
    theme: dict[str, Any],
    total_slides: int,
) -> dict[str, float]:
    """Human-grade editorial frame: ZERO top-edge stripe, 1-tier fixed title, crisp single hairline, minimal footer."""
    pal = theme["palette"]
    x_in = theme["x_in"]
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    usable_w = w_in - 2.0 * x_in

    bgs = theme.get("backgrounds") or {}
    pm = theme.get("pptx_master") or {}
    has_content_bg = _add_full_bleed_bg(slide, prs, bgs.get("content"))
    has_pptx_chrome = bool(pm.get("enabled") and pm.get("master_has_chrome"))
    has_template_chrome = has_content_bg or has_pptx_chrome
    hide_auto_footer = bool(bgs.get("hide_auto_footer", has_content_bg)) or has_pptx_chrome

    if has_template_chrome and hide_auto_footer:
        logo_reserve, logo_pos = 0.0, "hidden"
    else:
        logo_reserve, logo_pos = _draw_logo_in_slot(slide, prs, theme, is_cover=False)

    # Fixed 1-tier Title at exact same position on EVERY content slide (no tiny red eyebrow!)
    title_x = x_in + (logo_reserve if logo_pos == "top_left" else 0.0)
    title_w = usable_w - (logo_reserve if logo_pos in ("top_left", "top_right") else 0.0)
    raw_title = (sl.get("title") or "").strip()

    title_pt = theme["title_pt"]
    if _cjk_visual_units(raw_title) > (title_w * 72.0 * 0.94) / max(14.0, title_pt):
        title_pt = max(19.5, title_pt - 2.5)
    # Tight 1-line vs 2-line title estimation (respect explicit \n line breaks!)
    t_units_per_line = max(6.0, (title_w * 72.0 * 0.96) / max(12.0, title_pt * 1.02))
    title_lines = max(len(raw_title.splitlines()), 1 if _cjk_visual_units(raw_title) <= t_units_per_line else 2)
    title_h = 0.48 if title_lines == 1 else (0.86 if title_lines == 2 else 1.22)

    c_safe = (pm.get("safe_zones") or {}).get("content") if has_pptx_chrome else None
    y_title = max(theme["top_in"], float(c_safe[1])) if isinstance(c_safe, list) and len(c_safe) == 4 else theme["top_in"]
    _add_jp_textbox(
        slide, title_x, y_title, title_w, title_h,
        raw_title, theme, title_pt, pal["text"], bold=True,
        line_spacing=1.15, margin_l=0.0, margin_t=0.0, margin_b=0.0
    )

    # ONE single clean hairline directly beneath header (zero two-tone AI progress bar!)
    y_rule = y_title + title_h + 0.08
    _add_hline(slide, x_in, y_rule, usable_w, pal["border_strong"], thickness_in=0.012)

    # Optional concise Lead Message (readable medium-dark gray #4A5056)
    lead = (sl.get("lead_message") or sl.get("subtitle") or "").strip()
    if lead:
        lead_lines = min(2, max(1, _estimate_lines(lead, usable_w, theme["lead_pt"])))
        lead_h = 0.30 if lead_lines == 1 else 0.54
        _add_jp_textbox(
            slide, x_in, y_rule + 0.10, usable_w, lead_h,
            lead, theme, theme["lead_pt"], pal["text_sub"],
            line_spacing=1.24, margin_l=0.0, margin_t=0.0, margin_b=0.0
        )
        body_top = y_rule + 0.10 + lead_h + 0.30
    else:
        body_top = y_rule + 0.28

    # Clean minimal Footer & Footnote (※ / 出典) — respects template bottom wave/master clearance
    if has_content_bg:
        footer_y = h_in - float(bgs.get("content_bottom_in", 1.38))
        cite_right_res = float(bgs.get("citation_right_reserve_in", 2.60))
    elif has_pptx_chrome:
        footer_y = h_in - float(pm.get("content_bottom_in", 0.80))
        cite_right_res = 1.40
    else:
        footer_y = h_in - 0.44
        cite_right_res = 0.80
    cite_w = max(4.0, usable_w - cite_right_res)

    citation = (sl.get("source_citation") or sl.get("footnote") or "").strip()
    if citation:
        if not citation.startswith(("※", "出典", "注", "Nguồn", "nguồn", "Source", "source")):
            lang_code = str(theme.get("lang") or "ja-JP").lower()
            if lang_code.startswith("vi"):
                citation = f"Nguồn: {citation}"
            elif lang_code.startswith("en"):
                citation = f"Source: {citation}"
            else:
                citation = f"出典：{citation}"
        note_lines = min(2, max(1, _estimate_lines(citation, cite_w, theme["footnote_pt"])))
        note_h = 0.24 if note_lines == 1 else 0.42
        note_y = (footer_y + 0.04) if has_content_bg else (footer_y - note_h - 0.06)
        _add_jp_textbox(
            slide, x_in, note_y, cite_w, note_h,
            citation, theme, theme["footnote_pt"], pal["muted"],
            line_spacing=1.14, margin_l=0.0, margin_t=0.0, margin_b=0.0
        )
        body_bottom = (footer_y - 0.14) if has_content_bg else (note_y - 0.24)
    else:
        body_bottom = (footer_y - 0.06) if has_content_bg else (footer_y - 0.22)

    if theme["show_footer"]:
        if not (has_template_chrome and hide_auto_footer):
            org = (meta.get("organization") or "").strip()
            conf = (meta.get("confidential_label") or "").strip()
            left_parts = [p for p in ([f"© {org}" if org else theme["footer_text"], conf]) if p]
            left_txt = "  ｜  ".join(left_parts) if left_parts else ""
            left_x = x_in + (logo_reserve if logo_pos == "bottom_left" else 0.0)
            if left_txt:
                _add_jp_textbox(
                    slide, left_x, footer_y + 0.04, usable_w - 1.4 - (logo_reserve if logo_pos == "bottom_left" else 0.0), 0.28,
                    left_txt, theme, theme["footer_pt"], pal["muted"],
                    margin_l=0.0, margin_t=0.0, margin_b=0.0
                )
        if theme["show_page_number"]:
            if has_content_bg:
                p_align = str(bgs.get("page_num_align") or "left").lower()
                p_y = float(bgs.get("page_num_y_in", h_in - 0.48))
                p_clr = _clean_hex(str(bgs.get("page_num_color") or pal["accent_text"]), pal["accent_text"])
                p_x = x_in if p_align == "left" else (w_in - x_in - 0.70)
                _add_jp_textbox(
                    slide, p_x, p_y, 0.80, 0.28,
                    str(sl["index"]), theme, theme["footer_pt"], p_clr, bold=True,
                    align=p_align, margin_l=0.0, margin_r=0.0, margin_t=0.0, margin_b=0.0
                )
            else:
                # Real Japanese decks use clean single page number "3", NOT "Page 3 / 8"
                p_y = (h_in - 0.40) if has_pptx_chrome else (footer_y + 0.04)
                p_clr = _clean_hex(pm.get("page_num_color") or pal["muted"], pal["muted"]) if has_pptx_chrome else pal["muted"]
                _add_jp_textbox(
                    slide, w_in - x_in - 0.70, p_y, 0.70, 0.28,
                    str(sl["index"]), theme, theme["footer_pt"], p_clr,
                    align="right", margin_r=0.0, margin_t=0.0, margin_b=0.0
                )

    return {
        "x": x_in,
        "w": usable_w,
        "top": body_top,
        "bottom": body_bottom,
        "h": max(1.6, body_bottom - body_top),
        "slide_w": w_in,
        "slide_h": h_in,
    }


# ---------------------------------------------------------------------------
# Tables & Axis-Free Modern Consulting Native Charts
# ---------------------------------------------------------------------------

def _compute_col_widths(headers: list[str], rows: list[list[Any]], total_w: float) -> list[float]:
    n_cols = len(headers) if headers else (len(rows[0]) if rows else 1)
    weights: list[float] = []
    for c in range(n_cols):
        h_u = _cjk_visual_units(str(headers[c])) * 1.28 if c < len(headers) else 4.0
        col_vals = [str(r[c]) if c < len(r) else "" for r in rows]
        max_cell_u = max((_cjk_visual_units(v) for v in col_vals), default=4.0)
        if all((v.strip() in CENTER_BADGE_TOKENS or _cjk_visual_units(v.strip()) <= 3.5) for v in col_vals if v.strip()):
            w_score = max(h_u + 1.8, 5.4)
        elif c == 0:
            w_score = max(h_u + 2.2, min(max_cell_u * 1.15, 22.0) + 1.8)
        else:
            w_score = max(h_u + 1.8, min(max_cell_u * 0.92, 26.0) + 1.4)
        weights.append(w_score)
    total_score = sum(weights) or 1.0
    widths = [total_w * (w / total_score) for w in weights]
    min_col = min(0.75, total_w / max(1, n_cols))
    widths = [max(min_col, w) for w in widths]
    scale = total_w / sum(widths)
    return [w * scale for w in widths]


def _classify_cell_style(text: str, cud: dict[str, str], default_ink: str) -> tuple[str, str, bool]:
    t = text.strip()
    if not t or t in ("—", "-"):
        return "center", "#5B6068", False
    if t in ("◎", "順調", "完了", "済"):
        return "center", cud["ok"], True
    if t in ("○", "◯"):
        return "center", cud["good_alt"], True
    if t in ("△", "注意", "中", "進行中"):
        return "center", cud["warn"], True
    if t in ("×", "✕", "遅延", "高"):
        return "center", cud["critical"], True
    if t in ("低", "未着手"):
        return "center", "#5B6068", False
    if NUMERIC_CELL_RE.match(t):
        return "right", default_ink, False
    return "left", default_ink, False


def _add_jp_table(
    slide,
    left: float,
    top: float,
    width: float,
    max_height: float,
    table_data: dict[str, Any],
    theme: dict[str, Any],
    highlight_row: int | None = None,
    highlight_col: int | None = None,
    borderless_profile: bool = False,
) -> float:
    """Clean horizontal-only Japanese corporate native table.

    - `borderless_profile=True` (clean corporate 会社概要): omits `項目|内容` header row
      and renders crisp brand-colored horizontal rules directly on pure white.
    - `highlight_col` (decision matrix style): solid brand header + subtle column tint.
    """
    headers = [str(h) for h in (table_data.get("headers") or table_data.get("columns") or [])]
    rows = table_data.get("rows") or table_data.get("data") or table_data.get("items") or []
    if not rows and not headers:
        return 0.0

    pal = theme["palette"]
    cud = theme["cud"]

    # Borderless 2-column profile table omits generic "項目 / 内容" header bar
    show_header = bool(headers) and not borderless_profile
    n_cols = len(headers) if headers else len(rows[0])
    n_rows = len(rows) + (1 if show_header else 0)

    if highlight_col is None and "highlight_col" in table_data:
        highlight_col = table_data.get("highlight_col")
    if highlight_row is None and "highlight_row" in table_data:
        highlight_row = table_data.get("highlight_row")
    if highlight_row is None and highlight_col is None and not borderless_profile:
        for r_i, row in enumerate(rows):
            if any(k in " ".join(str(v) for v in row) for k in RECOMMEND_KEYWORDS):
                highlight_row = r_i
                break

    if borderless_profile and n_cols == 2:
        col_widths = [width * 0.25, width * 0.75]
    else:
        col_widths = _compute_col_widths(headers if show_header else [""] * n_cols, rows, width)

    body_pt = max(theme["min_pt"], 13.0 if borderless_profile else theme["table_body_pt"])
    header_pt = max(body_pt + 0.5, theme["table_header_pt"])
    if n_cols >= 6:
        body_pt = max(theme["min_pt"], 11.5)
        header_pt = max(theme["min_pt"] + 1.0, 12.0)

    header_h = 0.44 if show_header else 0.0
    row_heights: list[float] = []
    for row in rows:
        max_lines = 1
        for c_i in range(n_cols):
            val = str(row[c_i]) if c_i < len(row) else "—"
            max_lines = max(max_lines, _estimate_lines(val, max(0.55, col_widths[c_i] - 0.12), body_pt))
        row_heights.append(max(0.44, max_lines * (body_pt * 1.42 / 72.0) + 0.16))

    if borderless_profile and row_heights:
        # Uniform crisp row rhythm for 会社概要 tables (avoids uneven tall/short row jumps)
        uniform_rh = min(0.74, max(0.50, max(row_heights)))
        if uniform_rh * len(row_heights) > max_height:
            uniform_rh = max(0.36, max_height / len(row_heights))
        row_heights = [uniform_rh] * len(row_heights)
        total_est_h = header_h + sum(row_heights)
    else:
        total_est_h = header_h + sum(row_heights)
        if row_heights and total_est_h < max_height * 0.76:
            target_rows_h = min(max_height - header_h, len(row_heights) * 0.64)
            if target_rows_h > sum(row_heights):
                grow = target_rows_h / sum(row_heights)
                row_heights = [min(0.84, rh * grow) for rh in row_heights]
                total_est_h = header_h + sum(row_heights)
        elif total_est_h > max_height and row_heights:
            avail_h = max(0.8, max_height - header_h)
            ratio = avail_h / sum(row_heights)
            row_heights = [max(0.32, rh * ratio) for rh in row_heights]
            total_est_h = header_h + sum(row_heights)

    # Uniform column alignment consistency
    col_align_override: list[str | None] = []
    for c_i in range(n_cols):
        if borderless_profile:
            col_align_override.append("left")
            continue
        col_aligns = []
        for row in rows:
            rv = str(row[c_i]).strip() if c_i < len(row) and row[c_i] is not None else ""
            if rv and rv not in ("—", "-"):
                a, _, _ = _classify_cell_style(rv, cud, pal["text"])
                col_aligns.append(a)
        if col_aligns and all(a == "right" for a in col_aligns):
            col_align_override.append("right")
        elif col_aligns and all(a == "center" for a in col_aligns):
            col_align_override.append("center")
        elif col_aligns and ("left" in col_aligns and "right" in col_aligns):
            col_align_override.append("left")
        else:
            col_align_override.append(None)

    tbl = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(total_est_h)).table
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "1" if show_header else "0")
    tblPr.set("bandRow", "0")
    tblPr.set("bandCol", "0")

    for c_i, cw in enumerate(col_widths):
        tbl.columns[c_i].width = Inches(cw)
    row_offset = 0
    if show_header:
        tbl.rows[0].height = Inches(header_h)
        for c_i, h_text in enumerate(headers):
            cell = tbl.cell(0, c_i)
            is_hl_col = highlight_col is not None and c_i == highlight_col
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(pal["accent"] if is_hl_col else pal["header_bg"])
            _set_cell_borders(
                cell,
                top=(pal["border_strong"], 1.0) if not is_hl_col else (pal["accent"], 1.0),
                bottom=(pal["border_strong"], 1.25) if not is_hl_col else (pal["accent"], 1.25),
            )
            tf = cell.text_frame
            _configure_tf(tf, margin_l=0.06, margin_r=0.06, margin_t=0.04, margin_b=0.04, anchor="middle")
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (col_align_override[c_i] in ("center", "right") or is_hl_col) else PP_ALIGN.LEFT
            _set_paragraph_no_bullet(p)
            h_pt = header_pt
            while h_pt > theme["min_pt"] and _estimate_lines(h_text, max(0.5, col_widths[c_i] - 0.10), h_pt) > 1:
                h_pt = max(theme["min_pt"], h_pt - 0.5)
            r = p.add_run()
            r.text = h_text
            txt_c = _best_text_on(pal["accent"]) if is_hl_col else pal["text"]
            _set_run_font(r, theme["font"], h_pt, txt_c, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])
        row_offset = 1

    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    for r_i, row in enumerate(rows):
        tbl.rows[r_i + row_offset].height = Inches(row_heights[r_i])
        is_hl_row = highlight_row is not None and r_i == highlight_row
        is_first = r_i == 0
        is_last = r_i == len(rows) - 1

        for c_i in range(n_cols):
            raw_val = str(row[c_i]).strip() if c_i < len(row) and row[c_i] is not None else ""
            is_empty = not raw_val or raw_val in ("—", "-")
            display_val = "—" if not raw_val else raw_val
            is_hl_col = highlight_col is not None and c_i == highlight_col

            cell = tbl.cell(r_i + row_offset, c_i)
            cell.fill.solid()
            if is_hl_row or is_hl_col:
                bg = pal["accent_soft"]
            elif is_empty:
                bg = pal["surface"]
            else:
                bg = pal["background"]
            cell.fill.fore_color.rgb = _rgb(bg)

            if borderless_profile:
                rule_c = pal["accent_graphic"]
                _set_cell_borders(
                    cell,
                    top=(rule_c, 1.25) if is_first else None,
                    bottom=(rule_c, 1.25) if is_last else (rule_c, 0.75),
                )
            else:
                _set_cell_borders(
                    cell,
                    top=None,
                    bottom=(pal["border_strong"], 1.0) if is_last else (pal["border"], 0.6),
                )

            tf = cell.text_frame
            _configure_tf(tf, margin_l=0.08 if borderless_profile else 0.06, margin_r=0.06, margin_t=0.05, margin_b=0.05, anchor="middle")
            align_key, ink_hex, cell_bold = _classify_cell_style(display_val, cud, pal["text"])
            if col_align_override[c_i] is not None and not is_empty:
                align_key = col_align_override[c_i]
            if borderless_profile and c_i == 0:
                cell_bold = True
                ink_hex = pal["text"]
            elif c_i == 0 and is_hl_row:
                cell_bold = True
                ink_hex = pal["accent_text"]
            elif (is_hl_row or is_hl_col) and align_key == "right":
                cell_bold = True

            for l_i, line in enumerate(display_val.splitlines()):
                p = tf.paragraphs[0] if l_i == 0 else tf.add_paragraph()
                p.alignment = align_map.get(align_key, PP_ALIGN.LEFT)
                p.line_spacing = 1.20
                _set_paragraph_no_bullet(p)
                _append_rich_runs(p, line, theme, body_pt, pal["muted"] if l_i > 0 else ink_hex, base_bold=(cell_bold if l_i == 0 else False))

    return total_est_h


def _style_chart_xml(chart, theme: dict[str, Any], has_legend: bool) -> None:
    cs = chart._chartSpace
    spPr = cs.find(qn("c:spPr"))
    if spPr is None:
        spPr = etree.SubElement(cs, qn("c:spPr"))
    for child in list(spPr):
        spPr.remove(child)
    etree.SubElement(spPr, qn("a:noFill"))
    ln = etree.SubElement(spPr, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))

    txPr = cs.find(qn("c:txPr"))
    if txPr is None:
        txPr = etree.SubElement(cs, qn("c:txPr"))
    for child in list(txPr):
        txPr.remove(child)
    etree.SubElement(txPr, qn("a:bodyPr"))
    etree.SubElement(txPr, qn("a:lstStyle"))
    p = etree.SubElement(txPr, qn("a:p"))
    pPr = etree.SubElement(p, qn("a:pPr"))
    defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", str(int(theme["min_pt"] * 100)))
    defRPr.set("lang", theme["lang"])
    sf = etree.SubElement(defRPr, qn("a:solidFill"))
    srgb = etree.SubElement(sf, qn("a:srgbClr"))
    srgb.set("val", _clean_hex(theme["palette"]["text"]).lstrip("#"))
    for tag, fn in (("a:latin", theme["latin_font"]), ("a:ea", theme["font"]), ("a:cs", theme["font"])):
        el = etree.SubElement(defRPr, qn(tag))
        el.set("typeface", fn)

    if has_legend:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = theme["font"]
        chart.legend.font.size = Pt(theme["min_pt"])
    else:
        chart.has_legend = False


def _has_valid_chart_data(chart_dict: Any) -> bool:
    if not isinstance(chart_dict, dict):
        return False
    labels = chart_dict.get("labels") or chart_dict.get("categories") or chart_dict.get("x") or []
    raw_series = chart_dict.get("series")
    raw_values = chart_dict.get("values") or chart_dict.get("y") or []
    if not labels:
        raw_items = chart_dict.get("items") or (chart_dict.get("data") if isinstance(chart_dict.get("data"), list) else None)
        if isinstance(raw_items, list) and raw_items and isinstance(raw_items[0], dict):
            return True
        return False
    if isinstance(raw_series, list) and any(
        isinstance(s, dict) and (s.get("values") or s.get("data")) for s in raw_series
    ):
        return True
    if raw_values or (isinstance(chart_dict.get("data"), list) and chart_dict["data"]):
        return True
    return False


def _add_jp_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_dict: dict[str, Any],
    theme: dict[str, Any],
    draw_heading: bool = True,
) -> float:
    """Clean modern Japanese consulting native chart (axis-free value axis, direct bold labels, 1 highlighted bar)."""
    pal = theme["palette"]
    cud = theme["cud"]
    labels = [str(x) for x in (chart_dict.get("labels") or chart_dict.get("categories") or chart_dict.get("x") or [])]
    raw_series = chart_dict.get("series")
    raw_values = chart_dict.get("values") or chart_dict.get("y") or []

    # Support list-of-dicts format: data/items = [{"label": "ARIMA", "value": 14.8}, ...]
    if not labels:
        raw_items = chart_dict.get("items") or (chart_dict.get("data") if isinstance(chart_dict.get("data"), list) else None)
        if isinstance(raw_items, list) and raw_items and isinstance(raw_items[0], dict):
            labels = [str(it.get("label") or it.get("name") or it.get("category") or "") for it in raw_items]
            raw_values = [it.get("value", 0) for it in raw_items]
    elif not raw_series and not raw_values and isinstance(chart_dict.get("data"), list):
        raw_values = chart_dict["data"]

    if not labels or (not raw_series and not raw_values):
        return top

    unit = (chart_dict.get("unit") or "").strip()
    chart_title = (chart_dict.get("title") or "").strip()
    y_plot = top
    if draw_heading and (chart_title or unit):
        if chart_title:
            y_plot = _add_block_heading(slide, left, top, width, chart_title, theme, font_pt=13.5)
        if unit:
            _add_jp_textbox(
                slide, left, y_plot, width, 0.24,
                f"（単位：{unit}）", theme, theme["min_pt"], pal["muted"],
                margin_l=0.0, margin_t=0.0, margin_b=0.0
            )
            y_plot += 0.25

    plot_h = max(1.6, height - (y_plot - top))

    cd = CategoryChartData()
    cd.categories = labels
    series_list: list[tuple[str, list[float]]] = []
    if isinstance(raw_series, list) and raw_series:
        for s_item in raw_series:
            s_raw = s_item.get("values") if s_item.get("values") is not None else (s_item.get("data") or [])
            s_vals = [float(v) for v in s_raw]
            if s_vals:
                series_list.append((str(s_item.get("name") or unit or "値"), s_vals))
    else:
        series_list.append((unit or "値", [float(v) for v in raw_values]))
    for s_name, s_vals in series_list:
        cd.add_series(s_name, s_vals)

    ctype_str = (chart_dict.get("type") or "column").lower()
    xl_type = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "stacked_100": XL_CHART_TYPE.BAR_STACKED_100,
        "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
    }.get(ctype_str, XL_CHART_TYPE.COLUMN_CLUSTERED)

    chart = slide.shapes.add_chart(xl_type, Inches(left), Inches(y_plot), Inches(width), Inches(plot_h), cd).chart
    chart.has_title = False
    _style_chart_xml(chart, theme, has_legend=len(series_list) > 1)

    cud_order = [pal["accent_graphic"], cud["ok"], cud["good_alt"], cud["warn"], cud["critical"]]
    if len(series_list) == 1:
        ser = chart.series[0]
        vals = series_list[0][1]
        hl_idx = chart_dict.get("highlight_index")
        if hl_idx is None and vals:
            hl_idx = next((i for i, l in enumerate(labels) if any(k in l for k in RECOMMEND_KEYWORDS)), vals.index(max(vals)))
        if xl_type == XL_CHART_TYPE.LINE_MARKERS:
            ser.format.line.color.rgb = _rgb(pal["accent_graphic"])
            ser.format.line.width = Pt(2.5)
        else:
            for pt_i in range(len(vals)):
                p_obj = ser.points[pt_i]
                p_obj.format.fill.solid()
                p_obj.format.fill.fore_color.rgb = _rgb(pal["accent_graphic"] if pt_i == hl_idx else "#A8B0B9")
    else:
        for s_i, ser in enumerate(chart.series):
            c_hex = cud_order[s_i % len(cud_order)]
            if xl_type == XL_CHART_TYPE.LINE_MARKERS:
                ser.format.line.color.rgb = _rgb(c_hex)
                ser.format.line.width = Pt(2.25)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = _rgb(c_hex)

    # Direct bold data labels + hide redundant Y-axis clutter
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.name = theme["latin_font"]
        dl.font.size = Pt(max(theme["min_pt"], 12.0))
        dl.font.bold = True
        dl.font.color.rgb = _rgb(pal["text"])
        if xl_type in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            plot.gap_width = 90
    except Exception:
        pass

    try:
        cat_ax = chart.category_axis
        cat_ax.tick_labels.font.name = theme["font"]
        cat_ax.tick_labels.font.size = Pt(theme["min_pt"])
        cat_ax.tick_labels.font.color.rgb = _rgb(pal["text"])
        cat_ax.format.line.color.rgb = _rgb(pal["border_strong"])
        cat_ax.format.line.width = Pt(0.75)
    except Exception:
        pass

    try:
        val_ax = chart.value_axis
        all_vals = [v for _, vs in series_list for v in vs]
        if "%" in unit and all_vals and min(all_vals) >= 0 and max(all_vals) <= 100:
            val_ax.minimum_scale = 0.0
            if max(all_vals) >= 40.0:
                val_ax.maximum_scale = 100.0
            else:
                val_ax.maximum_scale = float(max(10.0, math.ceil(max(all_vals) * 1.28 / 5.0) * 5.0))
        elif all_vals and min(all_vals) >= 0 and xl_type != XL_CHART_TYPE.LINE_MARKERS:
            val_ax.minimum_scale = 0.0
        # Hide Y-axis clutter on clean single-series bar/column charts where direct labels carry the numbers
        if len(series_list) == 1 and xl_type in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED):
            val_ax.visible = False
            val_ax.has_major_gridlines = False
        else:
            val_ax.tick_labels.font.name = theme["latin_font"]
            val_ax.tick_labels.font.size = Pt(theme["min_pt"])
            val_ax.tick_labels.font.color.rgb = _rgb(pal["muted"])
            val_ax.major_gridlines.format.line.color.rgb = _rgb("#E8ECEF")
    except Exception:
        pass

    return y_plot


def _add_takeaway_strip(slide, left: float, top: float, width: float, height: float, text: str, theme: dict[str, Any], badge: str = "示唆") -> None:
    """Clean single-layer takeaway strip: accent label + bold text on soft tint."""
    pal = theme["palette"]
    _add_flat_rect(slide, left, top, width, height, fill_hex=pal["surface"], border_hex=None)
    badge_w = 0.85
    _add_jp_textbox(
        slide, left + 0.14, top, badge_w, height,
        badge, theme, 12.5, pal["accent_text"], bold=True, anchor="middle", margin_l=0.0
    )
    _add_jp_textbox(
        slide, left + 0.14 + badge_w + 0.06, top, width - badge_w - 0.34, height,
        text, theme, 13.0, pal["text"], bold=True, anchor="middle", margin_l=0.0
    )


# ---------------------------------------------------------------------------
# Human-Grade Slide Archetype Renderers (13 Distinct Visual Patterns)
# ---------------------------------------------------------------------------

def _render_cover(slide, prs, sl: dict[str, Any], meta: dict[str, Any], theme: dict[str, Any]) -> set[str]:
    """Cover renderer supporting Template Master BG, Split Visual, Executive Dark, and Clean Editorial modes."""
    pal = theme["palette"]
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    x_in = theme["x_in"]
    rendered: set[str] = set()

    images = [im for im in (sl.get("images") or []) if im.get("path") and Path(im["path"]).exists()]
    if not images and theme.get("cover_image") and Path(theme["cover_image"]).exists():
        images = [{"path": theme["cover_image"]}]
    bgs = theme.get("backgrounds") or {}
    pm = theme.get("pptx_master") or {}
    cover_bg = bgs.get("cover")
    use_pptx_master_cover = bool(pm.get("enabled")) and not cover_bg
    deck_type = str(meta.get("deck_type") or sl.get("deck_type") or "").strip().lower()
    if cover_bg or use_pptx_master_cover:
        default_cover_style = "template"
    elif images:
        default_cover_style = "split"
    elif deck_type == "company_intro":
        default_cover_style = "minimal_band"
    elif deck_type in ("business_plan", "kick_off"):
        default_cover_style = "executive_band"
    else:
        default_cover_style = "editorial"
    cover_style = (sl.get("cover_style") or default_cover_style).strip().lower()
    title_text = (sl.get("title") or meta.get("title") or "").strip()
    subtitle_text = (sl.get("subtitle") or meta.get("subtitle") or "").strip()
    recipient = (sl.get("recipient") or meta.get("recipient") or sl.get("section") or "").strip()
    conf = (meta.get("confidential_label") or "").strip()
    jp_date = _format_jp_date(meta.get("date_stamp") or "")
    org = (meta.get("organization") or "").strip()
    presenter = (meta.get("presenter") or "").strip()
    if org and presenter and (presenter == org or org in presenter):
        org = ""
    elif org and presenter and presenter in org:
        presenter = ""
    cover_bullets = [str(b) for b in (sl.get("bullets") or []) if str(b).strip()]

    # Mode 0: Official Master Cover (PDF extracted background OR native .pptx Slide Layout)
    if cover_style == "template" and (use_pptx_master_cover or _add_full_bleed_bg(slide, prs, cover_bg)):
        is_dark_cover = True if cover_bg else bool(pm.get("cover_is_dark", False))
        cov_safe = (pm.get("safe_zones") or {}).get("cover") if use_pptx_master_cover else None
        if use_pptx_master_cover and isinstance(cov_safe, list) and len(cov_safe) == 4:
            tx = float(sl.get("cover_text_x_in") or cov_safe[0])
            tw = max(4.5, float(cov_safe[2]))
        else:
            tx = float(sl.get("cover_text_x_in") or bgs.get("cover_text_x_in") or 4.10)
            tw = max(4.5, w_in - tx - 0.65)
        accent_hl = (pal["accent_secondary"] or "#FFFFFF") if is_dark_cover else pal["accent_text"]
        primary_ink = "#FFFFFF" if is_dark_cover else pal["text"]
        sub_ink = "#F1F5F9" if is_dark_cover else pal["text_sub"]
        meta_ink = "#E2ECF5" if is_dark_cover else pal["muted"]

        y_cur = 1.68
        if recipient:
            _add_jp_textbox(slide, tx, y_cur, tw, 0.42, recipient, theme, 16.0, primary_ink, bold=True, margin_l=0.0)
            y_cur += 0.50

        title_pt = 36.0 if _cjk_visual_units(title_text) <= 18 else 30.0
        t_lines = min(2, max(1, _estimate_lines(title_text, tw, title_pt)))
        t_h = 0.72 if t_lines == 1 else 1.38
        _add_jp_textbox(slide, tx, y_cur, tw, t_h, title_text, theme, title_pt, accent_hl if is_dark_cover else primary_ink, bold=True, line_spacing=1.22, margin_l=0.0)
        y_cur += t_h + 0.16
        _add_hline(slide, tx, y_cur, 2.4, accent_hl, thickness_in=0.036)
        y_cur += 0.28

        if subtitle_text:
            _add_jp_textbox(slide, tx, y_cur, tw, 1.05, subtitle_text, theme, 15.5, sub_ink, line_spacing=1.38, margin_l=0.0)
            y_cur += 1.08

        if cover_bullets:
            _add_jp_bullets(slide, tx, y_cur, tw, 0.90, cover_bullets[:2], theme, font_pt=13.0, color_hex=meta_ink, space_after_pt=4.0)
            rendered.add("bullets")

        meta_lines = [p for p in [jp_date, org, presenter] if p]
        if meta_lines:
            _add_jp_textbox(
                slide, tx, 4.78, tw, 0.95,
                "\n".join(meta_lines), theme, 13.0, meta_ink, line_spacing=1.35, margin_l=0.0
            )
        if conf:
            _add_jp_textbox(
                slide, w_in - 2.4, 0.45, 1.8, 0.34,
                conf, theme, 12.0, accent_hl, bold=True, align="right", margin_r=0.0
            )
        return rendered

    # Mode 1: Split Visual Cover (left visual/geometric brand panel + right editorial white)
    if cover_style == "split":
        split_x = w_in * 0.44
        if images:
            _add_cover_cropped_image(slide, 0.0, 0.0, split_x, h_in, images[0]["path"])
            rendered.add("images")
            if sl.get("cover_tagline"):
                _add_jp_textbox(
                    slide, 0.64, 0.56, split_x - 0.90, 1.10,
                    str(sl["cover_tagline"]).strip(), theme, 12.0, "#E2ECF5", bold=True, line_spacing=1.35, margin_l=0.0
                )
            if sl.get("cover_footer_motto"):
                motto_clr = pal["accent_secondary"] or "#E2ECF5"
                _add_jp_textbox(
                    slide, 0.44, h_in - 1.12, split_x - 0.88, 0.78,
                    str(sl["cover_footer_motto"]).strip(), theme, 11.5, motto_clr, bold=True, line_spacing=1.35, margin_l=0.0
                )
        else:
            # Architectural Swiss-Japanese modular corporate panel (100% native editable shapes)
            _add_flat_rect(slide, 0.0, 0.0, split_x, h_in, fill_hex=pal["dark_primary"])
            _add_flat_rect(slide, 0.0, h_in * 0.64, split_x * 0.62, h_in * 0.36, fill_hex=pal["accent"])
            _add_flat_rect(slide, split_x * 0.62, h_in * 0.64, split_x * 0.38, h_in * 0.36, fill_hex=pal["accent_graphic"])
            _add_flat_rect(slide, split_x * 0.62, h_in * 0.44, split_x * 0.38, h_in * 0.20, fill_hex=_blend_hex(pal["dark_primary"], pal["accent_graphic"], 0.45))
            # Optional crisp secondary brand rule for two-color corporate brands
            if pal.get("accent_secondary"):
                _add_hline(slide, 0.0, h_in * 0.64 - 0.05, split_x * 0.62, pal["accent_secondary"], thickness_in=0.055)
            # Subtle vertical accent hairline rhythm on left panel
            _add_vline(slide, 0.58, 0.72, 2.20, pal.get("accent_secondary") or pal["accent_graphic"], thickness_in=0.032)
            panel_tag = (sl.get("cover_tagline") or meta.get("english_name") or "COMPANY PROFILE").strip()
            _add_jp_textbox(
                slide, 0.82, 0.72, split_x - 1.10, 1.40,
                panel_tag, theme, 13.0, "#CBD5E1", bold=True, line_spacing=1.35, margin_l=0.0
            )
            if jp_date:
                _add_jp_textbox(
                    slide, 0.58, h_in - 0.68, split_x - 0.80, 0.34,
                    jp_date, theme, 12.0, "#E2E8F0", margin_l=0.0
                )

        rx = split_x + 0.72
        rw = w_in - rx - 0.60

        if recipient:
            _add_jp_textbox(slide, rx, 0.58, rw, 0.36, recipient, theme, 13.5, pal["text_sub"], bold=True, margin_l=0.0)

        # Hero auto-trimmed Company Logo positioned above Title
        y_cur = 1.65
        if theme.get("logo_path") and Path(theme["logo_path"]).exists():
            _, lh = _draw_trimmed_logo(slide, theme["logo_path"], rx, y_cur, target_h=0.72, max_w=min(3.5, rw * 0.72))
            y_cur += lh + 0.52

        title_pt = 34.0 if _cjk_visual_units(title_text) <= 16 else 28.0
        t_lines = min(2, max(1, _estimate_lines(title_text, rw, title_pt)))
        t_h = 0.70 if t_lines == 1 else 1.32
        _add_jp_textbox(slide, rx, y_cur, rw, t_h, title_text, theme, title_pt, pal["text"], bold=True, line_spacing=1.20, margin_l=0.0)
        y_cur += t_h + 0.16
        _add_hline(slide, rx, y_cur, 2.2, pal["accent_graphic"], thickness_in=0.040)
        y_cur += 0.30

        if subtitle_text:
            _add_jp_textbox(slide, rx, y_cur, rw, 0.90, subtitle_text, theme, 15.0, pal["text_sub"], line_spacing=1.38, margin_l=0.0)
            y_cur += 0.96
        if cover_bullets:
            _add_jp_bullets(slide, rx, y_cur, rw, 1.0, cover_bullets[:2], theme, font_pt=12.5, color_hex=pal["muted"], space_after_pt=4.0)
            rendered.add("bullets")

        # Bottom-right clean metadata (date already on left panel if no image; otherwise include here)
        right_meta = [p for p in ([jp_date] if images else []) + [org, presenter] if p]
        if right_meta:
            _add_jp_textbox(
                slide, rx, h_in - 1.25, rw, 0.85,
                "\n".join(right_meta), theme, 12.5, pal["text_sub"], line_spacing=1.35, margin_l=0.0
            )
        if conf:
            _add_jp_textbox(
                slide, w_in - 2.2, 0.58, 1.6, 0.32,
                conf, theme, 11.5, pal["muted"], bold=True, align="right", margin_r=0.0
            )
        return rendered

    # Mode 2: Executive Dark Cover
    if cover_style == "dark":
        bg = slide.background.fill
        bg.solid()
        bg.fore_color.rgb = _rgb(pal["dark_primary"])
        usable_w = w_in - 2 * x_in
        if recipient:
            _add_jp_textbox(slide, x_in, 0.65, usable_w, 0.38, recipient, theme, 13.5, "#CBD5E1", bold=True, margin_l=0.0)
        _add_jp_textbox(slide, x_in, 2.50, usable_w * 0.92, 1.30, title_text, theme, 34.0, "#FFFFFF", bold=True, line_spacing=1.22, margin_l=0.0)
        if subtitle_text:
            _add_jp_textbox(slide, x_in, 3.92, usable_w * 0.85, 0.72, subtitle_text, theme, 16.0, "#CBD5E1", margin_l=0.0)
        if cover_bullets:
            _add_jp_bullets(slide, x_in, 4.78, usable_w * 0.75, 1.0, cover_bullets[:2], theme, font_pt=12.5, color_hex="#CBD5E1", space_after_pt=4.0)
            rendered.add("bullets")
        foot = "  　  ".join(p for p in [jp_date, org, presenter, conf] if p)
        if foot:
            _add_jp_textbox(slide, x_in, h_in - 0.85, usable_w, 0.36, foot, theme, 12.0, "#94A3B8", margin_l=0.0)
        return rendered

    # Mode 2b: Minimal Left-Band Corporate Cover (clean white canvas + thin brand pillar, zero heavy 3-block graphic)
    if cover_style == "minimal_band":
        band_w = 0.42
        _add_flat_rect(slide, 0.0, 0.0, band_w, h_in, fill_hex=pal["dark_primary"])
        _add_flat_rect(slide, band_w, 0.0, 0.08, h_in, fill_hex=pal["accent_graphic"])
        tx = x_in + 0.45
        tw = w_in - tx - x_in
        if theme.get("logo_path") and Path(theme["logo_path"]).exists():
            _draw_trimmed_logo(slide, theme["logo_path"], w_in - x_in - 1.85, 0.48, target_h=0.46, max_w=1.85)
        if recipient:
            _add_jp_textbox(slide, tx, 0.56, tw * 0.68, 0.38, recipient, theme, 14.0, pal["text_sub"], bold=True, margin_l=0.0)
        title_pt = 34.0 if _cjk_visual_units(title_text) <= 22 else 28.0
        t_lines = min(2, max(1, _estimate_lines(title_text, tw * 0.92, title_pt)))
        t_h = 0.72 if t_lines == 1 else 1.36
        t_top = 2.15 if t_lines == 1 else 1.88
        _add_jp_textbox(slide, tx, t_top, tw * 0.92, t_h, title_text, theme, title_pt, pal["text"], bold=True, line_spacing=1.20, margin_l=0.0)
        rule_y = t_top + t_h + 0.16
        _add_hline(slide, tx, rule_y, 2.4, pal["accent_graphic"], thickness_in=0.040)
        sub_y = rule_y + 0.28
        if subtitle_text:
            _add_jp_textbox(slide, tx, sub_y, tw * 0.86, 0.78, subtitle_text, theme, 15.5, pal["text_sub"], line_spacing=1.35, margin_l=0.0)
            sub_y += 0.86
        if cover_bullets:
            _add_jp_bullets(slide, tx, sub_y, tw * 0.78, 1.05, cover_bullets[:3], theme, font_pt=12.5, color_hex=pal["muted"], space_after_pt=5.0)
            rendered.add("bullets")
        meta_lines = [p for p in [jp_date, org, presenter] if p]
        if meta_lines:
            _add_jp_textbox(
                slide, tx, h_in - 1.36, tw * 0.65, 1.00,
                "\n".join(meta_lines), theme, 12.5, pal["text_sub"], line_spacing=1.32, margin_l=0.0
            )
        if conf:
            _add_jp_textbox(slide, w_in - x_in - 2.6, h_in - 0.62, 2.6, 0.30, conf, theme, 11.5, pal["accent_text"], bold=True, align="right", margin_r=0.0)
        return rendered

    # Mode 2c: Executive Band Cover (pure white upper canvas + crisp dark footer band)
    if cover_style == "executive_band":
        band_h = 1.32
        usable_w = w_in - 2 * x_in
        _add_flat_rect(slide, 0.0, h_in - band_h, w_in, band_h, fill_hex=pal["dark_primary"])
        _add_hline(slide, 0.0, h_in - band_h, w_in, pal["accent_graphic"], thickness_in=0.045)
        if theme.get("logo_path") and Path(theme["logo_path"]).exists():
            _draw_trimmed_logo(slide, theme["logo_path"], w_in - x_in - 1.85, 0.46, target_h=0.46, max_w=1.85)
        if recipient:
            _add_jp_textbox(slide, x_in, 0.56, usable_w * 0.68, 0.38, recipient, theme, 14.0, pal["accent_text"], bold=True, margin_l=0.0)
        title_pt = 34.0 if _cjk_visual_units(title_text) <= 22 else 28.0
        t_lines = min(2, max(1, _estimate_lines(title_text, usable_w * 0.92, title_pt)))
        t_h = 0.72 if t_lines == 1 else 1.36
        t_top = 1.95 if t_lines == 1 else 1.72
        _add_jp_textbox(slide, x_in, t_top, usable_w * 0.92, t_h, title_text, theme, title_pt, pal["text"], bold=True, line_spacing=1.20, margin_l=0.0)
        sub_y = t_top + t_h + 0.24
        if subtitle_text:
            _add_jp_textbox(slide, x_in, sub_y, usable_w * 0.86, 0.80, subtitle_text, theme, 15.5, pal["text_sub"], line_spacing=1.35, margin_l=0.0)
            sub_y += 0.88
        if cover_bullets:
            _add_jp_bullets(slide, x_in, sub_y, usable_w * 0.78, 1.05, cover_bullets[:3], theme, font_pt=12.5, color_hex=pal["muted"], space_after_pt=5.0)
            rendered.add("bullets")
        meta_parts = [p for p in [jp_date, org, presenter] if p]
        if meta_parts:
            _add_jp_textbox(
                slide, x_in, h_in - band_h + 0.36, usable_w * 0.72, 0.60,
                "   ｜   ".join(meta_parts), theme, 12.5, "#E2E8F0", anchor="middle", margin_l=0.0
            )
        if conf:
            _add_jp_textbox(
                slide, w_in - x_in - 2.6, h_in - band_h + 0.36, 2.6, 0.60,
                conf, theme, 11.5, pal.get("accent_secondary") or "#CBD5E1", bold=True, align="right", anchor="middle", margin_r=0.0
            )
        return rendered

    # Mode 3: Clean Editorial White Cover (Ringi / Internal Proposal — ZERO top stripe, ZERO boxed red stamp)
    usable_w = w_in - 2 * x_in
    if theme.get("logo_path") and Path(theme["logo_path"]).exists():
        _draw_trimmed_logo(slide, theme["logo_path"], w_in - x_in - 1.75, 0.45, target_h=0.44, max_w=1.75)
    if recipient:
        _add_jp_textbox(slide, x_in, 0.52, usable_w * 0.65, 0.38, recipient, theme, 14.0, pal["text_sub"], bold=True, margin_l=0.0)
    if conf:
        _add_jp_textbox(slide, w_in - x_in - 2.6, h_in - 0.62, 2.6, 0.30, conf, theme, 11.5, pal["accent_text"], bold=True, align="right", margin_r=0.0)

    title_pt = 32.0 if _cjk_visual_units(title_text) <= 26 else 26.0
    t_lines = min(3, max(len(title_text.splitlines()), _estimate_lines(title_text, usable_w * 0.92, title_pt)))
    t_top = 2.25 if t_lines == 1 else (1.95 if t_lines == 2 else 1.72)
    t_h = 0.68 if t_lines == 1 else (1.36 if t_lines == 2 else 1.98)
    _add_jp_textbox(slide, x_in, t_top, usable_w * 0.92, t_h, title_text, theme, title_pt, pal["text"], bold=True, line_spacing=1.22, margin_l=0.0)
    rule_y = t_top + t_h + 0.16
    _add_hline(slide, x_in, rule_y, 2.8, pal["accent_graphic"], thickness_in=0.042)

    sub_y = rule_y + 0.28
    if subtitle_text:
        _add_jp_textbox(slide, x_in, sub_y, usable_w * 0.85, 0.70, subtitle_text, theme, 15.5, pal["text_sub"], margin_l=0.0)
        sub_y += 0.82
    if cover_bullets:
        _add_jp_bullets(slide, x_in, sub_y, usable_w * 0.72, 1.10, cover_bullets[:3], theme, font_pt=12.5, color_hex=pal["muted"], space_after_pt=5.0)
        rendered.add("bullets")

    meta_lines = [p for p in [jp_date, org, presenter] if p]
    if meta_lines:
        _add_jp_textbox(
            slide, x_in, h_in - 1.38, usable_w * 0.65, 1.00,
            "\n".join(meta_lines), theme, 12.5, pal["text_sub"], line_spacing=1.32, margin_l=0.0
        )
    return rendered


def _render_toc(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Open editorial Table of Contents directly on pure white."""
    pal = theme["palette"]
    raw_toc = sl.get("bullets") or sl.get("items") or sl.get("sections") or sl.get("entries") or sl.get("toc") or []
    items = [
        _strip_manual_bullet(str(b.get("title") or b.get("label") or b)) if isinstance(b, dict) else _strip_manual_bullet(str(b))
        for b in raw_toc
        if (isinstance(b, dict) and (b.get("title") or b.get("label"))) or (not isinstance(b, dict) and str(b).strip())
    ]
    if not items:
        return set()
    n = len(items)
    row_h = min(0.76, body["h"] / max(1, n))
    start_y = body["top"] + max(0.0, (body["h"] - row_h * n) * 0.16)

    for idx, item in enumerate(items):
        y = start_y + idx * row_h
        _add_jp_textbox(
            slide, body["x"] + 0.10, y, 0.72, row_h,
            f"{idx + 1:02d}", theme, 20.0, pal["accent_text"], bold=True, anchor="middle", margin_l=0.0
        )
        parts = re.split(r"\s*[｜|—]\s*", item, maxsplit=1)
        clean_title = re.sub(r"^\d{1,2}\s*(?:[.\)）:：・\-]\s*|\s+)", "", parts[0].strip()).strip() or parts[0].strip()
        _add_jp_textbox(
            slide, body["x"] + 0.96, y, body["w"] * (0.46 if len(parts) > 1 else 0.88), row_h,
            clean_title, theme, 16.0, pal["text"], bold=True, anchor="middle", margin_l=0.0
        )
        if len(parts) > 1:
            _add_jp_textbox(
                slide, body["x"] + 0.96 + body["w"] * 0.48, y, body["w"] * 0.42, row_h,
                parts[1].strip(), theme, 13.0, pal["muted"], anchor="middle", margin_l=0.0
            )
        if idx < n - 1:
            _add_hline(slide, body["x"] + 0.10, y + row_h - 0.01, body["w"] - 0.20, "#E8ECEF", thickness_in=0.010)
    return {"bullets"}


def _render_divider(slide, prs, sl: dict[str, Any], meta: dict[str, Any], theme: dict[str, Any], total_slides: int) -> set[str]:
    """Full-bleed Section / Appendix Divider: Master Template BG, Light Cool-Gray (default), or Brand Dark."""
    pal = theme["palette"]
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    x_in = theme["x_in"]

    bgs = theme.get("backgrounds") or {}
    pm = theme.get("pptx_master") or {}
    div_bg = bgs.get("divider")
    use_pptx_master_div = bool(pm.get("enabled")) and not div_bg
    div_style = (sl.get("divider_style") or ("template" if (div_bg or use_pptx_master_div) else "light")).strip().lower()
    sec = (sl.get("section") or ("APPENDIX" if sl.get("is_appendix") or sl.get("layout") == "appendix_divider" else "")).strip()
    title = (sl.get("title") or "参考資料").strip()
    sub = (sl.get("subtitle") or sl.get("lead_message") or "").strip()

    if div_style == "template" and (use_pptx_master_div or _add_full_bleed_bg(slide, prs, div_bg)):
        is_dark_div = True if div_bg else bool(pm.get("divider_is_dark", False))
        tx = 0.85
        tw = float(bgs.get("divider_text_w_in", w_in - 1.70 if use_pptx_master_div else 7.80))
        sec_clr = "#FFFFFF" if is_dark_div else pal["accent_text"]
        title_clr = (pal["accent_secondary"] or "#FFFFFF") if is_dark_div else pal["text"]
        sub_clr = "#E2ECF5" if is_dark_div else pal["text_sub"]
        page_clr = "#D8E8F4" if is_dark_div else pal["muted"]
        if sec:
            _add_jp_textbox(slide, tx, 2.22, tw, 0.50, sec, theme, 20.0, sec_clr, bold=True, margin_l=0.0)
            y_t = 2.82
        else:
            y_t = 2.60
        t_pt = 36.0 if _cjk_visual_units(title) <= 16 else 32.0
        t_lines = min(3, max(len(title.splitlines()), _estimate_lines(title, tw, t_pt)))
        t_h = 0.72 if t_lines == 1 else (1.44 if t_lines == 2 else 2.05)
        _add_jp_textbox(slide, tx, y_t, tw, t_h, title, theme, t_pt, title_clr, bold=True, line_spacing=1.22, margin_l=0.0)
        if sub:
            _add_jp_textbox(slide, tx, y_t + t_h + 0.18, tw, 0.78, sub, theme, 15.0, sub_clr, line_spacing=1.35, margin_l=0.0)
        if theme["show_footer"] and theme["show_page_number"]:
            _add_jp_textbox(slide, tx, h_in - 0.52, 0.80, 0.28, str(sl["index"]), theme, theme["footer_pt"], page_clr, margin_l=0.0)
        return set()

    is_dark = div_style == "dark"

    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = _rgb(pal["accent"] if is_dark else pal["divider_bg"])

    sec = (sl.get("section") or ("APPENDIX" if sl.get("is_appendix") or sl.get("layout") == "appendix_divider" else "")).strip()
    title = (sl.get("title") or "参考資料").strip()
    sub = (sl.get("subtitle") or sl.get("lead_message") or "").strip()

    sec_clr = (pal["accent_secondary"] or "#E2ECF5") if is_dark else pal["accent_text"]
    title_clr = "#FFFFFF" if is_dark else pal["text"]
    sub_clr = "#D8E8F4" if is_dark else pal["text_sub"]
    page_clr = "#D8E8F4" if is_dark else pal["muted"]

    if is_dark:
        # Clean vertical secondary-accent rule + architectural right-edge accent bar (echoing corporate/university identity without cartoon shapes)
        rule_clr = pal["accent_secondary"] or pal["accent_graphic"]
        _add_vline(slide, x_in + 0.10, 2.55, 2.35, rule_clr, thickness_in=0.048)
        _add_flat_rect(slide, w_in - 0.16, 0.0, 0.16, h_in, fill_hex=rule_clr)
        content_x = x_in + 0.48
    else:
        _add_vline(slide, x_in + 0.08, 2.52, 2.15, pal["accent_graphic"], thickness_in=0.044)
        content_x = x_in + 0.42

    # Crisp left-aligned chapter lockup with vertical breathing space
    if sec:
        _add_jp_textbox(slide, content_x, 2.52, w_in - 2 * x_in - 0.6, 0.56, sec, theme, 26.0, sec_clr, bold=True, margin_l=0.0)
        y_t = 3.14
    else:
        y_t = 2.85
    _add_jp_textbox(slide, content_x, y_t, w_in - 2 * x_in - 0.8, 0.92, title, theme, 32.0, title_clr, bold=True, margin_l=0.0)
    if sub:
        _add_jp_textbox(slide, content_x, y_t + 0.96, w_in - 2 * x_in - 1.0, 0.65, sub, theme, 14.5, sub_clr, margin_l=0.0)

    if theme["show_footer"]:
        logo_reserve, logo_pos = _draw_logo_in_slot(slide, prs, theme, is_cover=False)
        org = (meta.get("organization") or "").strip()
        left_txt = f"© {org}" if org else theme["footer_text"]
        if left_txt:
            left_x = x_in + (logo_reserve if logo_pos == "bottom_left" else 0.0)
            _add_jp_textbox(
                slide, left_x, h_in - 0.40, w_in - 2 * x_in - 1.4, 0.28,
                left_txt, theme, theme["footer_pt"], page_clr, margin_l=0.0, margin_t=0.0, margin_b=0.0
            )
        if theme["show_page_number"]:
            _add_jp_textbox(slide, w_in - x_in - 0.70, h_in - 0.40, 0.70, 0.28, str(sl["index"]), theme, theme["footer_pt"], page_clr, align="right", margin_r=0.0)
    return set()


def _render_statement_mvv(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Bold centered typographic statement OR Mission/Vision/Value matrix."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    mvv = sl.get("mvv") if isinstance(sl.get("mvv"), dict) else None

    # Resiliently accept top-level mission/vision/values or columns[] on layout="mvv" so content is never silently dropped
    if not mvv and (sl.get("mission") or sl.get("vision") or sl.get("values")):
        mvv = {
            "mission": sl.get("mission") or "",
            "vision": sl.get("vision") or "",
            "values": sl.get("values") or [],
        }
    elif not mvv and isinstance(sl.get("columns"), list) and sl["columns"]:
        mvv = {
            "mission": "",
            "vision": "",
            "values": [
                {
                    "title": str(c.get("title") or ""),
                    "desc": str(c.get("desc") or "\n".join(_strip_manual_bullet(str(b)) for b in (c.get("bullets") or []) if str(b).strip())),
                }
                for c in sl["columns"] if isinstance(c, dict)
            ],
        }

    if mvv:
        has_m = bool((mvv.get("mission") or "").strip())
        has_v = bool((mvv.get("vision") or "").strip())
        values = mvv.get("values") or []
        est_h = (0.74 + 0.18) * (int(has_m) + int(has_v))
        if values:
            n_val = min(5, len(values))
            cw_est = (w - 0.24 * (n_val - 1)) / n_val
            max_v_lines = max(
                (max(1, _estimate_lines(str(v.get("desc") or ""), cw_est, 12.5)) for v in values[:n_val]),
                default=2,
            )
            est_h += 0.14 + 0.36 + 0.66 + max_v_lines * (12.5 * 1.32 / 72.0) + 0.15
        cur_y = top + min(0.65, max(0.08, (h - est_h) * 0.36))
        for key_name, label in (("mission", "Mission"), ("vision", "Vision")):
            val = (mvv.get(key_name) or "").strip()
            if val:
                row_h = 0.74
                _add_flat_rect(slide, x, cur_y, 2.2, row_h, fill_hex=pal["accent_text"])
                _add_jp_textbox(slide, x, cur_y, 2.2, row_h, label, theme, 18.0, "#FFFFFF", bold=True, align="center", anchor="middle")
                _add_flat_rect(slide, x + 2.2, cur_y, w - 2.2, row_h, fill_hex=pal["surface"])
                _add_jp_textbox(slide, x + 2.45, cur_y, w - 2.65, row_h, val, theme, 16.5, pal["text"], bold=True, anchor="middle")
                cur_y += row_h + 0.18
        values = mvv.get("values") or []
        if values:
            cur_y += 0.14
            _add_block_heading(slide, x, cur_y, w, "Value（行動指針）", theme, font_pt=14.0, color_hex=pal["accent_text"])
            cur_y += 0.36
            n = min(5, len(values))
            gap = 0.24
            cw = (w - gap * (n - 1)) / n
            rem_h = max(1.2, bottom - cur_y)
            for i, v in enumerate(values[:n]):
                vx = x + i * (cw + gap)
                v_title = str(v.get("title") or "")
                v_desc = str(v.get("desc") or "")
                _add_hline(slide, vx, cur_y, cw, pal["accent_graphic"], thickness_in=0.024)
                _add_jp_textbox(slide, vx, cur_y + 0.16, cw, 0.44, v_title, theme, 15.0, pal["text"], bold=True, align="center")
                _add_jp_textbox(slide, vx, cur_y + 0.66, cw, rem_h - 0.72, v_desc, theme, 12.5, pal["text_sub"], align="left", line_spacing=1.28)
        return {"bullets"} if sl.get("bullets") else set()

    # Pure typographic statement slide (if no callout/statement text, fall back to bullets instead of repeating the title!)
    if not sl.get("callout") and sl.get("bullets"):
        return _render_bullets_general(slide, sl, body, theme)
    eyebrow = (sl.get("eyebrow") or sl.get("section") or "").strip()
    stmt = (sl.get("callout") or sl.get("subtitle") or sl.get("title") or "").strip()
    mid_y = top + h * 0.26
    if eyebrow:
        _add_jp_textbox(slide, x, mid_y - 0.56, w, 0.42, eyebrow, theme, 16.0, pal["accent_text"], bold=True, align="center")
    _add_jp_textbox(slide, x + 0.5, mid_y, w - 1.0, 1.50, stmt, theme, 28.0, pal["text"], bold=True, align="center", anchor="middle", line_spacing=1.35)
    rendered: set[str] = set()
    if sl.get("callout"):
        rendered.add("callout")
    if sl.get("bullets"):
        _add_jp_bullets(slide, x + 1.4, mid_y + 1.75, w - 2.8, max(0.8, bottom - (mid_y + 1.75)), sl["bullets"], theme, font_pt=13.5)
        rendered.add("bullets")
    return rendered


def _render_profile_table(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Borderless corporate profile (会社概要): horizontal brand rules on white + right visual/group panel."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    tbl = sl.get("table")
    images = [im for im in (sl.get("images") or []) if im.get("path")]
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    side_kpis = sl.get("side_blocks") or []
    rendered: set[str] = set()

    has_right = bool(images or side_kpis or bullets)
    if tbl and has_right:
        gap = 0.42
        left_w = w * 0.59
        right_w = w - left_w - gap
        rx = x + left_w + gap

        before_tbl = len(slide.shapes)
        actual_tbl_h = _add_jp_table(slide, x, top, left_w, h, tbl, theme, borderless_profile=True)
        rendered.add("table")

        # Lock y_top and y_bottom between Left Table and Right Panel, and optically balance vertically
        panel_h = max(2.2, min(h, actual_tbl_h))
        v_shift = min(0.55, max(0.0, (h - panel_h) * 0.34))
        panel_top = top + v_shift
        if v_shift > 0.04 and len(slide.shapes) > before_tbl:
            for sh in list(slide.shapes)[before_tbl:]:
                sh.top = int(round(sh.top + Inches(v_shift)))

        if images:
            _add_image_aspect_safe(slide, rx, panel_top, right_w, panel_h, images[0], theme)
            rendered.add("images")
        elif side_kpis:
            # Clean Group / Office breakdown block (locked to exact y_top & y_bottom of left table!)
            _add_flat_rect(slide, rx, panel_top, right_w, panel_h, fill_hex=pal["surface"], border_hex=None)
            _add_jp_textbox(
                slide, rx + 0.24, panel_top + 0.20, right_w - 0.48, 0.34,
                sl.get("side_heading") or "グループ拠点・体制", theme, 14.0, pal["accent_text"], bold=True, margin_l=0.0
            )
            _add_hline(slide, rx + 0.24, panel_top + 0.58, right_w - 0.48, pal["accent_graphic"], thickness_in=0.018)
            cur_y = panel_top + 0.72
            slot_h = max(0.65, (panel_h - 0.88) / max(1, len(side_kpis)))
            for i, sb in enumerate(side_kpis):
                _add_jp_textbox(slide, rx + 0.24, cur_y, right_w * 0.58, 0.30, str(sb.get("name") or ""), theme, 13.0, pal["text"], bold=True, margin_l=0.0)
                if sb.get("metric"):
                    _add_jp_textbox(slide, rx + right_w * 0.56, cur_y - 0.02, right_w * 0.44 - 0.24, 0.32, str(sb["metric"]), theme, 14.5, pal["accent_text"], bold=True, align="right", margin_r=0.0)
                if sb.get("detail"):
                    _add_jp_textbox(slide, rx + 0.24, cur_y + 0.30, right_w - 0.48, max(0.32, slot_h - 0.38), str(sb["detail"]), theme, 11.5, pal["muted"], line_spacing=1.18, margin_l=0.0)
                if i < len(side_kpis) - 1:
                    _add_hline(slide, rx + 0.24, cur_y + slot_h - 0.06, right_w - 0.48, pal["border"], thickness_in=0.008)
                cur_y += slot_h
        elif bullets:
            _add_block_heading(slide, rx, panel_top, right_w, sl.get("side_heading") or "特徴・拠点体制", theme, font_pt=14.0, color_hex=pal["accent_text"])
            _add_jp_bullets(slide, rx, panel_top + 0.38, right_w, panel_h - 0.40, bullets, theme, font_pt=13.0)
            rendered.add("bullets")
    elif tbl:
        before_tbl = len(slide.shapes)
        actual_tbl_h = _add_jp_table(slide, x, top, w, h, tbl, theme, borderless_profile=True)
        v_shift = min(0.55, max(0.0, (h - actual_tbl_h) * 0.34))
        if v_shift > 0.04 and len(slide.shapes) > before_tbl:
            for sh in list(slide.shapes)[before_tbl:]:
                sh.top = int(round(sh.top + Inches(v_shift)))
        rendered.add("table")
    else:
        rendered.update(_render_bullets_general(slide, sl, body, theme))
    return rendered


def _render_milestone_timeline(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Horizontal milestone timeline axis: ○ — ○ — ○ — ● directly on pure white."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    milestones = sl.get("milestones") or sl.get("events") or (sl.get("timeline") if isinstance(sl.get("timeline"), list) else None) or sl.get("items") or []
    rendered: set[str] = set()

    if not milestones:
        return _render_bullets_general(slide, sl, body, theme)

    # Optional prominent lead statement at top
    callout = (sl.get("callout") or "").strip()
    if callout:
        _add_jp_textbox(
            slide, x + 0.4, top + 0.06, w - 0.8, 0.85,
            callout, theme, 18.0, pal["text"], bold=True, align="center", anchor="middle", line_spacing=1.35
        )
        rendered.add("callout")
        axis_y = top + h * 0.50
    else:
        axis_y = top + h * 0.40

    # Clean horizontal brand axis + right arrow tip
    line_left = x + 0.35
    line_w = w - 0.75
    _add_hline(slide, line_left, axis_y, line_w, pal["accent_graphic"], thickness_in=0.042)
    tri = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(line_left + line_w - 0.04), Inches(axis_y - 0.08), Inches(0.18), Inches(0.20))
    tri.rotation = 90.0
    tri.fill.solid()
    tri.fill.fore_color.rgb = _rgb(pal["accent_graphic"])
    tri.line.fill.background()
    _strip_shape_shadow(tri)

    n = min(6, len(milestones))
    col_w = line_w / max(1, n)
    dot_d = 0.34
    for idx, ms in enumerate(milestones[:n]):
        cx = line_left + col_w * (idx + 0.5)
        is_filled = bool(ms.get("filled", idx == n - 1))

        # Year label above circle
        _add_jp_textbox(
            slide, cx - col_w * 0.46, axis_y - 0.68, col_w * 0.92, 0.40,
            str(ms.get("date") or ""), theme, 16.0, pal["accent_text"] if is_filled else pal["text"], bold=True, align="center", anchor="bottom"
        )

        # Open white-fill circle ○ (past) or Solid filled circle ● (current/milestone)
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - dot_d / 2.0), Inches(axis_y - dot_d / 2.0 + 0.02), Inches(dot_d), Inches(dot_d))
        oval.fill.solid()
        oval.fill.fore_color.rgb = _rgb(pal["accent_graphic"] if is_filled else "#FFFFFF")
        oval.line.color.rgb = _rgb(pal["accent_graphic"])
        oval.line.width = Pt(3.0)
        _strip_shape_shadow(oval)

        # Short vertical drop tick below circle
        _add_vline(slide, cx - 0.008, axis_y + dot_d / 2.0 + 0.04, 0.20, pal["accent_graphic"], thickness_in=0.016)

        # Title + short detail directly on pure white
        m_title = str(ms.get("title") or "")
        m_desc = str(ms.get("detail") or "")
        _add_jp_textbox(
            slide, cx - col_w * 0.46, axis_y + dot_d / 2.0 + 0.28, col_w * 0.92, 0.50,
            m_title, theme, 14.0, pal["accent_text"] if is_filled else pal["text"], bold=True, align="center", line_spacing=1.20
        )
        if m_desc:
            desc_align = "left" if _estimate_lines(m_desc, col_w * 0.92, 12.0) >= 2 else "center"
            _add_jp_textbox(
                slide, cx - col_w * 0.46, axis_y + dot_d / 2.0 + 0.80, col_w * 0.92, max(0.8, bottom - (axis_y + dot_d / 2.0 + 0.82)),
                m_desc, theme, 12.0, pal["text_sub"], align=desc_align, line_spacing=1.24
            )
    return rendered


def _render_kpi_highlights(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """KPI highlights (`数字で見る`): Brand Circles OR Open Typographic — zero gray top-border cards."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    kpis = sl.get("kpis") or sl.get("metrics") or sl.get("stats") or sl.get("cards") or []
    rendered: set[str] = set()
    if not kpis and sl.get("hero_metric"):
        hm = sl["hero_metric"]
        kpis = [{"value": hm.get("value", ""), "label": hm.get("label", ""), "note": hm.get("delta", "")}]
        rendered.add("hero_metric")
    if not kpis:
        return _render_bullets_general(slide, sl, body, theme)

    kpi_style = (sl.get("kpi_style") or "circles").strip().lower()
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    n = min(4, len(kpis))

    if kpi_style == "circles":
        # Crisp brand circles directly on pure white
        gap = 0.34
        max_d = min(2.65, (w - gap * (n - 1)) / n)
        total_row_w = n * max_d + (n - 1) * gap
        start_x = x + (w - total_row_w) / 2.0
        circ_top = top + (0.14 if bullets else max(0.25, (h - max_d - 0.65) * 0.42))

        solid_fill = pal["accent_text"]  # guaranteed WCAG AA (>=4.5:1) with crisp pure white text
        for idx, kpi in enumerate(kpis[:n]):
            cx = start_x + idx * (max_d + gap)
            is_solid = (idx % 2 == 0)
            fill_c = solid_fill if is_solid else "#FFFFFF"
            txt_c = "#FFFFFF" if is_solid else pal["accent_text"]
            sub_c = "#E6F4FC" if is_solid else pal["text_sub"]

            oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(circ_top), Inches(max_d), Inches(max_d))
            oval.fill.solid()
            oval.fill.fore_color.rgb = _rgb(fill_c)
            oval.line.color.rgb = _rgb(solid_fill if is_solid else pal["accent_graphic"])
            oval.line.width = Pt(2.75)
            _strip_shape_shadow(oval)

            # Label inside top of circle
            _add_jp_textbox(
                slide, cx + 0.24, circ_top + max_d * 0.17, max_d - 0.48, 0.42,
                str(kpi.get("label") or ""), theme, 12.5, txt_c, bold=True, align="center", anchor="middle"
            )

            # Split huge number + crisp unit inline (e.g. "1,000+" bold 30pt + "件" 14pt)
            raw_val = str(kpi.get("value") or "").strip()
            m = NUMERIC_UNIT_SPLIT_RE.match(raw_val)
            num_box = slide.shapes.add_textbox(Inches(cx + 0.12), Inches(circ_top + max_d * 0.36), Inches(max_d - 0.24), Inches(0.76))
            ntf = num_box.text_frame
            _configure_tf(ntf, margin_l=0.0, margin_r=0.0, margin_t=0.0, margin_b=0.0, anchor="middle")
            np = ntf.paragraphs[0]
            np.alignment = PP_ALIGN.CENTER
            _set_paragraph_no_bullet(np)
            if m and m.group(2):
                r1 = np.add_run()
                r1.text = m.group(1)
                num_pt = 32.0 if len(m.group(1)) <= 5 else 27.0
                _set_run_font(r1, theme["font"], num_pt, txt_c, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])
                unit_str = m.group(2).strip()
                # Authentic JP typography: no awkward space before CJK counters (万/億/件/社/名/%)
                needs_space = bool(unit_str and unit_str[0].isascii() and unit_str[0].isalpha())
                r2 = np.add_run()
                r2.text = f" {unit_str}" if needs_space else unit_str
                _set_run_font(r2, theme["font"], 14.0, txt_c, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])
            else:
                r1 = np.add_run()
                r1.text = raw_val
                _set_run_font(r1, theme["font"], 28.0, txt_c, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])

            if kpi.get("note"):
                _add_jp_textbox(
                    slide, cx + 0.28, circ_top + max_d * 0.68, max_d - 0.56, 0.50,
                    str(kpi["note"]), theme, 11.0, sub_c, align="center", anchor="top", line_spacing=1.15
                )

        if bullets:
            b_top = circ_top + max_d + 0.36
            _add_hline(slide, x, b_top - 0.10, w, pal["border"], thickness_in=0.010)
            _add_jp_bullets(slide, x, b_top, w, max(0.8, bottom - b_top), bullets, theme, font_pt=13.5, space_after_pt=6.0)
            rendered.add("bullets")
        return rendered

    # Mode "typographic": Open giant numbers on pure white separated only by vertical hairlines
    col_w = w / n
    y_top = top + (0.20 if bullets else h * 0.22)
    for idx, kpi in enumerate(kpis[:n]):
        kx = x + idx * col_w
        if idx > 0:
            _add_vline(slide, kx, y_top + 0.15, 1.85, pal["border"], thickness_in=0.010)
        _add_jp_textbox(slide, kx + 0.18, y_top, col_w - 0.36, 0.38, str(kpi.get("label") or ""), theme, 13.0, pal["text_sub"], bold=True, align="center")
        _add_jp_textbox(slide, kx + 0.10, y_top + 0.44, col_w - 0.20, 0.92, str(kpi.get("value") or ""), theme, 38.0, pal["accent_text"], bold=True, align="center", anchor="middle")
        if kpi.get("note"):
            note_txt = str(kpi["note"])
            note_align = "left" if _estimate_lines(note_txt, col_w - 0.36, 11.5) >= 2 else "center"
            _add_jp_textbox(slide, kx + 0.18, y_top + 1.44, col_w - 0.36, 0.55, note_txt, theme, 11.5, pal["muted"], align=note_align)
    if bullets:
        b_top = y_top + 2.25
        _add_jp_bullets(slide, x, b_top, w, max(0.8, bottom - b_top), bullets, theme, font_pt=13.5)
        rendered.add("bullets")
    return rendered


def _render_summary_horensou(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Executive summary label-rows directly on pure white + crisp evidence table below."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    callout = (sl.get("callout") or "").strip()
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    has_table = bool(sl.get("table") and sl["table"].get("headers"))
    rendered: set[str] = set()

    # Build clean Label | Content rows directly on pure white!
    rows_spec: list[tuple[str, str, bool]] = []
    if callout:
        m = re.match(r"^([^：:]+)[：:]\s*(.+)$", callout)
        if m:
            rows_spec.append((m.group(1).strip(), m.group(2).strip(), True))
        else:
            rows_spec.append(("承認事項", callout, True))
        rendered.add("callout")
    for b in bullets:
        clean_b = _strip_manual_bullet(b)
        m = LABEL_BULLET_RE.match(clean_b)
        if m:
            rows_spec.append((m.group(1).strip(), m.group(2).strip(), False))
        else:
            rows_spec.append(("要点", clean_b, False))
    if bullets:
        rendered.add("bullets")

    cur_y = top
    label_w = 2.05
    val_w = w - label_w - 0.25
    top_budget = h * (0.48 if has_table else 0.94)
    row_h = min(0.56, top_budget / max(1, len(rows_spec))) if rows_spec else 0.0

    for idx, (lbl, val, is_key) in enumerate(rows_spec):
        if is_key:
            _add_flat_rect(slide, x, cur_y, w, row_h, fill_hex=pal["accent_soft"])
        _add_jp_textbox(
            slide, x + 0.10, cur_y, label_w - 0.12, row_h,
            lbl, theme, 13.0, pal["accent_text"] if is_key else pal["text"], bold=True, anchor="middle", margin_l=0.0
        )
        _add_jp_textbox(
            slide, x + label_w + 0.12, cur_y, val_w, row_h,
            val, theme, 13.0 if is_key else 12.5, pal["accent_text"] if is_key else pal["text"], bold=is_key, anchor="middle", margin_l=0.0
        )
        _add_hline(slide, x, cur_y + row_h, w, pal["border"], thickness_in=0.008)
        cur_y += row_h

    if has_table:
        t_top = cur_y + 0.28
        _add_block_heading(slide, x, t_top, w, sl.get("evidence_heading") or "主要根拠・評価サマリー", theme, font_pt=13.5)
        _add_jp_table(slide, x, t_top + 0.34, w, max(1.2, bottom - (t_top + 0.34)), sl["table"], theme)
        rendered.add("table")

    return rendered


def _render_two_col(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any], is_as_is_to_be: bool = False) -> set[str]:
    """Authentic Japanese two-column layout:
    - Standard `two_col`: open typographic columns on pure white separated by whitespace + single crisp hairline (ZERO giant empty boxes).
    - `as_is_to_be`: content-fitted height (never stretches 2 bullets to full slide height), soft borderless left panel -> arrow -> focal bordered white right panel.
    """
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    callout = (sl.get("callout") or "").strip()
    takeaway_h = 0.52 if callout else 0.0
    avail_h = max(1.6, h - (takeaway_h + 0.24 if callout else 0.0))
    gap = 0.60 if is_as_is_to_be else 0.52
    col_w = (w - gap) / 2.0
    left_x, right_x = x, x + col_w + gap
    rendered: set[str] = set()

    lang_code = str(theme.get("lang") or "ja-JP").lower()
    if lang_code.startswith("vi"):
        def_l = "Hiện trạng (As-Is)" if is_as_is_to_be else "Bối cảnh / Hiện trạng"
        def_r = "Đề xuất (To-Be)" if is_as_is_to_be else "Giải pháp / Điểm chính"
    elif lang_code.startswith("en"):
        def_l = "Current (As-Is)" if is_as_is_to_be else "Context / Current"
        def_r = "Proposed (To-Be)" if is_as_is_to_be else "Approach / Outcome"
    else:
        def_l = "現行（As-Is）" if is_as_is_to_be else "現状・前提"
        def_r = "提案（To-Be）" if is_as_is_to_be else "方針・効果"

    def _col_bullets(c_obj: Any) -> list[str]:
        if not isinstance(c_obj, dict):
            return []
        raw = c_obj.get("bullets") or c_obj.get("items") or c_obj.get("points") or []
        if isinstance(raw, str):
            raw = [ln for ln in raw.splitlines() if ln.strip()]
        out_b = [str(b) for b in raw if str(b).strip()]
        if not out_b:
            fallback_txt = str(c_obj.get("desc") or c_obj.get("text") or c_obj.get("body") or "").strip()
            if fallback_txt:
                out_b = [ln.strip() for ln in fallback_txt.splitlines() if ln.strip()]
        return out_b

    cols = sl.get("columns")
    if isinstance(cols, list) and len(cols) >= 2:
        l_title = str(cols[0].get("title") or cols[0].get("heading") or def_l)
        r_title = str(cols[1].get("title") or cols[1].get("heading") or def_r)
        l_bullets = _col_bullets(cols[0])
        r_bullets = _col_bullets(cols[1])
    elif isinstance(sl.get("left"), dict) or isinstance(sl.get("right"), dict):
        l_obj = sl.get("left") if isinstance(sl.get("left"), dict) else {}
        r_obj = sl.get("right") if isinstance(sl.get("right"), dict) else {}
        l_title = str(l_obj.get("title") or l_obj.get("heading") or def_l)
        r_title = str(r_obj.get("title") or r_obj.get("heading") or def_r)
        l_bullets = _col_bullets(l_obj)
        r_bullets = _col_bullets(r_obj)
    elif isinstance(sl.get("as_is"), dict) or isinstance(sl.get("to_be"), dict):
        l_obj = sl.get("as_is") if isinstance(sl.get("as_is"), dict) else {}
        r_obj = sl.get("to_be") if isinstance(sl.get("to_be"), dict) else {}
        l_title = str(l_obj.get("title") or l_obj.get("heading") or def_l)
        r_title = str(r_obj.get("title") or r_obj.get("heading") or def_r)
        l_bullets = _col_bullets(l_obj)
        r_bullets = _col_bullets(r_obj)
    elif sl.get("left_bullets") or sl.get("right_bullets"):
        l_title = str(sl.get("left_title") or def_l)
        r_title = str(sl.get("right_title") or def_r)
        l_bullets = [str(b) for b in (sl.get("left_bullets") or []) if str(b).strip()]
        r_bullets = [str(b) for b in (sl.get("right_bullets") or []) if str(b).strip()]
    else:
        all_b = [str(b) for b in (sl.get("bullets") or []) if str(b).strip()]
        mid = max(1, (len(all_b) + 1) // 2)
        l_title, r_title = def_l, def_r
        l_bullets, r_bullets = all_b[:mid], all_b[mid:]
        if all_b:
            rendered.add("bullets")

    if not l_bullets and not r_bullets and not sl.get("images"):
        if sl.get("table"):
            return _render_table_layout(slide, sl, body, theme)
        if _has_valid_chart_data(sl.get("chart")):
            return _render_chart_layout(slide, sl, body, theme)

    max_n = max(len(l_bullets), len(r_bullets), 1)
    b_pt = 14.0 if max_n <= 3 else (13.0 if max_n <= 5 else 12.0)
    b_gap = 12.0 if max_n <= 4 else 8.0

    def _needed_h(items: list[str], inner_w: float) -> float:
        if not items:
            return 1.2
        lines_total = sum(max(1, _estimate_lines(BOLD_MARKDOWN_RE.sub(r"\1", it), inner_w - 0.22, b_pt)) for it in items)
        text_in = (lines_total * (b_pt * 1.38) + max(0, len(items) - 1) * b_gap) / 72.0
        return 0.72 + text_in + 0.34

    has_right_img = bool(sl.get("images") and not r_bullets)
    content_h = avail_h if has_right_img else min(avail_h, max(1.95, _needed_h(l_bullets, col_w - 0.44), _needed_h(r_bullets, col_w - 0.44)))

    if is_as_is_to_be:
        # Vertically balance compact As-Is -> To-Be panels so short content never sits inside a giant empty box
        panel_y = top + max(0.0, (avail_h - content_h) * 0.28)
        _add_flat_rect(slide, left_x, panel_y, col_w, content_h, fill_hex=pal["surface"], border_hex=None, rounded=False)
        _add_flat_rect(
            slide, right_x, panel_y, col_w, content_h,
            fill_hex="#FFFFFF", border_hex=pal["accent_graphic"], border_pt=1.5, rounded=False
        )
        tri = slide.shapes.add_shape(
            MSO_SHAPE.ISOSCELES_TRIANGLE,
            Inches(left_x + col_w + 0.18), Inches(panel_y + content_h / 2.0 - 0.16),
            Inches(0.24), Inches(0.32)
        )
        tri.rotation = 90.0
        tri.fill.solid()
        tri.fill.fore_color.rgb = _rgb(pal["accent_graphic"])
        tri.line.fill.background()
        _strip_shape_shadow(tri)

        _add_jp_textbox(slide, left_x + 0.24, panel_y + 0.20, col_w - 0.48, 0.36, l_title, theme, 15.5, pal["text_sub"], bold=True, margin_l=0.0)
        _add_jp_textbox(slide, right_x + 0.24, panel_y + 0.20, col_w - 0.48, 0.36, r_title, theme, 15.5, pal["accent_text"], bold=True, margin_l=0.0)
        _add_hline(slide, left_x + 0.24, panel_y + 0.60, col_w - 0.48, pal["border"], thickness_in=0.010)
        _add_hline(slide, right_x + 0.24, panel_y + 0.60, col_w - 0.48, pal["accent_graphic"], thickness_in=0.014)

        _add_jp_bullets(slide, left_x + 0.24, panel_y + 0.72, col_w - 0.48, max(0.8, content_h - 0.88), l_bullets, theme, font_pt=b_pt, space_after_pt=b_gap)
        if has_right_img:
            _add_image_aspect_safe(slide, right_x + 0.18, panel_y + 0.72, col_w - 0.36, max(0.8, content_h - 0.88), sl["images"][0], theme)
            rendered.add("images")
        else:
            _add_jp_bullets(slide, right_x + 0.24, panel_y + 0.72, col_w - 0.48, max(0.8, content_h - 0.88), r_bullets, theme, font_pt=b_pt, space_after_pt=b_gap)
    else:
        # Open typographic Japanese 2-column layout directly on pure white (no gray/white boxes!)
        col_y = top + max(0.0, (avail_h - content_h) * 0.14)
        _add_jp_textbox(slide, left_x, col_y, col_w, 0.38, l_title, theme, 15.5, pal["text"], bold=True, margin_l=0.0)
        _add_jp_textbox(slide, right_x, col_y, col_w, 0.38, r_title, theme, 15.5, pal["accent_text"], bold=True, margin_l=0.0)
        _add_hline(slide, left_x, col_y + 0.42, col_w, pal["border_strong"], thickness_in=0.016)
        _add_hline(slide, right_x, col_y + 0.42, col_w, pal["accent_graphic"], thickness_in=0.020)
        # Single clean vertical hairline separating the two columns
        _add_vline(slide, left_x + col_w + gap / 2.0, col_y + 0.06, min(avail_h - 0.10, content_h), pal["border"], thickness_in=0.010)

        body_y = col_y + 0.58
        body_h = max(0.8, avail_h - (body_y - top))
        _add_jp_bullets(slide, left_x, body_y, col_w, body_h, l_bullets, theme, font_pt=b_pt, space_after_pt=b_gap)
        if has_right_img:
            _add_image_aspect_safe(slide, right_x, body_y, col_w, body_h, sl["images"][0], theme)
            rendered.add("images")
        else:
            _add_jp_bullets(slide, right_x, body_y, col_w, body_h, r_bullets, theme, font_pt=b_pt, space_after_pt=b_gap)

    if callout:
        badge_default = "Điểm chính" if lang_code.startswith("vi") else ("Key Takeaway" if lang_code.startswith("en") else "示唆")
        _add_takeaway_strip(slide, x, bottom - takeaway_h, w, takeaway_h, callout, theme, badge=sl.get("callout_badge") or badge_default)
        rendered.add("callout")
    return rendered


def _render_pillars(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Multi-pillar columns: content-fitted Japanese columns with crisp header bars and compact bottom badges (zero giant empty vertical void)."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    cols = sl.get("columns") or sl.get("pillars") or sl.get("cards") or []
    rendered: set[str] = set()
    if not cols:
        cols = [{"title": f"柱 {i+1}", "bullets": [b]} for i, b in enumerate((sl.get("bullets") or sl.get("items") or [])[:4])]
        if sl.get("bullets"):
            rendered.add("bullets")
    # Normalize alternate keys inside each pillar column
    norm_cols: list[dict[str, Any]] = []
    for c in cols:
        if not isinstance(c, dict):
            continue
        c_bullets = c.get("bullets") or c.get("items") or c.get("points") or []
        if not c_bullets and (c.get("desc") or c.get("text")):
            c_bullets = [ln.strip() for ln in str(c.get("desc") or c.get("text")).splitlines() if ln.strip()]
        norm_cols.append({
            **c,
            "title": c.get("title") or c.get("heading") or c.get("name") or "",
            "bullets": c_bullets,
            "foot": c.get("foot") or c.get("footer") or c.get("badge") or c.get("note") or "",
        })
    cols = norm_cols
    if not cols:
        return _render_bullets_general(slide, sl, body, theme)
    n = max(1, min(4, len(cols)))
    gap = 0.30
    col_w = (w - gap * (n - 1)) / n

    has_callout = bool(sl.get("callout"))
    takeaway_h = 0.52 if has_callout else 0.0
    max_col_bottom = bottom - (takeaway_h + 0.24 if has_callout else 0.0)
    avail_total_h = max(1.8, max_col_bottom - top)
    has_any_foot = any(c.get("foot") for c in cols[:n])
    foot_h = 0.44 if has_any_foot else 0.0
    hdr_h = 0.52
    any_hl = any(c.get("highlight") for c in cols[:n])
    has_any_img = any(c.get("image") and Path(str(c["image"])).exists() for c in cols[:n])

    # Estimate actual needed text height so columns never leave a huge 2.5" empty void above foot badges
    b_pt = 13.5 if n <= 3 else 12.5
    b_gap = 10.0 if n <= 3 else 8.0
    if has_any_img:
        block_h = avail_total_h
    else:
        max_bullets_h = 1.15
        for col in cols[:n]:
            items = [_strip_manual_bullet(str(b)) for b in (col.get("bullets") or []) if str(b).strip()]
            if not items:
                continue
            lines_sum = sum(max(1, _estimate_lines(BOLD_MARKDOWN_RE.sub(r"\1", it), col_w - 0.36, b_pt)) for it in items)
            est_in = (lines_sum * (b_pt * 1.40) + max(0, len(items) - 1) * b_gap) / 72.0
            max_bullets_h = max(max_bullets_h, est_in)
        needed_h = hdr_h + 0.20 + max_bullets_h + 0.28 + (foot_h + 0.14 if foot_h else 0.0)
        block_h = min(avail_total_h, max(2.20, needed_h))

    # Vertically balance compact block cleanly inside the body region
    block_top = top + max(0.0, (avail_total_h - block_h) * 0.22)
    col_bottom = block_top + block_h

    for idx, col in enumerate(cols[:n]):
        cx = x + idx * (col_w + gap)
        is_hl = bool(col.get("highlight"))
        hdr_bg = pal["accent_text"] if (is_hl or not any_hl) else "#EAEEF2"
        if not any_hl and idx == 0:
            hdr_bg = pal["dark_primary"]
        elif not any_hl and idx == 1:
            hdr_bg = pal["accent_text"]
        elif not any_hl and idx == 2:
            hdr_bg = _blend_hex(pal["dark_primary"], pal["accent_text"], 0.45)
        hdr_txt = "#FFFFFF" if (is_hl or not any_hl) else pal["text"]

        # Crisp solid header strip
        _add_flat_rect(slide, cx, block_top, col_w, hdr_h, fill_hex=hdr_bg)
        _add_jp_textbox(
            slide, cx + 0.14, block_top, col_w - 0.28, hdr_h,
            str(col.get("title") or ""), theme, 14.0, hdr_txt, bold=True, align="center", anchor="middle", margin_l=0.0
        )

        # Content directly on PURE WHITE; highlighted column gets a compact content-fitted border (never stretched to floor!)
        body_y = block_top + hdr_h + 0.18
        body_avail = max(1.0, col_bottom - foot_h - body_y - (0.14 if foot_h else 0.0))
        if is_hl:
            _add_flat_rect(slide, cx, block_top + hdr_h, col_w, col_bottom - (block_top + hdr_h), fill_hex="#FFFFFF", border_hex=pal["accent_graphic"], border_pt=1.0)
        if col.get("image") and Path(str(col["image"])).exists():
            _add_image_aspect_safe(slide, cx, block_top + hdr_h + 0.10, col_w, body_avail, {"path": col["image"], "fit": "cover"}, theme)
        else:
            _add_jp_bullets(slide, cx + 0.12, body_y, col_w - 0.24, body_avail, col.get("bullets") or [], theme, font_pt=b_pt, space_after_pt=b_gap)

        if col.get("foot"):
            fy = col_bottom - foot_h
            _add_flat_rect(slide, cx + (0.08 if is_hl else 0.0), fy, col_w - (0.16 if is_hl else 0.0), foot_h - (0.06 if is_hl else 0.0), fill_hex=pal["accent_soft"] if is_hl else pal["surface"])
            _add_jp_textbox(
                slide, cx + 0.12, fy, col_w - 0.24, foot_h - (0.06 if is_hl else 0.0),
                str(col["foot"]), theme, 12.0, pal["accent_text"] if is_hl else pal["text_sub"], bold=True, align="center", anchor="middle"
            )

    if has_callout:
        _add_takeaway_strip(slide, x, bottom - takeaway_h, w, takeaway_h, str(sl["callout"]), theme, badge=sl.get("callout_badge") or "示唆")
        rendered.add("callout")
    return rendered


def _render_chevron_flow(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Horizontal chevron process flow + open white bullets + deliverable boxes + optional takeaway."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    raw_steps = sl.get("steps") or sl.get("stages") or sl.get("phases") or sl.get("nodes") or []
    steps = [
        {
            **st,
            "title": st.get("title") or st.get("name") or st.get("label") or f"工程 {i+1}",
            "bullets": st.get("bullets") or st.get("items") or ([str(st.get("detail") or st.get("desc") or st.get("text"))] if (st.get("detail") or st.get("desc") or st.get("text")) else []),
        }
        for i, st in enumerate(raw_steps) if isinstance(st, dict)
    ] or [
        {"title": f"Step {i+1}", "bullets": [_strip_manual_bullet(str(b))]}
        for i, b in enumerate((sl.get("bullets") or sl.get("items") or [])[:5])
    ]
    rendered: set[str] = set()
    if sl.get("bullets") and not sl.get("steps"):
        rendered.add("bullets")
    if not steps:
        return rendered

    n = min(5, len(steps))
    has_callout = bool(sl.get("callout"))
    has_out = any(st.get("out") or st.get("deliverable") for st in steps[:n])
    takeaway_h = 0.52 if has_callout else 0.0
    out_h = 0.56 if has_out else 0.0
    chev_h = 0.60
    gap = 0.08
    step_w = (w - gap * (n - 1)) / n

    # Graduated dark-to-light chevron tones with guaranteed WCAG AA text contrast
    tones = [
        (pal["dark_primary"], "#FFFFFF"),
        (_blend_hex(pal["dark_primary"], pal["accent_text"], 0.45), "#FFFFFF"),
        (pal["accent_text"], "#FFFFFF"),
        (_blend_hex(pal["accent_graphic"], "#FFFFFF", 0.22), pal["dark_primary"]),
        ("#E5EAEF", pal["text"]),
    ]

    # Estimate actual bullet height across steps to optically center the entire flow + callout (zero 3-inch dead void!)
    b_pt = 12.5 if n <= 4 else 12.0
    max_bullets_h = 0.70
    for st in steps[:n]:
        d_list = st.get("bullets") if isinstance(st.get("bullets"), list) else ([str(st.get("detail"))] if st.get("detail") else [])
        clean_d = [_strip_manual_bullet(str(b)) for b in d_list if str(b).strip()]
        if clean_d:
            lines_s = sum(max(1, _estimate_lines(BOLD_MARKDOWN_RE.sub(r"\1", it), max(1.0, step_w - 0.14), b_pt)) for it in clean_d)
            est_h = (lines_s * (b_pt * 1.42) + max(0, len(clean_d) - 1) * 10.0) / 72.0
            max_bullets_h = max(max_bullets_h, est_h)
    max_bullets_cap = max(0.9, h - chev_h - 0.24 - (out_h + 0.24 if has_out else 0.0) - (takeaway_h + 0.40 if has_callout else 0.0))
    eff_bullets_h = min(max_bullets_cap, max_bullets_h + 0.14)
    total_block_h = chev_h + 0.24 + eff_bullets_h + (out_h + 0.22 if has_out else 0.0) + (takeaway_h + 0.40 if has_callout else 0.0)
    flow_top = top + min(0.85, max(0.0, (h - total_block_h) * 0.36))
    b_top = flow_top + chev_h + 0.24
    out_top = min(bottom - takeaway_h - (0.32 if has_callout else 0.0) - out_h, b_top + eff_bullets_h + 0.20)
    flow_bottom = (out_top + out_h) if has_out else (b_top + eff_bullets_h)

    for idx, st in enumerate(steps[:n]):
        sx = x + idx * (step_w + gap)
        fill_c, txt_c = tones[min(idx, len(tones) - 1)]

        chev = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(sx), Inches(flow_top), Inches(step_w), Inches(chev_h))
        chev.fill.solid()
        chev.fill.fore_color.rgb = _rgb(fill_c)
        chev.line.fill.background()
        _strip_shape_shadow(chev)
        tf = chev.text_frame
        _configure_tf(tf, margin_l=0.22, margin_r=0.20, margin_t=0.04, margin_b=0.04, anchor="middle")
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        _set_paragraph_no_bullet(p)
        r = p.add_run()
        r.text = str(st.get("title") or f"工程 {idx+1}")
        _set_run_font(r, theme["font"], 13.0, txt_c, bold=True, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])

        # Open white bullets directly beneath chevron (NO gray box!)
        detail_list = st.get("bullets") if isinstance(st.get("bullets"), list) else ([str(st.get("detail"))] if st.get("detail") else [])
        _add_jp_bullets(slide, sx + 0.04, b_top, step_w - 0.08, eff_bullets_h, detail_list, theme, font_pt=b_pt, space_after_pt=10.0)

        # Deliverable box (`成果物` or custom `out_label`)
        deliv = str(st.get("out") or st.get("deliverable") or "").strip()
        if has_out and deliv:
            out_lbl = str(st.get("out_label") or sl.get("out_label") or "成果物")
            _add_flat_rect(slide, sx + 0.06, out_top, step_w - 0.12, out_h, fill_hex=pal["surface"], border_hex=pal["border"], border_pt=0.75)
            _add_jp_textbox(slide, sx + 0.14, out_top + 0.04, step_w - 0.28, 0.20, out_lbl, theme, theme["min_pt"], pal["muted"], margin_l=0.0)
            _add_jp_textbox(slide, sx + 0.14, out_top + 0.24, step_w - 0.28, 0.28, deliv, theme, 12.0, pal["text"], bold=True, margin_l=0.0)

    if has_callout:
        callout_y = min(bottom - takeaway_h, flow_bottom + 0.38)
        _add_takeaway_strip(slide, x, callout_y, w, takeaway_h, str(sl["callout"]), theme, badge=sl.get("callout_badge") or "示唆")
        rendered.add("callout")
    return rendered


def _render_table_layout(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    tbl = sl.get("table")
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    callout = (sl.get("callout") or "").strip()
    rendered: set[str] = set()

    if tbl and _has_valid_chart_data(sl.get("chart")):
        gap = 0.42
        chart_first = bool(sl.get("chart_left", False))
        n_cols = len(tbl.get("headers") or [])
        tbl_ratio = 0.55 if n_cols >= 5 else 0.48
        if chart_first:
            left_w = w * 0.43
            right_w = w - left_w - gap
            _add_jp_chart(slide, x, top, left_w, h, sl["chart"], theme, draw_heading=True)
            rendered.add("chart")
            y_t = _add_block_heading(slide, x + left_w + gap, top, right_w, sl.get("table_heading") or "主要項目一覧", theme, font_pt=13.5)
            _add_jp_table(slide, x + left_w + gap, y_t + 0.06, right_w, bottom - y_t - 0.06, tbl, theme)
            rendered.add("table")
        else:
            left_w = w * tbl_ratio
            right_w = w - left_w - gap
            y_t = _add_block_heading(slide, x, top, left_w, sl.get("table_heading") or "比較一覧", theme, font_pt=13.5)
            c_top = y_t + 0.06
            note_items = ([callout] if callout else []) + bullets
            tbl_budget = (bottom - c_top - 1.30) if note_items else (bottom - c_top)
            act_h = _add_jp_table(slide, x, c_top, left_w, max(1.6, tbl_budget), tbl, theme)
            rendered.add("table")
            if note_items:
                n_top = c_top + act_h + 0.24
                _add_jp_bullets(slide, x, n_top, left_w, max(0.8, bottom - n_top), note_items, theme, font_pt=12.0, space_after_pt=6.0)
                if callout:
                    rendered.add("callout")
                if bullets:
                    rendered.add("bullets")
            _add_jp_chart(slide, x + left_w + gap, top, right_w, h, sl["chart"], theme, draw_heading=True)
            rendered.add("chart")
        return rendered

    has_substantive_bullets = len(bullets) >= 2 or (len(bullets) == 1 and len(bullets[0]) >= 85)
    if tbl and has_substantive_bullets and len(tbl.get("headers") or tbl.get("columns") or []) <= 4:
        gap = 0.40
        left_w = w * 0.56
        right_w = w - left_w - gap
        y_t = _add_block_heading(slide, x, top, left_w, sl.get("table_heading") or "データ一覧", theme, font_pt=13.5)
        _add_jp_table(slide, x, y_t + 0.06, left_w, bottom - y_t - 0.06, tbl, theme)
        rendered.add("table")
        y_r = _add_block_heading(slide, x + left_w + gap, top, right_w, sl.get("sowhat_heading") or "読み取り・ポイント", theme, font_pt=13.5)
        _add_jp_bullets(slide, x + left_w + gap, y_r + 0.06, right_w, bottom - y_r - 0.06, bullets, theme, font_pt=13.5)
        rendered.add("bullets")
        return rendered

    if tbl:
        takeaway_h = 0.56 if callout else (0.95 if bullets else 0.0)
        tbl_max_h = max(1.6, h - (takeaway_h + 0.28 if takeaway_h else 0.0))
        before_len = len(slide.shapes)
        actual_h = _add_jp_table(slide, x, top, w, tbl_max_h, tbl, theme)
        rendered.add("table")
        total_block_h = actual_h + (takeaway_h + 0.28 if takeaway_h else 0.0)
        v_shift = min(0.75, max(0.0, (h - total_block_h) * 0.36))
        if v_shift > 0.04 and len(slide.shapes) > before_len:
            for sh in list(slide.shapes)[before_len:]:
                sh.top = int(round(sh.top + Inches(v_shift)))
        eff_tbl_bottom = top + v_shift + actual_h
        if callout:
            _add_takeaway_strip(slide, x, min(bottom - takeaway_h, eff_tbl_bottom + 0.28), w, takeaway_h, callout, theme, badge=sl.get("callout_badge") or "示唆")
            rendered.add("callout")
        elif bullets:
            b_top = min(bottom - takeaway_h, eff_tbl_bottom + 0.24)
            _add_jp_bullets(slide, x, b_top, w, max(0.6, bottom - b_top), bullets, theme, font_pt=12.5)
            rendered.add("bullets")
        return rendered

    return _render_bullets_general(slide, sl, body, theme)


def _render_chart_layout(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Chart layout: left clean axis-free chart + right open-white insights + optional bottom takeaway."""
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    chart_dict = sl.get("chart")
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    callout = (sl.get("callout") or "").strip()
    hm = sl.get("hero_metric")
    rendered: set[str] = set()

    if not _has_valid_chart_data(chart_dict):
        if sl.get("table"):
            return _render_table_layout(slide, sl, body, theme)
        return _render_bullets_general(slide, sl, body, theme)

    takeaway_h = 0.54 if callout else 0.0
    main_h = h - (takeaway_h + 0.26 if callout else 0.0)
    has_right = bool(bullets or hm)

    if has_right:
        gap = 0.44
        left_w = w * 0.56
        right_w = w - left_w - gap
        rx = x + left_w + gap
        _add_jp_chart(slide, x, top, left_w, main_h, chart_dict, theme, draw_heading=True)
        rendered.add("chart")

        cur_y = _add_block_heading(slide, rx, top, right_w, sl.get("sowhat_heading") or "読み取り", theme, font_pt=14.0) + 0.10
        if hm:
            _add_jp_textbox(slide, rx, cur_y, right_w, 0.28, str(hm.get("label") or ""), theme, 12.0, pal["muted"], bold=True, margin_l=0.0)
            _add_jp_textbox(slide, rx, cur_y + 0.28, right_w, 0.48, f"{hm.get('value', '')}  {hm.get('delta', '')}".strip(), theme, 22.0, pal["accent_text"], bold=True, margin_l=0.0)
            cur_y += 0.86
            rendered.add("hero_metric")
        if bullets:
            _add_jp_bullets(slide, rx, cur_y, right_w, max(0.8, top + main_h - cur_y), bullets, theme, font_pt=13.5, space_after_pt=10.0)
            rendered.add("bullets")
    else:
        _add_jp_chart(slide, x, top, w, main_h, chart_dict, theme, draw_heading=True)
        rendered.add("chart")

    if callout:
        _add_takeaway_strip(slide, x, bottom - takeaway_h, w, takeaway_h, callout, theme)
        rendered.add("callout")
    return rendered


def _render_timeline_gantt(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    """Native editable Japanese Gantt with holiday band, colored 凡例, right margin column & clean Go/No-Go."""
    pal = theme["palette"]
    cud = theme["cud"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    tl_raw = sl.get("timeline")
    if isinstance(tl_raw, list) and tl_raw:
        return _render_milestone_timeline(slide, sl, body, theme)
    tl = tl_raw if isinstance(tl_raw, dict) else {}
    periods: list[str] = [str(p) for p in (tl.get("periods") or [])]
    tasks: list[dict[str, Any]] = tl.get("tasks") or []
    holidays: dict[int, str] = {int(k): str(v) for k, v in (tl.get("holidays") or {}).items()}
    rendered: set[str] = set()

    if not periods or not tasks:
        if sl.get("milestones"):
            return _render_milestone_timeline(slide, sl, body, theme)
        if sl.get("table"):
            return _render_table_layout(slide, sl, body, theme)
        return _render_chevron_flow(slide, sl, body, theme)

    _add_block_heading(slide, x, top, w * 0.50, tl.get("heading") or "全体スケジュール（営業日基準）", theme, font_pt=13.5)
    leg_box = slide.shapes.add_textbox(Inches(x + w * 0.46), Inches(top), Inches(w * 0.54), Inches(0.28))
    leg_tf = leg_box.text_frame
    _configure_tf(leg_tf, margin_l=0.0, margin_r=0.0, margin_t=0.0, margin_b=0.0, anchor="middle")
    leg_p = leg_tf.paragraphs[0]
    leg_p.alignment = PP_ALIGN.RIGHT
    _set_paragraph_no_bullet(leg_p)
    for seg, c_hex, is_b in [
        ("■ ", pal["accent_graphic"], True), ("自社担当　", pal["muted"], False),
        ("■ ", "#4A5568", True), ("先方・決裁　", pal["muted"], False),
        ("◆ ", pal["accent_graphic"], True), ("マイルストーン", pal["muted"], False),
    ]:
        lr = leg_p.add_run()
        lr.text = seg
        _set_run_font(lr, theme["font"], theme["min_pt"], c_hex, bold=is_b, min_pt=theme["min_pt"], lang=theme["lang"], latin_font=theme["latin_font"])

    has_gonogo = bool(sl.get("callout") or sl.get("bullets"))
    gonogo_h = 1.15 if has_gonogo else 0.0
    gantt_top = top + 0.36
    gantt_h = max(1.8, h - 0.36 - (gonogo_h + 0.26 if has_gonogo else 0.0))

    display_periods = periods + [""]
    n_p = len(display_periods)
    label_w, owner_w = w * 0.29, w * 0.10
    grid_x = x + label_w + owner_w
    grid_w = w - label_w - owner_w
    col_w = grid_w / n_p

    header_h = 0.52
    n_tasks = len(tasks)
    row_h = min(0.56, (gantt_h - header_h) / max(1, n_tasks))
    actual_gantt_h = header_h + row_h * n_tasks

    # Draw header background and holiday/grid background layers BEFORE border lines
    # so shaded holiday columns never paint over the header bottom border.
    _add_flat_rect(slide, x, gantt_top, w, header_h, fill_hex=pal["header_bg"])
    for p_i in range(n_p):
        cx = grid_x + p_i * col_w
        if p_i in holidays:
            _add_flat_rect(slide, cx, gantt_top + header_h, col_w, actual_gantt_h - header_h, fill_hex="#F1F3F5")
        if p_i > 0:
            _add_vline(slide, cx, gantt_top + header_h, actual_gantt_h - header_h, "#E5E7EB", thickness_in=0.008)

    _add_hline(slide, x, gantt_top, w, pal["border_strong"], thickness_in=0.014)
    _add_hline(slide, x, gantt_top + header_h, w, pal["border_strong"], thickness_in=0.016)

    _add_jp_textbox(slide, x + 0.08, gantt_top, label_w - 0.12, header_h, "タスク・工程", theme, 12.0, pal["text"], bold=True, anchor="middle")
    _add_jp_textbox(slide, x + label_w, gantt_top, owner_w, header_h, "担当", theme, 12.0, pal["text"], bold=True, align="center", anchor="middle")

    for p_i, p_lbl in enumerate(display_periods):
        cx = grid_x + p_i * col_w
        if p_i in holidays:
            _add_jp_textbox(
                slide, cx, gantt_top + 0.02, col_w, header_h - 0.04,
                f"{p_lbl}\n{holidays[p_i]}" if p_lbl else holidays[p_i],
                theme, theme["min_pt"], pal["muted"], bold=True, align="center", anchor="middle", line_spacing=1.05
            )
        elif p_lbl:
            _add_jp_textbox(slide, cx, gantt_top, col_w, header_h, p_lbl, theme, theme["min_pt"], pal["text"], bold=True, align="center", anchor="middle")

    for t_i, task in enumerate(tasks):
        ry = gantt_top + header_h + t_i * row_h
        is_last = t_i == n_tasks - 1
        _add_hline(slide, x, ry + row_h, w, pal["border_strong"] if is_last else "#E5E7EB", thickness_in=0.012 if is_last else 0.008)
        t_owner = str(task.get("owner") or "自社")
        is_client = any(k in t_owner for k in ("先方", "貴社", "顧客", "経理", "法務", "決裁"))
        bar_hex = "#4A5568" if is_client else pal["accent_graphic"]

        _add_jp_textbox(slide, x + 0.08, ry, label_w - 0.12, row_h, str(task.get("name") or ""), theme, 11.5, pal["text"], anchor="middle")
        _add_jp_textbox(slide, x + label_w, ry, owner_w, row_h, t_owner, theme, 11.5, cud["ok"] if is_client else pal["text_sub"], bold=True, align="center", anchor="middle")

        s_col = float(task.get("start", 0))
        e_col = float(task.get("end", s_col + 1))
        bx = grid_x + s_col * col_w + 0.03
        bw = max(0.22, (e_col - s_col) * col_w - 0.06)
        bh = min(0.24, row_h * 0.46)
        _add_flat_rect(slide, bx, ry + (row_h - bh) / 2.0, bw, bh, fill_hex=bar_hex)
        if task.get("milestone"):
            d_sz = 0.18
            dm = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(bx + bw - d_sz / 2.0), Inches(ry + (row_h - d_sz) / 2.0), Inches(d_sz), Inches(d_sz))
            dm.fill.solid()
            dm.fill.fore_color.rgb = _rgb(pal["accent_graphic"])
            dm.line.fill.background()
            _strip_shape_shadow(dm)
        date_lbl = str(task.get("date_label") or "").strip()
        if date_lbl:
            lbl_x = bx + bw + 0.10
            avail_r = (grid_x + grid_w) - lbl_x
            if avail_r >= 0.85:
                _add_jp_textbox(slide, lbl_x, ry, avail_r, row_h, date_lbl, theme, theme["min_pt"], pal["text_sub"], anchor="middle")
            else:
                _add_jp_textbox(slide, bx, ry, max(bw, 0.9), row_h, date_lbl, theme, theme["min_pt"], _best_text_on(bar_hex), align="center", anchor="middle")

    if has_gonogo:
        g_top = gantt_top + actual_gantt_h + 0.26
        y_r = _add_block_heading(slide, x, g_top, w, sl.get("gonogo_heading") or "移行判断基準（Go / No-Go）", theme, font_pt=13.5, color_hex=pal["accent_text"])
        items = ([sl["callout"]] if sl.get("callout") else []) + [str(b) for b in (sl.get("bullets") or [])]
        _add_jp_bullets(slide, x, y_r + 0.04, w, max(0.50, bottom - y_r - 0.04), items, theme, font_pt=12.0, space_after_pt=4.0)
        if sl.get("callout"):
            rendered.add("callout")
        if sl.get("bullets"):
            rendered.add("bullets")
    return rendered


def _render_bullets_general(slide, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> set[str]:
    pal = theme["palette"]
    x, w, top, bottom, h = body["x"], body["w"], body["top"], body["bottom"], body["h"]
    raw_b = sl.get("bullets") or sl.get("items") or sl.get("points") or []
    if isinstance(raw_b, str):
        raw_b = [ln for ln in raw_b.splitlines() if ln.strip()]
    bullets = [str(b) for b in raw_b if str(b).strip()]
    if not bullets and isinstance(sl.get("body"), str) and sl["body"].strip():
        bullets = [ln.strip() for ln in sl["body"].splitlines() if ln.strip()]
    callout = (sl.get("callout") or "").strip()
    images = sl.get("images") or []
    math_png = sl.get("math_png_path") or ""
    quote = sl.get("quote") if isinstance(sl.get("quote"), dict) else None
    code_block = (sl.get("code_block") or "").strip()
    rendered: set[str] = set()

    if math_png and Path(math_png).exists():
        gap = 0.40
        left_w = w * 0.46
        right_w = w - left_w - gap
        _add_flat_rect(slide, x, top, left_w, h, fill_hex=pal["surface"])
        _add_image_aspect_safe(slide, x + 0.16, top + 0.20, left_w - 0.32, h - 0.40, {"path": math_png}, theme)
        rendered.add("math_png_path")
        if bullets:
            _add_jp_bullets(slide, x + left_w + gap, top + 0.06, right_w, h - 0.12, bullets, theme, font_pt=14.0)
            rendered.add("bullets")
        return rendered

    if images:
        gap = 0.42
        if bullets:
            left_w = w * 0.50
            right_w = w - left_w - gap
            _add_jp_bullets(slide, x, top + 0.06, left_w, h - (0.72 if callout else 0.0), bullets, theme, font_pt=14.0, space_after_pt=10.0)
            rendered.add("bullets")
            _add_image_aspect_safe(slide, x + left_w + gap, top, right_w, h, images[0], theme)
            rendered.add("images")
            if callout:
                _add_takeaway_strip(slide, x, bottom - 0.54, left_w, 0.54, callout, theme)
                rendered.add("callout")
        else:
            _add_image_aspect_safe(slide, x, top, w, h, images[0], theme)
            rendered.add("images")
        return rendered

    cur_y = top
    if quote and quote.get("text"):
        q_full = f"「{quote['text']}」" + (f"\n—— {quote['author']}" if quote.get("author") else "")
        q_h = min(1.30, max(0.76, _estimate_lines(q_full, w - 0.4, 15.0) * 0.30 + 0.28))
        _add_flat_rect(slide, x, cur_y, w, q_h, fill_hex=pal["surface"])
        _add_jp_textbox(slide, x + 0.24, cur_y + 0.08, w - 0.48, q_h - 0.16, q_full, theme, 15.0, pal["text"], bold=True, anchor="middle")
        cur_y += q_h + 0.22
        rendered.add("quote")

    takeaway_h = 0.54 if callout else 0.0
    code_h = min(1.75, max(0.90, len(code_block.splitlines()) * 0.24 + 0.26)) if code_block else 0.0
    if bullets:
        b_avail = max(0.90, bottom - cur_y - (takeaway_h + 0.22 if callout else 0.0) - (code_h + 0.18 if code_block else 0.0))
        _add_jp_bullets(slide, x, cur_y, w, b_avail, bullets, theme, font_pt=14.5, space_after_pt=10.0)
        cur_y += min(b_avail, max(0.70, len(bullets) * 0.46)) + 0.16
        rendered.add("bullets")

    if code_block:
        cb_top = min(bottom - takeaway_h - code_h - (0.18 if callout else 0.0), cur_y)
        _add_flat_rect(slide, x, cb_top, w, code_h, fill_hex=pal["surface"], border_hex=pal["border"], border_pt=0.75)
        _add_jp_textbox(slide, x + 0.16, cb_top + 0.08, w - 0.32, code_h - 0.16, code_block, theme, theme["min_pt"], pal["text_sub"])
        rendered.add("code_block")

    if callout:
        _add_takeaway_strip(slide, x, bottom - takeaway_h, w, takeaway_h, callout, theme)
        rendered.add("callout")
    return rendered


def _render_closing(slide, prs, sl: dict[str, Any], meta: dict[str, Any], theme: dict[str, Any]) -> set[str]:
    """Back Cover (`裏表紙`): Official Master Template Closing BG OR Minimal Pure-White Japanese Closing."""
    pal = theme["palette"]
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    x_in = theme["x_in"]
    usable_w = w_in - 2 * x_in
    rendered: set[str] = set()

    bgs = theme.get("backgrounds") or {}
    pm = theme.get("pptx_master") or {}
    close_bg = bgs.get("closing")
    use_pptx_master_close = bool(pm.get("enabled")) and not close_bg
    close_style = (sl.get("closing_style") or ("template" if (close_bg or use_pptx_master_close) else "light")).strip().lower()
    title = (sl.get("title") or meta.get("organization") or "ご清聴ありがとうございました").strip()
    # Closing slide (`裏表紙`) only holds thank-you + contact info, never citation lines
    raw_contact = [str(b).strip() for b in (sl.get("bullets") or []) if str(b).strip()]
    contact_lines = [
        c for c in raw_contact
        if not re.match(r"^(?:出典|出所|※\s*会社紹介資料|Nguồn:|Source:)", _strip_manual_bullet(c), re.IGNORECASE)
    ]
    if raw_contact:
        rendered.add("bullets")

    if close_style == "template" and (use_pptx_master_close or _add_full_bleed_bg(slide, prs, close_bg)):
        is_dark_close = True if close_bg else bool(pm.get("closing_is_dark", False))
        tx = 0.85
        tw = float(bgs.get("divider_text_w_in", w_in - 1.70 if use_pptx_master_close else 7.80))
        title_clr = "#FFFFFF" if is_dark_close else pal["text"]
        accent_hl = (pal["accent_secondary"] or "#FFFFFF") if is_dark_close else pal["accent_text"]
        body_clr = "#E2ECF5" if is_dark_close else pal["text_sub"]
        _add_jp_textbox(slide, tx, 2.20, tw, 0.86, title, theme, 32.0, title_clr, bold=True, margin_l=0.0)
        _add_hline(slide, tx, 3.16, 2.6, accent_hl, thickness_in=0.040)
        y_c = 3.46
        if sl.get("subtitle"):
            _add_jp_textbox(slide, tx, y_c, tw, 0.72, str(sl["subtitle"]), theme, 15.5, accent_hl, bold=True, line_spacing=1.35, margin_l=0.0)
            y_c += 0.80
        if contact_lines:
            _add_jp_textbox(
                slide, tx, y_c, tw, 2.00,
                "\n".join(_strip_manual_bullet(c) for c in contact_lines),
                theme, 13.0, body_clr, line_spacing=1.45, margin_l=0.0
            )
        return rendered

    y_cur = 2.15
    if theme.get("logo_path") and Path(theme["logo_path"]).exists():
        stream, ratio = _load_trimmed_image_stream(theme["logo_path"], trim_alpha=True)
        lh = 0.72
        lw = min(3.6, lh * ratio)
        lh = lw / max(0.2, ratio)
        slide.shapes.add_picture(stream, Inches((w_in - lw) / 2.0), Inches(y_cur), width=Inches(lw), height=Inches(lh))
        y_cur += lh + 0.42

    _add_jp_textbox(slide, x_in, y_cur, usable_w, 0.56, title, theme, 22.0, pal["text"], bold=True, align="center")
    y_cur += 0.64
    _add_hline(slide, (w_in - 2.0) / 2.0, y_cur, 2.0, pal["accent_graphic"], thickness_in=0.028)
    y_cur += 0.28

    if sl.get("subtitle"):
        contact_lines.insert(0, str(sl["subtitle"]))
    if contact_lines:
        _add_jp_textbox(
            slide, x_in + 1.4, y_cur, usable_w - 2.8, 1.80,
            "\n".join(_strip_manual_bullet(c) for c in contact_lines),
            theme, 12.5, pal["text_sub"], align="center", line_spacing=1.42
        )

    org = (meta.get("organization") or theme["footer_text"] or "").strip()
    if org:
        _add_jp_textbox(slide, x_in, h_in - 0.58, usable_w, 0.30, f"© {org}", theme, theme["footer_pt"], pal["muted"], align="center")
    return rendered


# ---------------------------------------------------------------------------
# Declarative ZonePlan (ADR 0001) & Public Entrypoints for pptx_adapter.py
# ---------------------------------------------------------------------------

def build_plan(slide: dict[str, Any], style: dict[str, Any]) -> ZonePlan:
    layout = (slide.get("layout") or "bullets").strip().lower()
    if layout.startswith("diagram_"):
        return ZonePlan(template="single", slots={"main": ["diagram"]})
    if layout == "cover":
        meta_items = ["meta"] + (["bullets"] if slide.get("bullets") else []) + (["images"] if slide.get("images") else [])
        return ZonePlan(template="cover", slots={"title": "title", "subtitle": "subtitle", "meta": meta_items})
    if layout == "closing":
        return ZonePlan(template="closing", slots={"main": "title", "meta": ["subtitle"] + (["bullets"] if slide.get("bullets") else [])})
    if layout in ("section_divider", "appendix_divider"):
        return ZonePlan(template="cover", slots={"title": "title", "subtitle": "subtitle"})
    if layout in ("statement", "mvv"):
        return ZonePlan(template="single", slots={"main": ["callout", "bullets"]})
    if layout == "milestone_timeline":
        return ZonePlan(template="single", slots={"main": ["callout", "bullets"]})
    if layout == "summary_horensou":
        if slide.get("table"):
            return ZonePlan(template="top_bottom", slots={"top": ["callout", "bullets"], "bottom": ["table"]})
        return ZonePlan(template="single", slots={"main": ["callout", "bullets"]})
    if layout == "timeline":
        if slide.get("callout") or slide.get("bullets"):
            return ZonePlan(template="top_bottom", slots={"top": ["table"], "bottom": ["callout", "bullets"]})
        return ZonePlan(template="single", slots={"main": ["table"]})
    if layout == "kpi_highlights":
        top_items = ["hero_metric"] if slide.get("hero_metric") else ["bullets"]
        if slide.get("bullets") and slide.get("hero_metric"):
            return ZonePlan(template="top_bottom", slots={"top": ["hero_metric"], "bottom": ["bullets", "callout"]})
        return ZonePlan(template="single", slots={"main": top_items + (["callout"] if slide.get("callout") else [])})
    if layout == "profile_table":
        if slide.get("images"):
            return ZonePlan(template="two_col_wide_left", slots={"left": ["table"], "right": ["images"]})
        if slide.get("bullets"):
            return ZonePlan(template="two_col_wide_left", slots={"left": ["table"], "right": ["bullets"]})
        return ZonePlan(template="single", slots={"main": ["table"]})
    if layout in ("two_col", "as_is_to_be"):
        return ZonePlan(template="two_col", slots={"left": ["bullets"], "right": ["images"]})
    if layout in ("pillars_diagram", "chevron_flow"):
        return ZonePlan(template="single", slots={"main": ["bullets", "callout"]})
    if slide.get("table") and slide.get("chart"):
        return ZonePlan(template="two_col_wide_left", slots={"left": ["table", "callout", "bullets"], "right": ["chart"]})
    if slide.get("table"):
        n_cols = len(slide["table"].get("headers") or [])
        if slide.get("bullets") and n_cols <= 4:
            return ZonePlan(template="two_col_wide_left", slots={"left": ["table"], "right": ["bullets", "callout"]})
        if slide.get("callout") or slide.get("bullets"):
            return ZonePlan(template="top_bottom", slots={"top": ["table"], "bottom": ["callout", "bullets"]})
        return ZonePlan(template="single", slots={"main": ["table"]})
    if slide.get("chart"):
        if slide.get("bullets") or slide.get("callout") or slide.get("hero_metric"):
            return ZonePlan(template="two_col_wide_left", slots={"left": ["chart"], "right": ["hero_metric", "callout", "bullets"]})
        return ZonePlan(template="single", slots={"main": ["chart"]})
    if slide.get("math_png_path"):
        return ZonePlan(template="two_col", slots={"left": ["math_png_path"], "right": ["bullets"]})
    if slide.get("images") and slide.get("bullets"):
        return ZonePlan(template="two_col", slots={"left": ["bullets", "callout"], "right": ["images"]})
    return ZonePlan(template="single", slots={"main": ["callout", "quote", "bullets", "code_block", "images"]})


def _normalize_diagram_shapes_jp(slide, prs, start_idx: int, theme: dict[str, Any]) -> None:
    """Enforce jp-corporate XML invariants (>= min_pt, <a:ea>, <a:cs>, ja-JP, kinsoku) on diagram_engine shapes."""
    min_pt = float(theme["min_pt"])
    ea_font = theme["font"]
    latin_font = theme["latin_font"]
    lang = theme["lang"]
    slide_w_emu = int(prs.slide_width)
    slide_h_emu = int(prs.slide_height)

    for sh in list(slide.shapes)[start_idx:]:
        tfs: list[tuple[Any, bool]] = []
        if sh.has_text_frame:
            tfs.append((sh.text_frame, True))
        if sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    tfs.append((cell.text_frame, False))

        for tf, is_shape in tfs:
            if not tf.text.strip():
                continue
            was_bumped = False
            for p in tf.paragraphs:
                _set_kinsoku(p)
                for run in p.runs:
                    if not run.text.strip():
                        continue
                    if run.font.size is None or run.font.size.pt < min_pt - 1e-6:
                        run.font.size = Pt(min_pt)
                        was_bumped = True
                    run.font.name = latin_font
                    rPr = run._r.get_or_add_rPr()
                    rPr.set("lang", lang)
                    rPr.set("altLang", "en-US")
                    latin = rPr.find(qn("a:latin"))
                    if latin is None:
                        latin = etree.SubElement(rPr, qn("a:latin"))
                    latin.set("typeface", latin_font)
                    for tag in ("a:ea", "a:cs"):
                        old = rPr.find(qn(tag))
                        if old is not None:
                            rPr.remove(old)
                    ea = etree.Element(qn("a:ea"))
                    ea.set("typeface", ea_font)
                    cs = etree.Element(qn("a:cs"))
                    cs.set("typeface", ea_font)
                    latin.addnext(ea)
                    ea.addnext(cs)

            # Gently expand compact edge-label pills whose font was bumped up to min_pt so Japanese text never clips
            if was_bumped and is_shape and sh.height < Inches(0.45) and sh.width < Inches(2.50):
                extra_w = int(round(0.36 * EMU_PER_INCH))
                extra_h = int(round(0.10 * EMU_PER_INCH))
                new_w = min(slide_w_emu, sh.width + extra_w)
                new_h = min(slide_h_emu, sh.height + extra_h)
                new_l = max(0, min(slide_w_emu - new_w, sh.left - extra_w // 2))
                new_t = max(0, min(slide_h_emu - new_h, sh.top - extra_h // 2))
                sh.left, sh.top, sh.width, sh.height = new_l, new_t, new_w, new_h


def _render_diagram_if_supported(slide, prs, sl: dict[str, Any], body: dict[str, float], theme: dict[str, Any]) -> bool:
    layout_name = str(sl.get("layout") or "").strip().lower()
    # Guardrail: in jp-corporate, never render a 2x2 matrix with empty quadrants; convert cleanly to a native comparison table
    if layout_name == "diagram_matrix":
        quads = [q for q in (sl.get("quadrants") or []) if isinstance(q, dict)]
        populated = [
            q for q in quads
            if str(q.get("name") or "").strip() or (
                isinstance(q.get("players"), list) and any(str(p).strip() for p in q["players"])
            ) or (isinstance(q.get("players"), str) and q["players"].strip())
        ]
        if len(populated) < 4 and populated:
            lang_code = str(theme.get("lang") or "ja-JP").lower()
            hdrs = (
                ["Nhóm / Phương án", "Đặc điểm / Đối tượng", "Vị trí"]
                if lang_code.startswith("vi")
                else (["Option / Group", "Details", "Position"] if lang_code.startswith("en") else ["区分・選択肢", "内容・特徴", "位置づけ"])
            )
            x_axis = str(sl.get("x_axis") or "").strip()
            y_axis = str(sl.get("y_axis") or "").strip()
            pos_labels = [
                f"{sl.get('y_high') or 'High'} / {sl.get('x_low') or 'Low'}",
                f"{sl.get('y_high') or 'High'} / {sl.get('x_high') or 'High'}",
                f"{sl.get('y_low') or 'Low'} / {sl.get('x_low') or 'Low'}",
                f"{sl.get('y_low') or 'Low'} / {sl.get('x_high') or 'High'}",
            ]
            rows: list[list[str]] = []
            hl_row = None
            for qi, q in enumerate(quads[:4]):
                q_name = str(q.get("name") or "").strip()
                raw_p = q.get("players")
                p_txt = " · ".join(str(p).strip() for p in raw_p if str(p).strip()) if isinstance(raw_p, list) else str(raw_p or "").strip()
                if not q_name and not p_txt:
                    continue
                if q.get("highlight"):
                    hl_row = len(rows)
                pos_txt = pos_labels[qi] if qi < len(pos_labels) else "—"
                if x_axis or y_axis:
                    pos_txt = f"◎ {pos_txt}" if q.get("highlight") else pos_txt
                rows.append([q_name or "—", p_txt or "—", pos_txt])
            if rows:
                tbl_spec: dict[str, Any] = {"headers": hdrs, "rows": rows}
                if hl_row is not None:
                    tbl_spec["highlight_row"] = hl_row
                _add_jp_table(slide, body["x"], body["top"], body["w"], body["h"], tbl_spec, theme)
                return True

    dg_path = _HERE / "diagram_engine.py"
    if not dg_path.exists():
        return False
    dg_spec = importlib.util.spec_from_file_location("slide_diagram_engine", dg_path)
    if not dg_spec or not dg_spec.loader:
        return False
    dg = importlib.util.module_from_spec(dg_spec)
    dg_spec.loader.exec_module(dg)
    lang_prefix = str(theme.get("lang") or "ja-JP").split("-")[0].lower()
    dg_ctx = {
        "palette": theme["palette"],
        "font_family": theme["font"],
        "language": lang_prefix if lang_prefix in ("ja", "vi", "en") else "ja",
        "min_font_pt": theme["min_pt"],
    }
    before_count = len(slide.shapes)
    ok = bool(dg.render_diagram_body(slide, prs, sl, dg_ctx, body["x"], body["top"], body["w"], body["h"], is_dark=False))
    if ok:
        _normalize_diagram_shapes_jp(slide, prs, before_count, theme)
    return ok


def _clear_existing_slides(prs) -> None:
    """Remove sample slides from a loaded template .pptx while keeping Slide Master, Layouts, and Theme intact."""
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        sldIdLst.remove(sldId)


def _strip_empty_placeholders(slide) -> None:
    """Delete unpopulated placeholder prompt boxes ('Click to add title') while keeping template visual graphics."""
    for sh in list(slide.shapes):
        if sh.is_placeholder:
            try:
                sp = sh._element
                sp.getparent().remove(sp)
            except Exception:
                pass


def _pick_template_slide_layout(prs, layout_name: str, pm: dict[str, Any]):
    """Select the matching SlideLayout from a preserved .pptx template master."""
    n_layouts = len(prs.slide_layouts)
    default_blank = prs.slide_layouts[6] if n_layouts > 6 else prs.slide_layouts[0]
    if not pm.get("enabled"):
        return default_blank

    lmap = pm.get("layout_map") or {}
    if layout_name == "cover":
        idx = lmap.get("cover", 0)
    elif layout_name in ("section_divider", "appendix_divider"):
        idx = lmap.get("section_divider", lmap.get("cover", 0))
    elif layout_name == "closing":
        idx = lmap.get("closing", lmap.get("section_divider", 6 if n_layouts > 6 else 0))
    else:
        idx = lmap.get("content", lmap.get("blank", 6 if n_layouts > 6 else 0))

    if isinstance(idx, int) and 0 <= idx < n_layouts:
        return prs.slide_layouts[idx]
    return default_blank


def render(prs, spec: dict[str, Any], style: dict[str, Any]) -> list[str]:
    """Render all slides in `spec` using Japanese Corporate layouts (with optional native .pptx/.pdf template support)."""
    theme = _resolve_theme(spec, style)
    _patch_presentation_theme(prs, ea_font=theme["font"], latin_font=theme["latin_font"])

    pal = theme["palette"]
    meta = spec.get("meta") or {}
    slides = spec.get("slides") or []
    total_slides = len(slides)
    lang = spec.get("language") or "ja"
    pm = theme.get("pptx_master") or {}
    preserve_master = bool(pm.get("enabled"))

    # When loaded from an existing .pptx template, clear sample slides while keeping Master + Layouts + Theme
    if preserve_master and len(prs.slides) > 0:
        _clear_existing_slides(prs)

    warnings: list[str] = []

    for sl in slides:
        layout_name = (sl.get("layout") or "bullets").strip().lower()
        slide_layout_obj = _pick_template_slide_layout(prs, layout_name, pm)
        slide = prs.slides.add_slide(slide_layout_obj)

        if preserve_master:
            _strip_empty_placeholders(slide)
        else:
            bg = slide.background.fill
            bg.solid()
            bg.fore_color.rgb = _rgb(pal["background"])

        rendered_keys: set[str] = set()

        if layout_name == "cover":
            rendered_keys = _render_cover(slide, prs, sl, meta, theme)
        elif layout_name in ("section_divider", "appendix_divider"):
            rendered_keys = _render_divider(slide, prs, sl, meta, theme, total_slides)
        elif layout_name == "closing":
            rendered_keys = _render_closing(slide, prs, sl, meta, theme)
        else:
            body = _draw_content_frame(slide, prs, sl, meta, theme, total_slides)
            shapes_before_body = len(slide.shapes)

            if layout_name.startswith("diagram_") and _render_diagram_if_supported(slide, prs, sl, body, theme):
                rendered_keys = {"diagram"}
            elif layout_name == "toc":
                rendered_keys = _render_toc(slide, sl, body, theme)
            elif layout_name in ("statement", "mvv"):
                rendered_keys = _render_statement_mvv(slide, sl, body, theme)
            elif layout_name == "profile_table":
                rendered_keys = _render_profile_table(slide, sl, body, theme)
            elif layout_name == "milestone_timeline":
                rendered_keys = _render_milestone_timeline(slide, sl, body, theme)
            elif layout_name == "summary_horensou":
                rendered_keys = _render_summary_horensou(slide, sl, body, theme)
            elif layout_name in ("two_col", "as_is_to_be"):
                rendered_keys = _render_two_col(slide, sl, body, theme, is_as_is_to_be=(layout_name == "as_is_to_be"))
            elif layout_name == "pillars_diagram":
                rendered_keys = _render_pillars(slide, sl, body, theme)
            elif layout_name in ("chevron_flow", "process_swimlane"):
                if sl.get("steps") or not sl.get("table"):
                    rendered_keys = _render_chevron_flow(slide, sl, body, theme)
                else:
                    rendered_keys = _render_table_layout(slide, sl, body, theme)
            elif layout_name == "kpi_highlights":
                rendered_keys = _render_kpi_highlights(slide, sl, body, theme)
            elif layout_name == "timeline":
                rendered_keys = _render_timeline_gantt(slide, sl, body, theme)
            elif layout_name in ("table", "risk_mitigation", "table_chart", "alternatives_matrix", "budget_4elem", "roi_effect", "action_plan") or (sl.get("table") and layout_name != "bullets"):
                rendered_keys = _render_table_layout(slide, sl, body, theme)
            elif layout_name in ("chart", "metric_chart") or sl.get("chart"):
                rendered_keys = _render_chart_layout(slide, sl, body, theme)
            else:
                rendered_keys = _render_bullets_general(slide, sl, body, theme)

            # Universal anti-blank-slide safety net: if the selected layout produced 0 body shapes, render whatever content exists!
            if len(slide.shapes) == shapes_before_body:
                if sl.get("table"):
                    rendered_keys = _render_table_layout(slide, sl, body, theme)
                elif _has_valid_chart_data(sl.get("chart")):
                    rendered_keys = _render_chart_layout(slide, sl, body, theme)
                elif sl.get("bullets") or sl.get("items") or sl.get("callout") or sl.get("images"):
                    rendered_keys = _render_bullets_general(slide, sl, body, theme)
                if len(slide.shapes) == shapes_before_body:
                    warnings.append(f"slide {sl['index']}: layout '{layout_name}' produced empty body (no renderable content keys)")

            if "bullets" in rendered_keys and sl.get("bullets"):
                joined = "\n".join(str(b) for b in sl["bullets"])
                if estimate_text_overflow(joined, body["w"], body["h"], theme["min_pt"], lang):
                    warnings.append(f"slide {sl['index']}: bullets may overflow even at {theme['min_pt']:.0f}pt")

        missing = find_unrendered_keys(sl, rendered_keys)
        if missing:
            warnings.append(f"slide {sl['index']}: unrendered content: {missing}")

        notes = (sl.get("speaker_notes") or "").strip()
        if notes:
            tf_notes = slide.notes_slide.notes_text_frame
            if tf_notes is not None:
                tf_notes.text = notes

    return warnings
