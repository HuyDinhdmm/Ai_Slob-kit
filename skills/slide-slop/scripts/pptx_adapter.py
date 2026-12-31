"""Primary PPTX adapter — Declarative Zone-Based Layout Engine (ADR 0001).

Design principles:
1. ZERO-CRASH DEFAULTS: missing optional inputs (template_pptx, logo_path, palette,
   font, meta, footer, aspect_ratio, layout, etc.) resolve safely with warnings.
2. 3-TIER PRIORITY: spec.brand.* (user override) > styles/<id>.yaml > adapter fallback.
3. DECLARATIVE ZONES: layouts only declare WHICH content goes in WHICH zone via ZonePlan.
   This shared module handles coordinates, font sizing, colors, overflow checks, and
   unrendered-content warnings.

Usage:
    python skills/slide-slop/scripts/pptx_adapter.py --spec sample.json --dry-run
    python skills/slide-slop/scripts/pptx_adapter.py --spec sample.json --out .anti-slop/output.pptx
"""

from __future__ import annotations

import argparse
import copy
import importlib.util
import json
import re
import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any, Callable

import yaml

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
STYLES_DIR = SKILL_DIR / "styles"
LAYOUTS_DIR = SKILL_DIR / "layouts"
if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))

ASPECT_RATIOS: dict[str, tuple[float, float]] = {
    "16:9": (13.333, 7.5),
    "4:3": (10.0, 7.5),
}

DEFAULT_PALETTE: dict[str, str] = {
    "background": "#FFFFFF",
    "text": "#171A1F",
    "accent": "#0E5A54",
    "muted": "#6C7480",
    "surface": "#F6F4EE",
    "border": "#DDD8CC",
}

SAFE_FONTS: dict[str, str] = {
    "vi": "Arial",
    "en": "Arial",
    "ja": "Yu Gothic",
    "multi": "Noto Sans",
}

DEFAULT_LAYOUT_MAX_CHARS: dict[str, int] = {
    "cover": 120,
    "single": 520,
    "bullets": 420,
    "two_col": 480,
    "two_col_wide_left": 500,
    "table": 600,
    "metric_chart": 320,
    "top_bottom": 500,
    "chart": 260,
    "appendix": 700,
    "closing": 140,
}

# Normalized zone rects (x, y, w, h) relative to body area (cover/closing use full canvas)
ZONE_TEMPLATES: dict[str, dict[str, tuple[float, float, float, float]]] = {
    "cover": {
        "title": (0.0, 0.28, 1.0, 0.22),
        "subtitle": (0.0, 0.52, 1.0, 0.10),
        "meta": (0.0, 0.68, 1.0, 0.08),
    },
    "closing": {
        "main": (0.0, 0.34, 1.0, 0.22),
        "meta": (0.0, 0.60, 1.0, 0.12),
    },
    "single": {
        "main": (0.0, 0.0, 1.0, 1.0),
    },
    "two_col": {
        "left": (0.0, 0.0, 0.48, 1.0),
        "right": (0.52, 0.0, 0.48, 1.0),
    },
    "two_col_wide_left": {
        "left": (0.0, 0.0, 0.61, 1.0),
        "right": (0.64, 0.0, 0.36, 1.0),
    },
    "metric_chart": {
        "primary_left": (0.0, 0.0, 0.38, 1.0),
        "primary_right": (0.41, 0.0, 0.59, 1.0),
    },
    "top_bottom": {
        "top": (0.0, 0.0, 1.0, 0.48),
        "bottom": (0.0, 0.52, 1.0, 0.48),
    },
}

# Keys inspected when checking for silently dropped slide content
TRACKED_CONTENT_KEYS = (
    "bullets",
    "table",
    "chart",
    "hero_metric",
    "math_png_path",
    "math_latex",
    "images",
    "callout",
    "code_block",
    "quote",
)

MARGIN_X_IN = 0.65
HEADER_TOP_IN = 0.35
FOOTER_HEIGHT_IN = 0.40
HEADER_BLOCK_HEIGHT_IN = 1.25
ZONE_STACK_GAP_IN = 0.18


@dataclass
class ZonePlan:
    """Declarative mapping from zone name -> content key(s) on a slide."""

    template: str
    slots: dict[str, str | list[str]] = field(default_factory=dict)

    def normalized_slots(self) -> dict[str, list[str]]:
        out: dict[str, list[str]] = {}
        for zone_name, items in self.slots.items():
            if isinstance(items, str):
                out[zone_name] = [items]
            else:
                out[zone_name] = list(items)
        return out


# ---------------------------------------------------------------------------
# 1. Defaults, style loading & pure-Python planning (works without python-pptx)
# ---------------------------------------------------------------------------

def load_style(style_id: str) -> tuple[dict[str, Any], list[str]]:
    warnings: list[str] = []
    path = STYLES_DIR / f"{style_id}.yaml"
    if not path.exists():
        fallback_path = STYLES_DIR / "standard-clean.yaml"
        warnings.append(f"style '{style_id}' not found -> fallback to 'standard-clean'")
        if not fallback_path.exists():
            return {"style_id": "standard-clean", "palette": DEFAULT_PALETTE.copy()}, warnings
        path = fallback_path
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    return data, warnings


def resolve_defaults(spec: dict[str, Any], style: dict[str, Any] | None = None) -> tuple[dict[str, Any], list[str]]:
    """Fill missing fields safely using priority: spec.brand.* > style YAML > fallback."""
    s = copy.deepcopy(spec)
    warnings: list[str] = []

    if not s.get("style_id"):
        s["style_id"] = "standard-clean"
        warnings.append("missing style_id -> default 'standard-clean'")

    if style is None:
        style, style_warns = load_style(s["style_id"])
        warnings.extend(style_warns)

    if s.get("aspect_ratio") not in ASPECT_RATIOS:
        if s.get("aspect_ratio"):
            warnings.append(f"unsupported aspect_ratio '{s['aspect_ratio']}' -> default '16:9'")
        s["aspect_ratio"] = "16:9"

    lang = s.get("language") or "vi"
    if lang not in SAFE_FONTS:
        warnings.append(f"unsupported language '{lang}' -> default 'vi'")
        lang = "vi"
    s["language"] = lang

    s.setdefault("output_path", ".anti-slop/output.pptx")

    # Meta defaults
    meta = dict(s.get("meta") or {})
    first_title = (s.get("slides") or [{}])[0].get("title") or "Untitled Presentation"
    meta.setdefault("title", first_title)
    meta.setdefault("subtitle", "")
    meta.setdefault("presenter", "")
    meta.setdefault("organization", "")
    if not meta.get("date_stamp"):
        meta["date_stamp"] = date.today().isoformat()
        warnings.append(f"missing meta.date_stamp -> default '{meta['date_stamp']}'")
    meta.setdefault("confidential_label", "")
    s["meta"] = meta

    # Brand & placement defaults
    brand = dict(s.get("brand") or {})
    tpl = brand.get("template_pptx")
    if tpl and not Path(tpl).exists():
        warnings.append(f"brand.template_pptx '{tpl}' not found -> using blank {s['aspect_ratio']} canvas")
        tpl = None
    elif not tpl:
        warnings.append(f"no template_pptx provided -> using blank {s['aspect_ratio']} canvas")
    brand["template_pptx"] = tpl

    logo = brand.get("logo_path")
    if logo and not Path(logo).exists():
        warnings.append(f"brand.logo_path '{logo}' not found -> skipped logo slot")
        logo = None
    brand["logo_path"] = logo

    style_layout = dict(style.get("layout_defaults") or {})
    style_margins = dict(style_layout.get("margins") or {})
    valid_logo_pos = {"top_right", "top_left", "bottom_right", "bottom_left", "hidden"}
    pos = brand.get("logo_position") or style_layout.get("logo_position") or "top_right"
    if pos not in valid_logo_pos:
        warnings.append(f"unsupported logo_position '{pos}' -> default 'top_right'")
        pos = "top_right"
    brand["logo_position"] = pos
    brand["logo_height_in"] = float(brand.get("logo_height_in") or style_layout.get("logo_height_in") or 0.42)

    brand["layout"] = {
        "x_in": float(style_margins.get("x_in", MARGIN_X_IN)),
        "top_in": float(style_margins.get("top_in", HEADER_TOP_IN)),
        "footer_in": float(style_margins.get("footer_in", FOOTER_HEIGHT_IN)),
        "title_pt": float(style_layout.get("title_pt", 22)),
        "body_pt": float(style_layout.get("body_pt", max(14, min(20, int(style.get("min_font_pt", 14)))))),
        "show_header_section": bool(style_layout.get("show_header_section", True)),
        "show_footer": bool(style_layout.get("show_footer", True)),
    }

    if not brand.get("footer_text"):
        parts = [p for p in [meta.get("organization"), meta.get("title")] if p]
        brand["footer_text"] = " · ".join(parts) if parts else "anti-slop-kit"
    if "show_page_number" not in brand:
        brand["show_page_number"] = bool(style_layout.get("show_page_number", True))

    palette = DEFAULT_PALETTE.copy()
    palette.update(style.get("palette") or {})
    palette.update(brand.get("palette_override") or {})
    brand["palette"] = palette

    font_family = brand.get("font_override") or style.get("font_family") or SAFE_FONTS[lang]
    if lang == "ja" and font_family == "Arial":
        font_family = SAFE_FONTS["ja"]
        warnings.append("language='ja' with Latin font -> fallback 'Yu Gothic'")
    brand["font_family"] = font_family
    brand["min_font_pt"] = int(style.get("min_font_pt", 14))
    s["brand"] = brand

    # Per-slide defaults
    default_title_kind = style.get("title_kind", "topic_title")
    normalized_slides: list[dict[str, Any]] = []
    for idx, raw_slide in enumerate(s.get("slides") or [], start=1):
        sl = dict(raw_slide)
        sl.setdefault("index", idx)
        sl.setdefault("section", "")
        layout = sl.get("layout") or ("cover" if idx == 1 and len(s["slides"]) > 1 else "single")
        sl["layout"] = layout
        sl.setdefault("title", f"Slide {idx}")
        sl.setdefault("subtitle", "")
        sl.setdefault("title_kind", default_title_kind)
        sl.setdefault("bullets", [])
        sl.setdefault("images", [])
        sl.setdefault("callout", "")
        sl.setdefault("code_block", "")
        sl.setdefault("source_citation", "")
        sl.setdefault("speaker_notes", "")
        sl.setdefault("is_appendix", False)
        sl.setdefault("max_chars", DEFAULT_LAYOUT_MAX_CHARS.get(layout, 420))

        clean_imgs = []
        for img in sl["images"]:
            img_path = img.get("path", "")
            if img_path and not Path(img_path).exists():
                warnings.append(f"slide {idx}: image '{img_path}' not found -> will draw placeholder")
            clean_imgs.append({"path": img_path, "caption": img.get("caption", ""), "fit": img.get("fit", "contain")})
        sl["images"] = clean_imgs

        if style.get("require_citation") and not sl["source_citation"] and (
            layout in {"chart", "metric_chart"} or (str(layout).startswith("diagram_") and layout not in {"diagram_flowchart", "diagram_pipeline", "diagram_pillars"})
        ):
            warnings.append(f"slide {idx}: style '{s['style_id']}' requires source_citation")
        if s["style_id"] == "jp-corporate" and layout not in {"cover", "closing", "section_divider", "appendix_divider"}:
            if not (sl.get("lead_message") or sl.get("subtitle")):
                warnings.append(f"slide {idx}: jp-corporate content slide requires 1-line lead_message (Key Message)")

        normalized_slides.append(sl)

    if not normalized_slides:
        normalized_slides.append({
            "index": 1,
            "section": "",
            "layout": "cover",
            "title": meta["title"],
            "subtitle": meta["subtitle"],
            "title_kind": default_title_kind,
            "bullets": [],
            "images": [],
            "callout": "",
            "code_block": "",
            "source_citation": "",
            "speaker_notes": "",
            "is_appendix": False,
            "max_chars": DEFAULT_LAYOUT_MAX_CHARS["cover"],
        })
        warnings.append("empty slides[] -> generated 1 default cover slide")

    s["slides"] = normalized_slides
    return s, warnings


def default_build_plan(slide: dict[str, Any], style: dict[str, Any]) -> ZonePlan:
    """Default declarative plan used when a style layout does not supply build_plan()."""
    if slide.get("layout") == "cover":
        return ZonePlan(template="cover", slots={"title": "title", "subtitle": "subtitle", "meta": "meta"})
    if slide.get("layout") == "closing":
        return ZonePlan(template="closing", slots={"main": "title", "meta": "subtitle"})

    if slide.get("math_png_path"):
        has_bullets = bool(slide.get("bullets"))
        has_table = bool(slide.get("table"))
        has_chart = bool(slide.get("chart"))
        has_images = bool(slide.get("images"))
        has_hero = bool(slide.get("hero_metric"))
        extras = [k for k in ("callout", "quote", "code_block") if slide.get(k)]
        if has_bullets and not any([has_table, has_chart, has_images, has_hero]):
            return ZonePlan(template="two_col", slots={"left": ["math_png_path"], "right": ["bullets"] + extras})
        if has_bullets and has_images and not any([has_table, has_chart, has_hero]):
            return ZonePlan(
                template="two_col_wide_left",
                slots={"left": ["bullets"], "right": ["images", "math_png_path"] + extras},
            )
        if has_bullets and has_table and not any([has_chart, has_images, has_hero]):
            return ZonePlan(template="two_col", slots={"left": ["bullets", "math_png_path"], "right": ["table"] + extras})
        if has_bullets and has_chart and not any([has_table, has_images, has_hero]):
            return ZonePlan(template="two_col", slots={"left": ["bullets", "math_png_path"], "right": ["chart"] + extras})
        main_items = ["math_png_path"]
        for k in ("bullets", "table", "chart", "hero_metric", "images", "quote", "code_block", "callout"):
            if slide.get(k):
                main_items.append(k)
        return ZonePlan(template="single", slots={"main": main_items})

    if slide.get("table"):
        items = ["table"] + (["callout"] if slide.get("callout") else [])
        return ZonePlan(template="single", slots={"main": items})

    if slide.get("chart") and slide.get("hero_metric"):
        left_items = ["hero_metric"] + (["bullets"] if slide.get("bullets") else [])
        return ZonePlan(template="metric_chart", slots={"primary_left": left_items, "primary_right": ["chart"]})

    if slide.get("chart") and slide.get("bullets"):
        return ZonePlan(template="two_col", slots={"left": ["bullets"], "right": ["chart"]})

    if slide.get("chart"):
        return ZonePlan(template="single", slots={"main": ["chart"]})

    if slide.get("images") and slide.get("bullets"):
        return ZonePlan(template="two_col_wide_left", slots={"left": ["bullets"], "right": ["images"]})

    main_items = [k for k in ("hero_metric", "quote", "bullets", "code_block", "images", "callout") if slide.get(k)]
    return ZonePlan(template="single", slots={"main": main_items or ["bullets"]})


def find_unrendered_keys(slide: dict[str, Any], rendered_keys: set[str]) -> list[str]:
    """Report non-empty tracked content keys that a layout plan forgot to place in any zone."""
    if "diagram" in rendered_keys:
        return []
    missing: list[str] = []
    for key in TRACKED_CONTENT_KEYS:
        val = slide.get(key)
        if not val:
            continue
        if key == "math_latex" and "math_png_path" in rendered_keys:
            continue
        if key not in rendered_keys:
            missing.append(key)
    return missing


def resolve_zone_rect(slide_w_in: float, slide_h_in: float, brand: dict[str, Any],
                      template_name: str, zone_name: str) -> tuple[float, float, float, float]:
    """Convert normalized zone ratio to absolute (left_in, top_in, width_in, height_in)."""
    tpl = ZONE_TEMPLATES.get(template_name) or ZONE_TEMPLATES["single"]
    rx, ry, rw, rh = tpl.get(zone_name) or next(iter(tpl.values()))
    lay = brand.get("layout") or {}
    x_margin = float(lay.get("x_in", MARGIN_X_IN))
    top_margin = float(lay.get("top_in", HEADER_TOP_IN))
    footer_h = float(lay.get("footer_in", FOOTER_HEIGHT_IN)) if lay.get("show_footer", True) else 0.15

    if template_name in {"cover", "closing"}:
        area_x, area_y = x_margin, 0.0
        area_w, area_h = slide_w_in - 2 * x_margin, slide_h_in
    else:
        area_x = x_margin
        area_y = top_margin + HEADER_BLOCK_HEIGHT_IN
        area_w = slide_w_in - 2 * x_margin
        area_h = max(1.0, slide_h_in - area_y - footer_h - 0.25)

    return (area_x + rx * area_w, area_y + ry * area_h, rw * area_w, rh * area_h)


def estimate_text_overflow(text: str, width_in: float, height_in: float, font_pt: float, lang: str = "vi") -> bool:
    """Rough char-capacity check to flag likely PPTX textbox overflow early."""
    if not text:
        return False
    char_width_factor = 0.95 if lang == "ja" else 0.56
    chars_per_line = max(1, int((width_in * 72) / max(1.0, font_pt * char_width_factor)))
    line_height_pt = font_pt * 1.38
    max_lines = max(1, int((height_in * 72) / line_height_pt))
    est_lines = sum(max(1, (len(p) + chars_per_line - 1) // chars_per_line) for p in text.splitlines())
    return est_lines > max_lines


def plan_slide_zones(
    spec: dict[str, Any],
    style: dict[str, Any],
    plan_fn: Callable[[dict[str, Any], dict[str, Any]], ZonePlan] | None = None,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Compute zone plans, overflow checks, and unrendered-content warnings without python-pptx."""
    planner = plan_fn or default_build_plan
    w_in, h_in = ASPECT_RATIOS[spec["aspect_ratio"]]
    brand = spec["brand"]
    lang = spec["language"]
    body_pt = float((brand.get("layout") or {}).get("body_pt", 16))
    plans_out: list[dict[str, Any]] = []
    warnings: list[str] = []

    for sl in spec["slides"]:
        if str(sl.get("layout") or "").startswith("diagram_"):
            plan = ZonePlan(template="single", slots={"main": ["diagram"]})
        else:
            plan = planner(sl, style)
        if plan.template not in ZONE_TEMPLATES:
            warnings.append(f"slide {sl['index']}: unknown template '{plan.template}' -> fallback 'single'")
            plan = ZonePlan(template="single", slots=plan.slots)

        slots = plan.normalized_slots()
        rendered: set[str] = set()
        resolved_zones: dict[str, dict[str, Any]] = {}
        for z_name, keys in slots.items():
            rect = resolve_zone_rect(w_in, h_in, brand, plan.template, z_name)
            resolved_zones[z_name] = {"rect_in": [round(v, 2) for v in rect], "items": keys}
            for k in keys:
                if k == "bullets" and sl.get("bullets"):
                    joined = "\n".join(sl["bullets"])
                    if estimate_text_overflow(joined, rect[2], rect[3], body_pt, lang):
                        warnings.append(f"slide {sl['index']} zone '{z_name}': bullets may overflow at {body_pt:.0f}pt")
                elif k == "callout" and sl.get("callout"):
                    if estimate_text_overflow(sl["callout"], rect[2], rect[3], max(11, body_pt - 2), lang):
                        warnings.append(f"slide {sl['index']} zone '{z_name}': callout may overflow")
                if k == "diagram" or sl.get(k) or k in {"title", "subtitle", "meta"}:
                    rendered.add(k)

        missing = find_unrendered_keys(sl, rendered)
        if missing:
            warnings.append(f"slide {sl['index']}: unrendered content: {missing}")

        plans_out.append({"index": sl["index"], "template": plan.template, "zones": resolved_zones})

    return plans_out, warnings


# ---------------------------------------------------------------------------
# 2. Internal python-pptx rendering primitives (module-owned, zero layout math for callers)
# ---------------------------------------------------------------------------

def _require_pptx():
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.enum.text import PP_ALIGN
        from pptx.util import Inches, Pt
        return Presentation, RGBColor, MSO_SHAPE, PP_ALIGN, Inches, Pt
    except ImportError as exc:
        raise RuntimeError("Thiếu thư viện python-pptx. Cài bằng: pip install python-pptx") from exc


def _hex_to_rgb(hex_color: str):
    _, RGBColor, *_ = _require_pptx()
    h = hex_color.lstrip("#")
    if len(h) != 6:
        h = "171A1F"
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _add_textbox(slide, rect: tuple[float, float, float, float], text: str,
                 font_family: str, font_pt: float, color_hex: str,
                 bold: bool = False, align: str = "left"):
    _, _, _, PP_ALIGN, Inches, Pt = _require_pptx()
    l_in, t_in, w_in, h_in = rect
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    box = slide.shapes.add_textbox(Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align_map.get(align, PP_ALIGN.LEFT)
    run = p.add_run()
    run.text = text
    run.font.name = font_family
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    run.font.color.rgb = _hex_to_rgb(color_hex)
    return box


def _add_bullets(slide, rect: tuple[float, float, float, float], bullets: list[str],
                 font_family: str, font_pt: float, color_hex: str) -> None:
    _, _, _, _, Inches, Pt = _require_pptx()
    l_in, t_in, w_in, h_in = rect
    box = slide.shapes.add_textbox(Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in))
    tf = box.text_frame
    tf.word_wrap = True
    bold_pat = re.compile(r"\*\*(.+?)\*\*")
    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        cursor = 0
        prefix_run = p.add_run()
        prefix_run.text = "• "
        prefix_run.font.name = font_family
        prefix_run.font.size = Pt(font_pt)
        prefix_run.font.color.rgb = _hex_to_rgb(color_hex)
        for m in bold_pat.finditer(item):
            if m.start() > cursor:
                r = p.add_run()
                r.text = item[cursor:m.start()]
                r.font.name = font_family
                r.font.size = Pt(font_pt)
                r.font.color.rgb = _hex_to_rgb(color_hex)
            rb = p.add_run()
            rb.text = m.group(1)
            rb.font.name = font_family
            rb.font.size = Pt(font_pt)
            rb.font.bold = True
            rb.font.color.rgb = _hex_to_rgb(color_hex)
            cursor = m.end()
        if cursor < len(item):
            r = p.add_run()
            r.text = item[cursor:]
            r.font.name = font_family
            r.font.size = Pt(font_pt)
            r.font.color.rgb = _hex_to_rgb(color_hex)


def _add_table(slide, rect: tuple[float, float, float, float], table_data: dict[str, Any], brand: dict[str, Any]) -> None:
    _, _, _, _, Inches, Pt = _require_pptx()
    headers = table_data.get("headers") or []
    rows = table_data.get("rows") or []
    if not headers or not rows:
        return
    l_in, t_in, w_in, h_in = rect
    palette = brand["palette"]
    font = brand["font_family"]
    tbl = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in)).table
    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _hex_to_rgb(palette["accent"])
        run = cell.text_frame.paragraphs[0].add_run()
        run.text = str(h_text)
        run.font.name = font
        run.font.size = Pt(11)
        run.font.bold = True
        run.font.color.rgb = _hex_to_rgb("#FFFFFF")
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _hex_to_rgb("#FFFFFF" if r_idx % 2 == 1 else palette.get("surface", "#F6F4EE"))
            run = cell.text_frame.paragraphs[0].add_run()
            run.text = str(val)
            run.font.name = font
            run.font.size = Pt(10.5)
            run.font.color.rgb = _hex_to_rgb(palette["text"])


def _add_bar_chart(slide, rect: tuple[float, float, float, float], chart_dict: dict[str, Any], brand: dict[str, Any]) -> None:
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    _, _, _, _, Inches, _ = _require_pptx()
    labels = chart_dict.get("labels") or []
    values = chart_dict.get("values") or []
    if not labels or not values:
        return
    l_in, t_in, w_in, h_in = rect
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series(chart_dict.get("unit", "Value"), values)
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in), cd
    ).chart
    chart.has_legend = False
    try:
        series = chart.series[0]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = _hex_to_rgb(brand["palette"]["accent"])
    except Exception:
        pass


def _resolve_asset_path(path_str: str) -> Path:
    p = Path(path_str)
    if p.exists():
        return p
    if not p.is_absolute():
        alt = ROOT / p
        if alt.exists():
            return alt
    return p


def _add_image_safe(slide, rect: tuple[float, float, float, float], img_info: dict[str, Any], brand: dict[str, Any]) -> None:
    _, _, MSO_SHAPE, _, Inches, _ = _require_pptx()
    l_in, t_in, max_w_in, max_h_in = rect
    path = img_info.get("path", "")
    if path and _resolve_asset_path(str(path)).exists():
        pic = slide.shapes.add_picture(str(_resolve_asset_path(str(path))), Inches(l_in), Inches(t_in))
        max_w, max_h = Inches(max_w_in), Inches(max_h_in)
        if pic.width > 0 and pic.height > 0:
            scale = min(max_w / pic.width, max_h / pic.height)
            pic.width = int(pic.width * scale)
            pic.height = int(pic.height * scale)
    else:
        ph = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l_in), Inches(t_in), Inches(max_w_in), Inches(max_h_in))
        ph.fill.solid()
        ph.fill.fore_color.rgb = _hex_to_rgb(brand["palette"].get("surface", "#F6F4EE"))
        ph.line.color.rgb = _hex_to_rgb(brand["palette"].get("border", "#DDD8CC"))
        _add_textbox(slide, (l_in + 0.15, t_in + max_h_in / 2 - 0.2, max_w_in - 0.3, 0.4),
                     f"[Missing image: {img_info.get('caption') or path or 'N/A'}]",
                     brand["font_family"], 10, brand["palette"]["muted"], align="center")


def _draw_chrome(slide, prs, slide_data: dict[str, Any], meta: dict[str, Any],
                 brand: dict[str, Any], total_slides: int, is_cover_or_closing: bool) -> None:
    _, _, MSO_SHAPE, _, Inches, _ = _require_pptx()
    palette = brand["palette"]
    font = brand["font_family"]
    lay = brand["layout"]
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    x_in = float(lay["x_in"])
    top_in = float(lay["top_in"])

    # Flat background + thin accent bar
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(palette["background"])
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.06))
    bar.fill.solid()
    bar.fill.fore_color.rgb = _hex_to_rgb(palette["accent"])
    bar.line.fill.background()

    # Logo
    logo_path = brand.get("logo_path")
    pos = brand.get("logo_position", "top_right")
    if pos != "hidden" and logo_path and Path(logo_path).exists():
        pic = slide.shapes.add_picture(logo_path, Inches(x_in), Inches(top_in), height=Inches(brand["logo_height_in"]))
        if pos == "top_right":
            pic.left = prs.slide_width - pic.width - Inches(x_in)
            pic.top = Inches(max(0.18, top_in - 0.08))
        elif pos == "top_left":
            pic.left = Inches(x_in)
            pic.top = Inches(max(0.18, top_in - 0.08))
        elif pos == "bottom_right":
            pic.left = prs.slide_width - pic.width - Inches(x_in)
            pic.top = prs.slide_height - pic.height - Inches(0.18)
        elif pos == "bottom_left":
            pic.left = Inches(x_in)
            pic.top = prs.slide_height - pic.height - Inches(0.18)

    if is_cover_or_closing:
        return

    usable_w = w_in - 2 * x_in
    has_top_logo = bool(logo_path) and pos in {"top_left", "top_right"}
    logo_offset = 1.2 if has_top_logo else 0.0
    title_x = x_in + (logo_offset if has_top_logo and pos == "top_left" else 0.0)
    if lay["show_header_section"] and slide_data.get("section"):
        _add_textbox(slide, (title_x, top_in, usable_w - logo_offset, 0.3),
                     slide_data["section"].upper(), font, 10, palette["accent"], bold=True)
        title_top = top_in + 0.30
    else:
        title_top = top_in + 0.06
    _add_textbox(slide, (title_x, title_top, usable_w - logo_offset, 0.78),
                 slide_data["title"], font, float(lay["title_pt"]), palette["text"], bold=True)

    if lay["show_footer"]:
        footer_top = h_in - float(lay["footer_in"]) - 0.12
        left_parts = [p for p in [slide_data.get("source_citation") or brand["footer_text"], meta.get("date_stamp")] if p]
        _add_textbox(slide, (x_in, footer_top, w_in - 2.4, 0.3),
                     " | ".join(left_parts), font, 9, palette["muted"])
        if brand.get("show_page_number", True):
            right_label = f"{slide_data['index']} / {total_slides}"
            if meta.get("confidential_label"):
                right_label = f"{meta['confidential_label']}  ·  {right_label}"
            _add_textbox(slide, (w_in - 2.4, footer_top, 2.4 - x_in, 0.3),
                         right_label, font, 9, palette["muted"], align="right")


def _render_item_in_rect(slide, key: str, rect: tuple[float, float, float, float],
                         sl: dict[str, Any], meta: dict[str, Any], brand: dict[str, Any],
                         is_cover: bool) -> bool:
    palette = brand["palette"]
    font = brand["font_family"]
    body_pt = float(brand["layout"]["body_pt"])
    title_pt = float(brand["layout"]["title_pt"])

    if key == "diagram":
        dg_path = LAYOUTS_DIR / "diagram_engine.py"
        if not dg_path.exists():
            return False
        dg_spec = importlib.util.spec_from_file_location("slide_diagram_engine", dg_path)
        if not dg_spec or not dg_spec.loader:
            return False
        dg = importlib.util.module_from_spec(dg_spec)
        dg_spec.loader.exec_module(dg)
        l_in, t_in, w_in, h_in = rect
        bg_hex = str(palette.get("background", "#FFFFFF")).lstrip("#")
        try:
            is_dark = (0.299 * int(bg_hex[0:2], 16) + 0.587 * int(bg_hex[2:4], 16) + 0.114 * int(bg_hex[4:6], 16)) < 90
        except Exception:
            is_dark = False
        dg_ctx = {
            "palette": palette,
            "font_family": font,
            "language": str(brand.get("language") or "vi"),
            "min_font_pt": float(brand.get("min_font_pt") or 10),
        }
        return bool(dg.render_diagram_body(slide, None, sl, dg_ctx, l_in, t_in, w_in, h_in, is_dark=is_dark))
    if key == "title":
        _add_textbox(slide, rect, sl["title"], font, max(title_pt, 32) if is_cover else title_pt, palette["text"], bold=True)
        return True
    if key == "subtitle":
        sub = sl.get("subtitle") or (meta.get("subtitle") if is_cover else "")
        if not sub:
            return False
        _add_textbox(slide, rect, sub, font, 18 if is_cover else body_pt, palette["muted"])
        return True
    if key == "meta":
        info = " · ".join(p for p in [meta.get("presenter"), meta.get("organization"), meta.get("date_stamp")] if p)
        if not info:
            return False
        _add_textbox(slide, rect, info, font, 13, palette["accent"])
        return True
    if key == "hero_metric" and sl.get("hero_metric"):
        hm = sl["hero_metric"]
        l_in, t_in, w_in, h_in = rect
        _add_textbox(slide, (l_in, t_in, w_in, h_in * 0.65), str(hm.get("value", "")), font, 44, palette["accent"], bold=True)
        _add_textbox(slide, (l_in, t_in + h_in * 0.65, w_in, h_in * 0.35), str(hm.get("label", "")), font, 13, palette["muted"])
        return True
    if key == "bullets" and sl.get("bullets"):
        _add_bullets(slide, rect, sl["bullets"], font, body_pt, palette["text"])
        return True
    if key == "table" and sl.get("table"):
        _add_table(slide, rect, sl["table"], brand)
        return True
    if key == "chart" and sl.get("chart"):
        _add_bar_chart(slide, rect, sl["chart"], brand)
        return True
    if key == "math_png_path" and sl.get("math_png_path"):
        _add_image_safe(slide, rect, {"path": sl["math_png_path"], "caption": "Equation"}, brand)
        return True
    if key == "images" and sl.get("images"):
        _add_image_safe(slide, rect, sl["images"][0], brand)
        return True
    if key == "callout" and sl.get("callout"):
        _, _, MSO_SHAPE, _, Inches, _ = _require_pptx()
        l_in, t_in, w_in, h_in = rect
        box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l_in), Inches(t_in), Inches(w_in), Inches(h_in))
        box.fill.solid()
        box.fill.fore_color.rgb = _hex_to_rgb(palette.get("surface", "#F6F4EE"))
        box.line.color.rgb = _hex_to_rgb(palette["accent"])
        _add_textbox(slide, (l_in + 0.16, t_in + 0.10, w_in - 0.32, h_in - 0.20),
                     sl["callout"], font, max(11, body_pt - 2), palette["text"], bold=True)
        return True
    if key == "code_block" and sl.get("code_block"):
        _add_textbox(slide, rect, sl["code_block"], "Consolas", max(10, body_pt - 3), palette["text"])
        return True
    if key == "quote" and sl.get("quote"):
        q = sl["quote"]
        txt = f"“{q.get('text', '')}”" + (f"\n— {q['author']}" if q.get("author") else "")
        _add_textbox(slide, rect, txt, font, max(18, body_pt + 2), palette["text"], bold=True)
        return True
    return False


def set_notes(slide, notes_text: str) -> None:
    if notes_text:
        tf = slide.notes_slide.notes_text_frame
        if tf is not None:
            tf.text = notes_text


# ---------------------------------------------------------------------------
# 2b. Backward-compatible public render helpers (used by custom layouts,
#     diagram_engine and M4/brand tooling)
# ---------------------------------------------------------------------------

def hex_to_rgb(hex_color: str):
    return _hex_to_rgb(hex_color)


def add_blank_slide(prs):
    layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    return prs.slides.add_slide(layout)


def set_slide_background(slide, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(hex_color)


def add_textbox(slide, left_in: float, top_in: float, width_in: float, height_in: float,
                text: str, font_family: str, font_pt: float, color_hex: str,
                bold: bool = False, align: str = "left"):
    return _add_textbox(slide, (left_in, top_in, width_in, height_in), text, font_family, font_pt, color_hex, bold=bold, align=align)


def add_bullets(slide, left_in: float, top_in: float, width_in: float, height_in: float,
                bullets: list[str], font_family: str, font_pt: float, color_hex: str) -> None:
    _add_bullets(slide, (left_in, top_in, width_in, height_in), bullets, font_family, font_pt, color_hex)


def add_table(slide, left_in: float, top_in: float, width_in: float, height_in: float,
              table_data: dict[str, Any], brand: dict[str, Any]) -> None:
    _add_table(slide, (left_in, top_in, width_in, height_in), table_data, brand)


def add_bar_chart(slide, left_in: float, top_in: float, width_in: float, height_in: float,
                  chart_data_dict: dict[str, Any], brand: dict[str, Any]) -> None:
    _add_bar_chart(slide, (left_in, top_in, width_in, height_in), chart_data_dict, brand)


def add_image_safe(slide, left_in: float, top_in: float, max_w_in: float, max_h_in: float,
                   img_info: dict[str, Any], brand: dict[str, Any]) -> None:
    _add_image_safe(slide, (left_in, top_in, max_w_in, max_h_in), img_info, brand)


def render_default_slides(prs, spec: dict[str, Any]) -> None:
    """Backward-compatible wrapper around declarative ZonePlan renderer."""
    style, _ = load_style(spec.get("style_id") or "standard-clean")
    if not spec.get("brand") or not spec.get("meta"):
        spec, _ = resolve_defaults(spec, style)
    render_deck(prs, spec, style)


# ---------------------------------------------------------------------------
# 3. Public declarative renderer + FIX utilities + CLI
# ---------------------------------------------------------------------------

def new_presentation(spec: dict[str, Any]):
    Presentation, _, _, _, Inches, _ = _require_pptx()
    tpl = spec["brand"].get("template_pptx")
    if tpl and Path(tpl).exists():
        return Presentation(tpl)
    prs = Presentation()
    w_in, h_in = ASPECT_RATIOS[spec["aspect_ratio"]]
    prs.slide_width = Inches(w_in)
    prs.slide_height = Inches(h_in)
    return prs


def render_deck(
    prs,
    spec: dict[str, Any],
    style: dict[str, Any],
    plan_fn: Callable[[dict[str, Any], dict[str, Any]], ZonePlan] | None = None,
) -> list[str]:
    """Render every slide using declarative ZonePlans; returns overflow/unrendered warnings."""
    brand = dict(spec["brand"])
    brand["language"] = spec.get("language", "vi")
    meta = spec["meta"]
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    total = len(spec["slides"])
    planner = plan_fn or default_build_plan
    warnings: list[str] = []

    for sl in spec["slides"]:
        layout_obj = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
        slide = prs.slides.add_slide(layout_obj)
        if str(sl.get("layout") or "").startswith("diagram_"):
            plan = ZonePlan(template="single", slots={"main": ["diagram"]})
        else:
            plan = planner(sl, style)
        if plan.template not in ZONE_TEMPLATES:
            warnings.append(f"slide {sl['index']}: unknown template '{plan.template}' -> fallback 'single'")
            plan = ZonePlan(template="single", slots=plan.slots)

        is_cover_or_closing = plan.template in {"cover", "closing"}
        _draw_chrome(slide, prs, sl, meta, brand, total, is_cover_or_closing)
        if sl.get("math_png_path"):
            mp = _resolve_asset_path(str(sl["math_png_path"]))
            if not mp.exists():
                warnings.append(
                    f"slide {sl['index']}: math_png_path '{sl['math_png_path']}' not found -> will draw placeholder"
                )

        rendered_keys: set[str] = set()
        body_pt = float((brand.get("layout") or {}).get("body_pt", 16))
        lang = spec["language"]
        for zone_name, keys in plan.normalized_slots().items():
            active_keys = [k for k in keys if (k in {"title", "subtitle", "meta", "diagram"} or bool(sl.get(k)))]
            if not active_keys:
                continue
            z_left, z_top, z_w, z_h = resolve_zone_rect(w_in, h_in, brand, plan.template, zone_name)
            slice_h = max(0.35, (z_h - ZONE_STACK_GAP_IN * (len(active_keys) - 1)) / len(active_keys))
            for i, key in enumerate(active_keys):
                item_rect = (z_left, z_top + i * (slice_h + ZONE_STACK_GAP_IN), z_w, slice_h)
                if key == "bullets" and sl.get("bullets") and estimate_text_overflow("\n".join(sl["bullets"]), item_rect[2], item_rect[3], body_pt, lang):
                    warnings.append(f"slide {sl['index']} zone '{zone_name}': bullets may overflow at {body_pt:.0f}pt")
                elif key == "callout" and sl.get("callout") and estimate_text_overflow(sl["callout"], item_rect[2], item_rect[3], max(11, body_pt - 2), lang):
                    warnings.append(f"slide {sl['index']} zone '{zone_name}': callout may overflow")
                if _render_item_in_rect(slide, key, item_rect, sl, meta, brand, plan.template == "cover"):
                    rendered_keys.add(key)

        missing = find_unrendered_keys(sl, rendered_keys)
        if missing:
            warnings.append(f"slide {sl['index']}: unrendered content: {missing}")

        if sl.get("speaker_notes"):
            slide.notes_slide.notes_text_frame.text = sl["speaker_notes"]

    return warnings


def extract_slide_text(pptx_path: str | Path) -> list[dict[str, Any]]:
    """Extract readable text, table cells, and speaker notes from an existing .pptx (for FIX/audit)."""
    Presentation, *_ = _require_pptx()
    prs = Presentation(str(pptx_path))
    slides_out: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        texts = [sh.text_frame.text.strip() for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        tables = [[[c.text.strip() for c in r.cells] for r in sh.table.rows] for sh in slide.shapes if sh.has_table]
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        slides_out.append({"index": idx, "texts": texts, "tables": tables, "speaker_notes": notes})
    return slides_out


def replace_run_text_preserve_style(shape, old_text: str, new_text: str) -> int:
    """Replace text inside shape runs while preserving original font, size, color, and bold."""
    if not shape.has_text_frame or not old_text:
        return 0
    replaced = 0
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if old_text in run.text:
                replaced += run.text.count(old_text)
                run.text = run.text.replace(old_text, new_text)
    return replaced


def _load_layout_module(style_id: str):
    module_name = style_id.replace("-", "_")
    layout_file = LAYOUTS_DIR / f"{module_name}.py"
    if not layout_file.exists():
        return None, module_name
    mod_spec = importlib.util.spec_from_file_location(f"slide_layout_{module_name}", layout_file)
    mod = importlib.util.module_from_spec(mod_spec)
    assert mod_spec and mod_spec.loader
    mod_spec.loader.exec_module(mod)
    return mod, module_name


def build_pptx(
    raw_spec: dict[str, Any],
    out_path: str | None = None,
    dry_run: bool = False,
    math_out_dir: str | Path | None = None,
) -> dict[str, Any]:
    style, style_warns = load_style(raw_spec.get("style_id") or "standard-clean")
    spec, spec_warns = resolve_defaults(raw_spec, style)
    warnings = style_warns + spec_warns
    from formula_mapper import map_slide_spec_math
    palette_text = str(((spec.get("brand") or {}).get("palette") or {}).get("text") or DEFAULT_PALETTE["text"])
    math_res = map_slide_spec_math(
        spec,
        out_dir=math_out_dir,
        render=not dry_run,
        detect_inline=True,
        native_inline_math=(spec.get("style_id") == "academic-defense"),
        color=palette_text,
    )
    spec = math_res["spec"]
    math_assets = math_res["math_assets"]
    warnings.extend(math_res["warnings"])
    target_out = Path(out_path or spec["output_path"])

    mod, module_name = _load_layout_module(spec["style_id"])
    plan_fn = getattr(mod, "build_plan", None) if mod else None

    if dry_run:
        zone_plans, plan_warns = plan_slide_zones(spec, style, plan_fn=plan_fn)
        return {
            "status": "DRY_RUN",
            "output_path": str(target_out),
            "layout_module": module_name if mod else "default",
            "warnings": warnings + plan_warns,
            "zone_plans": zone_plans,
            "resolved_spec": spec,
            "math_assets": math_assets,
        }

    prs = new_presentation(spec)
    used_layout = "default"
    if mod is not None and hasattr(mod, "render"):
        try:
            extra = mod.render(prs, spec, style)
            if isinstance(extra, list):
                warnings.extend(extra)
            used_layout = module_name
        except NotImplementedError:
            warnings.append(f"layout '{module_name}' not implemented yet -> used default ZonePlan renderer")
            warnings.extend(render_deck(prs, spec, style, plan_fn=plan_fn))
    elif mod is not None and plan_fn is not None:
        warnings.extend(render_deck(prs, spec, style, plan_fn=plan_fn))
        used_layout = module_name
    else:
        warnings.append(f"layout file '{module_name}.py' missing -> used default ZonePlan renderer")
        warnings.extend(render_deck(prs, spec, style, plan_fn=plan_fn))

    target_out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(target_out))
    return {
        "status": "SAVED",
        "output_path": str(target_out),
        "layout_used": used_layout,
        "warnings": warnings,
        "math_assets": math_assets,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build editable PPTX via declarative ZonePlans.")
    parser.add_argument("--spec", required=True, help="Path to slide_spec JSON file.")
    parser.add_argument("--out", default="", help="Output .pptx path (overrides spec.output_path).")
    parser.add_argument("--dry-run", action="store_true", help="Resolve defaults, zone plans & warnings without writing PPTX.")
    parser.add_argument("--math-out-dir", default="", help="Optional output dir for rendered formula PNGs (default: .anti-slop/math).")
    args = parser.parse_args()

    raw_spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    result = build_pptx(
        raw_spec,
        out_path=args.out or None,
        dry_run=args.dry_run,
        math_out_dir=args.math_out_dir or None,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
