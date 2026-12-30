"""Custom PPTX layout builder for western-keynote (Owner: M4).

Dispatched by skills/slide-slop/scripts/pptx_adapter.py::build_pptx() via render(prs, spec, style).

Supports two zero-conflict profiles under the same style_id ("western-keynote"):
1. keynote_strict (default 10/20/30):
   - Minimalist high-contrast dark canvas (#0B0D10 / #FFFFFF / #38BDF8)
   - 1 idea/slide, <= 25 words/slide, every text run >= 30pt, speaker notes on 100% slides
   - Layouts: cover, statement, hero_metric, pillars, metric_compare, cta
2. corporate_enterprise (activated by brand.brand_kit_path / brand.corporate_theme /
   brand.logo_variants or corp_* layouts):
   - Multi-theme big-company presets (nvidia-gtc-dark, apple-bento-dark,
     microsoft-fluent-light, enterprise-minimal-light) via brand_kit.yaml
   - Auto-selects logo variant by background luminance via brand_logo_engine
   - Layouts: corp_cover, corp_executive_summary, corp_bento, corp_problem_solution,
     corp_market_funnel, corp_architecture, corp_kpi_dashboard, corp_matrix, corp_closing_cta
"""

from __future__ import annotations

import math
import sys
from pathlib import Path
from typing import Any

_HERE = Path(__file__).resolve().parent
_SCRIPTS = _HERE.parent / "scripts"
for _p in (str(_HERE), str(_SCRIPTS)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import brand_logo_engine as ble  # noqa: E402
import diagram_engine as dg  # noqa: E402
import pptx_adapter as pa  # noqa: E402


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------

def _add_rect(slide, left_in: float, top_in: float, width_in: float, height_in: float,
              fill_hex: str, line_hex: str | None = None, line_pt: float = 0.75):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = pa.hex_to_rgb(fill_hex)
    if line_hex:
        shape.line.color.rgb = pa.hex_to_rgb(line_hex)
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def _add_lines_text(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    lines: list[tuple[str, float, str, bool]],
    font_family: str,
    align: str = "left",
    space_after_pt: float = 0.0,
):
    """Add multi-paragraph textbox where each tuple is (text, pt, hex_color, bold)."""
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    box = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    tf = box.text_frame
    tf.word_wrap = True
    for idx, (text, pt, color_hex, bold) in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align_map.get(align, PP_ALIGN.LEFT)
        if space_after_pt:
            p.space_after = Pt(space_after_pt)
        run = p.add_run()
        run.text = text
        run.font.name = font_family
        run.font.size = Pt(pt)
        run.font.bold = bold
        run.font.color.rgb = pa.hex_to_rgb(color_hex)
    return box


def _style_chart(chart, fg_hex: str, muted_hex: str, border_hex: str, accent_hex: str) -> None:
    """Apply high-contrast colors to native python-pptx bar chart (dark/light aware)."""
    try:
        from pptx.util import Pt
        chart.font.size = Pt(12)
        chart.font.color.rgb = pa.hex_to_rgb(muted_hex)
        if chart.has_title and chart.chart_title and chart.chart_title.has_text_frame:
            tf = chart.chart_title.text_frame
            for p in tf.paragraphs:
                for r in p.runs:
                    r.font.color.rgb = pa.hex_to_rgb(fg_hex)
                    r.font.size = Pt(14)
        chart.category_axis.tick_labels.font.color.rgb = pa.hex_to_rgb(muted_hex)
        chart.category_axis.tick_labels.font.size = Pt(12)
        chart.value_axis.tick_labels.font.color.rgb = pa.hex_to_rgb(muted_hex)
        chart.value_axis.tick_labels.font.size = Pt(12)
        chart.category_axis.format.line.color.rgb = pa.hex_to_rgb(border_hex)
        chart.value_axis.format.line.color.rgb = pa.hex_to_rgb(border_hex)
        if chart.value_axis.has_major_gridlines:
            chart.value_axis.major_gridlines.format.line.color.rgb = pa.hex_to_rgb(border_hex)
            chart.value_axis.major_gridlines.format.line.width = Pt(0.5)
        # Ensure series fill stays accent
        if chart.series:
            chart.series[0].format.fill.solid()
            chart.series[0].format.fill.fore_color.rgb = pa.hex_to_rgb(accent_hex)
    except Exception:
        pass


def _add_arrow_connector(slide, x1: float, y1: float, x2: float, y2: float,
                         color_hex: str, width_pt: float = 1.25, arrow: bool = True):
    """Draw a clean straight connector line with optional triangle arrowhead (no shadow)."""
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Inches, Pt

    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1), Inches(y1), Inches(x2), Inches(y2),
    )
    conn.line.color.rgb = pa.hex_to_rgb(color_hex)
    conn.line.width = Pt(width_pt)
    try:
        conn.shadow.inherit = False
    except Exception:
        pass
    if arrow:
        ln = conn._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ln")
        if ln is not None:
            from lxml import etree
            tail = etree.SubElement(ln, "{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd")
            tail.set("type", "triangle")
            tail.set("w", "sm")
            tail.set("len", "sm")
    return conn


def _add_rich_bullet_paragraphs(slide, left_in: float, top_in: float, width_in: float, height_in: float,
                                bullets: list[str], font_family: str, font_pt: float,
                                bullet_color_hex: str, accent_hex: str, text_hex: str,
                                space_after_pt: float = 8.0):
    """Render bullets where **Lead-in** text is bold accent color and rest is white."""
    import re
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    box = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    tf = box.text_frame
    tf.word_wrap = True
    pat = re.compile(r"\*\*(.+?)\*\*")
    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after_pt)
        dot = p.add_run()
        dot.text = "•  "
        dot.font.name = font_family
        dot.font.size = Pt(font_pt)
        dot.font.bold = True
        dot.font.color.rgb = pa.hex_to_rgb(bullet_color_hex)

        cursor = 0
        for m in pat.finditer(item):
            if m.start() > cursor:
                r = p.add_run()
                r.text = item[cursor:m.start()]
                r.font.name = font_family
                r.font.size = Pt(font_pt)
                r.font.color.rgb = pa.hex_to_rgb(text_hex)
            rb = p.add_run()
            rb.text = m.group(1)
            rb.font.name = font_family
            rb.font.size = Pt(font_pt)
            rb.font.bold = True
            rb.font.color.rgb = pa.hex_to_rgb(accent_hex)
            cursor = m.end()
        if cursor < len(item):
            r = p.add_run()
            r.text = item[cursor:]
            r.font.name = font_family
            r.font.size = Pt(font_pt)
            r.font.color.rgb = pa.hex_to_rgb(text_hex)
    return box


def _resolve_math_path(path_str: str) -> Path | None:
    if not path_str:
        return None
    for cand in (Path(path_str), pa.ROOT / path_str):
        if cand.is_file() and cand.stat().st_size > 0:
            return cand
    return None


def _draw_math_png(
    slide,
    path_str: str,
    left_in: float,
    top_in: float,
    max_w_in: float,
    max_h_in: float,
    *,
    font_family: str,
    palette: dict[str, str],
    slide_index: int,
) -> str | None:
    """Draw a rendered formula PNG (Minh's render_math_png.py output) fitted inside the box.

    Returns a warning string when the PNG is missing so build_pptx can surface it.
    """
    from pptx.util import Inches

    hint = str(path_str or "").strip()
    if not hint:
        return None
    resolved = _resolve_math_path(hint)
    if resolved is None:
        _add_rect(
            slide, left_in, top_in, max_w_in, max_h_in,
            palette.get("surface", "#141821"), line_hex=palette.get("border", "#2A3140"),
        )
        pa.add_textbox(
            slide, left_in + 0.18, top_in + max_h_in / 2 - 0.22, max_w_in - 0.36, 0.44,
            "[Missing formula image]", font_family, 14, palette.get("muted", "#9CA3AF"), align="center",
        )
        return f"slide {slide_index}: math_png_path '{hint}' not found -> drew placeholder"

    pic = slide.shapes.add_picture(str(resolved), Inches(left_in), Inches(top_in))
    if pic.width > 0 and pic.height > 0 and max_w_in > 0 and max_h_in > 0:
        box_w = int(Inches(max_w_in))
        box_h = int(Inches(max_h_in))
        scale = min(box_w / float(pic.width), box_h / float(pic.height))
        new_w = max(1, int(round(pic.width * scale)))
        new_h = max(1, int(round(pic.height * scale)))
        pic.width, pic.height = new_w, new_h
        pic.left = int(Inches(left_in) + max(0, (box_w - new_w) / 2))
        pic.top = int(Inches(top_in) + max(0, (box_h - new_h) / 2))
    return None


def _is_corporate_mode(spec: dict[str, Any]) -> bool:
    brand = spec.get("brand") or {}
    if brand.get("corporate_theme") or brand.get("brand_kit_path") or brand.get("logo_variants"):
        return True
    if brand.get("company_name") and brand.get("logo_position_by_layout"):
        return True
    for sl in spec.get("slides") or []:
        if str(sl.get("layout") or "").startswith("corp_"):
            return True
    return False


# ---------------------------------------------------------------------------
# Profile A: Strict Western Keynote (10/20/30)
# ---------------------------------------------------------------------------

def _render_keynote_strict(prs, spec: dict[str, Any], style: dict[str, Any]) -> list[str]:
    palette = dict(style.get("palette") or {})
    bg = palette.get("background", "#0B0D10")
    fg = palette.get("text", "#FFFFFF")
    accent = palette.get("accent", "#38BDF8")
    muted = palette.get("muted", "#9CA3AF")
    font = style.get("font_family") or (spec.get("brand") or {}).get("font_family") or "Arial"
    min_pt = float(style.get("min_font_pt", 30))
    lay = (spec.get("brand") or {}).get("layout") or {}
    x_in = float(lay.get("x_in", 0.90))
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    usable_w = w_in - 2 * x_in
    slides = spec.get("slides") or []
    warnings: list[str] = []
    fmt_palette = {
        "surface": "#141821", "border": "#2A3140", "muted": muted,
        "text": fg, "accent": accent, "background": bg,
    }

    def _safe_pt(val: float) -> float:
        return max(min_pt, float(val))

    for idx, sl in enumerate(slides, start=1):
        slide = pa.add_blank_slide(prs)
        pa.set_slide_background(slide, bg)
        layout = str(sl.get("layout") or "statement")
        title = str(sl.get("title") or "")
        subtitle = str(sl.get("subtitle") or "")
        bullets = list(sl.get("bullets") or [])
        citation = str(sl.get("source_citation") or "")
        section = str(sl.get("section") or "")

        _add_rect(slide, 0.0, 0.0, 0.12, h_in, accent)

        if layout.startswith("diagram_"):
            if section:
                pa.add_textbox(slide, x_in, 0.52, usable_w, 0.42, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 1.02, usable_w, 0.74, title, font, 36.0, fg, bold=True)
            footer_reserve = 0.82 if citation else 0.22
            dg_ctx = {"palette": palette, "font_family": font, "language": spec.get("language", "vi")}
            dg.render_diagram_body(slide, prs, sl, dg_ctx, x_in, 1.92, usable_w, h_in - footer_reserve - 1.92, is_dark=True)
            if citation:
                pa.add_textbox(slide, x_in, h_in - 0.92, usable_w, 0.42, citation, font, 16.0, muted)
            pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
            continue

        if layout == "cover":
            if section:
                pa.add_textbox(slide, x_in, 0.85, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 2.05, usable_w, 1.45, title, font, _safe_pt(66), fg, bold=True)
            if subtitle:
                pa.add_textbox(slide, x_in, 3.65, usable_w, 0.75, subtitle, font, _safe_pt(34), accent)
            elif bullets:
                pa.add_textbox(slide, x_in, 3.65, usable_w, 0.85, bullets[0], font, _safe_pt(34), accent)
            if sl.get("math_png_path"):
                warn = _draw_math_png(
                    slide, str(sl["math_png_path"]), x_in, 4.70, usable_w,
                    max(0.8, (h_in - 1.20) - 4.70),
                    font_family=font, palette=fmt_palette, slide_index=idx,
                )
                if warn:
                    warnings.append(warn)
        elif layout == "hero_metric":
            if section:
                pa.add_textbox(slide, x_in, 0.65, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 1.35, usable_w, 0.75, title, font, _safe_pt(40), fg, bold=True)
            hm = sl.get("hero_metric") or {}
            metric_val = str(hm.get("value") or "")
            metric_lbl = str(hm.get("label") or (bullets[0] if bullets else ""))
            pa.add_textbox(slide, x_in, 2.35, usable_w, 1.70, metric_val, font, _safe_pt(118), accent, bold=True)
            if metric_lbl:
                pa.add_textbox(slide, x_in, 4.35, usable_w, 0.85, metric_lbl, font, _safe_pt(36), fg)
            if sl.get("math_png_path"):
                warn = _draw_math_png(
                    slide, str(sl["math_png_path"]), x_in, 5.25, usable_w,
                    max(0.8, (h_in - 1.15) - 5.25),
                    font_family=font, palette=fmt_palette, slide_index=idx,
                )
                if warn:
                    warnings.append(warn)
        elif layout == "pillars":
            if section:
                pa.add_textbox(slide, x_in, 0.65, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 1.35, usable_w, 0.85, title, font, _safe_pt(44), fg, bold=True)
            items = bullets[:3]
            if items:
                gap = 0.35
                card_w = (usable_w - gap * (len(items) - 1)) / len(items)
                card_y = 2.85
                card_h = 3.25
                for i, item in enumerate(items):
                    cx = x_in + i * (card_w + gap)
                    _add_rect(slide, cx, card_y, card_w, card_h, "#141821", line_hex="#2A3140")
                    _add_rect(slide, cx, card_y, 0.10, card_h, accent)
                    pa.add_textbox(slide, cx + 0.25, card_y + 0.28, card_w - 0.45, 0.55,
                                   f"0{i + 1}", font, _safe_pt(30), accent, bold=True)
                    pa.add_textbox(slide, cx + 0.25, card_y + 1.05, card_w - 0.45, card_h - 1.30,
                                   item, font, _safe_pt(32), fg, bold=True)
        elif layout == "metric_compare":
            if section:
                pa.add_textbox(slide, x_in, 0.65, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 1.30, usable_w, 0.80, title, font, _safe_pt(42), fg, bold=True)
            metrics = list(sl.get("metrics") or [])
            if metrics:
                cols = min(3, int(usable_w // 3.2))
                if cols >= 2 and len(metrics) >= cols:
                    rows = [metrics[i:i + cols] for i in range(0, len(metrics), cols)]
                else:
                    cols = max(1, len(metrics))
                    rows = [metrics]
                row_h = min(3.1, 4.2 / max(1, len(rows)))
                gap = 0.32
                cell_w = (usable_w - gap * (cols - 1)) / cols
                for r_idx, row in enumerate(rows):
                    ry = 2.45 + r_idx * (row_h + 0.25)
                    for c_idx, m in enumerate(row):
                        cx = x_in + c_idx * (cell_w + gap)
                        _add_rect(slide, cx, ry, cell_w, row_h, "#141821", line_hex="#2A3140")
                        _add_rect(slide, cx, ry, cell_w, 0.08, accent)
                        pa.add_textbox(slide, cx + 0.22, ry + 0.35, cell_w - 0.44, 1.15,
                                       str(m.get("value") or ""), font, _safe_pt(56), accent, bold=True)
                        pa.add_textbox(slide, cx + 0.22, ry + 1.55, cell_w - 0.44, row_h - 1.75,
                                       str(m.get("label") or ""), font, _safe_pt(30), fg)
            elif bullets:
                pa.add_bullets(slide, x_in, 2.45, usable_w, 3.4, bullets, font, _safe_pt(32), fg)
        elif layout == "cta":
            if section:
                pa.add_textbox(slide, x_in, 0.85, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 2.00, usable_w, 1.40, title, font, _safe_pt(56), fg, bold=True)
            if subtitle:
                pa.add_textbox(slide, x_in, 3.65, usable_w, 0.80, subtitle, font, _safe_pt(32), muted)
            elif bullets:
                pa.add_textbox(slide, x_in, 3.65, usable_w, 0.85, bullets[0], font, _safe_pt(32), accent)
            if sl.get("math_png_path"):
                warn = _draw_math_png(
                    slide, str(sl["math_png_path"]), x_in, 4.65, usable_w,
                    max(0.8, (h_in - 1.20) - 4.65),
                    font_family=font, palette=fmt_palette, slide_index=idx,
                )
                if warn:
                    warnings.append(warn)
        elif layout == "image" and sl.get("images"):
            if section:
                pa.add_textbox(slide, x_in, 0.55, usable_w, 0.48, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 0.72 if not section else 1.05, usable_w, 0.85, title, font, _safe_pt(40), fg, bold=True)
            img_item = (sl.get("images") or [{}])[0]
            img_path = str(img_item.get("path") or "").strip() if isinstance(img_item, dict) else str(img_item).strip()
            img_cap = str(img_item.get("caption") or "").strip() if isinstance(img_item, dict) else ""
            mat_top = 1.80 if not section else 2.00
            mat_h = max(2.2, (h_in - (1.05 if img_cap else 0.55)) - mat_top)
            _add_rect(slide, x_in, mat_top, usable_w, mat_h, "#FFFFFF", line_hex="#2A3140")
            pad = 0.20
            warn = _draw_math_png(
                slide, img_path, x_in + pad, mat_top + pad,
                usable_w - pad * 2, mat_h - pad * 2,
                font_family=font, palette=fmt_palette, slide_index=idx,
            )
            if warn:
                warnings.append(warn.replace("math_png_path", "image"))
            if img_cap:
                pa.add_textbox(
                    slide, x_in, mat_top + mat_h + 0.14, usable_w, 0.52,
                    img_cap, font, _safe_pt(30), muted, align="center",
                )
        else:
            if section:
                pa.add_textbox(slide, x_in, 0.70, usable_w, 0.55, section.upper(), font, _safe_pt(30), accent, bold=True)
            pa.add_textbox(slide, x_in, 1.55, usable_w, 1.25, title, font, _safe_pt(52), fg, bold=True)
            math_hint = str(sl.get("math_png_path") or "").strip()
            if math_hint:
                cursor_y = 2.90
                if subtitle:
                    pa.add_textbox(slide, x_in, cursor_y, usable_w, 0.72, subtitle, font, _safe_pt(30), accent)
                    cursor_y += 0.80
                bottom_limit = h_in - 1.60 if citation else h_in - 0.45
                bullets_h = 1.25 if bullets else 0.0
                math_h = max(1.10, min(2.20, bottom_limit - cursor_y - bullets_h))
                warn = _draw_math_png(
                    slide, math_hint, x_in, cursor_y, usable_w, math_h,
                    font_family=font, palette=fmt_palette, slide_index=idx,
                )
                if warn:
                    warnings.append(warn)
                if bullets:
                    by = cursor_y + math_h + 0.18
                    _add_lines_text(
                        slide, x_in, by, usable_w, max(0.55, bottom_limit - by),
                        [(str(b), _safe_pt(30), fg, False) for b in bullets],
                        font,
                    )
            elif subtitle:
                pa.add_textbox(slide, x_in, 3.05, usable_w, 0.80, subtitle, font, _safe_pt(32), accent)
            elif bullets:
                _add_lines_text(
                    slide, x_in, 3.25, usable_w, 2.45,
                    [(str(b), _safe_pt(32), fg, False) for b in bullets],
                    font,
                )

        if citation:
            pa.add_textbox(slide, x_in, h_in - 1.05, usable_w, 0.55, citation, font, _safe_pt(30), muted)

        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))

    return warnings


# ---------------------------------------------------------------------------
# Profile B: Corporate Enterprise Branded (Multi Big-Company Themes)
# ---------------------------------------------------------------------------

def _corp_header(slide, prs, sl: dict[str, Any], brand_ctx: dict[str, Any],
                 logo_info: dict[str, Any] | None, is_dark: bool) -> float:
    """Draw top header with logo (top-left), section kicker + action title, divider rule."""
    pal = brand_ctx["palette"]
    font = brand_ctx["font_family"]
    w_in = prs.slide_width / 914400.0
    margin = float(brand_ctx["safe_margin_in"])
    clearspace = float(brand_ctx["logo_clearspace_in"])

    title_x = margin
    title_right = w_in - margin
    if logo_info:
        logo_pos = str(logo_info.get("position") or "top_left")
        if logo_pos == "top_left":
            logo_right = float(logo_info.get("right_in", margin)) + clearspace
            title_x = max(margin, logo_right + 0.08)
        elif logo_pos == "top_right":
            title_right = min(title_right, float(logo_info.get("left_in", w_in - margin)) - clearspace - 0.08)
    title_w = max(2.0, title_right - title_x)

    fg = pal["text_on_dark"] if is_dark else pal["text"]
    accent = pal["accent_on_dark"] if is_dark else pal["accent"]
    div_col = pal.get("border_on_dark", "#3C3C3C") if is_dark else pal["border"]

    section = str(sl.get("section") or "")
    if section:
        pa.add_textbox(slide, title_x, 0.50, title_w, 0.30, section.upper(), font, 12, accent, bold=True)
        title_top = 0.84
    else:
        title_top = 0.64

    pa.add_textbox(
        slide, title_x, title_top, title_w, 0.92,
        str(sl.get("title") or ""), font, 23, fg, bold=True,
    )

    _add_rect(slide, margin, 1.78, w_in - 2 * margin, 0.014, div_col)
    return 1.98


def _corp_footer(slide, prs, sl: dict[str, Any], meta: dict[str, Any], brand_ctx: dict[str, Any],
                 total: int, surface: str = "light") -> None:
    pal = brand_ctx["palette"]
    font = brand_ctx["font_family"]
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    margin = float(brand_ctx["safe_margin_in"])
    muted_col = pal["muted_on_dark"] if surface == "dark" else pal["muted"]
    y_footer = h_in - 0.56

    left_parts = [p for p in [str(sl.get("source_citation") or ""), str(meta.get("date_stamp") or "")] if p]
    if left_parts:
        pa.add_textbox(slide, margin, y_footer, w_in - margin - 3.0, 0.32,
                       "  |  ".join(left_parts), font, 12, muted_col)

    right_label = f"{sl.get('index', 1)} / {total}"
    if meta.get("confidential_label"):
        right_label = f"{meta['confidential_label']}  ·  {right_label}"
    pa.add_textbox(slide, w_in - 3.10, y_footer, 3.10 - margin, 0.32,
                   right_label, font, 12, muted_col, align="right")


def _add_arc_arrow(slide, cx: float, cy: float, r: float, start_deg: float, end_deg: float,
                   color_hex: str, width_pt: float = 2.25, arrow: bool = True):
    """Draw a smooth native PowerPoint circular ARC with optional arrowhead (true curve, no polygon chords)."""
    from lxml import etree
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ARC,
        Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r),
    )
    shape.fill.background()
    shape.line.color.rgb = pa.hex_to_rgb(color_hex)
    shape.line.width = Pt(width_pt)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    prst = shape._element.spPr.find(f"{ns}prstGeom")
    if prst is not None:
        av = prst.find(f"{ns}avLst")
        if av is None:
            av = etree.SubElement(prst, f"{ns}avLst")
        for ch in list(av):
            av.remove(ch)
        a1 = etree.SubElement(av, f"{ns}gd")
        a1.set("name", "adj1")
        a1.set("fmla", f"val {int(round(start_deg * 60000))}")
        a2 = etree.SubElement(av, f"{ns}gd")
        a2.set("name", "adj2")
        a2.set("fmla", f"val {int(round(end_deg * 60000))}")
    if arrow:
        ln = shape._element.spPr.find(f"{ns}ln")
        if ln is not None:
            for tag in ("headEnd", "tailEnd"):
                old = ln.find(f"{ns}{tag}")
                if old is not None:
                    ln.remove(old)
            tail = etree.SubElement(ln, f"{ns}tailEnd")
            tail.set("type", "triangle")
            tail.set("w", "med")
            tail.set("len", "med")
    return shape


def _add_rounded_rect(slide, left_in: float, top_in: float, width_in: float, height_in: float,
                      fill_hex: str, line_hex: str | None = None, radius: float = 0.12):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in),
    )
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass
    shape.fill.solid()
    shape.fill.fore_color.rgb = pa.hex_to_rgb(fill_hex)
    if line_hex:
        shape.line.color.rgb = pa.hex_to_rgb(line_hex)
        shape.line.width = Pt(0.75)
    else:
        shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def _add_oval(slide, left_in: float, top_in: float, width_in: float, height_in: float,
              fill_hex: str | None, line_hex: str | None = None, line_pt: float = 1.0):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in),
    )
    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = pa.hex_to_rgb(fill_hex)
    else:
        shape.fill.background()
    if line_hex:
        shape.line.color.rgb = pa.hex_to_rgb(line_hex)
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def _draw_pillar_icon(slide, kind: str, left: float, top: float, size: float,
                      color_hex: str, soft_hex: str, bg_hex: str, fg_hex: str):
    """Draw clean semantic flat vector icons matched to each Kaopiz pillar (no plastic generic squares)."""
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    # Soft rounded icon tile container
    _add_rounded_rect(slide, left, top, size, size, soft_hex, line_hex=None, radius=0.18)
    cx = left + size / 2.0
    cy = top + size / 2.0
    s = size

    if kind == "ai":
        # Neural network hub: center core square + 4 connected nodes
        core = s * 0.22
        _add_rounded_rect(slide, cx - core / 2, cy - core / 2, core, core, color_hex, radius=0.15)
        node_d = s * 0.13
        offsets = [(0.0, -s * 0.28), (0.0, s * 0.28), (-s * 0.28, 0.0), (s * 0.28, 0.0)]
        for dx, dy in offsets:
            nx, ny = cx + dx, cy + dy
            # connector from core edge to node center
            ux, uy = dx, dy
            length = math.hypot(ux, uy) or 1.0
            x1 = cx + ux / length * (core * 0.45)
            y1 = cy + uy / length * (core * 0.45)
            x2 = nx - ux / length * (node_d * 0.45)
            y2 = ny - uy / length * (node_d * 0.45)
            _add_arrow_connector(slide, x1, y1, x2, y2, color_hex, width_pt=1.1, arrow=False)
            _add_oval(slide, nx - node_d / 2, ny - node_d / 2, node_d, node_d, color_hex)

    elif kind == "cloud":
        # Cloud silhouette (3 circles + base bar) with upward deployment arrow
        base_w = s * 0.56
        _add_rounded_rect(slide, cx - base_w / 2, cy + s * 0.02, base_w, s * 0.26, color_hex, radius=0.45)
        _add_oval(slide, cx - base_w * 0.42, cy - s * 0.10, s * 0.28, s * 0.28, color_hex)
        _add_oval(slide, cx - base_w * 0.20, cy - s * 0.26, s * 0.36, s * 0.36, color_hex)
        _add_oval(slide, cx + base_w * 0.14, cy - s * 0.10, s * 0.28, s * 0.28, color_hex)
        # Small up arrow (cloud deploy) cut in background/white
        arr_w, arr_h = s * 0.12, s * 0.20
        arrow = slide.shapes.add_shape(
            MSO_SHAPE.UP_ARROW,
            Inches(cx - arr_w / 2), Inches(cy - arr_h * 0.20),
            Inches(arr_w), Inches(arr_h),
        )
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = pa.hex_to_rgb(soft_hex)
        arrow.line.fill.background()
        try:
            arrow.shadow.inherit = False
        except Exception:
            pass

    elif kind == "product":
        # Clean application window icon with header and modular blocks
        w, h = s * 0.56, s * 0.46
        x0, y0 = cx - w / 2, cy - h / 2
        _add_rounded_rect(slide, x0, y0, w, h, bg_hex, line_hex=color_hex, radius=0.12)
        # Header bar (on top)
        _add_rect(slide, x0 + 0.035, y0 + 0.035, w - 0.07, h * 0.24, color_hex)
        # Inside layout blocks
        _add_rect(slide, x0 + 0.06, y0 + h * 0.38, w * 0.34, h * 0.48, color_hex)
        _add_rect(slide, x0 + w * 0.48, y0 + h * 0.38, w * 0.40, h * 0.20, color_hex)
        _add_rect(slide, x0 + w * 0.48, y0 + h * 0.66, w * 0.40, h * 0.20, color_hex)

    elif kind == "security":
        # Shield silhouette (top rect + bottom downward triangle) + white checkmark
        sw = s * 0.44
        _add_rect(slide, cx - sw / 2, cy - s * 0.34, sw, s * 0.30, color_hex)
        tri = slide.shapes.add_shape(
            MSO_SHAPE.ISOSCELES_TRIANGLE,
            Inches(cx - sw * 0.70), Inches(cy - s * 0.05),
            Inches(sw * 1.40), Inches(s * 0.38),
        )
        tri.rotation = 180
        tri.fill.solid()
        tri.fill.fore_color.rgb = pa.hex_to_rgb(color_hex)
        tri.line.fill.background()
        try:
            tri.shadow.inherit = False
        except Exception:
            pass
        # Checkmark inside shield
        _add_arrow_connector(slide, cx - s * 0.12, cy - s * 0.04, cx - s * 0.01, cy + s * 0.08, bg_hex if bg_hex else "#FFFFFF", width_pt=2.0, arrow=False)
        _add_arrow_connector(slide, cx - s * 0.01, cy + s * 0.08, cx + s * 0.15, cy - s * 0.12, bg_hex if bg_hex else "#FFFFFF", width_pt=2.0, arrow=False)

    else:  # talent / people
        side_col = "#52B8F5" if color_hex.upper() != "#1A6EA6" else "#379FD8"
        # Main person center
        _add_oval(slide, cx - s * 0.11, cy - s * 0.26, s * 0.22, s * 0.22, color_hex)
        _add_rounded_rect(slide, cx - s * 0.19, cy + s * 0.01, s * 0.38, s * 0.25, color_hex, radius=0.45)
        # Side teammates
        _add_oval(slide, cx - s * 0.28, cy - s * 0.16, s * 0.15, s * 0.15, side_col)
        _add_rounded_rect(slide, cx - s * 0.33, cy + s * 0.04, s * 0.18, s * 0.19, side_col, radius=0.4)
        _add_oval(slide, cx + s * 0.13, cy - s * 0.16, s * 0.15, s * 0.15, side_col)
        _add_rounded_rect(slide, cx + s * 0.15, cy + s * 0.04, s * 0.18, s * 0.19, side_col, radius=0.4)


def _render_ndr_slide(slide, prs, sl: dict[str, Any], brand_ctx: dict[str, Any],
                      _unused_logo_info, bg: str, is_dark: bool, total: int) -> None:
    """NDR-2026 layout family modeled directly on the official NVIDIA July 2026 NDR PDF.

    Pure black #000000 canvas, centered 26.5pt bold white titles + 11.5pt gray subtitles,
    accent used sparingly (~1.9%), top-left logo on cover, subtle bottom-right logo on content,
    flat vector geometry only (zero XML gradients).
    """
    import math

    pal = brand_ctx["palette"]
    font = brand_ctx["font_family"]
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    margin = float(brand_ctx.get("safe_margin_in", 0.55))
    accent = pal.get("accent_on_dark", pal.get("accent", "#76B900")) if is_dark else pal.get("accent", "#1B6CA3")
    accent2 = pal.get("accent_secondary", "#303F9F")
    blue2 = pal.get("blue_accent", "#3E9BFF") if is_dark else "#64748B"
    fg = "#FFFFFF" if is_dark else pal.get("text", "#111827")
    body_fg = "#E5E7EB" if is_dark else "#1F2937"
    muted = pal.get("muted_on_dark", "#A6A6A6") if is_dark else pal.get("muted", "#5B6472")
    panel = pal.get("surface_on_dark", "#111317") if is_dark else pal.get("surface", "#F3F5F8")
    border = pal.get("border_on_dark", "#262A30") if is_dark else pal.get("border", "#D9E0E8")
    rule_col = "#D1D5DB" if is_dark else "#475569"
    src_col = "#8B949E" if is_dark else "#6B7280"
    slide_bg = bg
    layout = str(sl.get("layout") or "ndr_platform")

    def _br_logo(height_in: float = 0.26):
        return ble.place_logo(
            slide, prs, brand_ctx, bg_hex=slide_bg, layout_name=layout,
            position_override="bottom_right", height_in_override=height_in,
        )

    def _src():
        cit = str(sl.get("source_citation") or "")
        if cit:
            pa.add_textbox(slide, margin, h_in - 0.42, w_in - margin - 2.0, 0.26, cit, font, 9.5, src_col)

    # ------------------------------------------------------------------
    # 1. Cover (mirrors NDR p1: faceted geometry + right brand emblem)
    # ------------------------------------------------------------------
    if layout == "ndr_cover":
        # Optional full-bleed faceted dark cover background image (no XML gradient) — dark only
        cover_bg = brand_ctx.get("cover_bg_image") if is_dark else None
        if cover_bg and Path(str(cover_bg)).exists():
            slide.shapes.add_picture(str(cover_bg), 0, 0, width=prs.slide_width, height=prs.slide_height)
        else:
            facets = (
                [
                    (7.2, 0.0, 3.2, 2.8, "#0B0D11"), (10.2, 0.0, 3.13, 2.5, "#111419"),
                    (8.4, 2.4, 2.8, 2.6, "#0F1217"), (11.0, 2.2, 2.33, 2.9, "#14181F"),
                    (7.6, 4.8, 2.9, 2.7, "#0E1116"), (10.3, 4.9, 3.03, 2.6, "#12161D"),
                ]
                if is_dark
                else [
                    (7.2, 0.0, 3.2, 2.8, "#F4F8FC"), (10.2, 0.0, 3.13, 2.5, "#EAF2FA"),
                    (8.4, 2.4, 2.8, 2.6, "#F8FBFE"), (11.0, 2.2, 2.33, 2.9, "#E4EFF8"),
                    (7.6, 4.8, 2.9, 2.7, "#F1F6FC"), (10.3, 4.9, 3.03, 2.6, "#F6FAFE"),
                ]
            )
            for fx, fy, fw, fh, col in facets:
                _add_rect(slide, fx, fy, fw, fh, col)
        _add_arrow_connector(slide, 7.1, 7.45, 12.6, 1.4, "#232830" if is_dark else "#D5E3F0", width_pt=1.0, arrow=False)
        _add_arrow_connector(slide, 8.8, 7.45, 13.1, 2.9, "#1F242C" if is_dark else "#C8DAEB", width_pt=0.8, arrow=False)

        # Top-left full official wordmark logo (auto-selects light/dark variant by bg)
        ble.place_logo(
            slide, prs, brand_ctx, bg_hex=slide_bg, layout_name=layout,
            position_override="top_left", height_in_override=0.50,
        )

        # Right-side large COMPACT official K emblem (clean mark only, never cut mid-word)
        icon_path = (brand_ctx.get("variants") or {}).get("icon")
        if icon_path and Path(icon_path).exists():
            slide.shapes.add_picture(icon_path, int(8.68 * 914400), int(1.75 * 914400), height=int(3.72 * 914400))
        else:
            _add_rect(slide, 9.1, 1.9, 3.3, 3.3, accent)
            _add_rect(slide, 9.55, 2.35, 2.4, 2.4, slide_bg)
            pa.add_textbox(slide, 9.55, 2.55, 2.4, 1.9, "K", font, 96, accent, bold=True, align="center")

        # Large left-bottom title + date (mirrors NDR p1 hierarchy)
        title_val = str(sl.get("title") or "")
        pa.add_textbox(slide, 0.70, 4.15, 7.15, 1.55, title_val, font, 40, fg, bold=True)
        sub_val = str(sl.get("subtitle") or "")
        if sub_val:
            pa.add_textbox(slide, 0.70, 5.78, 6.8, 0.48, sub_val, font, 16, "#E0E0E0" if is_dark else muted)
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # Shared centered header for content slides (mirrors p4/p5/p9/p21/p22)
    if layout in {"ndr_platform", "ndr_stack", "ndr_chart", "ndr_highlights"}:
        pa.add_textbox(slide, 0.70, 0.54, w_in - 1.40, 0.68,
                       str(sl.get("title") or ""), font, 26.5, fg, bold=True, align="center")
        sub = str(sl.get("subtitle") or "")
        if sub:
            pa.add_textbox(slide, 0.95, 1.24, w_in - 1.90, 0.62,
                           sub, font, 11.5, muted, align="center")

    # ------------------------------------------------------------------
    # 2. Profile panel (mirrors NDR p3: dark geometric left + right panel + accent footer line)
    # ------------------------------------------------------------------
    if layout == "ndr_profile":
        # Clean left visual panel (light: soft ice-blue grid + compact K emblem centered; dark: charcoal)
        _add_rect(slide, 0.0, 0.0, 4.90, h_in, "#0A0D12" if is_dark else "#F2F7FC")
        for i in range(6):
            _add_rect(slide, 0.28 + (i % 3) * 1.45, 0.62 + (i // 3) * 2.55, 1.32, 2.35,
                      ("#11151C" if i % 2 == 0 else "#0F1319") if is_dark else ("#FFFFFF" if i % 2 == 0 else "#E8F1FA"))
        icon_path = (brand_ctx.get("variants") or {}).get("icon")
        if icon_path and Path(icon_path).exists():
            # Compact K emblem centered in left panel (square icon: width == height)
            h_icon = 2.30
            slide.shapes.add_picture(icon_path, int((2.45 - h_icon / 2.0) * 914400), int((3.65 - h_icon / 2.0) * 914400), height=int(h_icon * 914400))

        # Right panel (top/bottom 1.05in symmetric, right margin 0.70in)
        _add_rect(slide, 5.20, 1.05, 7.43, 5.40, "#12161C" if is_dark else "#FAFBFD", line_hex="#252A31" if is_dark else border)
        pa.add_textbox(slide, 5.62, 1.36, 6.55, 0.62,
                       str(sl.get("title") or ""), font, 29, fg, bold=True)
        paras = list(sl.get("paragraphs") or sl.get("bullets") or [])
        cy = 2.08
        for p_text in paras[:4]:
            txt = str(p_text)
            est_lines = max(1, (len(txt) + 84) // 85)
            box_h = est_lines * 0.195 + 0.08
            pa.add_textbox(slide, 5.62, cy, 6.58, box_h, txt, font, 11, body_fg)
            cy += box_h + 0.14
        hl = str(sl.get("highlight_line") or "")
        if hl:
            pa.add_textbox(slide, 5.62, 5.76, 6.58, 0.40, hl, font, 11, accent, bold=True)
        _br_logo(0.24)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 3. Platform ascending timeline (mirrors NDR p4) — unified node centers
    # ------------------------------------------------------------------
    if layout == "ndr_platform":
        milestones = list(sl.get("milestones") or sl.get("stages") or [])[:6]
        if milestones:
            n = len(milestones)
            cx0 = 1.62
            step_x = 1.94
            ny0 = 5.00
            step_y = 0.44
            pts = [(cx0 + i * step_x, ny0 - i * step_y) for i in range(n)]
            dot_d = 0.12
            dot_off_y = -0.28
            top_label = str(sl.get("timeline_label") or "FULL-STACK PLATFORM")
            pa.add_textbox(slide, pts[-1][0] - 1.40, 1.82, 2.80, 0.48, top_label, font, 10.5, accent, bold=True, align="center")
            # Connectors run exactly from dot_i right edge to dot_{i+1} left edge (no gaps)
            for i in range(n - 1):
                x1 = pts[i][0] + dot_d / 2.0 + 0.02
                y1 = pts[i][1] + dot_off_y
                x2 = pts[i + 1][0] - dot_d / 2.0 - 0.02
                y2 = pts[i + 1][1] + dot_off_y
                _add_arrow_connector(
                    slide, x1, y1, x2, y2,
                    rule_col if i < n - 2 else accent, width_pt=1.3, arrow=True,
                )
            for i, ms in enumerate(milestones):
                cx, ny = pts[i]
                is_hl = bool(ms.get("highlight", i == n - 1))
                year = str(ms.get("year") or ms.get("step") or "")
                name = str(ms.get("name") or ms.get("label") or "")
                sub = str(ms.get("detail") or ms.get("sub") or "")
                col_year = accent if is_hl else muted
                # Node dot centered on the arrow anchor line
                _add_rect(slide, cx - dot_d / 2.0, ny + dot_off_y - dot_d / 2.0, dot_d, dot_d,
                          accent if is_hl else ("#D1D5DB" if is_dark else "#475569"))
                # All labels centered on node center cx (zero horizontal jitter)
                pa.add_textbox(slide, cx - 0.95, ny, 1.90, 0.26, year, font, 11.5, col_year, bold=True, align="center")
                pa.add_textbox(slide, cx - 0.95, ny + 0.26, 1.90, 0.46, name, font, 11.5, fg, bold=True, align="center")
                if sub:
                    pa.add_textbox(slide, cx - 0.95, ny + 0.74, 1.90, 0.46, sub, font, 9.2, muted, align="center")
        _br_logo(0.26)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 4. Stack / pillars + full-width pipeline bar (mirrors NDR p5)
    # ------------------------------------------------------------------
    if layout == "ndr_stack":
        pillars = list(sl.get("pillars") or sl.get("stages") or [])[:5]
        if pillars:
            n = len(pillars)
            gap = 0.22
            cw = (w_in - 1.40 - gap * (n - 1)) / n
            cy = 2.00
            ch = 3.52
            card_fill = "#0D1015" if is_dark else "#FFFFFF"
            tile_bg = "#16202C" if is_dark else "#EAF3FB"
            desc_col = body_fg if is_dark else "#475569"
            default_icons = ["ai", "cloud", "product", "security", "talent"]
            for i, pitem in enumerate(pillars):
                cx = 0.70 + i * (cw + gap)
                _add_rect(slide, cx, cy, cw, ch, card_fill, line_hex=border)
                _add_rect(slide, cx, cy, cw, 0.06, accent)
                icon_kind = str(pitem.get("icon") or default_icons[i % len(default_icons)]).lower()
                _draw_pillar_icon(slide, icon_kind, cx + 0.22, cy + 0.24, 0.72, accent, tile_bg, card_fill, fg)
                pa.add_textbox(slide, cx + cw - 0.62, cy + 0.26, 0.42, 0.30,
                               f"0{i + 1}", font, 11, accent, bold=True, align="right")
                pa.add_textbox(slide, cx + 0.22, cy + 1.10, cw - 0.44, 0.66,
                               str(pitem.get("name") or ""), font, 13.5, fg, bold=True)
                pa.add_textbox(slide, cx + 0.22, cy + 1.80, cw - 0.44, 1.08,
                               str(pitem.get("detail") or ""), font, 10.2, desc_col)
                _add_rect(slide, cx + 0.22, cy + 2.98, cw - 0.44, 0.012, border)
                tags = str(pitem.get("tags") or "")
                if tags:
                    pa.add_textbox(slide, cx + 0.22, cy + 3.10, cw - 0.44, 0.36,
                                   tags, font, 9.2, accent, bold=True)
            # Sleek borderless flow rail aligned directly under the 5 pillars (no heavy empty frame)
            rail_y = 5.86
            cxs = [0.70 + i * (cw + gap) + cw / 2.0 for i in range(n)]
            line_col = "#D3DFEC" if not is_dark else "#3C3C3C"
            for cx_mid in cxs:
                _add_arrow_connector(slide, cx_mid, cy + ch, cx_mid, rail_y,
                                     line_col, width_pt=1.25, arrow=False)
            if n > 1:
                _add_arrow_connector(slide, cxs[0], rail_y, cxs[-1], rail_y,
                                     line_col, width_pt=1.75, arrow=False)
            raw_steps = list(sl.get("pipeline") or [])
            pipeline_steps = [s for s in raw_steps if str(s).strip() not in {"→", "->", "-"}]
            node_d = 0.14
            for i, cx_mid in enumerate(cxs):
                is_last = i == n - 1
                _add_oval(slide, cx_mid - node_d / 2, rail_y - node_d / 2, node_d, node_d,
                          accent if is_last else slide_bg, line_hex=accent, line_pt=1.75)
                if i < len(pipeline_steps):
                    pa.add_textbox(slide, cx_mid - cw / 2.0, rail_y + 0.16, cw, 0.36,
                                   str(pipeline_steps[i]), font, 11.0,
                                   accent if is_last else fg, bold=True, align="center")
        _br_logo(0.26)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 5. Flywheel split layout (mirrors NDR p7 / p14)
    # ------------------------------------------------------------------
    if layout == "ndr_flywheel":
        # Left narrative column
        pa.add_textbox(slide, 0.68, 1.22, 5.45, 1.35,
                       str(sl.get("title") or ""), font, 26.5, fg, bold=True)
        paras = list(sl.get("paragraphs") or sl.get("bullets") or [])
        cy = 2.78
        for p_text in paras[:4]:
            txt = str(p_text)
            est_lines = max(1, (len(txt) + 60) // 61)
            box_h = est_lines * 0.23 + 0.14
            pa.add_textbox(slide, 0.68, cy, 5.45, box_h, txt, font, 11.0, muted if cy > 2.85 else body_fg)
            cy += box_h + 0.12

        # Right circular flywheel: smooth native circular ARC arrows (true curves, no polygon chords)
        nodes = list(sl.get("flywheel_nodes") or [])[:5]
        if nodes:
            cx, cy_c, r = 9.45, 3.92, 1.58
            # Faint base orbital circle
            _add_oval(slide, cx - r, cy_c - r, 2 * r, 2 * r, None,
                      line_hex="#2C313A" if is_dark else "#E2EAF2", line_pt=1.0)
            n = len(nodes)
            seg_deg = 360.0 / n
            coords = []
            for i in range(n):
                ang = -math.pi / 2 + i * (2 * math.pi / n)
                nx = cx + r * math.cos(ang)
                ny = cy_c + r * math.sin(ang)
                coords.append((nx, ny, ang))
            dot_d = 0.18
            gap_deg = math.degrees((dot_d / 2.0 + 0.04) / r)
            for i in range(n):
                start_raw = -90.0 + i * seg_deg + gap_deg
                end_raw = -90.0 + (i + 1) * seg_deg - gap_deg
                # Normalize both to [0, 360): DrawingML arc sweeps clockwise and wraps when end < start
                s_deg = start_raw % 360.0
                e_deg = end_raw % 360.0
                _add_arc_arrow(slide, cx, cy_c, r, s_deg, e_deg, accent, width_pt=2.4, arrow=True)
            # Circular nodes + outward labels
            for i, node in enumerate(nodes):
                nx, ny, ang = coords[i]
                label = node.get("label") if isinstance(node, dict) else str(node)
                _add_oval(slide, nx - dot_d / 2, ny - dot_d / 2, dot_d, dot_d,
                          slide_bg, line_hex=accent, line_pt=2.4)
                _add_oval(slide, nx - dot_d * 0.22, ny - dot_d * 0.22, dot_d * 0.44, dot_d * 0.44, accent)
                cos_a, sin_a = math.cos(ang), math.sin(ang)
                if sin_a < -0.7:  # top centered
                    lw, lh = 2.25, 0.42
                    lx, ly, al = nx - lw / 2, ny - lh - 0.16, "center"
                elif sin_a > 0.5:  # lower nodes: align outward
                    lw, lh = 1.65, 0.62
                    if cos_a > 0:
                        lx, ly, al = nx + 0.15, ny + 0.10, "left"
                    else:
                        lx, ly, al = nx - lw - 0.15, ny + 0.10, "right"
                elif cos_a > 0:  # right side
                    lw, lh = 1.62, 0.62
                    lx, ly, al = nx + 0.15, ny - lh / 2, "left"
                else:  # left side
                    lw, lh = 1.62, 0.62
                    lx, ly, al = nx - lw - 0.15, ny - lh / 2, "right"
                pa.add_textbox(slide, lx, ly, lw, lh, label, font, 10.5, fg, bold=True, align=al)
            center_lbl = str(sl.get("flywheel_center") or brand_ctx.get("company_name") or "ECOSYSTEM")
            pa.add_textbox(slide, cx - 1.15, cy_c - 0.34, 2.30, 0.42, center_lbl, font, 14, accent, bold=True, align="center")
            pa.add_textbox(slide, cx - 1.25, cy_c + 0.08, 2.50, 0.30, "GLOBAL DELIVERY FLYWHEEL", font, 8.5, muted, bold=True, align="center")
        _br_logo(0.26)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 6. Chart & KPI layout (mirrors NDR p9 / p21)
    # ------------------------------------------------------------------
    if layout == "ndr_chart":
        chart = sl.get("chart") or {}
        labels = list(chart.get("labels") or [])
        values = list(chart.get("values") or [])
        display_vals = list(chart.get("display_values") or [str(v) for v in values])
        if labels and values:
            cx0, cy0, cw, ch_h = 0.70, 2.02, 7.35, 4.00
            pa.add_textbox(slide, cx0, cy0, cw, 0.36,
                           str(sl.get("chart_title") or "Verified Capacity"),
                           font, 13, fg, bold=True, align="center")
            plot_x = 2.50
            plot_w = 4.85
            plot_top = 2.62
            plot_h = 2.72
            axis_max = float(chart.get("axis_max") or max(values) or 1.0)
            if axis_max <= 0:
                axis_max = 1.0
            n_ticks = 5
            axis_line_col = "#94A3B8" if not is_dark else "#6B7280"
            grid_col = "#E2E8F0" if not is_dark else "#1F242C"
            # Vertical axis & light horizontal-value gridlines (no decorative arrows)
            for t in range(n_ticks):
                gx = plot_x + plot_w * t / (n_ticks - 1)
                if t == 0:
                    _add_rect(slide, gx, plot_top, 0.014, plot_h, axis_line_col)
                else:
                    _add_rect(slide, gx, plot_top, 0.008, plot_h, grid_col)
                tick_val = axis_max * t / (n_ticks - 1)
                pa.add_textbox(slide, gx - 0.42, plot_top + plot_h + 0.12, 0.84, 0.28,
                               f"{tick_val:,.0f}", font, 9.2, muted, align="center")
            pa.add_textbox(slide, cx0, plot_top + plot_h + 0.46, cw, 0.28,
                           f"Unit: {chart.get('unit', 'Count')} — source-verified figures (2014–2026)",
                           font, 9.2, muted, align="center")
            # Horizontal bars with explicit end-of-bar numeric labels (every value auditable)
            n = len(labels)
            row_h = plot_h / max(1, n)
            bar_h = min(0.48, row_h * 0.50)
            bar_colors = [accent2, accent, "#379FD8" if not is_dark else blue2, "#5B6472"]
            for i, (lbl, val, disp) in enumerate(zip(labels, values, display_vals)):
                row_cy = plot_top + i * row_h + row_h / 2.0
                pa.add_textbox(slide, cx0, row_cy - 0.22, plot_x - cx0 - 0.16, 0.44,
                               str(lbl), font, 10.8, fg, bold=True, align="right")
                bw = plot_w * min(1.0, float(val) / axis_max)
                bcol = bar_colors[i % len(bar_colors)]
                _add_rect(slide, plot_x + 0.014, row_cy - bar_h / 2.0, max(0.06, bw - 0.014), bar_h, bcol)
                pa.add_textbox(slide, plot_x + bw + 0.10, row_cy - 0.20, 1.20, 0.40,
                               str(disp), font, 11.5, fg, bold=True, align="left")
        # Right KPI / callout block (symmetric right margin 0.70in, aligned top/height)
        metrics = list(sl.get("metrics") or [])[:4]
        if metrics:
            mx0, my0, mw, mh = 8.37, 2.02, 4.26, 4.00
            _add_rect(slide, mx0, my0, mw, mh, "#0E1116" if is_dark else panel, line_hex=border)
            cell_w = (mw - 0.44) / 2.0
            cell_h = 1.72
            # Subtle internal separators
            _add_rect(slide, mx0 + 0.22, my0 + 1.96, mw - 0.44, 0.012, border)
            _add_rect(slide, mx0 + mw / 2.0, my0 + 0.24, 0.012, mh - 0.48, border)
            for i, m in enumerate(metrics):
                r_i, c_i = divmod(i, 2)
                kx = mx0 + 0.24 + c_i * cell_w
                ky = my0 + 0.22 + r_i * cell_h
                pa.add_textbox(slide, kx, ky, cell_w - 0.14, 0.66,
                               str(m.get("value") or ""), font, 28, accent, bold=True)
                pa.add_textbox(slide, kx, ky + 0.70, cell_w - 0.14, 0.34,
                               str(m.get("label") or ""), font, 10.5, body_fg, bold=True)
                dlt = str(m.get("delta") or "")
                if dlt:
                    pa.add_textbox(slide, kx, ky + 1.06, cell_w - 0.14, 0.42, dlt, font, 9.2, muted)
        if sl.get("callout"):
            pa.add_textbox(slide, 0.70, 6.26, w_in - 1.40, 0.36, str(sl["callout"]), font, 10.5, muted, align="center")
        _br_logo(0.26)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 7. Highlights bullets (mirrors NDR p22: section subheads, accent dots & lead-ins)
    # ------------------------------------------------------------------
    if layout == "ndr_highlights":
        sections = list(sl.get("sections") or [])
        if not sections and sl.get("bullets"):
            sections = [{"heading": "", "bullets": sl["bullets"]}]
        cy = 1.90
        for sec in sections:
            heading = str(sec.get("heading") or "")
            if heading:
                pa.add_textbox(slide, 0.70, cy, 8.8, 0.36, heading, font, 13, fg, bold=True)
                cy += 0.44
            s_bullets = list(sec.get("bullets") or [])
            if s_bullets:
                total_lines = sum(max(1, (len(str(b)) + 115) // 116) for b in s_bullets)
                est_h = total_lines * 0.24 + len(s_bullets) * 0.125
                _add_rich_bullet_paragraphs(
                    slide, 0.94, cy, w_in - 1.74, est_h, s_bullets,
                    font, 12, accent, accent, body_fg, space_after_pt=9.0,
                )
                cy += est_h + 0.28
        _br_logo(0.26)
        _src()
        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))
        return

    # ------------------------------------------------------------------
    # 8. Closing CTA (NDR dark closing)
    # ------------------------------------------------------------------
    pa.add_textbox(slide, 1.0, 2.35, w_in - 2.0, 0.90,
                   str(sl.get("title") or ""), font, 34, fg, bold=True, align="center")
    sub = str(sl.get("subtitle") or "")
    if sub:
        pa.add_textbox(slide, 1.4, 3.45, w_in - 2.8, 0.56, sub, font, 15, muted, align="center")
    bl = list(sl.get("bullets") or [])
    if bl:
        _add_lines_text(
            slide, 2.5, 4.35, w_in - 5.0, 1.35,
            [(str(b), 13, accent if i == 0 else body_fg, i == 0) for i, b in enumerate(bl)],
            font, align="center", space_after_pt=6,
        )
    _br_logo(0.30)
    _src()
    pa.set_notes(slide, str(sl.get("speaker_notes") or ""))


def _render_corporate(prs, spec: dict[str, Any], style: dict[str, Any]) -> list[str]:
    brand_ctx = ble.resolve_corporate_brand(spec, style)
    pal = brand_ctx["palette"]
    font = brand_ctx["font_family"]
    theme = brand_ctx.get("corporate_theme", "enterprise-minimal-light")
    margin = float(brand_ctx["safe_margin_in"])
    meta = spec.get("meta") or {}
    slides = spec.get("slides") or []
    total = len(slides)
    w_in = prs.slide_width / 914400.0
    h_in = prs.slide_height / 914400.0
    usable_w = w_in - 2 * margin
    warnings: list[str] = []

    dark_theme = theme in {"nvidia-gtc-dark", "apple-bento-dark", "ndr-dark-2026"} or ble.relative_luminance(
        pal.get("background", "#FFFFFF")
    ) < ble.WCAG_LUMINANCE_CROSSOVER
    surface_mode = brand_ctx.get("surface_mode", "auto")

    for idx, sl in enumerate(slides, start=1):
        slide = pa.add_blank_slide(prs)
        layout = str(sl.get("layout") or "corp_executive_summary")
        if surface_mode == "light":
            surface = "light"
        elif surface_mode == "dark":
            surface = "dark"
        elif surface_mode == "mixed":
            surface = "dark" if layout in {"corp_cover", "corp_closing_cta", "ndr_cover", "ndr_closing"} else "light"
        elif sl.get("surface"):
            surface = str(sl["surface"])
        elif dark_theme or layout in {"corp_cover", "corp_closing_cta"}:
            surface = "dark"
        else:
            surface = "light"
        is_dark = surface == "dark"
        surf_label = "dark" if is_dark else "light"

        bg = pal["bg_dark"] if is_dark else pal["background"]
        fg = pal["text_on_dark"] if is_dark else pal["text"]
        muted_col = pal["muted_on_dark"] if is_dark else pal["muted"]
        accent_hero = pal["accent_on_dark"] if is_dark else pal["accent"]

        # Adaptive card / surface / border tokens
        c_bg = pal.get("surface_on_dark", "#1A1A1A") if is_dark else pal.get("surface", "#F8FAFC")
        c_border = pal.get("border_on_dark", "#3C3C3C") if is_dark else pal.get("border", "#E2E8F0")
        c_fg = fg
        c_muted = muted_col
        c_accent = accent_hero
        c_alert = "#FF6B6B" if is_dark else pal.get("alert", "#B91C1C")
        c_soft = "#262626" if is_dark else pal.get("accent_soft", "#EFF6FF")
        accent_on_fill = "#000000" if is_dark and ble.contrast_ratio("#000000", c_accent) >= 4.5 else "#FFFFFF"
        corp_math_palette = {
            "surface": c_bg, "border": c_border, "muted": c_muted,
            "text": c_fg, "accent": c_accent, "background": bg,
        }

        pa.set_slide_background(slide, bg)

        logo_h = 0.74 if is_dark else 0.56
        logo_info = None if layout.startswith("ndr_") else ble.place_logo(
            slide,
            prs,
            brand_ctx,
            bg_hex=bg,
            layout_name=layout,
            height_in_override=logo_h,
        )

        if layout.startswith("ndr_"):
            _render_ndr_slide(slide, prs, sl, brand_ctx, logo_info, bg, is_dark, total)
        elif layout.startswith("diagram_"):
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            body_h = max(1.8, (h_in - 0.70) - body_y)
            dg_ctx = {"palette": pal, "font_family": font, "language": spec.get("language", "vi")}
            dg.render_diagram_body(slide, prs, sl, dg_ctx, margin, body_y, usable_w, body_h, is_dark=is_dark)
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)
        elif layout == "corp_cover":
            _add_rect(slide, 0.0, 0.0, 0.14, h_in, accent_hero)
            section = str(sl.get("section") or "")
            if section:
                pa.add_textbox(slide, margin, 1.98, usable_w, 0.42, section.upper(), font, 14, accent_hero, bold=True)
            pa.add_textbox(
                slide, margin, 2.45, usable_w - 0.5, 1.60,
                str(sl.get("title") or ""), font, 44, fg, bold=True,
            )
            sub = str(sl.get("subtitle") or brand_ctx.get("tagline") or "")
            if sub:
                pa.add_textbox(slide, margin, 4.15, usable_w - 1.2, 0.90, sub, font, 20, muted_col)
            info = " · ".join(p for p in [
                str(meta.get("presenter") or ""),
                str(meta.get("organization") or ""),
            ] if p)
            if info:
                pa.add_textbox(slide, margin, 5.65, usable_w, 0.40, info, font, 12, muted_col)
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface="dark")

        elif layout == "corp_closing_cta":
            _add_rect(slide, 0.0, 0.0, 0.14, h_in, accent_hero)
            section = str(sl.get("section") or "")
            if section:
                pa.add_textbox(slide, margin, 1.98, usable_w, 0.42, section.upper(), font, 14, accent_hero, bold=True)
            pa.add_textbox(slide, margin, 2.42, usable_w - 0.5, 1.45, str(sl.get("title") or ""), font, 40, fg, bold=True)
            sub = str(sl.get("subtitle") or "")
            if sub:
                pa.add_textbox(slide, margin, 3.95, usable_w - 1.3, 0.75, sub, font, 18, muted_col)
            bullets = list(sl.get("bullets") or [])
            if bullets:
                _add_lines_text(
                    slide, margin, 4.82, usable_w - 1.0, 1.55,
                    [(str(b), 16, accent_hero, True if theme == "nvidia-gtc-dark" else False) for b in bullets],
                    font,
                )
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface="dark")

        elif layout == "corp_executive_summary":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            metrics = list(sl.get("metrics") or [])
            if metrics:
                shown = metrics[:3]
                gap = 0.28
                card_w = (usable_w - gap * (len(shown) - 1)) / len(shown)
                card_h = 2.70
                for i, m in enumerate(shown):
                    cx = margin + i * (card_w + gap)
                    _add_rect(slide, cx, body_y, card_w, card_h, c_bg, line_hex=c_border)
                    _add_rect(slide, cx, body_y, card_w, 0.08, c_accent)
                    val_str = str(m.get("value") or "")
                    val_pt = 40 if len(val_str) <= 8 else (28 if len(val_str) <= 13 else 22)
                    pa.add_textbox(slide, cx + 0.24, body_y + 0.30, card_w - 0.48, 1.00,
                                   val_str, font, val_pt, c_accent, bold=True)
                    pa.add_textbox(slide, cx + 0.24, body_y + 1.38, card_w - 0.48, 0.50,
                                   str(m.get("label") or ""), font, 14, c_fg, bold=True)
                    delta = str(m.get("delta") or "")
                    if delta:
                        pa.add_textbox(slide, cx + 0.24, body_y + 1.94, card_w - 0.48, 0.46,
                                       delta, font, 12.5, c_muted)
            callout_lines = list(sl.get("bullets") or [])
            if sl.get("callout"):
                callout_lines = [str(sl["callout"])] + callout_lines
            if callout_lines:
                band_y = body_y + (2.95 if metrics else 0.0)
                band_h = min(1.70, h_in - 0.78 - band_y)
                _add_rect(slide, margin, band_y, usable_w, band_h, c_soft, line_hex=c_border if is_dark else None)
                _add_rect(slide, margin, band_y, 0.09, band_h, c_accent)
                _add_lines_text(
                    slide, margin + 0.30, band_y + 0.22, usable_w - 0.55, band_h - 0.40,
                    [(str(t), 15 if len(callout_lines) == 1 else 14, c_fg, False) for t in callout_lines],
                    font,
                    space_after_pt=6,
                )
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_bento":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            tiles = list(sl.get("tiles") or sl.get("metrics") or [])[:4]
            if tiles:
                gap_x = 0.20
                gap_y = 0.18
                avail_w = usable_w - gap_x
                w_big = avail_w * 0.59
                w_small = avail_w * 0.41
                tile_h = 2.18
                coords = [
                    (margin, body_y, w_big, tile_h),
                    (margin + w_big + gap_x, body_y, w_small, tile_h),
                    (margin, body_y + tile_h + gap_y, w_small, tile_h),
                    (margin + w_small + gap_x, body_y + tile_h + gap_y, w_big, tile_h),
                ]
                for i, tile in enumerate(tiles):
                    tx, ty, tw, th = coords[i]
                    _add_rect(slide, tx, ty, tw, th, c_bg, line_hex=c_border, line_pt=1.0)
                    # Top micro accent line inside tile
                    _add_rect(slide, tx + 0.26, ty + 0.24, 0.42, 0.045, c_accent)
                    if tile.get("eyebrow"):
                        pa.add_textbox(slide, tx + 0.26, ty + 0.34, tw - 0.52, 0.30,
                                       str(tile["eyebrow"]).upper(), font, 11.5, c_muted, bold=True)
                    if tile.get("value"):
                        pa.add_textbox(slide, tx + 0.26, ty + 0.58, tw - 0.52, 0.82,
                                       str(tile["value"]), font, 42, c_fg, bold=True)
                        pa.add_textbox(slide, tx + 0.26, ty + 1.42, tw - 0.52, 0.42,
                                       str(tile.get("label") or ""), font, 15, c_fg, bold=True)
                        if tile.get("delta"):
                            pa.add_textbox(slide, tx + 0.26, ty + 1.84, tw - 0.52, 0.30,
                                           str(tile["delta"]), font, 12.5, c_muted)
                    else:
                        pa.add_textbox(slide, tx + 0.26, ty + 0.64, tw - 0.52, 0.52,
                                       str(tile.get("label") or tile.get("title") or ""), font, 19, c_fg, bold=True)
                        pa.add_textbox(slide, tx + 0.26, ty + 1.22, tw - 0.52, th - 1.36,
                                       str(tile.get("detail") or tile.get("delta") or ""), font, 13.5, c_muted)
            elif sl.get("bullets"):
                _add_lines_text(
                    slide, margin, body_y + 0.20, usable_w, h_in - 0.90 - body_y,
                    [("•  " + str(b), 16, c_fg, False) for b in sl["bullets"][:4]],
                    font, space_after_pt=10,
                )
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_problem_solution":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            gap = 0.33
            col_w = (usable_w - gap) / 2.0
            col_h = h_in - 0.88 - body_y
            prob_title = str(sl.get("left_title") or "Problem / Vấn đề")
            sol_title = str(sl.get("right_title") or "Solution / Giải pháp")
            left_items = list(sl.get("left_bullets") or sl.get("bullets") or [])[:4]
            right_items = list(sl.get("right_bullets") or sl.get("solution_bullets") or [])[:4]

            _add_rect(slide, margin, body_y, col_w, col_h, c_bg, line_hex=c_border)
            _add_rect(slide, margin, body_y, 0.09, col_h, c_alert)
            pa.add_textbox(slide, margin + 0.30, body_y + 0.28, col_w - 0.52, 0.45,
                           prob_title, font, 17, c_alert, bold=True)
            if left_items:
                _add_lines_text(
                    slide, margin + 0.30, body_y + 0.92, col_w - 0.56, col_h - 1.20,
                    [("•  " + str(t), 15, c_fg, False) for t in left_items],
                    font,
                    space_after_pt=12,
                )

            rx = margin + col_w + gap
            _add_rect(slide, rx, body_y, col_w, col_h, c_soft if not is_dark else c_bg, line_hex=c_border)
            _add_rect(slide, rx, body_y, 0.09, col_h, c_accent)
            pa.add_textbox(slide, rx + 0.30, body_y + 0.28, col_w - 0.52, 0.45,
                           sol_title, font, 17, c_accent, bold=True)
            if right_items:
                _add_lines_text(
                    slide, rx + 0.30, body_y + 0.92, col_w - 0.56, col_h - 1.20,
                    [("•  " + str(t), 15, c_fg, False) for t in right_items],
                    font,
                    space_after_pt=12,
                )
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_market_funnel":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            tiers = list(sl.get("funnel") or sl.get("tiers") or sl.get("stages") or [])[:3]
            if is_dark:
                bar_colors = [c_bg, "#262626", c_accent]
                bar_borders = [c_border, c_accent, c_accent]
                name_cols = [c_fg, c_fg, accent_on_fill]
                detail_cols = [c_muted, c_muted, accent_on_fill]
                val_cols = [c_fg, c_accent, accent_on_fill]
            else:
                bar_colors = [pal["bg_dark"], pal["accent"], "#0B4F78"]
                bar_borders = [None, None, None]
                name_cols = ["#FFFFFF", "#FFFFFF", "#FFFFFF"]
                detail_cols = ["#E2E8F0", "#E2E8F0", "#E2E8F0"]
                val_cols = ["#FFFFFF", "#FFFFFF", "#FFFFFF"]

            bar_heights = [1.12, 1.00, 0.88]
            max_w = usable_w - 0.6
            widths = [max_w, max_w * 0.78, max_w * 0.56]
            y = body_y
            for i, tier in enumerate(tiers):
                bw = widths[min(i, len(widths) - 1)]
                bh = bar_heights[min(i, len(bar_heights) - 1)]
                bx = margin + (max_w - bw) / 2.0
                _add_rect(slide, bx, y, bw, bh, bar_colors[min(i, 2)], line_hex=bar_borders[min(i, 2)], line_pt=1.0)
                pa.add_textbox(slide, bx + 0.24, y + 0.16, bw * 0.62, 0.42,
                               str(tier.get("name") or f"Tier {i + 1}"), font, 15.5, name_cols[min(i, 2)], bold=True)
                detail = str(tier.get("detail") or tier.get("note") or "")
                if detail:
                    pa.add_textbox(slide, bx + 0.24, y + 0.60, bw * 0.64, 0.34,
                                   detail, font, 12, detail_cols[min(i, 2)])
                pa.add_textbox(slide, bx + bw * 0.68, y + 0.16, bw * 0.29, 0.68,
                               str(tier.get("value") or ""), font, 24, val_cols[min(i, 2)], bold=True, align="right")
                y += bh + 0.20
            callout = str(sl.get("callout") or "")
            if callout and y < h_in - 0.90:
                pa.add_textbox(slide, margin, h_in - 0.98, usable_w, 0.38, callout, font, 12.5, c_muted)
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_architecture":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            stages = list(sl.get("stages") or sl.get("steps") or [])[:4]
            if stages:
                n = len(stages)
                arrow_w = 0.36
                card_w = (usable_w - arrow_w * (n - 1)) / n
                card_h = 3.55
                for i, st in enumerate(stages):
                    cx = margin + i * (card_w + arrow_w)
                    _add_rect(slide, cx, body_y + 0.30, card_w, card_h, c_bg, line_hex=c_border)
                    _add_rect(slide, cx, body_y + 0.30, card_w, 0.09, c_accent)
                    step_no = str(st.get("step") or f"{i + 1:02d}")
                    pa.add_textbox(slide, cx + 0.20, body_y + 0.56, card_w - 0.40, 0.54,
                                   step_no.zfill(2) if step_no.isdigit() else step_no,
                                   font, 26, c_accent, bold=True)
                    pa.add_textbox(slide, cx + 0.20, body_y + 1.20, card_w - 0.40, 0.66,
                                   str(st.get("name") or ""), font, 16, c_fg, bold=True)
                    pa.add_textbox(slide, cx + 0.20, body_y + 1.98, card_w - 0.40, card_h - 2.15,
                                   str(st.get("detail") or ""), font, 13, c_muted)
                    if i < n - 1:
                        pa.add_textbox(slide, cx + card_w + 0.04, body_y + 1.88, arrow_w - 0.08, 0.50,
                                       "→", font, 22, c_accent, bold=True, align="center")
            elif sl.get("bullets"):
                pa.add_bullets(slide, margin, body_y + 0.15, usable_w, 3.8, sl["bullets"], font, 14, c_fg)
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_kpi_dashboard":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            metrics = list(sl.get("metrics") or [])[:4]
            if metrics:
                n = len(metrics)
                gap = 0.24
                card_w = (usable_w - gap * (n - 1)) / n
                card_h = 1.82
                for i, m in enumerate(metrics):
                    cx = margin + i * (card_w + gap)
                    _add_rect(slide, cx, body_y, card_w, card_h, c_bg, line_hex=c_border)
                    _add_rect(slide, cx, body_y, card_w, 0.07, c_accent)
                    val_str = str(m.get("value") or "")
                    val_pt = 30 if len(val_str) <= 7 else (22 if len(val_str) <= 11 else 18)
                    pa.add_textbox(slide, cx + 0.18, body_y + 0.18, card_w - 0.36, 0.72,
                                   val_str, font, val_pt, c_accent, bold=True)
                    pa.add_textbox(slide, cx + 0.18, body_y + 0.94, card_w - 0.36, 0.44,
                                   str(m.get("label") or ""), font, 12.5, c_fg, bold=True)
                    delta = str(m.get("delta") or "")
                    if delta:
                        pa.add_textbox(slide, cx + 0.18, body_y + 1.38, card_w - 0.36, 0.34,
                                       delta, font, 12, c_muted)
            lower_y = body_y + 2.05
            lower_h = h_in - 0.78 - lower_y
            if sl.get("chart") and sl["chart"].get("labels") and sl["chart"].get("values"):
                chart_w = usable_w * 0.60 if sl.get("bullets") else usable_w
                before_shapes = len(slide.shapes)
                pa.add_bar_chart(slide, margin, lower_y, chart_w, lower_h, sl["chart"],
                                 {"palette": pal, "font_family": font})
                if len(slide.shapes) > before_shapes:
                    last_shape = slide.shapes[len(slide.shapes) - 1]
                    if getattr(last_shape, "has_chart", False):
                        ch_pal = dict(pal)
                        ch_pal["accent"] = c_accent
                        _style_chart(last_shape.chart, c_fg, c_muted, c_border, c_accent)
                if sl.get("bullets"):
                    bx = margin + chart_w + 0.35
                    bw = usable_w - chart_w - 0.35
                    _add_rect(slide, bx, lower_y, bw, lower_h, c_bg, line_hex=c_border)
                    _add_lines_text(
                        slide, bx + 0.22, lower_y + 0.22, bw - 0.44, lower_h - 0.40,
                        [("•  " + str(b), 13.5, c_fg, False) for b in sl["bullets"][:4]],
                        font,
                        space_after_pt=8,
                    )
            elif sl.get("bullets"):
                _add_lines_text(
                    slide, margin, lower_y + 0.05, usable_w, lower_h,
                    [("•  " + str(b), 14, c_fg, False) for b in sl["bullets"][:4]],
                    font,
                )
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        elif layout == "corp_matrix":
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            quadrants = list(sl.get("quadrants") or [])[:4]
            x_low = str(sl.get("x_low") or "Low / Thấp")
            x_high = str(sl.get("x_high") or "High / Cao")
            y_high = str(sl.get("y_high") or "High / Trên")
            y_low = str(sl.get("y_low") or "Low / Dưới")
            grid_x = margin + 1.55
            grid_y = body_y + 0.05
            grid_w = usable_w - 1.75
            grid_h = h_in - 1.45 - grid_y
            gap = 0.14
            q_w = (grid_w - gap) / 2.0
            q_h = (grid_h - gap) / 2.0

            pa.add_textbox(slide, margin, grid_y + 0.10, 1.40, 0.65, y_high, font, 12, c_accent, bold=True)
            pa.add_textbox(slide, margin, grid_y + grid_h - 0.75, 1.40, 0.65, y_low, font, 12, c_muted, bold=True)

            for qi in range(4):
                row, col = divmod(qi, 2)
                qx = grid_x + col * (q_w + gap)
                qy = grid_y + row * (q_h + gap)
                q = quadrants[qi] if qi < len(quadrants) else {"name": "", "players": ""}
                hi = bool(q.get("highlight", False))
                if hi:
                    fill = c_accent
                    txt = accent_on_fill
                    sub_txt = accent_on_fill
                else:
                    fill = c_bg
                    txt = c_fg
                    sub_txt = c_muted
                _add_rect(slide, qx, qy, q_w, q_h, fill, line_hex=c_border if not hi else c_accent)
                pa.add_textbox(slide, qx + 0.20, qy + 0.14, q_w - 0.40, 0.44,
                               str(q.get("name") or ""), font, 15.5, txt, bold=True)
                players = q.get("players") or ""
                if isinstance(players, list):
                    players = " · ".join(str(p) for p in players)
                pa.add_textbox(slide, qx + 0.20, qy + 0.64, q_w - 0.40, q_h - 0.78,
                               str(players), font, 12.5, sub_txt)

            xaxis_y = grid_y + grid_h + 0.08
            pa.add_textbox(slide, grid_x, xaxis_y, q_w, 0.32, x_low, font, 12, c_muted, bold=True)
            pa.add_textbox(slide, grid_x + q_w, xaxis_y, q_w, 0.32, x_high, font, 12, c_accent, bold=True, align="right")
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        else:
            body_y = _corp_header(slide, prs, sl, brand_ctx, logo_info, is_dark)
            body_h = h_in - 0.78 - body_y
            math_hint = str(sl.get("math_png_path") or "").strip()
            has_table = bool(sl.get("table") and sl["table"].get("headers") and sl["table"].get("rows"))
            has_chart = bool(sl.get("chart") and sl["chart"].get("labels") and sl["chart"].get("values"))
            if math_hint and not has_table and not has_chart:
                box_h = min(max(1.40, body_h - 0.05), 3.30)
                if sl.get("bullets"):
                    gap = 0.35
                    left_w = usable_w * 0.50
                    right_w = usable_w - left_w - gap
                    _add_rect(slide, margin, body_y + 0.05, left_w, box_h, c_bg, line_hex=c_border)
                    warn = _draw_math_png(
                        slide, math_hint, margin + 0.18, body_y + 0.20,
                        left_w - 0.36, max(0.90, box_h - 0.30),
                        font_family=font, palette=corp_math_palette, slide_index=idx,
                    )
                    if warn:
                        warnings.append(warn)
                    _add_lines_text(
                        slide, margin + left_w + gap, body_y + 0.20, right_w, max(1.0, body_h - 0.30),
                        [("•  " + str(b), 14, c_fg, False) for b in sl["bullets"][:4]],
                        font, space_after_pt=8,
                    )
                else:
                    _add_rect(slide, margin, body_y + 0.05, usable_w, box_h, c_bg, line_hex=c_border)
                    warn = _draw_math_png(
                        slide, math_hint, margin + 0.20, body_y + 0.20,
                        usable_w - 0.40, max(0.90, box_h - 0.30),
                        font_family=font, palette=corp_math_palette, slide_index=idx,
                    )
                    if warn:
                        warnings.append(warn)
            elif has_table:
                pa.add_table(slide, margin, body_y, usable_w, min(body_h, 4.3), sl["table"],
                             {"palette": pal, "font_family": font})
            elif has_chart:
                before_shapes = len(slide.shapes)
                pa.add_bar_chart(slide, margin, body_y, usable_w, min(body_h, 4.3), sl["chart"],
                                 {"palette": pal, "font_family": font})
                if len(slide.shapes) > before_shapes:
                    last_shape = slide.shapes[len(slide.shapes) - 1]
                    if getattr(last_shape, "has_chart", False):
                        _style_chart(last_shape.chart, c_fg, c_muted, c_border, c_accent)
            elif sl.get("bullets"):
                pa.add_bullets(slide, margin, body_y + 0.10, usable_w, body_h - 0.15, sl["bullets"], font, 14, c_fg)
            elif sl.get("subtitle"):
                pa.add_textbox(slide, margin, body_y + 0.25, usable_w, 1.0, sl["subtitle"], font, 18, c_muted)
            _corp_footer(slide, prs, sl, meta, brand_ctx, total, surface=surf_label)

        pa.set_notes(slide, str(sl.get("speaker_notes") or ""))

    return warnings


def _clear_existing_slides(prs) -> None:
    """Drop sample slides from a loaded template_pptx while preserving its Slide Master and Theme."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        try:
            prs.part.drop_rel(sld_id.rId)
        except Exception:
            pass
        sld_id_lst.remove(sld_id)


def render(prs, spec: dict[str, Any], style: dict[str, Any]) -> list[str]:
    """Entry point called by pptx_adapter.build_pptx()."""
    if (spec.get("brand") or {}).get("template_pptx") and len(prs.slides) > 0:
        _clear_existing_slides(prs)
    if _is_corporate_mode(spec):
        return _render_corporate(prs, spec, style)
    return _render_keynote_strict(prs, spec, style)


def build_plan(slide: dict[str, Any], style: dict[str, Any]) -> pa.ZonePlan:
    """Declarative ZonePlan fallback for dry-run / generic ZonePlan paths."""
    if slide.get("layout") == "cover":
        return pa.ZonePlan(template="cover", slots={"title": "title", "subtitle": "subtitle"})
    if slide.get("layout") == "closing":
        return pa.ZonePlan(template="closing", slots={"main": "title"})
    if slide.get("math_png_path"):
        if slide.get("bullets"):
            return pa.ZonePlan(template="two_col", slots={"left": ["math_png_path"], "right": ["bullets"]})
        return pa.ZonePlan(
            template="single",
            slots={"main": ["math_png_path"] + [k for k in ("callout", "quote", "images") if slide.get(k)]},
        )
    if slide.get("quote"):
        return pa.ZonePlan(template="single", slots={"main": ["quote"]})
    if slide.get("hero_metric") and slide.get("chart"):
        return pa.ZonePlan(template="metric_chart", slots={"primary_left": ["hero_metric"], "primary_right": ["chart"]})
    if slide.get("hero_metric"):
        return pa.ZonePlan(template="single", slots={"main": ["hero_metric"]})
    return pa.ZonePlan(template="single", slots={"main": ["bullets"]})
