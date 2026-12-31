"""Clean-room native PPTX diagram renderer for slide-slop.

Renders grounded diagram layouts into editable native PowerPoint shapes with:
- 8pt/4pt grid alignment and symmetric safe margins (0.55–0.70in)
- Zero-gap connectors / native smooth ARC arrows for flywheel (no polygon chords)
- Explicit numeric labels + units, axis starting at 0, no Indexed/x100 scales
- WCAG AA >= 4.5:1 contrast enforcement on fills and text
- Zero gradients, zero glow, zero emoji, zero raw LaTeX

Supported layouts:
    diagram_horizontal_bar, diagram_vertical_bar, diagram_timeline,
    diagram_pipeline, diagram_funnel, diagram_matrix, diagram_flywheel,
    diagram_pillars, diagram_table (+ hero_metric, statement fallback)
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
import pptx_adapter as pa  # noqa: E402

GRID_4PT = 4.0 / 72.0
GRID_8PT = 8.0 / 72.0


# ---------------------------------------------------------------------------
# Color, geometry & shape helpers
# ---------------------------------------------------------------------------

def _snap(v: float, step: float = GRID_4PT) -> float:
    return round(round(float(v) / step) * step, 4)


def _ensure_contrast(color_hex: str, bg_hex: str, fallback_light: str = "#111827", fallback_dark: str = "#FFFFFF") -> str:
    if ble.contrast_ratio(color_hex, bg_hex) >= 4.5:
        return color_hex
    bg_lum = ble.relative_luminance(bg_hex)
    if bg_lum > 0.45:
        darkened = ble.darken_for_contrast(color_hex, bg_hex, 4.5)
        if ble.contrast_ratio(darkened, bg_hex) >= 4.5:
            return darkened
        return fallback_light
    # Dark background: prefer white/fallback if insufficient
    for cand in (color_hex, fallback_dark, "#E5E7EB"):
        if ble.contrast_ratio(cand, bg_hex) >= 4.5:
            return cand
    return "#FFFFFF"


def _on_color(fill_hex: str) -> str:
    w = ble.contrast_ratio("#FFFFFF", fill_hex)
    b = ble.contrast_ratio("#111827", fill_hex)
    return "#FFFFFF" if w >= b else "#111827"


def _subtle_fill(base_hex: str, mix_hex: str, ratio: float) -> str:
    r1, g1, b1 = ble.hex_to_rgb_int(base_hex)
    r2, g2, b2 = ble.hex_to_rgb_int(mix_hex)
    r = int(round(r1 * (1 - ratio) + r2 * ratio))
    g = int(round(g1 * (1 - ratio) + g2 * ratio))
    b = int(round(b1 * (1 - ratio) + b2 * ratio))
    return f"#{r:02X}{g:02X}{b:02X}"


def _palette(brand_ctx: dict[str, Any], is_dark: bool) -> dict[str, str]:
    raw = dict(brand_ctx.get("palette") or pa.DEFAULT_PALETTE)
    bg = raw.get("bg_dark" if is_dark else "background") or ("#0B0D10" if is_dark else "#FFFFFF")
    fg = raw.get("text_on_dark" if is_dark else "text") or ("#FFFFFF" if is_dark else "#171A1F")
    muted = raw.get("muted_on_dark" if is_dark else "muted") or ("#9CA3AF" if is_dark else "#6C7480")
    accent = raw.get("accent_on_dark" if is_dark else "accent") or raw.get("accent") or "#0E5A54"
    surface = raw.get("surface_on_dark" if is_dark else "surface") or ("#141821" if is_dark else "#F6F4EE")
    border = raw.get("border_on_dark" if is_dark else "border") or ("#2A3140" if is_dark else "#DDD8CC")
    alert = raw.get("alert") or ("#FCA5A5" if is_dark else "#B91C1C")
    accent_soft = raw.get("accent_soft") or ("#162030" if is_dark else "#EFF6FC")
    if is_dark:
        accent_soft = _subtle_fill(bg, accent, 0.14)
    fg = _ensure_contrast(fg, bg)
    muted = _ensure_contrast(muted, bg, "#4B5563", "#CBD5E1")
    muted = _ensure_contrast(muted, surface, "#4B5563", "#CBD5E1")
    accent = _ensure_contrast(accent, bg, "#1A6EA6", "#7DD3FC")
    accent = _ensure_contrast(accent, surface, "#1A6EA6", "#7DD3FC")
    alert = _ensure_contrast(alert, surface, "#B91C1C", "#FCA5A5")
    fg = _ensure_contrast(fg, surface, "#111827", "#FFFFFF")
    return {
        "bg": bg,
        "fg": fg,
        "muted": muted,
        "accent": accent,
        "alert": alert,
        "surface": surface,
        "border": border,
        "accent_soft": accent_soft,
        "grid": _subtle_fill(bg, border, 0.55),
    }


def _ctx(brand_ctx: dict[str, Any], is_dark: bool) -> dict[str, Any]:
    pal = _palette(brand_ctx, is_dark)
    lang = str(brand_ctx.get("language") or "vi")
    return {
        "pal": pal,
        "font": str(brand_ctx.get("font_family") or "Arial"),
        "is_dark": is_dark,
        "lang": lang,
        "min_pt": float(brand_ctx.get("min_font_pt") or (12 if is_dark else 10)),
    }


def _add_rect(slide, left: float, top: float, w: float, h: float,
              fill_hex: str | None, line_hex: str | None = None, line_pt: float = 0.75):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h)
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


def _add_round_rect(slide, left: float, top: float, w: float, h: float,
                    fill_hex: str | None, line_hex: str | None = None,
                    line_pt: float = 0.75, radius: float = 0.08):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h)
    )
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass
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


def _add_oval(slide, left: float, top: float, w: float, h: float,
              fill_hex: str | None, line_hex: str | None = None, line_pt: float = 1.0):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(w), Inches(h)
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


def _add_connector(slide, x1: float, y1: float, x2: float, y2: float,
                   color_hex: str, width_pt: float = 1.5, arrow: bool = True):
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Inches, Pt

    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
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
            tail.set("w", "med")
            tail.set("len", "med")
    return conn


def _add_arc_arrow(slide, cx: float, cy: float, r: float,
                   start_deg: float, end_deg: float,
                   color_hex: str, width_pt: float = 2.2, arrow: bool = True):
    """Native MSO_SHAPE.ARC with adj1/adj2 normalized to [0,360) — true smooth curve."""
    from lxml import etree
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ARC, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r)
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
        a1.set("fmla", f"val {int(round((start_deg % 360.0) * 60000))}")
        a2 = etree.SubElement(av, f"{ns}gd")
        a2.set("name", "adj2")
        a2.set("fmla", f"val {int(round((end_deg % 360.0) * 60000))}")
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


def _fit_pt(text: str, width_in: float, height_in: float,
            max_pt: float, min_pt: float = 8.5, lang: str = "vi") -> float:
    pt = float(max_pt)
    floor = max(float(min_pt), 7.5)
    while pt > floor:
        if not pa.estimate_text_overflow(str(text or ""), max(0.2, width_in), max(0.15, height_in), pt, lang):
            return round(pt, 1)
        pt -= 0.5
    return round(floor, 1)


def _add_text(slide, left: float, top: float, width: float, height: float,
              text: str, font: str, pt: float, color_hex: str,
              bold: bool = False, align: str = "left", valign: str = "middle",
              fit: bool = True, min_pt: float = 8.5, lang: str = "vi",
              name: str | None = None):
    from pptx.enum.text import MSO_ANCHOR

    use_pt = _fit_pt(text, width, height, pt, min_pt, lang) if fit else float(pt)
    box = pa.add_textbox(slide, left, top, width, height, str(text or ""), font, use_pt, color_hex, bold=bold, align=align)
    if name:
        box.name = name
    try:
        anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}.get(valign, MSO_ANCHOR.MIDDLE)
        box.text_frame.vertical_anchor = anchor
        box.text_frame.auto_size = None
    except Exception:
        pass
    return box, use_pt


def _draw_callout(slide, sl: dict[str, Any], c: dict[str, Any], x: float, y: float, w: float) -> None:
    callout = str(sl.get("callout") or "").strip()
    if not callout:
        return
    _add_text(slide, x, y, w, 0.32, callout, c["font"], 10.5, c["pal"]["muted"], align="center", min_pt=8.5, lang=c["lang"])


def _content_box(sl: dict[str, Any], x: float, y: float, w: float, h: float) -> tuple[float, float, float | None]:
    has_callout = bool(str(sl.get("callout") or "").strip())
    if has_callout:
        return y, max(0.8, h - 0.40), y + h - 0.36
    return y, h, None


def _fmt_tick(val: float) -> str:
    if abs(val) >= 100 or val == int(val):
        return f"{val:,.0f}"
    return f"{val:,.1f}"


def _disp_with_unit(raw_disp: str, raw_val: Any, unit: str) -> str:
    s = str(raw_disp if raw_disp not in (None, "") else raw_val).strip()
    u = str(unit or "").strip()
    if not u:
        return s
    if u == "%":
        return s if "%" in s or "％" in s else f"{s}%"
    if u.lower() in s.lower():
        return s
    return f"{s} {u}"


def _est_text_w(text: str, pt: float, lang: str = "vi") -> float:
    factor = 0.95 if lang == "ja" else 0.56
    return (len(str(text or "")) * pt * factor) / 72.0


# ---------------------------------------------------------------------------
# 1. Horizontal Bar
# ---------------------------------------------------------------------------

def _render_horizontal_bar(slide, sl: dict[str, Any], c: dict[str, Any],
                           x: float, y: float, w: float, h: float) -> bool:
    chart = sl.get("chart") or {}
    labels = list(chart.get("labels") or [])
    values = list(chart.get("values") or [])
    if not labels or not values:
        return False
    pal = c["pal"]
    font = c["font"]
    n = min(len(labels), len(values))
    labels, values = labels[:n], values[:n]
    disp_src = list(chart.get("display_values") or [])
    unit = str(chart.get("unit") or sl.get("unit") or "").strip()

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    metrics = [m for m in (sl.get("metrics") or [])[:4] if isinstance(m, dict)]
    if metrics:
        chart_w = _snap(w * 0.68)
        panel_x = x + chart_w + 0.28
        panel_w = w - chart_w - 0.28
    else:
        chart_w = w
        panel_x = panel_w = 0.0

    chart_title = str(sl.get("chart_title") or chart.get("chart_title") or "").strip()
    plot_top = my + (0.38 if chart_title else 0.06)
    if chart_title:
        _add_text(slide, x, my, chart_w, 0.32, chart_title, font, 12.5, pal["fg"], bold=True, align="left", min_pt=9.5, lang=c["lang"])

    bottom_reserve = 0.62  # ticks + unit label
    plot_h = max(1.2, mh - (plot_top - my) - bottom_reserve)
    left_w = min(2.55, max(1.35, chart_w * 0.28))
    val_w = 1.40
    plot_x = _snap(x + left_w + 0.14)
    plot_w = max(2.2, chart_w - left_w - val_w - 0.22)

    try:
        fvals = [float(v) for v in values]
    except Exception:
        return False
    raw_max = max(fvals) if fvals else 1.0
    axis_max = float(chart.get("axis_max") or raw_max or 1.0)
    if axis_max < raw_max:
        axis_max = raw_max * 1.05

    # Vertical gridlines + tick labels
    n_ticks = 5
    for t in range(n_ticks):
        gx = _snap(plot_x + plot_w * t / (n_ticks - 1))
        col = pal["muted"] if t == 0 else pal["grid"]
        _add_rect(slide, gx, plot_top, 0.014 if t == 0 else 0.008, plot_h, col)
        _add_text(slide, gx - 0.42, plot_top + plot_h + 0.08, 0.84, 0.24,
                  _fmt_tick(axis_max * t / (n_ticks - 1)), font, 9.0, pal["muted"], align="center", fit=False, lang=c["lang"],
                  name="DiagramAxisTick")

    unit_text = f"Đơn vị: {unit}" if unit else "Giá trị thực"
    _add_text(slide, x, plot_top + plot_h + 0.36, chart_w, 0.24, unit_text, font, 9.2, pal["muted"], align="center", fit=False, lang=c["lang"])

    row_h = plot_h / max(1, n)
    bar_h = min(0.44, row_h * 0.48)
    for i in range(n):
        row_cy = plot_top + i * row_h + row_h / 2.0
        lbl = str(labels[i])
        _add_text(slide, x, row_cy - 0.24, plot_x - x - 0.14, 0.48, lbl, font, 11.0, pal["fg"],
                  bold=True, align="right", min_pt=8.5, lang=c["lang"])
        bw = max(0.06, plot_w * max(0.0, min(1.0, fvals[i] / axis_max)))
        _add_rect(slide, plot_x + 0.014, row_cy - bar_h / 2.0, max(0.06, bw - 0.014), bar_h, pal["accent"])
        disp = _disp_with_unit(disp_src[i] if i < len(disp_src) else str(values[i]), values[i], unit)
        est_w = _est_text_w(disp, 10.5, c["lang"])
        end_x = plot_x + bw + 0.10
        if end_x + est_w <= x + chart_w + 0.08:
            _add_text(slide, end_x, row_cy - 0.22, max(0.8, est_w + 0.15), 0.44, disp, font, 10.5, pal["fg"],
                      bold=True, align="left", min_pt=8.5, lang=c["lang"])
        elif bw > est_w + 0.18:
            _add_text(slide, plot_x + bw - est_w - 0.16, row_cy - 0.22, est_w + 0.14, 0.44, disp, font, 10.0,
                      _on_color(pal["accent"]), bold=True, align="right", min_pt=8.5, lang=c["lang"])
        else:
            _add_text(slide, plot_x + bw + 0.04, row_cy - 0.22, min(val_w, chart_w - (plot_x - x) - bw - 0.04), 0.44,
                      disp, font, 9.2, pal["fg"], bold=True, align="left", min_pt=8.0, lang=c["lang"])

    # Right KPI panel
    if metrics:
        _add_rect(slide, panel_x, my, panel_w, mh, pal["surface"], line_hex=pal["border"])
        _add_rect(slide, panel_x, my, panel_w, 0.06, pal["accent"])
        rows = 2
        cols = 2
        cell_w = (panel_w - 0.36) / cols
        cell_h = (mh - 0.30) / rows
        for i, m in enumerate(metrics[:4]):
            r_i, c_i = divmod(i, cols)
            kx = panel_x + 0.18 + c_i * cell_w
            ky = my + 0.18 + r_i * cell_h
            _add_text(slide, kx, ky, cell_w - 0.10, 0.54, str(m.get("value") or ""), font, 23, pal["accent"],
                      bold=True, align="left", min_pt=11, lang=c["lang"])
            _add_text(slide, kx, ky + 0.56, cell_w - 0.10, 0.30, str(m.get("label") or ""), font, 10.2, pal["fg"],
                      bold=True, align="left", min_pt=8.0, lang=c["lang"])
            if m.get("delta"):
                _add_text(slide, kx, ky + 0.88, cell_w - 0.10, 0.30, str(m.get("delta") or ""), font, 9.0, pal["muted"],
                          align="left", min_pt=7.5, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 2. Vertical Bar
# ---------------------------------------------------------------------------

def _render_vertical_bar(slide, sl: dict[str, Any], c: dict[str, Any],
                         x: float, y: float, w: float, h: float) -> bool:
    chart = sl.get("chart") or {}
    labels = list(chart.get("labels") or [])
    values = list(chart.get("values") or [])
    if not labels or not values:
        return False
    pal = c["pal"]
    font = c["font"]
    n = min(len(labels), len(values), 8)
    labels, values = labels[:n], values[:n]
    disp_src = list(chart.get("display_values") or [])
    unit = str(chart.get("unit") or sl.get("unit") or "").strip()

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)
    chart_title = str(sl.get("chart_title") or chart.get("chart_title") or "").strip()
    plot_top = my + (0.44 if chart_title else 0.36)
    if chart_title:
        _add_text(slide, x, my, w, 0.32, chart_title, font, 12.5, pal["fg"], bold=True, align="left", min_pt=9.5, lang=c["lang"])

    axis_left = x + 0.72
    plot_x = axis_left + 0.12
    plot_w = max(2.4, w - 0.95)
    label_h = 0.56
    unit_h = 0.26
    plot_h = max(1.4, mh - (plot_top - my) - label_h - unit_h - 0.10)
    baseline_y = plot_top + plot_h

    try:
        fvals = [float(v) for v in values]
    except Exception:
        return False
    raw_max = max(fvals) if fvals else 1.0
    axis_max = float(chart.get("axis_max") or raw_max or 1.0)
    if axis_max < raw_max:
        axis_max = raw_max * 1.05

    # Horizontal gridlines + Y ticks (starts strictly at 0)
    n_ticks = 5
    for t in range(n_ticks):
        val = axis_max * t / (n_ticks - 1)
        gy = _snap(baseline_y - (plot_h * t / (n_ticks - 1)))
        if t == 0:
            _add_rect(slide, axis_left, gy, plot_w + 0.12, 0.014, pal["muted"])
        else:
            _add_rect(slide, axis_left, gy, plot_w + 0.12, 0.008, pal["grid"])
        _add_text(slide, x, gy - 0.14, 0.66, 0.28, _fmt_tick(val), font, 9.0, pal["muted"], align="right", fit=False, lang=c["lang"],
                  name="DiagramAxisTick")

    slot_w = plot_w / max(1, n)
    bar_w = min(0.95, slot_w * 0.56)
    for i in range(n):
        cx = plot_x + (i + 0.5) * slot_w
        bh = max(0.03, plot_h * max(0.0, min(1.0, fvals[i] / axis_max)))
        by = baseline_y - bh
        _add_rect(slide, cx - bar_w / 2.0, by, bar_w, bh, pal["accent"])
        disp = _disp_with_unit(disp_src[i] if i < len(disp_src) else str(values[i]), values[i], unit)
        _add_text(slide, cx - slot_w * 0.48, by - 0.34, slot_w * 0.96, 0.30, disp, font, 10.0, pal["fg"],
                  bold=True, align="center", min_pt=7.8, lang=c["lang"])
        _add_text(slide, cx - slot_w * 0.48, baseline_y + 0.08, slot_w * 0.96, label_h - 0.08, str(labels[i]),
                  font, 10.2, pal["fg"], bold=True, align="center", min_pt=8.0, lang=c["lang"])

    unit_text = f"Đơn vị: {unit}" if unit else ""
    if unit_text:
        _add_text(slide, x, baseline_y + label_h + 0.04, w, unit_h, unit_text, font, 9.2, pal["muted"], align="center", fit=False, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 3. Timeline
# ---------------------------------------------------------------------------

def _render_timeline(slide, sl: dict[str, Any], c: dict[str, Any],
                     x: float, y: float, w: float, h: float) -> bool:
    milestones = [m for m in (sl.get("milestones") or [])[:6] if isinstance(m, dict)]
    if not milestones:
        return False
    pal = c["pal"]
    font = c["font"]
    n = len(milestones)

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    pad_x = 0.55
    x0 = x + pad_x
    x1 = x + w - pad_x
    axis_y = _snap(my + mh * 0.50)
    xs = [x + w / 2.0] if n == 1 else [_snap(x0 + i * (x1 - x0) / (n - 1)) for i in range(n)]

    dot_d = 0.16
    half = dot_d / 2.0
    # Axis line
    _add_connector(slide, x0 - 0.12, axis_y, x1 + 0.16, axis_y, pal["border"], width_pt=1.4, arrow=True)
    # Zero-gap connectors between node edges + node markers
    for i in range(n):
        is_last = i == n - 1
        if i < n - 1:
            seg_x1 = xs[i] + half + 0.03
            seg_x2 = xs[i + 1] - half - 0.03
            _add_connector(slide, seg_x1, axis_y, seg_x2, axis_y, pal["accent"] if is_last else pal["muted"], width_pt=1.6, arrow=True)
        _add_rect(slide, xs[i] - half, axis_y - half, dot_d, dot_d, pal["accent"] if is_last else pal["bg"],
                  line_hex=pal["accent"], line_pt=1.6)

    block_h = min(1.60, max(1.10, (mh - 0.30) / 2.0))
    node_spacing = (x1 - x0) / max(1, n - 1) if n > 1 else w - 1.0
    bw = min(2.55, max(1.35, min(node_spacing - 0.18, (w - 0.6) / max(1, n) * 1.0)))
    # Avoid overlapping sibling blocks if n is large
    if n > 1:
        bw = min(bw, node_spacing - 0.14)

    for i, ms in enumerate(milestones):
        cx = xs[i]
        above = (i % 2 == 0)
        bx = max(x + 0.05, min(x + w - bw - 0.05, cx - bw / 2.0))
        if above:
            by = max(my + 0.02, axis_y - 0.22 - block_h)
        else:
            by = min(my + mh - block_h - 0.02, axis_y + 0.22)
        # Stem connector zero-gap from dot edge to block edge
        if above:
            _add_connector(slide, cx, axis_y - half, cx, by + block_h, pal["border"], width_pt=1.1, arrow=False)
        else:
            _add_connector(slide, cx, axis_y + half, cx, by, pal["border"], width_pt=1.1, arrow=False)

        _add_rect(slide, bx, by, bw, block_h, pal["surface"], line_hex=pal["border"])
        _add_rect(slide, bx, by, 0.06, block_h, pal["accent"] if i == n - 1 else pal["muted"])
        inner_x = bx + 0.14
        inner_w = bw - 0.24
        year = str(ms.get("year") or "")
        name = str(ms.get("name") or "")
        detail = str(ms.get("detail") or "")
        _add_text(slide, inner_x, by + 0.06, inner_w, 0.28, year, font, 12.2, pal["accent"], bold=True,
                  align="left", min_pt=9.0, lang=c["lang"])
        _add_text(slide, inner_x, by + 0.34, inner_w, 0.36, name, font, 10.5, pal["fg"], bold=True,
                  align="left", min_pt=8.0, lang=c["lang"])
        if detail:
            _add_text(slide, inner_x, by + 0.70, inner_w, max(0.34, block_h - 0.76), detail, font, 9.2, pal["muted"],
                      align="left", min_pt=7.5, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 4. Pipeline
# ---------------------------------------------------------------------------

def _render_pipeline(slide, sl: dict[str, Any], c: dict[str, Any],
                     x: float, y: float, w: float, h: float) -> bool:
    raw_stages = sl.get("stages") or sl.get("steps") or sl.get("pillars") or []
    stages = [s if isinstance(s, dict) else {"name": str(s)} for s in raw_stages[:5]]
    stages = [s for s in stages if str(s.get("name") or "").strip()]
    if not stages:
        return False
    pal = c["pal"]
    font = c["font"]
    n = len(stages)

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    plan_labels = [str(p) for p in (sl.get("pipeline") or []) if str(p).strip() not in {"→", "->", "-"}]
    has_rail = bool(plan_labels)
    cards_h = mh - (0.95 if has_rail else 0.08)
    card_y = my + 0.04
    gap = 0.42 if n > 1 else 0.0
    card_w = (w - gap * (n - 1)) / n

    for i, st in enumerate(stages):
        cx = x + i * (card_w + gap)
        is_last = i == n - 1
        _add_rect(slide, cx, card_y, card_w, cards_h, pal["surface"], line_hex=pal["border"])
        _add_rect(slide, cx, card_y, card_w, 0.07, pal["accent"] if is_last else pal["muted"])
        step_no = str(st.get("step") or f"{i + 1:02d}")
        if step_no.isdigit():
            step_no = step_no.zfill(2)
        _add_text(slide, cx + 0.16, card_y + 0.16, card_w - 0.32, 0.40, step_no, font, 19, pal["accent"],
                  bold=True, align="left", min_pt=10, lang=c["lang"], name="DiagramStepIndex")
        _add_text(slide, cx + 0.16, card_y + 0.58, card_w - 0.32, 0.62, str(st.get("name") or ""), font, 13.5,
                  pal["fg"], bold=True, align="left", min_pt=8.5, lang=c["lang"])
        detail = str(st.get("detail") or "")
        tags = str(st.get("tags") or "")
        detail_h = cards_h - 1.34 - (0.34 if tags else 0.0)
        if detail:
            _add_text(slide, cx + 0.16, card_y + 1.24, card_w - 0.32, max(0.45, detail_h), detail, font, 10.2,
                      pal["muted"], align="left", valign="top", min_pt=7.8, lang=c["lang"])
        if tags:
            _add_text(slide, cx + 0.16, card_y + cards_h - 0.34, card_w - 0.32, 0.26, tags, font, 9.0,
                      pal["accent"], bold=True, align="left", min_pt=7.5, lang=c["lang"])
        if i < n - 1:
            mid_y = card_y + cards_h * 0.42
            _add_connector(slide, cx + card_w, mid_y, cx + card_w + gap, mid_y, pal["accent"], width_pt=1.8, arrow=True)

    if has_rail:
        rail_y = card_y + cards_h + 0.28
        cxs = [x + i * (card_w + gap) + card_w / 2.0 for i in range(n)]
        for i, cx_mid in enumerate(cxs):
            _add_connector(slide, cx_mid, card_y + cards_h, cx_mid, rail_y, pal["border"], width_pt=1.15, arrow=False)
            is_last = i == n - 1
            _add_oval(slide, cx_mid - 0.065, rail_y - 0.065, 0.13, 0.13,
                      pal["accent"] if is_last else pal["bg"], line_hex=pal["accent"], line_pt=1.5)
            if i < len(plan_labels):
                lbl_y = rail_y + 0.14
                max_lbl_h = max(0.24, (my + mh) - lbl_y)
                _add_text(slide, cx_mid - card_w / 2.0, lbl_y, card_w, min(0.34, max_lbl_h), plan_labels[i], font,
                          10.0, pal["accent"] if is_last else pal["fg"], bold=True, align="center", min_pt=7.8, lang=c["lang"])
        if n > 1:
            _add_connector(slide, cxs[0], rail_y, cxs[-1], rail_y, pal["border"], width_pt=1.4, arrow=False)

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 5. Funnel
# ---------------------------------------------------------------------------

def _render_funnel(slide, sl: dict[str, Any], c: dict[str, Any],
                   x: float, y: float, w: float, h: float) -> bool:
    raw_tiers = sl.get("funnel") or sl.get("tiers") or []
    tiers = [t for t in raw_tiers[:5] if isinstance(t, dict)]
    if len(tiers) < 2:
        return False
    pal = c["pal"]
    font = c["font"]
    n = len(tiers)

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    gap = 0.14
    avail_h = mh - 0.10
    tier_h = (avail_h - gap * (n - 1)) / n
    max_h = 1.18
    if tier_h > max_h:
        total_h = max_h * n + gap * (n - 1)
        start_y = _snap(my + (avail_h - total_h) / 2.0)
        tier_h = max_h
    else:
        start_y = my + 0.04

    max_w = w - 0.40
    if n == 3:
        ratios = [1.0, 0.78, 0.56]
    else:
        step = 0.46 / max(1, n - 1)
        ratios = [1.0 - i * step for i in range(n)]

    if c["is_dark"]:
        fills = [pal["surface"], pal["accent"]] + [pal["accent"]] * max(0, n - 2)
        borders = [pal["border"], pal["accent"]] + [pal["accent"]] * max(0, n - 2)
    else:
        deep_fg = "#111827" if ble.contrast_ratio("#111827", pal["bg"]) >= 4.5 else "#171A1F"
        accent_deep = ble.darken_for_contrast(pal["accent"], "#FFFFFF", 4.5)
        accent_deeper = _subtle_fill(accent_deep, "#000000", 0.35)
        fills = [deep_fg, accent_deep] + [accent_deeper] * max(0, n - 2)
        borders = [None, None] + [None] * max(0, n - 2)

    cur_y = start_y
    for i, t in enumerate(tiers):
        bw = max_w * ratios[min(i, len(ratios) - 1)]
        bx = _snap(x + (w - bw) / 2.0)
        fill = fills[min(i, len(fills) - 1)]
        border = borders[min(i, len(borders) - 1)]
        _add_rect(slide, bx, cur_y, bw, tier_h, fill, line_hex=border)
        txt_main = _on_color(fill)
        txt_sub = txt_main
        if ble.contrast_ratio(txt_sub, fill) < 4.5:
            txt_sub = _on_color(fill)
        name = str(t.get("name") or f"Tier {i + 1}")
        detail = str(t.get("detail") or "")
        val_str = str(t.get("value") or "")
        unit = str(t.get("unit") or "")
        if unit and unit not in val_str:
            val_str = f"{val_str} {unit}".strip()
        _add_text(slide, bx + 0.22, cur_y + 0.10, max(1.0, bw * 0.60 - 0.26), 0.40, name, font, 14.5, txt_main, bold=True,
                  align="left", min_pt=9.5, lang=c["lang"])
        if detail:
            _add_text(slide, bx + 0.22, cur_y + 0.50, max(1.0, bw * 0.60 - 0.26), max(0.28, tier_h - 0.58), detail, font, 10.2,
                      txt_sub, align="left", min_pt=7.8, lang=c["lang"])
        if val_str:
            _add_text(slide, bx + bw * 0.64, cur_y + 0.10, max(1.0, bw * 0.33), tier_h - 0.20, val_str, font, 20.0,
                      txt_main, bold=True, align="right", min_pt=10.0, lang=c["lang"])
        cur_y += tier_h + gap

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 6. Matrix 2x2
# ---------------------------------------------------------------------------

def _render_matrix(slide, sl: dict[str, Any], c: dict[str, Any],
                   x: float, y: float, w: float, h: float) -> bool:
    quads = list(sl.get("quadrants") or [])[:4]
    if not quads:
        return False
    pal = c["pal"]
    font = c["font"]
    x_low = str(sl.get("x_low") or "")
    x_high = str(sl.get("x_high") or "")
    y_low = str(sl.get("y_low") or "")
    y_high = str(sl.get("y_high") or "")
    x_axis = str(sl.get("x_axis") or "")
    y_axis = str(sl.get("y_axis") or "")

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    left_col = 1.30
    bottom_row = 0.62 if (x_axis or x_low or x_high) else 0.08
    grid_x = _snap(x + left_col + 0.10)
    grid_y = my + 0.04
    grid_w = w - (left_col + 0.10)
    grid_h = max(1.6, mh - bottom_row - 0.08)
    gap = 0.14
    q_w = (grid_w - gap) / 2.0
    q_h = (grid_h - gap) / 2.0

    min_pt = float(c.get("min_pt") or 10.0)
    # Y labels
    if y_high:
        _add_text(slide, x, grid_y, left_col, 0.50, y_high, font, max(11.0, min_pt), pal["accent"], bold=True, align="center", min_pt=min_pt, lang=c["lang"])
    if y_low:
        _add_text(slide, x, grid_y + grid_h - 0.50, left_col, 0.50, y_low, font, max(11.0, min_pt), pal["muted"], bold=True, align="center", min_pt=min_pt, lang=c["lang"])
    if y_axis:
        _add_text(slide, x, grid_y + grid_h / 2.0 - 0.34, left_col, 0.68, y_axis, font, max(10.5, min_pt), pal["muted"],
                  bold=True, align="center", min_pt=min_pt, lang=c["lang"])

    for qi in range(4):
        row, col = divmod(qi, 2)
        qx = _snap(grid_x + col * (q_w + gap))
        qy = _snap(grid_y + row * (q_h + gap))
        q = quads[qi] if qi < len(quads) and isinstance(quads[qi], dict) else {}
        q_name = str(q.get("name") or "").strip()
        players = q.get("players") or ""
        if isinstance(players, list):
            players_text = " · ".join(str(p) for p in players if str(p).strip())
        else:
            players_text = str(players).strip()
        hi = bool(q.get("highlight", False))
        is_empty = not q_name and not players_text
        if is_empty:
            # Leave empty quadrant clean/transparent with subtle border instead of a heavy empty gray block
            _add_rect(slide, qx, qy, q_w, q_h, pal.get("bg") or "#FFFFFF", line_hex=pal["border"])
            continue
        fill = pal["accent"] if hi else pal["surface"]
        border = pal["accent"] if hi else pal["border"]
        txt = _on_color(fill) if hi else pal["fg"]
        sub = txt if hi else pal["muted"]
        _add_rect(slide, qx, qy, q_w, q_h, fill, line_hex=border)
        if q_name:
            _add_text(slide, qx + 0.16, qy + 0.10, q_w - 0.32, 0.40, q_name, font, 13.2, txt, bold=True,
                      align="left", min_pt=min_pt, lang=c["lang"])
        if players_text:
            _add_text(slide, qx + 0.16, qy + 0.54, q_w - 0.32, max(0.30, q_h - 0.64), players_text, font, 11.2,
                      sub, align="left", valign="top", min_pt=min_pt, lang=c["lang"])

    # X labels
    x_row_y = grid_y + grid_h + 0.10
    if x_low:
        _add_text(slide, grid_x, x_row_y, q_w, 0.28, x_low, font, max(11.0, min_pt), pal["muted"], bold=True, align="left", min_pt=min_pt, lang=c["lang"])
    if x_high:
        _add_text(slide, grid_x + q_w + gap, x_row_y, q_w, 0.28, x_high, font, max(11.0, min_pt), pal["accent"], bold=True, align="right", min_pt=min_pt, lang=c["lang"])
    if x_axis:
        _add_text(slide, grid_x, x_row_y + 0.28, grid_w, 0.26, x_axis, font, max(10.5, min_pt), pal["muted"], bold=True, align="center", min_pt=min_pt, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 7. Flywheel
# ---------------------------------------------------------------------------

def _render_flywheel(slide, sl: dict[str, Any], c: dict[str, Any],
                     x: float, y: float, w: float, h: float) -> bool:
    raw_nodes = sl.get("flywheel_nodes") or []
    nodes: list[str] = []
    for n_obj in raw_nodes[:5]:
        if isinstance(n_obj, dict):
            lbl = str(n_obj.get("label") or n_obj.get("name") or "").strip()
        else:
            lbl = str(n_obj or "").strip()
        if lbl:
            nodes.append(lbl)
    if len(nodes) < 2:
        return False
    pal = c["pal"]
    font = c["font"]
    n = len(nodes)

    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    paras = [str(p) for p in (sl.get("paragraphs") or sl.get("bullets") or []) if str(p).strip()]
    if paras:
        left_w = _snap(w * 0.38)
        cy0 = my + 0.08
        for p in paras[:4]:
            ph = max(0.42, min(1.0, 0.23 * max(1, (len(p) + 55) // 56)))
            _add_text(slide, x, cy0, left_w, ph, p, font, 11.0, pal["fg"], align="left", valign="top", min_pt=8.5, lang=c["lang"])
            cy0 += ph + 0.14
        ax = x + left_w + 0.28
        aw = w - left_w - 0.28
    else:
        ax, aw = x, w

    cx = _snap(ax + aw / 2.0)
    cy = _snap(my + mh / 2.0)
    r = min(aw * 0.32, mh * 0.34)
    r = max(0.85, min(r, 1.55))

    # Faint orbital circle
    _add_oval(slide, cx - r, cy - r, 2 * r, 2 * r, None, line_hex=pal["grid"], line_pt=1.0)

    seg_deg = 360.0 / n
    coords: list[tuple[float, float, float]] = []
    for i in range(n):
        ang = -math.pi / 2.0 + i * (2.0 * math.pi / n)
        coords.append((cx + r * math.cos(ang), cy + r * math.sin(ang), ang))

    dot_d = 0.18
    gap_deg = math.degrees((dot_d / 2.0 + 0.04) / r)
    for i in range(n):
        start_raw = -90.0 + i * seg_deg + gap_deg
        end_raw = -90.0 + (i + 1) * seg_deg - gap_deg
        _add_arc_arrow(slide, cx, cy, r, start_raw % 360.0, end_raw % 360.0, pal["accent"], width_pt=2.2, arrow=True)

    for i, (nx, ny, ang) in enumerate(coords):
        _add_oval(slide, nx - dot_d / 2.0, ny - dot_d / 2.0, dot_d, dot_d, pal["bg"], line_hex=pal["accent"], line_pt=2.2)
        _add_oval(slide, nx - dot_d * 0.24, ny - dot_d * 0.24, dot_d * 0.48, dot_d * 0.48, pal["accent"])
        cos_a, sin_a = math.cos(ang), math.sin(ang)
        if sin_a < -0.65:
            lw, lh = 2.15, 0.42
            lx = max(ax, min(ax + aw - lw, nx - lw / 2.0))
            ly = max(my, ny - lh - 0.16)
            al = "center"
        elif sin_a > 0.55:
            lw, lh = 1.95, 0.52
            lx = max(ax, min(ax + aw - lw, nx - lw / 2.0))
            ly = min(my + mh - lh, ny + 0.16)
            al = "center"
        elif cos_a >= 0:
            lw = min(2.15, max(1.15, ax + aw - (nx + 0.16)))
            lh = 0.56
            lx = min(ax + aw - lw, nx + 0.16)
            ly = max(my, min(my + mh - lh, ny - lh / 2.0))
            al = "left"
        else:
            lw = min(2.15, max(1.15, (nx - 0.16) - ax))
            lh = 0.56
            lx = max(ax, nx - 0.16 - lw)
            ly = max(my, min(my + mh - lh, ny - lh / 2.0))
            al = "right"
        _add_text(slide, lx, ly, lw, lh, nodes[i], font, 10.5, pal["fg"], bold=True, align=al, min_pt=7.8, lang=c["lang"])

    center_lbl = str(sl.get("flywheel_center") or "").strip()
    if center_lbl:
        cw = min(r * 1.42, 2.3)
        _add_text(slide, cx - cw / 2.0, cy - 0.26, cw, 0.52, center_lbl, font, 13.5, pal["accent"],
                  bold=True, align="center", min_pt=9.0, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 8. Pillars
# ---------------------------------------------------------------------------

def _render_pillars(slide, sl: dict[str, Any], c: dict[str, Any],
                    x: float, y: float, w: float, h: float) -> bool:
    raw = sl.get("pillars") or []
    items: list[dict[str, Any]] = []
    for p in raw[:5]:
        if isinstance(p, dict):
            nm = str(p.get("name") or "").strip()
            if nm:
                items.append({"name": nm, "detail": str(p.get("detail") or ""), "tags": str(p.get("tags") or "")})
        elif str(p).strip():
            items.append({"name": str(p).strip(), "detail": "", "tags": ""})
    if not items:
        for b in (sl.get("bullets") or [])[:5]:
            if str(b).strip():
                items.append({"name": str(b).strip(), "detail": "", "tags": ""})
    if not items:
        return False

    pal = c["pal"]
    font = c["font"]
    n = len(items)
    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)

    gap = 0.20 if n > 1 else 0.0
    card_w = (w - gap * (n - 1)) / n
    card_h = min(max(1.9, mh - 0.08), 4.1)
    card_y = _snap(my + min(0.06, max(0.0, (mh - card_h) / 2.0)))

    for i, it in enumerate(items):
        cx = _snap(x + i * (card_w + gap))
        _add_rect(slide, cx, card_y, card_w, card_h, pal["surface"], line_hex=pal["border"])
        _add_rect(slide, cx, card_y, card_w, 0.07, pal["accent"])
        _add_text(slide, cx + 0.18, card_y + 0.18, card_w - 0.36, 0.34, f"{i + 1:02d}", font, 16.5, pal["accent"],
                  bold=True, align="left", min_pt=10, lang=c["lang"], name="DiagramStepIndex")
        _add_text(slide, cx + 0.18, card_y + 0.58, card_w - 0.36, 0.62, it["name"], font, 13.2, pal["fg"],
                  bold=True, align="left", min_pt=8.5, lang=c["lang"])
        if it["detail"]:
            _add_rect(slide, cx + 0.18, card_y + 1.28, card_w - 0.36, 0.010, pal["border"])
            _add_text(slide, cx + 0.18, card_y + 1.38, card_w - 0.36, max(0.42, card_h - 1.86), it["detail"], font, 10.4,
                      pal["muted"], align="left", valign="top", min_pt=7.8, lang=c["lang"])
        if it["tags"]:
            _add_text(slide, cx + 0.18, card_y + card_h - 0.38, card_w - 0.36, 0.26, it["tags"], font, 9.2,
                      pal["accent"], bold=True, align="left", min_pt=7.5, lang=c["lang"])

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 9. Table
# ---------------------------------------------------------------------------

def _render_table(slide, sl: dict[str, Any], c: dict[str, Any],
                  x: float, y: float, w: float, h: float) -> bool:
    tbl = sl.get("table")
    if not isinstance(tbl, dict) or not tbl.get("headers") or not tbl.get("rows"):
        return False
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    pal = c["pal"]
    font = c["font"]
    headers = [str(h) for h in tbl["headers"]]
    rows = [[str(cell) for cell in row] for row in tbl["rows"]]
    my, mh, callout_y = _content_box(sl, x, y, w, h)
    row_count = len(rows) + 1
    est_h = min(mh, max(1.0, min(4.4, row_count * 0.42)))

    header_fill = pal["accent"]
    if max(ble.contrast_ratio("#FFFFFF", header_fill), ble.contrast_ratio("#111827", header_fill)) < 4.5:
        header_fill = ble.darken_for_contrast(header_fill, "#FFFFFF", 4.5)
    header_txt = _on_color(header_fill)
    body_fills = [pal["bg"] if not c["is_dark"] else pal["surface"], pal["surface"] if not c["is_dark"] else _subtle_fill(pal["bg"], pal["fg"], 0.06)]
    body_txt = pal["fg"]

    shape = slide.shapes.add_table(row_count, len(headers), Inches(x), Inches(my), Inches(w), Inches(est_h))
    table = shape.table
    max_cols = max(1, len(headers))
    try:
        table.columns[0].width = Inches(w * (0.38 if max_cols > 1 else 1.0))
        rest_w = w - float(table.columns[0].width) / 914400.0
        for ci in range(1, max_cols):
            table.columns[ci].width = Inches(rest_w / (max_cols - 1))
    except Exception:
        pass

    for ci, h_text in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = pa.hex_to_rgb(header_fill)
        cell.margin_left = Inches(0.07)
        cell.margin_right = Inches(0.07)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = h_text
        run.font.name = font
        run.font.size = Pt(_fit_pt(h_text, max(0.8, w / max_cols - 0.14), 0.34, 11.5, 8.5, c["lang"]))
        run.font.bold = True
        run.font.color.rgb = pa.hex_to_rgb(header_txt)

    for ri, row in enumerate(rows, start=1):
        fill_hex = body_fills[(ri - 1) % len(body_fills)]
        for ci in range(len(headers)):
            val = str(row[ci]) if ci < len(row) else ""
            cell = table.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = pa.hex_to_rgb(fill_hex)
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.07)
            cell.margin_top = Inches(0.025)
            cell.margin_bottom = Inches(0.025)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            run.font.name = font
            run.font.size = Pt(_fit_pt(val, max(0.8, w / max_cols - 0.14), 0.32, 10.2, 8.0, c["lang"]))
            run.font.color.rgb = pa.hex_to_rgb(body_txt)

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# 10. Mermaid Flowchart (clean-room IR compiler)
# ---------------------------------------------------------------------------

_FLOW_SHAPE_MAP = {
    "rect": "RECTANGLE",
    "round": "ROUNDED_RECTANGLE",
    "stadium": "FLOWCHART_TERMINATOR",
    "subroutine": "FLOWCHART_PREDEFINED_PROCESS",
    "cylinder": "CAN",
    "circle": "OVAL",
    "double_circle": "OVAL",
    "diamond": "DIAMOND",
    "hexagon": "HEXAGON",
    "parallelogram": "PARALLELOGRAM",
    "parallelogram_alt": "FLOWCHART_DATA",
    "trapezoid": "TRAPEZOID",
    "trapezoid_alt": "TRAPEZOID",
    "flag": "FLOWCHART_CARD",
}


def _set_line_dash(shape_or_conn, val: str = "dash") -> None:
    from lxml import etree
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    ln = shape_or_conn._element.spPr.find(f"{ns_a}ln")
    if ln is None:
        return
    old = ln.find(f"{ns_a}prstDash")
    if old is not None:
        ln.remove(old)
    d = etree.Element(f"{ns_a}prstDash")
    d.set("val", val)
    insert_at = len(ln)
    for i, child in enumerate(ln):
        if child.tag in (f"{ns_a}headEnd", f"{ns_a}tailEnd", f"{ns_a}extLst"):
            insert_at = i
            break
    ln.insert(insert_at, d)


def _set_connector_glue(conn, start_shape, start_idx: int, end_shape, end_idx: int) -> None:
    """Attach OOXML stCxn/endCxn metadata so PowerPoint keeps connectors glued on move."""
    from lxml import etree
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    nv = conn._element.find(f"{ns_p}nvCxnSpPr")
    if nv is None:
        return
    c_nv = nv.find(f"{ns_p}cNvCxnSpPr")
    if c_nv is None:
        return
    for tag in ("stCxn", "endCxn"):
        old = c_nv.find(f"{ns_a}{tag}")
        if old is not None:
            c_nv.remove(old)
    st = etree.SubElement(c_nv, f"{ns_a}stCxn")
    st.set("id", str(start_shape.shape_id))
    st.set("idx", str(start_idx))
    en = etree.SubElement(c_nv, f"{ns_a}endCxn")
    en.set("id", str(end_shape.shape_id))
    en.set("idx", str(end_idx))


def _add_connector_styled(slide, x1: float, y1: float, x2: float, y2: float,
                          color_hex: str, width_pt: float = 1.5, style: str = "solid",
                          arrow_end: bool = True, arrow_start: bool = False,
                          marker_end: str = "arrow"):
    from lxml import etree
    conn = _add_connector(slide, x1, y1, x2, y2, color_hex, width_pt=width_pt, arrow=False)
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    ln = conn._element.spPr.find(f"{ns_a}ln")
    if ln is None:
        return conn
    if style == "dotted":
        _set_line_dash(conn, "dash")
    marker_map = {"arrow": "triangle", "circle": "oval", "cross": "diamond", "none": None}
    mtype = marker_map.get(marker_end, "triangle")
    if arrow_start:
        head = etree.SubElement(ln, f"{ns_a}headEnd")
        head.set("type", "triangle")
        head.set("w", "sm")
        head.set("len", "sm")
    if arrow_end and mtype:
        tail = etree.SubElement(ln, f"{ns_a}tailEnd")
        tail.set("type", mtype)
        tail.set("w", "sm")
        tail.set("len", "sm")
    return conn


def _boundary_point(cx: float, cy: float, w: float, h: float,
                    tx: float, ty: float, shape: str = "rect") -> tuple[float, float]:
    dx, dy = tx - cx, ty - cy
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return cx + w / 2.0, cy
    hw, hh = w / 2.0, h / 2.0
    if shape == "diamond":
        denom = (abs(dx) / hw) + (abs(dy) / hh)
        s = 1.0 / denom if denom > 0 else 0.0
    elif shape in {"circle", "double_circle"}:
        s = 1.0 / math.sqrt((dx / hw) ** 2 + (dy / hh) ** 2)
    else:
        sx = hw / abs(dx) if abs(dx) > 1e-6 else 1e9
        sy = hh / abs(dy) if abs(dy) > 1e-6 else 1e9
        s = min(sx, sy)
    return cx + dx * s, cy + dy * s


def _render_flowchart(slide, sl: dict[str, Any], c: dict[str, Any],
                      x: float, y: float, w: float, h: float) -> bool:
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    fc = sl.get("flowchart") or {}
    nodes = [n for n in (fc.get("nodes") or []) if isinstance(n, dict) and n.get("id")]
    edges = [e for e in (fc.get("edges") or []) if isinstance(e, dict)]
    if not nodes:
        return False

    pal = c["pal"]
    font = c["font"]
    x, y, w, h = _snap(x), _snap(y), _snap(w), _snap(h)
    my, mh, callout_y = _content_box(sl, x, y, w, h)
    direction = str(fc.get("direction") or "LR").upper()
    horizontal = direction in {"LR", "RL"}
    mirror = direction in {"RL", "BT"}

    node_ids = [str(n["id"]) for n in nodes]
    node_by_id = {str(n["id"]): n for n in nodes}
    adj: dict[str, list[str]] = {nid: [] for nid in node_ids}
    for e in edges:
        s, t = str(e.get("source") or ""), str(e.get("target") or "")
        if s in adj and t in adj:
            adj[s].append(t)

    # DFS back-edge detection to produce a DAG for clean layered layout
    color = {nid: 0 for nid in node_ids}
    back_edges: set[tuple[str, str]] = set()

    def _dfs(u: str) -> None:
        color[u] = 1
        for v in adj.get(u, []):
            if color[v] == 1:
                back_edges.add((u, v))
            elif color[v] == 0:
                _dfs(v)
        color[u] = 2

    for nid in node_ids:
        if color[nid] == 0:
            _dfs(nid)

    dag_adj: dict[str, list[str]] = {nid: [v for v in adj[nid] if (nid, v) not in back_edges] for nid in node_ids}
    dag_indeg: dict[str, int] = {nid: 0 for nid in node_ids}
    for u, vs in dag_adj.items():
        for v in vs:
            dag_indeg[v] += 1
    from collections import deque
    q = deque([nid for nid in node_ids if dag_indeg[nid] == 0])
    layer: dict[str, int] = {nid: 0 for nid in node_ids}
    processed = 0
    while q:
        u = q.popleft()
        processed += 1
        for v in dag_adj[u]:
            layer[v] = max(layer[v], layer[u] + 1)
            dag_indeg[v] -= 1
            if dag_indeg[v] == 0:
                q.append(v)
    if processed < len(node_ids):
        # Fallback for residual cycles: assign sequentially
        for i, nid in enumerate(node_ids):
            if nid not in layer:
                layer[nid] = i
    level_values = sorted(set(layer.values()))
    level_norm = {lv: i for i, lv in enumerate(level_values)}
    layers: list[list[str]] = [[] for _ in level_values]
    for nid in node_ids:
        layers[level_norm[layer[nid]]].append(nid)

    n_layers = len(layers)
    max_per_layer = max((len(ly) for ly in layers), default=1)

    def _desired_size(n: dict[str, Any]) -> tuple[float, float]:
        shape = str(n.get("shape") or "rect")
        lbl = str(n.get("label") or n.get("id") or "")
        base_w = max(1.05, min(2.15, 0.38 + len(lbl) * 0.088))
        base_h = 0.68
        if shape == "diamond":
            base_w = max(1.50, min(2.25, 0.55 + len(lbl) * 0.105))
            base_h = 0.94
        elif shape in {"circle", "double_circle"}:
            base_w, base_h = 1.15, 0.85
        elif shape == "hexagon":
            base_w += 0.20
            base_h = 0.76
        elif shape in {"stadium", "subroutine", "cylinder", "parallelogram", "parallelogram_alt", "trapezoid", "trapezoid_alt", "flag"}:
            base_w += 0.16
            base_h = 0.74 if shape == "cylinder" else 0.68
        return base_w, base_h

    geom: dict[str, dict[str, Any]] = {}
    if horizontal:
        col_w = w / max(1, n_layers)
        for li, ly in enumerate(layers):
            m = len(ly)
            if mirror:
                cx_col = x + w - (li + 0.5) * col_w
            else:
                cx_col = x + (li + 0.5) * col_w
            row_spacing = mh / max(1, m + 1)
            for j, nid in enumerate(ly):
                n = node_by_id[nid]
                dw, dh = _desired_size(n)
                nw = min(dw, max(0.75, col_w - 0.44))
                nh = min(dh, max(0.48, min(0.95, row_spacing * 0.62 if m > 1 else 0.82)))
                cy = my + mh * (j + 1) / (m + 1)
                geom[nid] = {"cx": _snap(cx_col), "cy": _snap(cy), "w": _snap(nw), "h": _snap(nh), "node": n}
    else:
        row_h = mh / max(1, n_layers)
        for li, ly in enumerate(layers):
            m = len(ly)
            if mirror:
                cy_row = my + mh - (li + 0.5) * row_h
            else:
                cy_row = my + (li + 0.5) * row_h
            col_spacing = w / max(1, m + 1)
            for j, nid in enumerate(ly):
                n = node_by_id[nid]
                dw, dh = _desired_size(n)
                nw = min(dw, max(0.85, min(2.25, col_spacing * 0.72 if m > 1 else 1.95)))
                nh = min(dh, max(0.48, row_h - 0.34))
                cx = x + w * (j + 1) / (m + 1)
                geom[nid] = {"cx": _snap(cx), "cy": _snap(cy_row), "w": _snap(nw), "h": _snap(nh), "node": n}

    # 1. Subgraph/group frames (behind edges & nodes)
    for grp in fc.get("groups") or []:
        if not isinstance(grp, dict):
            continue
        members = [geom[nid] for nid in (grp.get("nodes") or []) if nid in geom]
        if not members:
            continue
        gx1 = min(g["cx"] - g["w"] / 2.0 for g in members) - 0.14
        gy1 = min(g["cy"] - g["h"] / 2.0 for g in members) - 0.30
        gx2 = max(g["cx"] + g["w"] / 2.0 for g in members) + 0.14
        gy2 = max(g["cy"] + g["h"] / 2.0 for g in members) + 0.14
        gx1 = max(x, gx1)
        gy1 = max(my, gy1)
        gx2 = min(x + w, gx2)
        gy2 = min(my + mh, gy2)
        if gx2 > gx1 + 0.3 and gy2 > gy1 + 0.3:
            frame = _add_round_rect(slide, gx1, gy1, gx2 - gx1, gy2 - gy1, None,
                                    line_hex=pal["border"], line_pt=1.0, radius=0.06)
            _set_line_dash(frame, "dash")
            if grp.get("title"):
                _add_text(slide, gx1 + 0.08, gy1 + 0.03, min(2.4, gx2 - gx1 - 0.16), 0.24,
                          str(grp["title"]), font, 9.2, pal["muted"], bold=True, align="left",
                          min_pt=7.5, lang=c["lang"])

    # 2. Edges (drawn before nodes so arrows touch node borders cleanly)
    node_shapes: dict[str, Any] = {}
    pending_glue: list[tuple[Any, str, str, int, int]] = []
    rect_glue_family = {"rect"}
    for ei, e in enumerate(edges):
        s_id, t_id = str(e.get("source") or ""), str(e.get("target") or "")
        if s_id not in geom or t_id not in geom:
            continue
        gs, gt = geom[s_id], geom[t_id]
        # Aspect-correct boundary points: use rect coords scaled for non-rect shapes
        def _edge_endpoint(g_from: dict[str, Any], g_to: dict[str, Any]) -> tuple[float, float]:
            # Use normalized coordinates to avoid aspect distortion for diamonds/ovals
            cx1, cy1, w1, h1 = g_from["cx"], g_from["cy"], g_from["w"], g_from["h"]
            cx2, cy2 = g_to["cx"], g_to["cy"]
            # Scale y by aspect so diamond/ellipse boundary looks right in inches
            dx, dy = cx2 - cx1, cy2 - cy1
            sh = str(g_from["node"].get("shape") or "rect")
            if sh in {"diamond", "circle", "double_circle"}:
                # Work in normalized unit-box space
                ux, uy = dx / (w1 / 2.0), dy / (h1 / 2.0)
                if sh == "diamond":
                    s = 1.0 / (abs(ux) + abs(uy)) if (abs(ux) + abs(uy)) > 0 else 0.0
                else:
                    s = 1.0 / math.sqrt(ux * ux + uy * uy) if (ux or uy) else 0.0
                return cx1 + ux * s * (w1 / 2.0), cy1 + uy * s * (h1 / 2.0)
            return _boundary_point(cx1, cy1, w1, h1, cx2, cy2, "rect")

        x1, y1 = _edge_endpoint(gs, gt)
        x2, y2 = _edge_endpoint(gt, gs)
        if math.hypot(x2 - x1, y2 - y1) < 0.05:
            continue
        style = str(e.get("style") or "solid")
        width_pt = 2.2 if style == "thick" else (1.35 if style == "dotted" else 1.55)
        conn = _add_connector_styled(
            slide, x1, y1, x2, y2, pal["accent"], width_pt=width_pt, style=style,
            arrow_end=bool(e.get("arrow_end", True)),
            arrow_start=bool(e.get("arrow_start", False)),
            marker_end=str(e.get("marker_end") or "arrow"),
        )
        conn.name = f"DiagramEdge_{s_id}_{t_id}_{ei}"
        ns = node_by_id[s_id].get("shape") or "rect"
        nt = node_by_id[t_id].get("shape") or "rect"
        if ns in rect_glue_family and nt in rect_glue_family:
            dx = gt["cx"] - gs["cx"]
            dy = gt["cy"] - gs["cy"]
            if abs(dx) >= abs(dy):
                s_idx, e_idx = (3, 1) if dx >= 0 else (1, 3)
            else:
                s_idx, e_idx = (2, 0) if dy >= 0 else (0, 2)
            pending_glue.append((conn, s_id, t_id, s_idx, e_idx))
        lbl = str(e.get("label") or "").strip()
        if lbl:
            mx, my_e = (x1 + x2) / 2.0, (y1 + y2) / 2.0
            lw = max(0.48, min(1.5, _est_text_w(lbl, 9.5, c["lang"]) + 0.16))
            lh = 0.24
            bx = max(x + 0.04, min(x + w - lw - 0.04, mx - lw / 2.0))
            by = max(my + 0.02, min(my + mh - lh - 0.02, my_e - lh / 2.0))
            _add_rect(slide, bx, by, lw, lh, pal["bg"], line_hex=pal["border"], line_pt=0.5)
            _add_text(slide, bx, by, lw, lh, lbl, font, 9.2, pal["fg"], bold=True, align="center", min_pt=7.2, lang=c["lang"])

    # 3. Nodes
    for nid in node_ids:
        g = geom[nid]
        n = node_by_id[nid]
        shape_kind = str(n.get("shape") or "rect")
        classes = {str(cl).lower() for cl in (n.get("classes") or [])}
        if classes & {"accent", "highlight", "primary", "start", "end", "terminator"} or shape_kind == "stadium":
            fill, stroke, txt_col = pal["accent"], pal["accent"], _on_color(pal["accent"])
        elif classes & {"warn", "alert", "danger"}:
            fill, stroke, txt_col = pal["surface"], pal["alert"], pal["fg"]
        elif shape_kind == "diamond" or "decision" in classes:
            fill, stroke, txt_col = pal["surface"], pal["accent"], pal["fg"]
        elif classes & {"muted", "secondary"}:
            fill, stroke, txt_col = pal["surface"], pal["border"], pal["muted"]
        else:
            fill, stroke, txt_col = pal["surface"], pal["accent"], pal["fg"]

        mso_name = _FLOW_SHAPE_MAP.get(shape_kind, "RECTANGLE")
        mso_shape = getattr(MSO_SHAPE, mso_name, MSO_SHAPE.RECTANGLE)
        nx, ny, nw, nh = g["cx"] - g["w"] / 2.0, g["cy"] - g["h"] / 2.0, g["w"], g["h"]
        shape = slide.shapes.add_shape(mso_shape, Inches(nx), Inches(ny), Inches(nw), Inches(nh))
        if mso_name == "ROUNDED_RECTANGLE":
            try:
                shape.adjustments[0] = 0.18
            except Exception:
                pass
        shape.fill.solid()
        shape.fill.fore_color.rgb = pa.hex_to_rgb(fill)
        shape.line.color.rgb = pa.hex_to_rgb(stroke)
        shape.line.width = Pt(1.35)
        try:
            shape.shadow.inherit = False
        except Exception:
            pass
        shape.name = f"DiagramNode_{nid}"
        label = str(n.get("label") or nid)
        try:
            shape._element.nvSpPr.cNvPr.set("descr", label)
        except Exception:
            pass
        if shape_kind == "double_circle":
            _add_oval(slide, nx + nw * 0.11, ny + nh * 0.11, nw * 0.78, nh * 0.78, None, line_hex=stroke, line_pt=1.1)
        node_shapes[nid] = shape

        # Text: shape text frame for clean native editability; tighter inscribed area for diamond/oval
        if shape_kind == "diamond":
            tw, th = nw * 0.60, nh * 0.58
        elif shape_kind in {"circle", "double_circle"}:
            tw, th = nw * 0.72, nh * 0.64
        else:
            tw, th = nw - 0.14, nh - 0.10
        pt = _fit_pt(label, max(0.35, tw), max(0.25, th), 11.2, 7.6, c["lang"])
        tf = shape.text_frame
        tf.word_wrap = True
        try:
            tf.margin_left = Inches(0.04)
            tf.margin_right = Inches(0.04)
            tf.margin_top = Inches(0.02)
            tf.margin_bottom = Inches(0.02)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        except Exception:
            pass
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run() if not p.runs else p.runs[0]
        run.text = label
        run.font.name = font
        run.font.size = Pt(pt)
        run.font.bold = shape_kind in {"stadium", "diamond"} or bool(classes & {"accent", "highlight"})
        run.font.color.rgb = pa.hex_to_rgb(txt_col)

    for conn, s_id, t_id, s_idx, e_idx in pending_glue:
        if s_id in node_shapes and t_id in node_shapes:
            _set_connector_glue(conn, node_shapes[s_id], s_idx, node_shapes[t_id], e_idx)

    if callout_y is not None:
        _draw_callout(slide, sl, c, x, callout_y, w)
    return True


# ---------------------------------------------------------------------------
# Fallback layouts (hero_metric / statement) when planner chooses non-diagram
# ---------------------------------------------------------------------------

def _render_hero_metric(slide, sl: dict[str, Any], c: dict[str, Any],
                        x: float, y: float, w: float, h: float) -> bool:
    hm = sl.get("hero_metric") or {}
    val = str(hm.get("value") or "").strip()
    raw_lbl = hm.get("label")
    if not raw_lbl and isinstance(sl.get("bullets"), list) and sl["bullets"]:
        raw_lbl = sl["bullets"][0]
    lbl = str(raw_lbl or "").strip()
    if not val:
        return False
    pal = c["pal"]
    font = c["font"]
    _add_text(slide, x, y + h * 0.10, w, 1.45, val, font, 84, pal["accent"], bold=True, align="center", min_pt=36, lang=c["lang"])
    if lbl:
        _add_text(slide, x, y + h * 0.62, w, 0.80, str(lbl), font, 22, pal["fg"], bold=False, align="center", min_pt=12, lang=c["lang"])
    return True


def _render_statement(slide, sl: dict[str, Any], c: dict[str, Any],
                      x: float, y: float, w: float, h: float) -> bool:
    pal = c["pal"]
    font = c["font"]
    bullets = [str(b) for b in (sl.get("bullets") or [])[:4] if str(b).strip()]
    sub = str(sl.get("subtitle") or "").strip()
    cur_y = y + 0.20
    if sub:
        _add_text(slide, x, cur_y, w, 0.88, sub, font, 20, pal["muted"], align="center", min_pt=12, lang=c["lang"])
        cur_y += 1.05
    if bullets:
        line_h = min(0.62, max(0.40, (y + h - cur_y - 0.15) / max(1, len(bullets))))
        for b in bullets:
            _add_text(slide, x + 0.4, cur_y, w - 0.8, line_h, f"•  {b}", font, 15.5, pal["fg"], align="left", min_pt=10, lang=c["lang"])
            cur_y += line_h + 0.12
    return bool(sub or bullets)


# ---------------------------------------------------------------------------
# Dispatcher & entry points
# ---------------------------------------------------------------------------

_DISPATCH = {
    "diagram_horizontal_bar": _render_horizontal_bar,
    "diagram_vertical_bar": _render_vertical_bar,
    "diagram_timeline": _render_timeline,
    "diagram_pipeline": _render_pipeline,
    "diagram_funnel": _render_funnel,
    "diagram_matrix": _render_matrix,
    "diagram_flywheel": _render_flywheel,
    "diagram_pillars": _render_pillars,
    "diagram_table": _render_table,
    "diagram_flowchart": _render_flowchart,
    "hero_metric": _render_hero_metric,
    "statement": _render_statement,
}


def is_diagram_layout(layout: str | None) -> bool:
    return str(layout or "") in _DISPATCH


def render_diagram_body(
    slide,
    prs,
    sl: dict[str, Any],
    brand_ctx: dict[str, Any],
    x_in: float,
    top_in: float,
    usable_w: float,
    usable_h: float,
    is_dark: bool = False,
) -> bool:
    """Draw the diagram body inside the given slide bounds. Returns True if drawn."""
    layout = str(sl.get("layout") or "")
    fn = _DISPATCH.get(layout)
    if fn is None:
        return False
    ctx = _ctx(brand_ctx, is_dark)
    return bool(fn(slide, sl, ctx, x_in, top_in, usable_w, usable_h))
