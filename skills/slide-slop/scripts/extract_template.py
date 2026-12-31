"""Universal Slide Template Extractor (.pptx / .potx / .pdf / .png / .jpg).

Extracts real master layouts, clean text-free background layers, brand color
palettes, font schemes, and safe-content bounding boxes into a portable
`.anti-slop/template_profile.json` consumed by `jp_corporate.py` (and reusable
across styles).

Supports 3 explicit modes (`--mode`):
- `exact`       : Reuse original Slide Masters/Layouts (.pptx/.potx) or clean
                  extracted background layers (.pdf) with auto-measured safe zones.
- `hybrid`      : Keep original brand masters/backgrounds + colors + safe zones
                  while rendering clean anti-slop body components natively.
- `tokens_only` : Extract palette, font hints, and layout cues only; render 100%
                  native slides without copying proprietary backgrounds or logos.

Usage:
    python skills/slide-slop/scripts/extract_template.py \\
        --input path/to/template.pdf --mode hybrid
    python skills/slide-slop/scripts/extract_template.py \\
        --input path/to/template.pptx --mode exact \\
        --inject-spec spec.json --out-spec .anti-slop/merged_spec.json
"""

from __future__ import annotations

import argparse
import colorsys
import hashlib
import json
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image

EMU_PER_INCH = 914400.0
VALID_MODES = ("exact", "hybrid", "tokens_only")

# Default Office theme blues that indicate an uncustomized blank template
OFFICE_DEFAULT_ACCENTS = {"#4472C4", "#5B9BD5", "#4F81BD", "#156082"}


# ---------------------------------------------------------------------------
# Color & Contrast Helpers
# ---------------------------------------------------------------------------

def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.strip().lstrip("#")
    if len(h) != 6:
        return (7, 82, 137)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _blend_hex(hex_a: str, hex_b: str, weight_a: float) -> str:
    ra, ga, ba = _hex_to_rgb(hex_a)
    rb, gb, bb = _hex_to_rgb(hex_b)
    w = max(0.0, min(1.0, weight_a))
    return _rgb_to_hex((
        int(round(ra * w + rb * (1 - w))),
        int(round(ga * w + gb * (1 - w))),
        int(round(ba * w + bb * (1 - w))),
    ))


def _rel_luminance(hex_color: str) -> float:
    def _c(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4
    r, g, b = _hex_to_rgb(hex_color)
    return 0.2126 * _c(r) + 0.7152 * _c(g) + 0.0722 * _c(b)


def _contrast_ratio(hex1: str, hex2: str) -> float:
    l1, l2 = _rel_luminance(hex1), _rel_luminance(hex2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _ensure_aa_on_white(hex_color: str, min_ratio: float = 4.5) -> str:
    if _contrast_ratio(hex_color, "#FFFFFF") >= min_ratio:
        return hex_color
    for step in range(1, 18):
        cand = _blend_hex("#0A192F", hex_color, step * 0.05)
        if _contrast_ratio(cand, "#FFFFFF") >= min_ratio:
            return cand
    return "#1B2A4A"


def _hue_distance(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    h1, _, _ = colorsys.rgb_to_hsv(rgb1[0] / 255.0, rgb1[1] / 255.0, rgb1[2] / 255.0)
    h2, _, _ = colorsys.rgb_to_hsv(rgb2[0] / 255.0, rgb2[1] / 255.0, rgb2[2] / 255.0)
    d = abs(h1 - h2)
    return min(d, 1.0 - d)


def _iter_rgb(im: Image.Image):
    """Pillow 13/14-safe flattened pixel iterator without DeprecationWarning."""
    fn = getattr(im, "get_flattened_data", None)
    return fn() if callable(fn) else im.getdata()


def _sample_brand_palette(images: list[Image.Image]) -> dict[str, str]:
    """Extract primary brand color, vivid graphic color, dark primary, and optional secondary accent."""
    buckets: Counter[tuple[int, int, int]] = Counter()
    exact_sums: dict[tuple[int, int, int], list[int]] = {}

    for im in images:
        small = im.convert("RGB").resize((240, 135), Image.Resampling.BILINEAR)
        for r, g, b in _iter_rgb(small):
            _, s, v = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
            # Keep meaningful brand colors (ignore white, near-gray, pure black)
            if s < 0.25 or v < 0.16 or (v > 0.96 and s < 0.35):
                continue
            # Weight vivid corporate brand hues (s >= 0.48) higher than muted photography slate/browns
            weight = 3 if s >= 0.48 else 1
            key = (r // 16, g // 16, b // 16)
            buckets[key] += weight
            if key not in exact_sums:
                exact_sums[key] = [0, 0, 0, 0]
            exact_sums[key][0] += r
            exact_sums[key][1] += g
            exact_sums[key][2] += b
            exact_sums[key][3] += 1

    if not buckets:
        return {}

    ranked: list[tuple[tuple[int, int, int], int]] = []
    for key, cnt in buckets.most_common(40):
        sr, sg, sb, n = exact_sums[key]
        avg_rgb = (int(round(sr / n)), int(round(sg / n)), int(round(sb / n)))
        ranked.append((avg_rgb, cnt))

    # Merge nearby hue clusters so slight shading variants count together
    clusters: list[tuple[tuple[int, int, int], int]] = []
    for rgb, cnt in ranked:
        merged = False
        for i, (c_rgb, c_cnt) in enumerate(clusters):
            if _hue_distance(rgb, c_rgb) < 0.08:
                # Keep representative color of the heavier sub-bucket
                clusters[i] = (c_rgb, c_cnt + cnt)
                merged = True
                break
        if not merged:
            clusters.append((rgb, cnt))
    clusters.sort(key=lambda x: x[1], reverse=True)

    # Prefer a rich mid/dark color for primary accent (avoid picking pure neon yellow as primary!)
    primary_rgb = clusters[0][0]
    primary_count = clusters[0][1]
    if _rel_luminance(_rgb_to_hex(primary_rgb)) > 0.62 and len(clusters) > 1:
        for cand_rgb, cand_cnt in clusters[1:]:
            if _rel_luminance(_rgb_to_hex(cand_rgb)) <= 0.55 and cand_cnt >= primary_count * 0.20:
                primary_rgb = cand_rgb
                break

    primary_hex = _rgb_to_hex(primary_rgb)
    accent_hex = _ensure_aa_on_white(primary_hex, min_ratio=4.5)
    dark_primary = _blend_hex("#071526", accent_hex, 0.70)

    # Find distinct vivid lighter variant in same hue family for graphic bars/circles, if present
    accent_graphic = primary_hex
    for cand_rgb, cand_cnt in ranked[:20]:
        if _hue_distance(cand_rgb, primary_rgb) < 0.06 and cand_cnt >= 30:
            c_hex = _rgb_to_hex(cand_rgb)
            if 0.12 < _rel_luminance(c_hex) < 0.45 and c_hex != accent_hex:
                accent_graphic = c_hex
                break

    pal: dict[str, str] = {
        "accent": accent_hex,
        "accent_graphic": accent_graphic,
        "dark_primary": dark_primary,
    }

    # Optional distinct secondary brand color (e.g. gold/yellow #FCDF05 on deep blue #075289)
    for cand_rgb, cand_cnt in clusters:
        if _hue_distance(cand_rgb, primary_rgb) >= 0.14 and cand_cnt >= max(40, primary_count * 0.06):
            sec_hex = _rgb_to_hex(cand_rgb)
            if _contrast_ratio(sec_hex, accent_hex) >= 3.2:
                pal["accent_secondary"] = sec_hex
                break

    return pal


# ---------------------------------------------------------------------------
# Safe-Zone Pixel Geometry Analysis (for PDF / Image Master Backgrounds)
# ---------------------------------------------------------------------------

def _is_strong_graphic_pixel(r: int, g: int, b: int, bg_rgb: tuple[int, int, int]) -> bool:
    """Detect solid graphic bars/waves/badges while ignoring subtle watermarks or gentle paper gradients."""
    dr = abs(r - bg_rgb[0])
    dg = abs(g - bg_rgb[1])
    db = abs(b - bg_rgb[2])
    dist = dr + dg + db
    _, sat, val = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
    bg_luma = (0.299 * bg_rgb[0] + 0.587 * bg_rgb[1] + 0.114 * bg_rgb[2]) / 255.0
    if bg_luma > 0.78:
        # On white/light canvas: ignore subtle light gray watermarks (gray > 185, low saturation)
        return (sat >= 0.24 and dist >= 65) or (val < 0.62 and dist >= 160)
    # On dark canvas: detect bright/contrasting geometric shapes (e.g. yellow swoosh/bars)
    return (sat >= 0.35 and val >= 0.55 and dist >= 150) or (dist >= 220)


def _measure_content_bg_clearance(im: Image.Image, slide_w_in: float, slide_h_in: float, palette: dict[str, str]) -> dict[str, Any]:
    """Measure bottom wave/footer graphic height, right corner badge width, and best page-number ink."""
    w, h = 320, 180
    small = im.convert("RGB").resize((w, h), Image.Resampling.BILINEAR)
    px = small.load()

    # Estimate dominant interior canvas background from upper-middle safe patch
    bg_samples = [px[x, y] for y in range(int(h * 0.12), int(h * 0.30)) for x in range(int(w * 0.10), int(w * 0.35))]
    bg_rgb = Counter(bg_samples).most_common(1)[0][0]

    # Scan bottom 35% of slide for strong graphic bands (waves / colored footers / corner badges)
    full_top_row = h
    left_center_top_row = h
    right_badge_left_col = w

    for y in range(int(h * 0.62), h):
        strong_all = sum(1 for x in range(int(w * 0.04), int(w * 0.96)) if _is_strong_graphic_pixel(*px[x, y], bg_rgb))
        strong_lc = sum(1 for x in range(int(w * 0.04), int(w * 0.72)) if _is_strong_graphic_pixel(*px[x, y], bg_rgb))
        strong_right = sum(1 for x in range(int(w * 0.72), int(w * 0.98)) if _is_strong_graphic_pixel(*px[x, y], bg_rgb))

        if strong_all >= int(w * 0.06) and full_top_row == h:
            full_top_row = y
        if strong_lc >= int(w * 0.08) and left_center_top_row == h:
            left_center_top_row = y
        if strong_right >= int(w * 0.04) and y < left_center_top_row:
            for x in range(int(w * 0.68), int(w * 0.98)):
                if _is_strong_graphic_pixel(*px[x, y], bg_rgb):
                    right_badge_left_col = min(right_badge_left_col, x)
                    break

    # Convert pixel rows to clean bottom clearance inches (with breathing margin above wave crest)
    if full_top_row < h:
        wave_height_in = slide_h_in * (1.0 - full_top_row / float(h))
        content_bottom_in = round(min(1.85, max(0.65, wave_height_in + 0.12)), 2)
    else:
        content_bottom_in = 0.55

    if right_badge_left_col < w:
        badge_w_in = slide_w_in * (1.0 - right_badge_left_col / float(w)) + 0.30
        citation_right_reserve_in = round(min(3.40, max(1.20, badge_w_in)), 2)
    else:
        citation_right_reserve_in = 1.00

    # Sample lower-left corner footer surface to choose WCAG-AA page number color (prefer brand accent when >= 5.0:1)
    ll_samples = [px[x, y] for y in range(int(h * 0.91), int(h * 0.96)) for x in range(int(w * 0.04), int(w * 0.12))]
    ll_rgb = Counter(ll_samples).most_common(1)[0][0]
    ll_hex = _rgb_to_hex(ll_rgb)
    brand_acc = palette.get("accent", "#075289")
    if _contrast_ratio(brand_acc, ll_hex) >= 5.0:
        best_page_clr = brand_acc
    else:
        best_page_clr = max(["#25282A", "#FFFFFF", "#5B6068"], key=lambda c: _contrast_ratio(c, ll_hex))

    has_heavy_footer = full_top_row < int(h * 0.92)
    return {
        "content_bottom_in": content_bottom_in,
        "citation_right_reserve_in": citation_right_reserve_in,
        "hide_auto_footer": has_heavy_footer,
        "page_num_color": best_page_clr,
        "page_num_y_in": round(slide_h_in - 0.52, 2),
        "page_num_align": "left" if right_badge_left_col < w else "right",
    }


def _measure_cover_text_x(im: Image.Image, slide_w_in: float) -> float:
    """Detect left decorative graphic width on a Cover background to return safe left text start."""
    w, h = 320, 180
    small = im.convert("RGB").resize((w, h), Image.Resampling.BILINEAR)
    px = small.load()
    # Background reference from center-right upper sky
    bg_samples = [px[x, y] for y in range(int(h * 0.22), int(h * 0.55)) for x in range(int(w * 0.36), int(w * 0.65))]
    bg_rgb = Counter(bg_samples).most_common(1)[0][0]

    left_graphic_end = 0
    for x in range(0, int(w * 0.42)):
        strong = sum(1 for y in range(int(h * 0.22), int(h * 0.78)) if _is_strong_graphic_pixel(*px[x, y], bg_rgb))
        if strong >= int(h * 0.07):
            left_graphic_end = x

    if left_graphic_end > int(w * 0.08):
        return round(min(5.20, max(1.00, slide_w_in * (left_graphic_end / float(w)) + 1.15)), 2)
    return 0.85


def _measure_divider_text_w(im: Image.Image, slide_w_in: float) -> float:
    """Detect right-side decorative graphics on a Divider/Closing background to bound left text width."""
    w, h = 320, 180
    small = im.convert("RGB").resize((w, h), Image.Resampling.BILINEAR)
    px = small.load()
    bg_samples = [px[x, y] for y in range(int(h * 0.25), int(h * 0.70)) for x in range(int(w * 0.08), int(w * 0.45))]
    bg_rgb = Counter(bg_samples).most_common(1)[0][0]

    right_graphic_start = w
    for x in range(int(w * 0.55), w):
        strong = sum(1 for y in range(int(h * 0.15), int(h * 0.85)) if _is_strong_graphic_pixel(*px[x, y], bg_rgb))
        if strong >= int(h * 0.06):
            right_graphic_start = x
            break

    if right_graphic_start < int(w * 0.92):
        safe_right_in = slide_w_in * (right_graphic_start / float(w)) - 1.25
        return round(min(11.4, max(5.8, safe_right_in - 0.85)), 2)
    return round(slide_w_in - 1.70, 2)


# ---------------------------------------------------------------------------
# Branch 1: .pptx / .potx Extraction
# ---------------------------------------------------------------------------

def _convert_potx_to_pptx(potx_path: Path, out_dir: Path) -> Path:
    """Convert .potx PowerPoint template to .pptx by updating presentationml main content-type."""
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / f"{potx_path.stem}_master.pptx"
    with zipfile.ZipFile(potx_path, "r") as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8", errors="ignore")
                text = text.replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    return target


def _parse_pptx_theme(prs) -> tuple[dict[str, str], dict[str, str]]:
    """Read theme1.xml colors and font scheme from a python-pptx Presentation."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml.ns import qn

    theme_colors: dict[str, str] = {}
    font_hints: dict[str, str] = {}

    theme_part = None
    for rel in prs.slide_master.part.rels.values():
        if rel.reltype == RT.THEME:
            theme_part = rel.target_part
            break
    if theme_part is None:
        return theme_colors, font_hints

    root = etree.fromstring(theme_part.blob)
    clr_scheme = root.find(f".//{qn('a:clrScheme')}")
    if clr_scheme is not None:
        for slot in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
            el = clr_scheme.find(qn(f"a:{slot}"))
            if el is None:
                continue
            srgb = el.find(qn("a:srgbClr"))
            if srgb is not None and srgb.get("val"):
                theme_colors[slot] = f"#{srgb.get('val').upper()}"
                continue
            sys_clr = el.find(qn("a:sysClr"))
            if sys_clr is not None and sys_clr.get("lastClr"):
                theme_colors[slot] = f"#{sys_clr.get('lastClr').upper()}"

    font_scheme = root.find(f".//{qn('a:fontScheme')}")
    if font_scheme is not None:
        for key_prefix, tag in (("major", "a:majorFont"), ("minor", "a:minorFont")):
            blk = font_scheme.find(qn(tag))
            if blk is None:
                continue
            lat = blk.find(qn("a:latin"))
            if lat is not None and lat.get("typeface"):
                font_hints[f"{key_prefix}_latin"] = lat.get("typeface")
            ea = blk.find(qn("a:ea"))
            if ea is not None and ea.get("typeface"):
                font_hints[f"{key_prefix}_ea"] = ea.get("typeface")
            else:
                for fnt in blk.findall(qn("a:font")):
                    if fnt.get("script") == "Jpan" and fnt.get("typeface"):
                        font_hints[f"{key_prefix}_ea"] = fnt.get("typeface")
                        break

    return theme_colors, font_hints


def _layout_bg_is_dark(layout, master) -> bool:
    """Check whether a SlideLayout or its SlideMaster has a dark solid background."""
    for target in (layout, master):
        try:
            fill = target.background.fill
            if fill.type == 1 and fill.fore_color is not None and fill.fore_color.rgb is not None:
                return _rel_luminance(f"#{fill.fore_color.rgb}") < 0.35
        except Exception:
            pass
    return False


def _classify_pptx_layout_role(name: str, ph_types: set[str], is_dark: bool, idx: int) -> str:
    n = name.lower()
    if any(k in n for k in ("closing", "end", "thank", "裏表紙", "最終", "終了")):
        return "closing"
    if any(k in n for k in ("cover", "title slide", "タイトル スライド", "表紙")) or (
        "CENTER_TITLE" in ph_types and "SUBTITLE" in ph_types
    ):
        return "cover"
    if any(k in n for k in ("section", "divider", "chapter", "セクション", "中扉", "区切り")):
        return "section_divider"
    if any(k in n for k in ("two content", "comparison", "2つのコンテンツ", "比較")):
        return "two_col"
    if any(k in n for k in ("title only", "タイトルのみ")):
        return "title_only"
    if any(k in n for k in ("blank", "白紙")) or not ph_types:
        return "blank"
    if "TITLE" in ph_types and ("BODY" in ph_types or "OBJECT" in ph_types):
        return "content"
    if idx == 0 and is_dark:
        return "cover"
    return "content"


def _compute_pptx_layout_safe_rect(layout, master, slide_w_in: float, slide_h_in: float) -> tuple[list[float], str | None]:
    """Estimate safe content rect (x, y, w, h) in inches and optional bottom master bar hex color."""
    top_edge = 0.36
    bottom_edge = slide_h_in - 0.50
    left_edge = 0.60
    right_edge = slide_w_in - 0.60
    footer_bar_hex: str | None = None

    for container in (master, layout):
        for sh in container.shapes:
            if sh.is_placeholder:
                continue
            l = sh.left / EMU_PER_INCH
            t = sh.top / EMU_PER_INCH
            w = sh.width / EMU_PER_INCH
            h = sh.height / EMU_PER_INCH
            b = t + h
            # Skip full-bleed background shapes
            if w > slide_w_in * 0.85 and h > slide_h_in * 0.85:
                continue
            # Detect bottom decorative bar/wave
            if t > slide_h_in * 0.72 and w > slide_w_in * 0.35 and h < slide_h_in * 0.30:
                bottom_edge = min(bottom_edge, max(slide_h_in * 0.68, t - 0.14))
                if b >= slide_h_in - 0.35 and h >= 0.25:
                    try:
                        if sh.fill.type == 1 and sh.fill.fore_color and sh.fill.fore_color.rgb:
                            footer_bar_hex = f"#{sh.fill.fore_color.rgb}"
                    except Exception:
                        pass
            # Detect top decorative banner
            elif b < slide_h_in * 0.22 and w > slide_w_in * 0.35 and h < slide_h_in * 0.20:
                top_edge = max(top_edge, min(1.40, b + 0.14))

    return [
        round(left_edge, 2),
        round(top_edge, 2),
        round(max(4.0, right_edge - left_edge), 2),
        round(max(2.5, bottom_edge - top_edge), 2),
    ], footer_bar_hex


def _full_slide_picture(slide_xml: bytes, slide_w: int, slide_h: int) -> tuple[str, bool] | None:
    """(relationship id, nothing else on the slide) of a picture that covers the whole slide and lies at the back, or None.

    Design tools such as Canva export the background as a normal shape (picture, or freeform filled with a
    picture, often inside a group) instead of <p:bg>. Only the backmost shape counts, and it must cover at least 95%.
    """
    from lxml import etree

    ns = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    root = etree.fromstring(slide_xml, etree.XMLParser(resolve_entities=False, no_network=True))
    shapes = root.xpath("p:cSld/p:spTree/*[self::p:pic or self::p:sp or self::p:grpSp]", namespaces=ns)
    if not shapes:
        return None
    back = shapes[0]
    size = back.xpath("(p:spPr|p:grpSpPr)/a:xfrm/a:ext", namespaces=ns)
    if not size or int(size[0].get("cx", 0)) < 0.95 * slide_w or int(size[0].get("cy", 0)) < 0.95 * slide_h:
        return None
    start = back.xpath("(p:spPr|p:grpSpPr)/a:xfrm/a:off", namespaces=ns)
    if start and (abs(int(start[0].get("x", 0))) > 0.05 * slide_w or abs(int(start[0].get("y", 0))) > 0.05 * slide_h):
        return None
    if back.xpath(".//a:t[normalize-space()]", namespaces=ns):
        return None  # a group that also holds text is content, not a background
    found = back.xpath(".//a:blip/@r:embed", namespaces=ns)
    return (str(found[0]), len(shapes) == 1) if len(found) == 1 else None


def _extract_pptx_slide_backgrounds(working_pptx: Path, out_dir: Path) -> tuple[dict[str, str], list[Image.Image]]:
    """Extract per-slide background images: <p:bg><p:bgPr><a:blipFill>, or a picture that covers the whole slide."""
    backgrounds: dict[str, str] = {}
    sample_images: list[Image.Image] = []
    slide_bg_members: list[tuple[int, str]] = []
    as_shape: dict[int, bool] = {}  # slides whose background is a normal shape: True when the slide has nothing else
    import re as _re
    import posixpath

    with zipfile.ZipFile(working_pptx, "r") as z:
        names = set(z.namelist())
        slide_files = sorted(
            (n for n in names if _re.fullmatch(r"ppt/slides/slide(\d+)\.xml", n)),
            key=lambda n: int(_re.search(r"slide(\d+)\.xml$", n).group(1)),
        )
        m_size = _re.search(r"<p:sldSz[^>]*>", z.read("ppt/presentation.xml").decode("utf-8", "ignore"))
        slide_w, slide_h = (
            int(_re.search(rf'\b{side}="(\d+)"', m_size.group(0)).group(1)) if m_size else 0 for side in ("cx", "cy")
        )
        for sfile in slide_files:
            s_num = int(_re.search(r"slide(\d+)\.xml$", sfile).group(1))
            s_xml = z.read(sfile).decode("utf-8", "ignore")
            m_rid = _re.search(r"<p:bg>.*?r:embed=\"([^\"]+)\".*?</p:bg>", s_xml, _re.S)
            rid = m_rid.group(1) if m_rid else None
            if not rid and slide_w:
                shape_bg = _full_slide_picture(z.read(sfile), slide_w, slide_h)
                if shape_bg:
                    rid, as_shape[s_num] = shape_bg
            if not rid:
                continue
            rel_file = f"ppt/slides/_rels/slide{s_num}.xml.rels"
            if rel_file not in names:
                continue
            r_xml = z.read(rel_file).decode("utf-8", "ignore")
            m_tgt = _re.search(rf'Id="{_re.escape(rid)}"[^>]*Target="([^"]+)"', r_xml)
            if not m_tgt:
                m_tgt = _re.search(rf'Target="([^"]+)"[^>]*Id="{_re.escape(rid)}"', r_xml)
            if not m_tgt:
                continue
            resolved = posixpath.normpath(posixpath.join("ppt/slides", m_tgt.group(1)))
            if resolved in names:
                slide_bg_members.append((s_num, resolved))

        # A scanned deck has one picture per slide with the words inside it: that is content, not a background.
        uses = Counter(member for _, member in slide_bg_members)
        slide_bg_members = [(n, m) for n, m in slide_bg_members if not (as_shape.get(n) and max(uses.values()) < 2)]
        if not slide_bg_members:
            return backgrounds, sample_images

        by_idx = dict(slide_bg_members)
        all_nums = [int(_re.search(r"slide(\d+)\.xml$", n).group(1)) for n in slide_files]
        first_num, last_num = all_nums[0], all_nums[-1]
        middle_targets = [m for idx, m in slide_bg_members if idx not in (first_num, last_num)]
        if not middle_targets:
            middle_targets = [m for _, m in slide_bg_members]

        role_members: dict[str, str] = {}
        if first_num in by_idx:
            role_members["cover"] = by_idx[first_num]
        usual, times = Counter(middle_targets).most_common(1)[0]
        # Different full-size photos on the middle slides are content too: none of them is the background of all slides.
        if times >= 2 or len(set(middle_targets)) == 1 or not all(n in as_shape for n, m in slide_bg_members if m == usual):
            role_members["content"] = usual
        if last_num in by_idx and last_num != first_num:
            role_members["closing"] = by_idx[last_num]
        # A picture used on several middle slides, but not the usual one, opens the parts of the talk. It has its own role,
        # because a layout may expect the "divider" picture (from a PDF) to be dark.
        others = Counter(m for m in middle_targets if m not in (role_members.get("content"), role_members.get("cover")))
        if others and others.most_common(1)[0][1] >= 2:
            role_members["section"] = others.most_common(1)[0][0]

        out_dir.mkdir(parents=True, exist_ok=True)
        saved_by_member: dict[str, Path] = {}
        for role, member in role_members.items():
            ext = Path(member).suffix.lower() or ".png"
            if ext not in (".png", ".jpg", ".jpeg", ".webp", ".bmp"):
                continue
            if member in saved_by_member:
                backgrounds[role] = str(saved_by_member[member])
                continue
            out_file = out_dir / f"bg_{role}{ext}"
            out_file.write_bytes(z.read(member))
            saved_by_member[member] = out_file
            backgrounds[role] = str(out_file)
            if role in ("content", "cover"):
                try:
                    with Image.open(out_file) as im:
                        sample_images.append(im.convert("RGB").copy())
                except Exception:
                    pass
    return backgrounds, sample_images


def _extract_pptx(input_path: Path, mode: str, out_dir: Path) -> dict[str, Any]:
    from pptx import Presentation

    warnings: list[str] = []
    out_dir.mkdir(parents=True, exist_ok=True)
    source_type = input_path.suffix.lower().lstrip(".")

    working_pptx = _convert_potx_to_pptx(input_path, out_dir) if source_type == "potx" else input_path
    prs = Presentation(str(working_pptx))

    slide_w_in = round(prs.slide_width / EMU_PER_INCH, 3)
    slide_h_in = round(prs.slide_height / EMU_PER_INCH, 3)
    aspect = "16:9" if abs((slide_w_in / max(0.1, slide_h_in)) - (16.0 / 9.0)) < 0.15 else "4:3"

    theme_colors, font_hints = _parse_pptx_theme(prs)

    # Derive brand palette from theme1.xml (or fallback to inspecting embedded images on slides)
    palette_override: dict[str, str] = {}
    acc1 = theme_colors.get("accent1")
    dk2 = theme_colors.get("dk2")
    acc2 = theme_colors.get("accent2")

    chosen_primary = None
    if acc1 and acc1 not in OFFICE_DEFAULT_ACCENTS:
        chosen_primary = acc1
    elif dk2 and dk2 not in OFFICE_DEFAULT_ACCENTS and _rel_luminance(dk2) < 0.55:
        chosen_primary = dk2

    if chosen_primary:
        accent_aa = _ensure_aa_on_white(chosen_primary, min_ratio=4.5)
        palette_override = {
            "accent": accent_aa,
            "accent_graphic": chosen_primary,
            "dark_primary": _blend_hex("#071526", accent_aa, 0.70),
        }
        if acc2 and acc2 not in OFFICE_DEFAULT_ACCENTS:
            if _hue_distance(_hex_to_rgb(acc2), _hex_to_rgb(chosen_primary)) >= 0.12 and _contrast_ratio(acc2, accent_aa) >= 3.0:
                palette_override["accent_secondary"] = acc2
    else:
        # Fallback: sample colors from pictures embedded inside master/slides (e.g. Canva-exported PPTX)
        sampled_imgs: list[Image.Image] = []
        for container in [prs.slide_master, *list(prs.slide_layouts)[:4], *list(prs.slides)[:4]]:
            for sh in container.shapes:
                if sh.shape_type == 13:  # PICTURE
                    try:
                        from io import BytesIO
                        sampled_imgs.append(Image.open(BytesIO(sh.image.blob)))
                    except Exception:
                        pass
        if sampled_imgs:
            palette_override = _sample_brand_palette(sampled_imgs)
            warnings.append("theme1.xml used default Office colors -> sampled brand palette from embedded template visuals")
        elif acc1:
            accent_aa = _ensure_aa_on_white(acc1, min_ratio=4.5)
            palette_override = {
                "accent": accent_aa,
                "accent_graphic": acc1,
                "dark_primary": _blend_hex("#071526", accent_aa, 0.70),
            }

    # Inspect and classify all slide layouts on the Slide Master
    layouts_summary: list[dict[str, Any]] = []
    role_candidates: dict[str, list[int]] = {}
    detected_footer_bar_hex: str | None = None
    for idx, lay in enumerate(prs.slide_layouts):
        ph_types = {str(ph.placeholder_format.type).split("(")[0].strip() for ph in lay.placeholders}
        is_dark = _layout_bg_is_dark(lay, prs.slide_master)
        role = _classify_pptx_layout_role(lay.name or f"Layout {idx}", ph_types, is_dark, idx)
        safe_rect, f_hex = _compute_pptx_layout_safe_rect(lay, prs.slide_master, slide_w_in, slide_h_in)
        if f_hex and not detected_footer_bar_hex:
            detected_footer_bar_hex = f_hex
        layouts_summary.append({
            "index": idx,
            "name": lay.name or f"Layout {idx}",
            "role": role,
            "is_dark": is_dark,
            "placeholders": sorted(ph_types),
            "safe_rect_in": safe_rect,
        })
        role_candidates.setdefault(role, []).append(idx)

    # Resolve best layout index per semantic role (prefer Blank/Title-Only for clean anti-slop body rendering)
    blank_idx = (role_candidates.get("blank") or role_candidates.get("title_only") or [len(prs.slide_layouts) - 1])[0]
    cover_idx = (role_candidates.get("cover") or [0])[0]
    divider_idx = (role_candidates.get("section_divider") or role_candidates.get("cover") or [blank_idx])[0]
    closing_idx = (role_candidates.get("closing") or role_candidates.get("section_divider") or [blank_idx])[0]
    content_idx = (role_candidates.get("blank") or role_candidates.get("title_only") or role_candidates.get("content") or [blank_idx])[0]

    layout_map = {
        "cover": cover_idx,
        "section_divider": divider_idx,
        "content": content_idx,
        "two_col": (role_candidates.get("two_col") or [content_idx])[0],
        "blank": blank_idx,
        "closing": closing_idx,
    }

    content_rect = layouts_summary[content_idx]["safe_rect_in"] if content_idx < len(layouts_summary) else [0.60, 0.36, slide_w_in - 1.2, slide_h_in - 0.9]
    content_bottom_in = round(max(0.45, slide_h_in - (content_rect[1] + content_rect[3])), 2)

    # Check whether the template master has non-placeholder visual elements (footer/logo/wave)
    master_has_chrome = any(not sh.is_placeholder for sh in prs.slide_master.shapes) or any(
        not sh.is_placeholder for sh in prs.slide_layouts[content_idx].shapes
    )

    cover_is_dark = bool(layouts_summary[cover_idx]["is_dark"])
    divider_is_dark = bool(layouts_summary[divider_idx]["is_dark"])
    closing_is_dark = bool(layouts_summary[closing_idx]["is_dark"])

    backgrounds: dict[str, str] = {}
    if mode in ("exact", "hybrid"):
        backgrounds, bg_sample_imgs = _extract_pptx_slide_backgrounds(working_pptx, out_dir)
        if backgrounds:
            master_has_chrome = True
            for role_key in ("cover", "closing"):
                bp = backgrounds.get(role_key)
                if bp and Path(bp).is_file():
                    try:
                        with Image.open(bp) as im:
                            # Average luminance of center region where title text sits
                            rgb = im.convert("RGB").resize((120, 68), Image.Resampling.BILINEAR)
                            crop = rgb.crop((18, 14, 102, 54))
                            px = list(_iter_rgb(crop))
                            mean_luma = sum((0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 for r, g, b in px) / max(1, len(px))
                            if role_key == "cover":
                                cover_is_dark = mean_luma < 0.35
                            else:
                                closing_is_dark = mean_luma < 0.35
                    except Exception:
                        pass
            content_bg_path = backgrounds.get("content")
            if content_bg_path and Path(content_bg_path).is_file():
                try:
                    with Image.open(content_bg_path) as im:
                        rgb = im.convert("RGB").resize((120, 68), Image.Resampling.BILINEAR)
                        px_rows = []
                        for ry in range(68):
                            row = [rgb.getpixel((rx, ry)) for rx in range(120)]
                            px_rows.append(
                                [(0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 < 0.75 for r, g, b in row]
                            )
                        mid_dark = sum(sum(px_rows[ry]) / 120.0 for ry in range(17, 42)) / 25.0
                        if mid_dark < 0.15:
                            # Scan upward inside bottom ~25% of slide to clear heavy decorative wave/footer badges
                            chrome_top_row = None
                            for ry in range(67, 50, -1):
                                flags = px_rows[ry]
                                all_dark = sum(flags) / 120.0
                                max_q_dark = max(sum(flags[q * 30:(q + 1) * 30]) / 30.0 for q in range(4))
                                if all_dark >= 0.20 or max_q_dark >= 0.55:
                                    chrome_top_row = ry
                                else:
                                    break
                            if chrome_top_row is not None:
                                detected_bottom_in = round(min(1.60, (68 - chrome_top_row) / 68.0 * slide_h_in + 0.05), 2)
                                if detected_bottom_in > content_bottom_in:
                                    content_bottom_in = detected_bottom_in
                                    max_safe_bottom = round(slide_h_in - content_bottom_in, 2)
                                    if content_rect[1] + content_rect[3] > max_safe_bottom:
                                        content_rect = [
                                            content_rect[0],
                                            content_rect[1],
                                            content_rect[2],
                                            round(max(3.5, max_safe_bottom - content_rect[1]), 2),
                                        ]
                except Exception:
                    pass
            if bg_sample_imgs:
                sampled_pal = _sample_brand_palette(bg_sample_imgs)
                if sampled_pal:
                    # Prefer real artwork colors over untouched/generic dark-blue Office theme defaults
                    cur_acc = str(palette_override.get("accent") or "").upper()
                    if not cur_acc or cur_acc in OFFICE_DEFAULT_ACCENTS or cur_acc in {"#1F497D", "#0E2540"}:
                        palette_override.update(sampled_pal)
            warnings.append(
                f"Extracted {len(backgrounds)} per-slide background image(s): {sorted(backgrounds.keys())}"
            )

    page_num_color = "#5B6068"
    if detected_footer_bar_hex:
        page_num_color = "#FFFFFF" if _contrast_ratio("#FFFFFF", detected_footer_bar_hex) >= _contrast_ratio("#25282A", detected_footer_bar_hex) else "#25282A"

    profile: dict[str, Any] = {
        "schema_version": "1.0",
        "source_path": str(input_path),
        "source_type": source_type,
        "requested_mode": mode,
        "effective_mode": mode,
        "warnings": warnings,
        "aspect_ratio": aspect,
        "slide_size_in": [slide_w_in, slide_h_in],
        "palette_override": palette_override,
        "font_hints": font_hints,
        "pptx_layout_map": layout_map,
        "pptx_layouts_summary": layouts_summary,
        "safe_zones": {
            "cover": layouts_summary[cover_idx]["safe_rect_in"],
            "divider": layouts_summary[divider_idx]["safe_rect_in"],
            "content": content_rect,
            "closing": layouts_summary[closing_idx]["safe_rect_in"],
        },
        "master_has_chrome": master_has_chrome,
        "backgrounds": backgrounds,
        "content_bottom_in": content_bottom_in,
        "page_num_color": page_num_color,
        "cover_is_dark": cover_is_dark,
        "divider_is_dark": divider_is_dark,
        "closing_is_dark": closing_is_dark,
    }

    if mode in ("exact", "hybrid"):
        profile["template_pptx"] = str(working_pptx)
    else:
        profile["template_pptx"] = None

    return profile


# ---------------------------------------------------------------------------
# Branch 2: .pdf Master Background & Token Extraction (via PyMuPDF / fitz)
# ---------------------------------------------------------------------------

def _extract_pdf(input_path: Path, mode: str, out_dir: Path) -> dict[str, Any]:
    try:
        import fitz  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "PyMuPDF (pymupdf / fitz) is required to extract templates from .pdf files. "
            "Install with: pip install pymupdf"
        ) from exc

    warnings: list[str] = []
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(input_path))
    n_pages = len(doc)
    if n_pages == 0:
        raise RuntimeError(f"PDF has 0 pages: {input_path}")

    r0 = doc[0].rect
    w_pt, h_pt = float(r0.width), float(r0.height)
    ratio = w_pt / max(1.0, h_pt)
    aspect = "16:9" if abs(ratio - (16.0 / 9.0)) < 0.15 else "4:3"
    slide_w_in, slide_h_in = (13.333, 7.5) if aspect == "16:9" else (10.0, 7.5)

    # Pass 1: inspect extractable text & full-bleed background images across all pages
    page_records: list[dict[str, Any]] = []
    bg_hash_counts: Counter[str] = Counter()
    bg_blob_map: dict[str, tuple[bytes, str, Image.Image, float]] = {}  # hash -> (bytes, ext, PIL, luma)
    pages_with_text = 0

    for pno, page in enumerate(doc):
        txt = (page.get_text("text") or "").strip()
        if len(txt) >= 4:
            pages_with_text += 1
        page_area = max(1.0, float(page.rect.width * page.rect.height))

        # Find full-bleed background image (>= 78% page area)
        best_bg_hash: str | None = None
        best_coverage = 0.0
        for im_info in page.get_images(full=True):
            xref = im_info[0]
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            max_cov = 0.0
            for rc in rects:
                cov = (abs(rc.width) * abs(rc.height)) / page_area
                max_cov = max(max_cov, cov)
            if max_cov >= 0.78 and max_cov > best_coverage:
                base = doc.extract_image(xref)
                raw = base["image"]
                ext = base["ext"]
                h_dig = hashlib.sha1(raw).hexdigest()[:12]
                if h_dig not in bg_blob_map:
                    from io import BytesIO
                    pil_im = Image.open(BytesIO(raw)).convert("RGB")
                    tiny = pil_im.resize((40, 22), Image.Resampling.BILINEAR)
                    luma = sum(0.299 * r + 0.587 * g + 0.114 * b for r, g, b in _iter_rgb(tiny)) / (40 * 22 * 255.0)
                    bg_blob_map[h_dig] = (raw, ext, pil_im, luma)
                best_bg_hash = h_dig
                best_coverage = max_cov

        if best_bg_hash:
            bg_hash_counts[best_bg_hash] += 1
        page_records.append({
            "page": pno + 1,
            "text_len": len(txt),
            "bg_hash": best_bg_hash,
            "bg_luma": bg_blob_map[best_bg_hash][3] if best_bg_hash else None,
        })

    # Detect flattened raster PDFs (zero real text vectors -> background images contain baked text!)
    is_flattened = pages_with_text == 0
    effective_mode = mode
    if is_flattened and mode in ("exact", "hybrid"):
        effective_mode = "tokens_only"
        warnings.append(
            "PDF has no extractable text layer (appears flattened/rasterized) -> "
            "downgraded effective_mode to 'tokens_only' to avoid reusing baked text backgrounds."
        )

    # Sample brand palette evenly across the entire PDF (up to 12 representative pages)
    if n_pages <= 12:
        sample_pages = list(range(n_pages))
    else:
        sample_pages = sorted({int(round(i * (n_pages - 1) / 11.0)) for i in range(12)})
    rendered_samples: list[Image.Image] = []
    for sp in sample_pages:
        pix = doc[sp].get_pixmap(dpi=72)
        rendered_samples.append(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))
    palette_override = _sample_brand_palette(rendered_samples)

    # Assign semantic roles to clean extracted background streams
    cover_hash: str | None = None
    content_hash: str | None = None
    divider_hash: str | None = None
    closing_hash: str | None = None

    if not is_flattened and bg_blob_map:
        # Cover = page 1 full-bleed background only if page 1 has real overlay text above it
        if page_records[0]["bg_hash"] and page_records[0]["text_len"] >= 6:
            cover_hash = page_records[0]["bg_hash"]

        # Content = most frequent light background across pages 2..N (must repeat >=2 pages when n>=4)
        light_counts = Counter(
            r["bg_hash"] for r in page_records[1:]
            if r["bg_hash"] and (r["bg_luma"] or 0.0) >= 0.70
        )
        if light_counts:
            cand_c, cand_c_cnt = light_counts.most_common(1)[0]
            if n_pages < 4 or cand_c_cnt >= 2:
                # Verify raw image opacity matches actual rendered PDF page brightness (detect faded watermarks!)
                sample_pno = next(r["page"] - 1 for r in page_records[1:] if r["bg_hash"] == cand_c)
                r_pix = doc[sample_pno].get_pixmap(dpi=48)
                r_im = Image.frombytes("RGB", [r_pix.width, r_pix.height], r_pix.samples).resize((40, 22), Image.Resampling.BILINEAR)
                rendered_luma = sum(0.299 * r + 0.587 * g + 0.114 * b for r, g, b in _iter_rgb(r_im)) / (40 * 22 * 255.0)
                raw_luma = bg_blob_map[cand_c][3]
                if rendered_luma - raw_luma > 0.08:
                    # PDF applied low graphics-state opacity to a dark graphic -> skip opaque raw bitmap to keep clean canvas
                    warnings.append(
                        f"Content background stream had PDF alpha fade (raw_luma={raw_luma:.2f} vs rendered={rendered_luma:.2f}) -> "
                        "skipped opaque raw watermark to preserve clean white canvas."
                    )
                else:
                    content_hash = cand_c
            else:
                warnings.append("No repeated content master background found in PDF -> skipped content background.")

        # Divider = dark background reused on >=2 pages (never grab a one-off infographic page!)
        dark_counts = Counter(
            r["bg_hash"] for r in page_records[1:]
            if r["bg_hash"] and (r["bg_luma"] or 1.0) < 0.55 and r["bg_hash"] != cover_hash
        )
        if dark_counts:
            cand_d, cand_d_cnt = dark_counts.most_common(1)[0]
            if n_pages <= 5 or cand_d_cnt >= 2:
                divider_hash = cand_d

        # Closing = last page background only if reused divider OR last page has clean overlay text
        last_rec = page_records[-1]
        last_bg = last_rec["bg_hash"]
        if last_bg and last_bg == divider_hash:
            closing_hash = last_bg
        elif last_bg and last_bg != content_hash and last_rec["text_len"] >= 10:
            closing_hash = last_bg
        elif divider_hash:
            closing_hash = divider_hash

    backgrounds: dict[str, Any] = {}
    safe_zones: dict[str, list[float]] = {
        "cover": [0.85, 1.50, round(slide_w_in - 1.70, 2), round(slide_h_in - 2.60, 2)],
        "divider": [0.85, 2.00, round(slide_w_in - 1.70, 2), 3.60],
        "content": [0.60, 0.36, round(slide_w_in - 1.20, 2), round(slide_h_in - 0.90, 2)],
        "closing": [0.85, 2.00, round(slide_w_in - 1.70, 2), 3.60],
    }

    if effective_mode in ("exact", "hybrid") and any((cover_hash, divider_hash, content_hash, closing_hash)):
        saved_paths: dict[str, str] = {}
        for role_key, h_dig in (
            ("cover", cover_hash),
            ("divider", divider_hash),
            ("content", content_hash),
            ("closing", closing_hash),
        ):
            if not h_dig:
                continue
            raw, ext, pil_im, _ = bg_blob_map[h_dig]
            out_file = out_dir / f"{input_path.stem}_{role_key}_bg.{ext}"
            out_file.write_bytes(raw)
            saved_paths[role_key] = str(out_file)
            backgrounds[role_key] = str(out_file)

        if content_hash:
            c_im = bg_blob_map[content_hash][2]
            clearance = _measure_content_bg_clearance(c_im, slide_w_in, slide_h_in, palette_override)
            backgrounds.update(clearance)
            safe_zones["content"] = [
                0.60,
                0.36,
                round(slide_w_in - 1.20, 2),
                round(slide_h_in - 0.36 - clearance["content_bottom_in"], 2),
            ]

        if cover_hash:
            cov_x = _measure_cover_text_x(bg_blob_map[cover_hash][2], slide_w_in)
            backgrounds["cover_text_x_in"] = cov_x
            safe_zones["cover"] = [cov_x, 1.65, round(slide_w_in - cov_x - 0.65, 2), 4.00]

        div_for_measure = divider_hash or closing_hash
        if div_for_measure:
            div_w = _measure_divider_text_w(bg_blob_map[div_for_measure][2], slide_w_in)
            backgrounds["divider_text_w_in"] = div_w
            safe_zones["divider"] = [0.85, 2.00, div_w, 3.60]
            safe_zones["closing"] = [0.85, 2.00, div_w, 3.60]
    cover_image_path: str | None = None
    logo_path: str | None = None
    if effective_mode in ("exact", "hybrid") and not is_flattened:
        # Composite/multi-image PDF cover (no single >=78% full-bleed BG): extract hero cover photo + brand logo
        p0 = doc[0]
        p0_w, p0_h = max(1.0, float(p0.rect.width)), max(1.0, float(p0.rect.height))
        p0_area = p0_w * p0_h
        best_hero: tuple[float, int] | None = None
        best_logo: tuple[float, int] | None = None
        for im_info in p0.get_images(full=True):
            xref, _, px_w, px_h = im_info[0], im_info[1], int(im_info[2] or 0), int(im_info[3] or 0)
            try:
                rects = p0.get_image_rects(xref)
            except Exception:
                rects = []
            for rc in rects:
                rw, rh = abs(float(rc.width)), abs(float(rc.height))
                cov = (rw * rh) / p0_area
                aspect_im = rw / max(1.0, rh)
                if not cover_hash and px_w >= 600 and px_h >= 350 and 0.12 <= cov < 0.78 and 0.55 <= aspect_im <= 2.4:
                    score = cov * (px_w * px_h / 1_000_000.0)
                    if best_hero is None or score > best_hero[0]:
                        best_hero = (score, xref)
                in_chrome_y = (rc.y0 <= p0_h * 0.16) or (rc.y1 >= p0_h * 0.82)
                if in_chrome_y and 0.005 <= cov <= 0.12 and aspect_im >= 2.2 and px_w >= 200:
                    logo_score = px_w * (1.5 if rc.y0 <= p0_h * 0.16 else 1.0)
                    if best_logo is None or logo_score > best_logo[0]:
                        best_logo = (logo_score, xref)

        if best_hero is not None:
            base = doc.extract_image(best_hero[1])
            hp = out_dir / f"cover_hero.{base['ext']}"
            hp.write_bytes(base["image"])
            try:
                cover_image_path = hp.resolve().relative_to(Path.cwd().resolve()).as_posix()
            except ValueError:
                cover_image_path = str(hp)
        if best_logo is not None:
            base = doc.extract_image(best_logo[1])
            lp = out_dir / f"brand_logo.{base['ext']}"
            lp.write_bytes(base["image"])
            try:
                logo_path = lp.resolve().relative_to(Path.cwd().resolve()).as_posix()
            except ValueError:
                logo_path = str(lp)

    if effective_mode in ("exact", "hybrid") and not backgrounds and not cover_image_path and not logo_path:
        effective_mode = "tokens_only"
        warnings.append("PDF contained no clean full-bleed background streams -> fell back to 'tokens_only' (palette tokens only).")

    return {
        "schema_version": "1.0",
        "source_path": str(input_path),
        "source_type": "pdf",
        "requested_mode": mode,
        "effective_mode": effective_mode,
        "page_count": n_pages,
        "is_flattened_pdf": is_flattened,
        "warnings": warnings,
        "aspect_ratio": aspect,
        "slide_size_in": [slide_w_in, slide_h_in],
        "palette_override": palette_override,
        "font_hints": {},
        "template_pptx": None,
        "backgrounds": backgrounds if effective_mode in ("exact", "hybrid") else {},
        "cover_image": cover_image_path,
        "logo_path": logo_path,
        "safe_zones": safe_zones,
    }


# ---------------------------------------------------------------------------
# Branch 3: Raster Reference Image (.png / .jpg / .webp)
# ---------------------------------------------------------------------------

def _extract_image(input_path: Path, mode: str) -> dict[str, Any]:
    im = Image.open(input_path).convert("RGB")
    w, h = im.size
    ratio = w / max(1.0, h)
    aspect = "16:9" if abs(ratio - (16.0 / 9.0)) < 0.20 else "4:3"
    slide_w_in, slide_h_in = (13.333, 7.5) if aspect == "16:9" else (10.0, 7.5)

    tiny = im.resize((40, 22), Image.Resampling.BILINEAR)
    luma = sum(0.299 * r + 0.587 * g + 0.114 * b for r, g, b in _iter_rgb(tiny)) / (40 * 22 * 255.0)
    palette_override = _sample_brand_palette([im])

    warnings: list[str] = []
    if mode != "tokens_only":
        warnings.append(
            "Single raster reference image cannot supply multi-layout masters -> "
            "effective_mode set to 'tokens_only' (extracted brand palette & surface tone)."
        )

    return {
        "schema_version": "1.0",
        "source_path": str(input_path),
        "source_type": "image",
        "requested_mode": mode,
        "effective_mode": "tokens_only",
        "surface_mode_hint": "dark" if luma < 0.45 else "light",
        "warnings": warnings,
        "aspect_ratio": aspect,
        "slide_size_in": [slide_w_in, slide_h_in],
        "palette_override": palette_override,
        "font_hints": {},
        "template_pptx": None,
        "backgrounds": {},
        "safe_zones": {
            "cover": [0.85, 1.50, round(slide_w_in - 1.70, 2), round(slide_h_in - 2.60, 2)],
            "divider": [0.85, 2.00, round(slide_w_in - 1.70, 2), 3.60],
            "content": [0.60, 0.36, round(slide_w_in - 1.20, 2), round(slide_h_in - 0.90, 2)],
            "closing": [0.85, 2.00, round(slide_w_in - 1.70, 2), 3.60],
        },
    }


# ---------------------------------------------------------------------------
# Public Entrypoint & Spec Injection
# ---------------------------------------------------------------------------

def extract_template(
    input_path: str | Path,
    mode: str = "hybrid",
    out_dir: str | Path = ".anti-slop/template_assets",
) -> dict[str, Any]:
    if mode not in VALID_MODES:
        raise ValueError(f"Unsupported mode '{mode}'. Must be one of {VALID_MODES}")
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"Template source not found: {src}")

    ext = src.suffix.lower()
    assets_dir = Path(out_dir)
    if ext in (".pptx", ".potx"):
        return _extract_pptx(src, mode, assets_dir)
    if ext == ".pdf":
        return _extract_pdf(src, mode, assets_dir)
    if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp"):
        return _extract_image(src, mode)
    raise ValueError(f"Unsupported template file format '{ext}'. Supported: .pptx, .potx, .pdf, .png, .jpg, .webp")


def inject_profile_into_spec(spec: dict[str, Any], profile: dict[str, Any], profile_path: Path | None = None) -> dict[str, Any]:
    """Merge extracted template_profile cleanly into a slide_spec dict (user overrides win)."""
    merged = json.loads(json.dumps(spec))
    brand = dict(merged.get("brand") or {})

    brand["template_mode"] = profile.get("effective_mode", "hybrid")
    if profile_path is not None:
        brand["template_profile"] = str(profile_path)

    # Merge palette_override (user's explicit palette_override keys take precedence)
    ext_pal = dict(profile.get("palette_override") or {})
    user_pal = dict(brand.get("palette_override") or {})
    ext_pal.update(user_pal)
    if ext_pal:
        brand["palette_override"] = ext_pal

    # Attach template_pptx or extracted PDF backgrounds only for exact/hybrid modes
    if profile.get("effective_mode") in ("exact", "hybrid"):
        if profile.get("template_pptx") and not brand.get("template_pptx"):
            brand["template_pptx"] = profile["template_pptx"]
        if profile.get("backgrounds") and not brand.get("backgrounds"):
            brand["backgrounds"] = dict(profile["backgrounds"])
            if brand["backgrounds"].get("hide_auto_footer"):
                brand.setdefault("logo_position", "hidden")
        if profile.get("cover_image") and not brand.get("cover_image"):
            brand["cover_image"] = profile["cover_image"]
        if profile.get("logo_path") and not brand.get("logo_path"):
            brand["logo_path"] = profile["logo_path"]

    merged["brand"] = brand
    merged.setdefault("aspect_ratio", profile.get("aspect_ratio", "16:9"))
    return merged


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract slide template masters, backgrounds, colors & safe zones.")
    parser.add_argument("--input", required=True, help="Path to template file (.pptx, .potx, .pdf, .png, .jpg).")
    parser.add_argument("--mode", choices=VALID_MODES, default="hybrid", help="Template usage mode (default: hybrid).")
    parser.add_argument("--out-dir", default=".anti-slop/template_assets", help="Directory for extracted assets.")
    parser.add_argument("--out-profile", default=".anti-slop/template_profile.json", help="Output profile JSON path.")
    parser.add_argument("--inject-spec", default="", help="Optional existing slide_spec.json to merge template into.")
    parser.add_argument("--out-spec", default="", help="Output path for merged slide_spec.json (when --inject-spec set).")
    args = parser.parse_args()

    profile = extract_template(args.input, mode=args.mode, out_dir=args.out_dir)
    profile_path = Path(args.out_profile)
    profile_path.parent.mkdir(parents=True, exist_ok=True)
    profile_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.inject_spec:
        spec_in = Path(args.inject_spec)
        spec_data = json.loads(spec_in.read_text(encoding="utf-8"))
        merged = inject_profile_into_spec(spec_data, profile, profile_path=profile_path)
        out_spec = Path(args.out_spec or (profile_path.parent / f"{spec_in.stem}_with_template.json"))
        out_spec.parent.mkdir(parents=True, exist_ok=True)
        out_spec.write_text(json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
        profile["injected_spec_path"] = str(out_spec)

    print(json.dumps(profile, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
