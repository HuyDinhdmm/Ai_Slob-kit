"""In-place PPTX remediation with mandatory .bak backup and source-number preservation (Owner: M1 · S1-14).

Workflow (aligned with `skills/slide-slop/SKILL.md` FIX mode & `AGENTS.md`):
1. Run `check_slide_slop.check_slide_deck()` to capture findings & Slop Score (Before).
2. Create and SHA-256-verify a `.bak` backup in `.anti-slop/backup/` (or `--backup-dir`)
   BEFORE modifying any byte of the target `.pptx`.
3. Apply approved in-place fixes across `SLIDE-FACT-01` .. `SLIDE-OVER-08` while:
   - Preserving slide masters, themes, untouched shapes, and run formatting.
   - Preserving all verified source numbers (never fabricating numbers or fake sources).
   - Moving trimmed verbose copy into `notes_slide` so no original context is lost.
4. Re-scan with `check_slide_slop.py` and emit Slop Score (After), diff summary, and
   `source_numbers_preserved` verification.

Usage:
    python skills/slide-slop/scripts/fix_slide_inplace.py \\
        --target Agen/slide-slop-fixture/fixture_slop_slide.pptx \\
        --style academic-defense \\
        --evidence Agen/slide-slop-fixture/fixture_evidence.csv
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = Path(__file__).resolve().parent
for _p in (str(ROOT), str(SCRIPTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import check_slide_slop as checker  # noqa: E402
from core.score_engine import compute_file_sha256  # noqa: E402

EMU_PER_INCH = 914400.0
ALL_FIXABLE_RULES = (
    "SLIDE-FACT-01",
    "SLIDE-MATH-02",
    "SLIDE-VIS-03",
    "SLIDE-FONT-04",
    "SLIDE-WORD-05",
    "SLIDE-COPY-06",
    "SLIDE-CITE-07",
    "SLIDE-OVER-08",
)


# ---------------------------------------------------------------------------
# Helpers: colors, backup, shape lookup, run-preserving text replacement
# ---------------------------------------------------------------------------


def _hex_to_rgb(hex_str: str, fallback: str = "1B4965") -> RGBColor:
    cleaned = str(hex_str or fallback).strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", cleaned):
        cleaned = fallback
    return RGBColor.from_string(cleaned.upper())


def _rgb_luminance(rgb: RGBColor) -> float:
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _create_verified_backup(target: Path, backup_dir: Path) -> tuple[Path, str]:
    """Copy `target` to `backup_dir` as `.bak` and verify identical SHA-256."""
    orig_sha = compute_file_sha256(target)
    backup_dir.mkdir(parents=True, exist_ok=True)
    candidate = backup_dir / f"{target.name}.bak"
    if candidate.exists():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        candidate = backup_dir / f"{target.stem}_{ts}{target.suffix}.bak"
    shutil.copy2(target, candidate)
    bak_sha = compute_file_sha256(candidate)
    if bak_sha != orig_sha:
        raise RuntimeError(f"Backup verification failed: {bak_sha} != {orig_sha}")
    return candidate, orig_sha


def _parse_location(location: str) -> tuple[int | None, str | None]:
    m = re.match(r"slide\s+(\d+)(?:\s*/\s*(.+))?$", str(location or "").strip(), re.IGNORECASE)
    if not m:
        return None, None
    return int(m.group(1)), (m.group(2).strip() if m.group(2) else None)


def _find_shape_by_name(slide, shape_name: str | None):
    if not shape_name:
        return None
    for shape in checker._iter_shapes_recursive(slide.shapes):
        if (getattr(shape, "name", "") or "").strip() == shape_name:
            return shape
    return None


def _replace_text_preserve_style(shape, old_text: str, new_text: str) -> int:
    """Replace `old_text` with `new_text` across runs/paragraphs while preserving run styling."""
    if not old_text:
        return 0
    replaced = 0
    frames = []
    if shape.has_text_frame:
        frames.append(shape.text_frame)
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                frames.append(cell.text_frame)

    for tf in frames:
        for para in tf.paragraphs:
            # First try direct single-run replacement (preserves mixed run formatting)
            hit_in_run = False
            for run in para.runs:
                if old_text in run.text:
                    cnt = run.text.count(old_text)
                    run.text = run.text.replace(old_text, new_text)
                    replaced += cnt
                    hit_in_run = True
            if hit_in_run:
                continue
            # Fallback if `old_text` spans multiple runs in the same paragraph
            full = "".join(r.text for r in para.runs)
            if old_text in full and para.runs:
                cnt = full.count(old_text)
                para.runs[0].text = full.replace(old_text, new_text)
                for r in para.runs[1:]:
                    r.text = ""
                replaced += cnt
    return replaced


def _get_first_run_style(shape) -> dict[str, Any]:
    style_info: dict[str, Any] = {"font_name": "Arial", "font_pt": 20.0, "bold": False, "color": "14181F"}
    if not shape.has_text_frame:
        return style_info
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            if run.text and run.text.strip():
                if run.font.name:
                    style_info["font_name"] = run.font.name
                pt = checker._get_run_font_pt(run, para)
                if pt is not None:
                    style_info["font_pt"] = pt
                if run.font.bold is not None:
                    style_info["bold"] = bool(run.font.bold)
                try:
                    if run.font.color and run.font.color.type is not None and run.font.color.rgb is not None:
                        style_info["color"] = str(run.font.color.rgb)
                except Exception:
                    pass
                return style_info
    return style_info


def _collect_verified_numbers(prs: Presentation, evidence_facts: list[dict[str, Any]]) -> dict[int, list[tuple[str, str]]]:
    """Snapshot all evidence-matching (label, raw_value) occurrences per slide."""
    snapshot: dict[int, list[tuple[str, str]]] = {}
    if not evidence_facts:
        return snapshot
    for s_idx, slide in enumerate(prs.slides, start=1):
        hits: list[tuple[str, str]] = []
        for shape in checker._iter_shapes_recursive(slide.shapes):
            parts = []
            if shape.has_text_frame and shape.text_frame.text.strip():
                parts.append(shape.text_frame.text.strip())
            if shape.has_table:
                for row in shape.table.rows:
                    parts.append(" ".join(c.text.strip() for c in row.cells if c.text.strip()))
            txt = "\n".join(parts)
            if not txt:
                continue
            norm_txt = checker._normalize_text(txt)
            for fact in evidence_facts:
                if fact["norm_label"] in norm_txt and re.search(rf"(?<!\d){re.escape(fact['raw_value'])}(?!\d)", txt):
                    pair = (fact["label"], fact["raw_value"])
                    if pair not in hits:
                        hits.append(pair)
        if hits:
            snapshot[s_idx] = hits
    return snapshot


def _collect_all_slide_numbers(prs: Presentation) -> dict[int, list[str]]:
    """Snapshot raw numeric tokens per slide (excluding dates/page numbers)."""
    out: dict[int, list[str]] = {}
    for s_idx, slide in enumerate(prs.slides, start=1):
        nums: list[str] = []
        for shape in checker._iter_shapes_recursive(slide.shapes):
            if not shape.has_text_frame and not shape.has_table:
                continue
            parts = []
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    parts.extend(c.text for c in row.cells)
            txt = checker.DATE_TOKEN_RE.sub("", "\n".join(parts))
            if checker.PAGE_NUMBER_RE.match(txt.strip()):
                continue
            for m in checker.NUMBER_TOKEN_RE.finditer(txt):
                nums.append(m.group(1))
        out[s_idx] = nums
    return out


# ---------------------------------------------------------------------------
# Math PNG renderer (uses M2 render_math_png if available, else matplotlib fallback)
# ---------------------------------------------------------------------------


def _clean_latex_delimiters(expr: str) -> str:
    s = expr.strip()
    for left, right in (("$$", "$$"), (r"\[", r"\]"), (r"\(", r"\)"), ("$", "$")):
        if s.startswith(left) and s.endswith(right) and len(s) > len(left) + len(right):
            s = s[len(left):-len(right)].strip()
            break
    return s


def _render_latex_to_png(latex: str, out_png: Path, font_size_pt: float = 28.0, color_hex: str = "#14181F") -> Path:
    """Render a LaTeX expression to transparent 300 DPI PNG without requiring full TeX."""
    formula = _clean_latex_delimiters(latex)
    color = f"#{color_hex.lstrip('#')}"
    out_png.parent.mkdir(parents=True, exist_ok=True)

    # 1. Try sibling M2 `render_math_png.py` if implemented
    try:
        import render_math_png as rmp  # type: ignore

        if hasattr(rmp, "render_math_png"):
            res = rmp.render_math_png(formula, out_png, font_size_pt=max(12.0, min(72.0, font_size_pt)), color=color)
            if res and res.get("output_path") and Path(res["output_path"]).exists():
                return Path(res["output_path"])
    except Exception:
        pass

    # 2. Built-in matplotlib mathtext renderer (transparent 300 DPI PNG)
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    from matplotlib.font_manager import FontProperties
    from matplotlib.patches import PathPatch
    from matplotlib.textpath import TextPath
    from matplotlib.transforms import Affine2D
    import matplotlib

    dpi = 300
    pad_px = 14
    size_pt = max(14.0, min(64.0, float(font_size_pt)))
    expr_wrapped = f"${formula}$"

    with matplotlib.rc_context({"mathtext.fontset": "dejavuserif"}):
        prop = FontProperties(size=size_pt)
        tp = TextPath((0, 0), expr_wrapped, prop=prop, usetex=False)
        bbox = tp.get_extents()
        if bbox.width <= 0 or bbox.height <= 0:
            raise ValueError(f"Empty mathtext bounding box for '{formula}'")
        scale = dpi / 72.0
        w_px = math.ceil(bbox.width * scale) + 2 * pad_px
        h_px = math.ceil(bbox.height * scale) + 2 * pad_px
        fig = Figure(figsize=(w_px / dpi, h_px / dpi), dpi=dpi)
        FigureCanvasAgg(fig)
        transform = Affine2D().translate(-bbox.x0, -bbox.y0).scale(scale).translate(pad_px, pad_px)
        fig.add_artist(PathPatch(tp, facecolor=color, linewidth=0, transform=transform))
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi, transparent=True)
        out_png.write_bytes(buf.getvalue())

    return out_png


# ---------------------------------------------------------------------------
# Individual In-Place Fixers (SLIDE-FACT-01 .. SLIDE-OVER-08)
# ---------------------------------------------------------------------------


def _fix_fact_01(slide, finding: dict[str, Any]) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    obs_raw = str(finding.get("observed_raw") or "")
    exp_raw = str(finding.get("expected_raw") or "")
    if not shape or not obs_raw or not exp_raw:
        return None
    count = _replace_text_preserve_style(shape, obs_raw, exp_raw)
    if count <= 0:
        return None
    return {
        "rule_id": "SLIDE-FACT-01",
        "location": finding["location"],
        "action": f"Updated metric from '{obs_raw}' to verified evidence value '{exp_raw}' ({finding.get('evidence_source', 'evidence')}).",
        "before": obs_raw,
        "after": exp_raw,
    }


def _fix_math_02(slide, finding: dict[str, Any], slide_idx: int, math_dir: Path, style: dict[str, Any]) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    raw_expr = str(finding.get("observed") or "").strip()
    if not shape or not raw_expr or not shape.has_text_frame:
        return None

    run_style = _get_first_run_style(shape)
    color_hex = run_style.get("color") or (style.get("palette") or {}).get("text", "#14181F")
    font_pt = float(run_style.get("font_pt") or 28.0)

    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", sname or "math").strip("_") or "math"
    box_left = shape.left
    box_top = shape.top
    box_w = max(shape.width, int(Inches(1.5)))
    box_h = max(shape.height, int(Inches(0.6)))

    from PIL import Image

    exprs: list[str] = [raw_expr]
    rendered_paths: list[str] = []
    removed_shape = False
    for idx in range(6):
        expr = exprs[-1]
        suffix = "" if idx == 0 else f"_{idx + 1}"
        out_png = math_dir / f"slide{slide_idx}_{safe_name}{suffix}.png"
        _render_latex_to_png(expr, out_png, font_size_pt=font_pt, color_hex=color_hex)
        rendered_paths.append(str(out_png.relative_to(ROOT).as_posix()) if out_png.is_relative_to(ROOT) else str(out_png))

        with Image.open(out_png) as img:
            img_w_px, img_h_px = img.size
        aspect = img_w_px / max(1, img_h_px)

        # Fit image cleanly within box_w x box_h (pass ONLY width or height to preserve aspect ratio)
        natural_h_emu = int((img_h_px / 300.0) * EMU_PER_INCH)
        target_h = min(box_h, max(int(Inches(0.45)), natural_h_emu))
        target_w = int(target_h * aspect)
        if target_w > box_w:
            pic = slide.shapes.add_picture(str(out_png), box_left, box_top, width=box_w)
        else:
            pic = slide.shapes.add_picture(str(out_png), box_left, box_top, height=target_h)
        pic.name = f"{sname or 'math'}-rendered{suffix}"

        full_text = shape.text_frame.text.strip()
        if full_text == expr or _clean_latex_delimiters(full_text) == _clean_latex_delimiters(expr):
            # Pure formula textbox: remove original raw-LaTeX textbox node cleanly
            sp_el = shape._element
            parent = sp_el.getparent()
            if parent is not None:
                parent.remove(sp_el)
            removed_shape = True
            break

        # Mixed prose + inline formula: strip raw formula from text and place rendered image below
        _replace_text_preserve_style(shape, expr, "")
        offset = idx * int(pic.height + Inches(0.06))
        pic.top = min(int(box_top + box_h * 0.65) + offset, int(Inches(6.2) - pic.height))
        if idx >= 5:
            break
        nxt = checker._find_raw_latex(shape.text_frame.text)
        if not nxt or nxt in exprs:
            break
        exprs.append(nxt)

    return {
        "rule_id": "SLIDE-MATH-02",
        "location": finding["location"],
        "action": f"Rendered {len(rendered_paths)} raw LaTeX expression(s) to transparent 300 DPI PNG and replaced raw text.",
        "before": "; ".join(exprs),
        "after": "; ".join(rendered_paths),
    }


def _fix_vis_03(slide, finding: dict[str, Any], style: dict[str, Any]) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    palette = style.get("palette") or {}
    bg_hex = str(palette.get("background") or "#FFFFFF")
    accent_hex = str(palette.get("accent") or "#1B4965")
    surface_hex = str(palette.get("surface") or "#F3F5F7")

    if sname == "background":
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = _hex_to_rgb(bg_hex, "FFFFFF")
        return {
            "rule_id": "SLIDE-VIS-03",
            "location": finding["location"],
            "action": f"Replaced slide background gradient with solid style background {bg_hex}.",
            "before": "a:gradFill",
            "after": f"solidFill {bg_hex}",
        }

    shape = _find_shape_by_name(slide, sname)
    if not shape:
        return None

    changed_parts: list[str] = []
    grad_el = shape._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
    if grad_el is not None:
        # Choose high-contrast solid fill from style palette
        fill_hex = accent_hex
        if shape.has_text_frame and shape.text_frame.text.strip():
            run_style = _get_first_run_style(shape)
            text_rgb = _hex_to_rgb(run_style.get("color", "14181F"))
            if _rgb_luminance(text_rgb) < 0.45:
                fill_hex = surface_hex
        shape.fill.solid()
        shape.fill.fore_color.rgb = _hex_to_rgb(fill_hex)
        changed_parts.append(f"solidFill {fill_hex}")

    # Strip forbidden <a:glow> if present
    for glow_el in list(shape._element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}glow")):
        parent = glow_el.getparent()
        if parent is not None:
            parent.remove(glow_el)
            changed_parts.append("removed a:glow")

    if not changed_parts:
        return None
    return {
        "rule_id": "SLIDE-VIS-03",
        "location": finding["location"],
        "action": f"Removed forbidden visual effect ({', '.join(changed_parts)}).",
        "before": finding.get("evidence", "a:gradFill"),
        "after": ", ".join(changed_parts),
    }


def _fix_font_04(slide, finding: dict[str, Any], style: dict[str, Any], slide_h_in: float) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    if not shape:
        return None

    min_pt = float(style.get("min_font_pt", 14))
    frames = []
    if shape.has_text_frame:
        frames.append(shape.text_frame)
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                frames.append(cell.text_frame)

    bumped = 0
    min_before: float | None = None
    for tf in frames:
        for para in tf.paragraphs:
            for run in para.runs:
                if not run.text or not run.text.strip():
                    continue
                pt = checker._get_run_font_pt(run, para)
                if pt is not None and pt < min_pt - 1e-6:
                    if min_before is None or pt < min_before:
                        min_before = pt
                    run.font.size = Pt(min_pt)
                    bumped += 1

    if bumped == 0:
        return None

    # Expand textbox height slightly if enlarged font needs more vertical room (staying above footer)
    if shape.has_text_frame and shape.width and shape.height:
        w_in = max(1.0, shape.width / EMU_PER_INCH)
        h_in = shape.height / EMU_PER_INCH
        top_in = shape.top / EMU_PER_INCH
        text_len = len(shape.text_frame.text.strip())
        chars_per_line = max(12, int(w_in / (min_pt * 0.0085)))
        est_lines = max(1, math.ceil(text_len / chars_per_line))
        needed_h_in = est_lines * (min_pt / 72.0) * 1.45 + 0.12
        max_h_in = max(h_in, slide_h_in - 0.85 - top_in)
        if needed_h_in > h_in:
            shape.height = Inches(min(needed_h_in, max_h_in))

    return {
        "rule_id": "SLIDE-FONT-04",
        "location": finding["location"],
        "action": f"Increased {bumped} text run(s) from {min_before:g} pt to style minimum {min_pt:g} pt.",
        "before": f"{min_before:g} pt",
        "after": f"{min_pt:g} pt",
    }


def _condense_to_budget(text: str, max_words: int, is_jp: bool = False) -> list[str]:
    """Condense prose into concise bullet lines within budget while preserving sentences with numbers."""
    raw_lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    sentences: list[str] = []
    split_re = re.compile(r"(?<=[.!?。])\s+")
    for ln in raw_lines:
        # Never split numbered section headings like "1. Bài toán..." into an orphan "1."
        if re.match(r"^\d+[.)]\s+\S", ln):
            sentences.append(ln)
            continue
        for sent in split_re.split(ln):
            s = sent.strip()
            if s:
                sentences.append(s)
    if not sentences:
        return [text.strip()]

    # Prioritize keeping sentences that contain numbers so source metrics are never dropped
    indexed = list(enumerate(sentences))
    has_num = {idx for idx, s in indexed if re.search(r"\d", s)}
    selected_indices: list[int] = []

    def _cost(s: str) -> int:
        return len(re.sub(r"\s+", "", s)) if is_jp else len(s.split())

    budget = max(8, int(max_words * 0.88))
    used = 0

    # Pass 1: lock all numeric sentences first
    for idx, s in indexed:
        if idx in has_num:
            c = _cost(s)
            if used + c <= max_words or not selected_indices:
                selected_indices.append(idx)
                used += c

    # Pass 2: add earliest non-numeric sentences while staying under budget
    for idx, s in indexed:
        if idx in selected_indices:
            continue
        c = _cost(s)
        if used + c <= budget:
            selected_indices.append(idx)
            used += c

    if not selected_indices:
        # Single overly long sentence: trim cleanly to budget words (preserving any numeric clause)
        first = sentences[0]
        if is_jp:
            trimmed = first[:budget].rstrip("、, ") + "…"
        else:
            words = first.split()
            trimmed = " ".join(words[:budget]).rstrip(",;:") + "."
        return [trimmed]

    selected_indices.sort()
    return [sentences[i] for i in selected_indices]


def _fix_word_05(slide, finding: dict[str, Any], style: dict[str, Any]) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    if not shape or not shape.has_text_frame:
        return None

    original = shape.text_frame.text.strip()
    obs_before, limit, unit_lbl = checker._count_density(original, style)
    if obs_before <= limit:
        return None

    # Archive complete original copy into speaker notes so zero context is lost
    notes_tf = slide.notes_slide.notes_text_frame
    existing_notes = notes_tf.text.strip()
    archive_block = f"[Original slide body preserved by fix_slide_inplace]\n{original}"
    if original not in existing_notes:
        notes_tf.text = f"{existing_notes}\n\n{archive_block}".strip() if existing_notes else archive_block

    run_style = _get_first_run_style(shape)
    bullets = _condense_to_budget(original, limit, is_jp=(unit_lbl == "chars"))

    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(6)
        run = p.add_run()
        run.text = line
        run.font.name = run_style["font_name"]
        run.font.size = Pt(max(float(style.get("min_font_pt", 14)), float(run_style["font_pt"])))
        run.font.bold = bool(run_style["bold"])
        run.font.color.rgb = _hex_to_rgb(run_style["color"])

    obs_after, _, _ = checker._count_density("\n".join(bullets), style)
    return {
        "rule_id": "SLIDE-WORD-05",
        "location": finding["location"],
        "action": f"Condensed body from {obs_before} to {obs_after} {unit_lbl} (limit {limit}) and archived full text to notes_slide.",
        "before": f"{obs_before} {unit_lbl}",
        "after": f"{obs_after} {unit_lbl}",
    }


def _strip_banned_from_text(
    text: str,
    phrases: list[str],
    remove_emojis: bool,
    file_paths: list[str] | None = None,
    lang: str = "vi",
) -> str:
    out = text
    for phrase in phrases:
        # Remove phrase plus optional trailing comma/colon/whitespace
        pat = re.compile(re.escape(phrase) + r"[\s,，、:：;-]*", re.IGNORECASE)
        out = pat.sub("", out)
    if file_paths:
        # If the whole value after 出所：/出典：/Nguồn:/Source: is just a raw filename/path, replace with a natural label
        natural_src = "社内評価データ" if lang == "ja" else ("Internal evaluation data" if lang == "en" else "Dữ liệu đánh giá nội bộ")
        for fp in file_paths:
            # Remove separators adjacent to the raw filename inside parentheses or lists (e.g. （results.csv・未丸め原値） -> （未丸め原値）)
            out = re.sub(r"[・/／,，、]\s*" + re.escape(fp), "", out, flags=re.IGNORECASE)
            out = re.sub(re.escape(fp) + r"\s*[・/／,，、]\s*", "", out, flags=re.IGNORECASE)
            out = re.sub(re.escape(fp), "", out, flags=re.IGNORECASE)
        # Clean empty parentheses left behind (e.g. 方式別の評価値（） -> 方式別の評価値)
        out = re.sub(r"[（(]\s*[)）]", "", out)
        # If citation prefix became empty (e.g. "※ 出所：。"), fill with natural non-fabricated label
        out = re.sub(
            r"((?:出典|出所|Nguồn|Source)\s*[:：]\s*)(?=[。.\s]*$)",
            r"\1" + natural_src,
            out,
            flags=re.IGNORECASE,
        )
    if remove_emojis:
        out = checker.EMOJI_RE.sub("", out)
    out = re.sub(r"[ \t]{2,}", " ", out).strip()
    # Clean leading punctuation left after removing an introductory cliché and re-capitalize
    out = re.sub(r"^[,，、:：;\-–—\s]+", "", out)
    if out and out[0].islower():
        out = out[0].upper() + out[1:]
    return out


def _fix_copy_06(slide, finding: dict[str, Any], style: dict[str, Any] | None = None) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    if not shape:
        return None

    phrases = list(finding.get("matched_phrases") or [])
    file_paths = list(finding.get("matched_file_paths") or [])
    remove_emojis = bool(finding.get("emoji_count"))
    if not phrases and not remove_emojis and not file_paths:
        obs = str(finding.get("observed") or "").strip()
        if obs:
            phrases = [obs]
    lang = str((style or {}).get("output_language") or "vi").lower()

    frames = []
    if shape.has_text_frame:
        frames.append(shape.text_frame)
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                frames.append(cell.text_frame)

    before_samples: list[str] = []
    after_samples: list[str] = []
    changed = False
    for tf in frames:
        for para in tf.paragraphs:
            full = "".join(r.text for r in para.runs)
            if not full.strip():
                continue
            cleaned = _strip_banned_from_text(full, phrases, remove_emojis, file_paths=file_paths, lang=lang)
            if cleaned != full and para.runs:
                before_samples.append(full.strip()[:80])
                after_samples.append(cleaned[:80])
                para.runs[0].text = cleaned
                for r in para.runs[1:]:
                    r.text = ""
                changed = True

    if not changed:
        return None
    action_msg = (
        "Removed leaked local file paths / raw input filenames while preserving run typography."
        if file_paths
        else "Removed banned AI cliché phrases / emojis while preserving run typography."
    )
    return {
        "rule_id": "SLIDE-COPY-06",
        "location": finding["location"],
        "action": action_msg,
        "before": "; ".join(before_samples),
        "after": "; ".join(after_samples),
    }


def _fix_cite_07(
    slide,
    finding: dict[str, Any],
    style: dict[str, Any],
    slide_w_in: float,
    slide_h_in: float,
    evidence_path: Path | None,
) -> dict[str, Any] | None:
    # Skip if a citation already exists (e.g. duplicate finding on same slide)
    existing_texts = [sh.text_frame.text for sh in checker._iter_shapes_recursive(slide.shapes) if sh.has_text_frame]
    existing_names = [(getattr(sh, "name", "") or "") for sh in checker._iter_shapes_recursive(slide.shapes) if sh.has_text_frame]
    if checker._slide_has_citation(existing_texts, existing_names):
        return None

    lang = str(style.get("output_language") or "vi").lower()
    if evidence_path and evidence_path.exists():
        # Use a human-readable source label instead of leaking raw local filenames (.csv/.json) onto the slide
        if lang == "ja":
            cite_text = "出典：社内評価データ（検証済）"
        elif lang == "en":
            cite_text = "Source: Verified internal evaluation data"
        else:
            cite_text = "Nguồn: Dữ liệu đối chứng nội bộ"
    else:
        # Strict anti-fabrication: NEVER invent a source name when no evidence file is given
        if lang == "ja":
            cite_text = "出典：[要確認：データ元未指定 / UNVERIFIED]"
        elif lang == "en":
            cite_text = "Source: [UNVERIFIED — specify data source]"
        else:
            cite_text = "Nguồn: [cần bổ sung: nguồn dữ liệu / UNVERIFIED]"

    margins = ((style.get("layout_defaults") or {}).get("margins") or {})
    x_in = float(margins.get("x_in", 0.65))
    w_in = max(4.0, slide_w_in - 2 * x_in)
    h_in = 0.50
    y_in = max(0.5, slide_h_in - 0.80)

    min_pt = float(style.get("min_font_pt", 14))
    palette = style.get("palette") or {}
    font_name = str(style.get("font_family") or "Arial")
    ink_hex = str(palette.get("text") or palette.get("muted") or "#182838")

    box = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    box.name = "source"
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = cite_text
    run.font.name = font_name
    run.font.size = Pt(min_pt)
    run.font.color.rgb = _hex_to_rgb(ink_hex)

    return {
        "rule_id": "SLIDE-CITE-07",
        "location": finding["location"],
        "action": f"Added grounded source footer textbox at y={y_in:.2f} in ({min_pt:g} pt).",
        "before": "(missing source citation)",
        "after": cite_text,
    }


def _fix_over_08(
    slide,
    finding: dict[str, Any],
    style: dict[str, Any],
    slide_w_in: float,
    slide_h_in: float,
) -> dict[str, Any] | None:
    _, sname = _parse_location(finding["location"])
    shape = _find_shape_by_name(slide, sname)
    if not shape:
        return None

    margins = ((style.get("layout_defaults") or {}).get("margins") or {})
    margin_x = min(0.65, float(margins.get("x_in", 0.50)))
    margin_y = min(0.35, float(margins.get("top_in", 0.35)))

    left_in = shape.left / EMU_PER_INCH
    top_in = shape.top / EMU_PER_INCH
    w_in = shape.width / EMU_PER_INCH
    h_in = shape.height / EMU_PER_INCH
    before_desc = f"x={left_in:.2f}, y={top_in:.2f}, w={w_in:.2f}, h={h_in:.2f} (right={left_in + w_in:.2f})"

    max_w = max(0.5, slide_w_in - 2 * margin_x)
    max_h = max(0.5, slide_h_in - 2 * margin_y)

    new_w = min(w_in, max_w)
    new_h = min(h_in, max_h)
    new_left = left_in
    new_top = top_in

    if new_left < margin_x:
        new_left = margin_x
    if new_left + new_w > slide_w_in - margin_x:
        new_left = max(margin_x, slide_w_in - margin_x - new_w)
    if new_top < margin_y:
        new_top = margin_y
    if new_top + new_h > slide_h_in - margin_y:
        new_top = max(margin_y, slide_h_in - margin_y - new_h)

    if (
        abs(new_left - left_in) < 1e-3
        and abs(new_top - top_in) < 1e-3
        and abs(new_w - w_in) < 1e-3
        and abs(new_h - h_in) < 1e-3
    ):
        return None

    shape.left = Inches(new_left)
    shape.top = Inches(new_top)
    shape.width = Inches(new_w)
    shape.height = Inches(new_h)

    after_desc = f"x={new_left:.2f}, y={new_top:.2f}, w={new_w:.2f}, h={new_h:.2f} (right={new_left + new_w:.2f})"
    return {
        "rule_id": "SLIDE-OVER-08",
        "location": finding["location"],
        "action": "Clamped overflowing shape inside safe slide boundaries.",
        "before": before_desc,
        "after": after_desc,
    }


# ---------------------------------------------------------------------------
# Public Orchestrator & CLI
# ---------------------------------------------------------------------------


def fix_pptx_inplace(
    target_path: str | Path,
    style_id: str | None = None,
    evidence_path: str | Path | None = None,
    approved_rules: set[str] | None = None,
    backup_dir: str | Path | None = None,
    no_fact_edit: bool = False,
    dry_run: bool = False,
) -> dict[str, Any]:
    """Fix detected slop issues in-place on a .pptx file with mandatory .bak backup."""
    target = Path(target_path)
    if not target.exists():
        raise FileNotFoundError(f"Target PPTX file not found: {target}")
    if target.suffix.lower() != ".pptx":
        raise ValueError(f"fix_slide_inplace only modifies .pptx files in-place, got '{target.suffix}'.")

    resolved_style, style = checker.load_style(style_id)
    ev_path = Path(evidence_path) if evidence_path else None
    evidence_facts = checker.load_evidence(ev_path)

    # 1. Pre-fix audit
    before_report = checker.check_slide_deck(target, style_id=resolved_style, evidence_path=ev_path, mode="FIX")
    before_findings = before_report["findings"]
    allowed = {r.upper() for r in approved_rules} if approved_rules else set(ALL_FIXABLE_RULES)

    if not before_findings:
        return {
            "status": "NO_CHANGES",
            "style_id": resolved_style,
            "target": str(target),
            "backup_path": None,
            "findings_before_count": 0,
            "findings_after_count": 0,
            "score_before": before_report["score"],
            "score_after": before_report["score"],
            "applied_fixes": [],
            "skipped_fixes": [],
            "source_numbers_preserved": True,
        }

    if dry_run:
        planned = [
            {
                "rule_id": f["rule_id"],
                "location": f["location"],
                "planned_action": f.get("suggested_fix") or f["message"],
            }
            for f in before_findings
            if f["rule_id"] in allowed and not (no_fact_edit and f["rule_id"] == "SLIDE-FACT-01")
        ]
        return {
            "status": "DRY_RUN",
            "style_id": resolved_style,
            "target": str(target),
            "backup_path": None,
            "findings_before_count": len(before_findings),
            "score_before": before_report["score"],
            "planned_fixes": planned,
        }

    # 2. Mandatory verified .bak backup BEFORE modifying target
    bak_dir = Path(backup_dir) if backup_dir else (ROOT / ".anti-slop" / "backup")
    if not bak_dir.is_absolute():
        bak_dir = ROOT / bak_dir
    backup_path, backup_sha = _create_verified_backup(target, bak_dir)

    # 3. Load presentation & capture pre-fix source number snapshots
    prs = Presentation(str(target))
    slide_w_in = prs.slide_width / EMU_PER_INCH
    slide_h_in = prs.slide_height / EMU_PER_INCH
    verified_before = _collect_verified_numbers(prs, evidence_facts)
    all_nums_before = _collect_all_slide_numbers(prs)

    math_dir = ROOT / ".anti-slop" / "math_fix"
    applied_fixes: list[dict[str, Any]] = []
    skipped_fixes: list[dict[str, Any]] = []
    fact_fixed_slides: set[int] = set()

    for finding in before_findings:
        rule_id = finding["rule_id"]
        loc = finding["location"]
        if rule_id not in allowed:
            skipped_fixes.append({"rule_id": rule_id, "location": loc, "reason": "Not in approved --rules list."})
            continue

        slide_no, _ = _parse_location(loc)
        if slide_no is None or not (1 <= slide_no <= len(prs.slides)):
            skipped_fixes.append({"rule_id": rule_id, "location": loc, "reason": "Could not resolve slide index."})
            continue
        slide = prs.slides[slide_no - 1]

        fix_rec: dict[str, Any] | None = None
        if rule_id == "SLIDE-FACT-01":
            if no_fact_edit or not evidence_facts:
                skipped_fixes.append({
                    "rule_id": rule_id,
                    "location": loc,
                    "reason": "Skipped numeric edit (--no-fact-edit or no --evidence provided); requires manual review.",
                })
                continue
            fix_rec = _fix_fact_01(slide, finding)
            if fix_rec:
                fact_fixed_slides.add(slide_no)
        elif rule_id == "SLIDE-MATH-02":
            try:
                fix_rec = _fix_math_02(slide, finding, slide_no, math_dir, style)
            except Exception as exc:
                skipped_fixes.append({"rule_id": rule_id, "location": loc, "reason": f"Math render error: {exc}"})
                continue
        elif rule_id == "SLIDE-VIS-03":
            fix_rec = _fix_vis_03(slide, finding, style)
        elif rule_id == "SLIDE-FONT-04":
            fix_rec = _fix_font_04(slide, finding, style, slide_h_in)
        elif rule_id == "SLIDE-WORD-05":
            fix_rec = _fix_word_05(slide, finding, style)
        elif rule_id == "SLIDE-COPY-06":
            fix_rec = _fix_copy_06(slide, finding, style=style)
        elif rule_id == "SLIDE-CITE-07":
            fix_rec = _fix_cite_07(slide, finding, style, slide_w_in, slide_h_in, ev_path)
        elif rule_id == "SLIDE-OVER-08":
            fix_rec = _fix_over_08(slide, finding, style, slide_w_in, slide_h_in)
        else:
            skipped_fixes.append({"rule_id": rule_id, "location": loc, "reason": "No automatic fixer for rule."})
            continue

        if fix_rec:
            applied_fixes.append(fix_rec)
        else:
            skipped_fixes.append({"rule_id": rule_id, "location": loc, "reason": "Target shape unchanged or already clean."})

    # 4. Save in-place & verify source number preservation
    prs.save(str(target))
    after_sha = compute_file_sha256(target)

    prs_after = Presentation(str(target))
    verified_after = _collect_verified_numbers(prs_after, evidence_facts)
    all_nums_after = _collect_all_slide_numbers(prs_after)

    # Check every previously verified source number is still present,
    # and slides without SLIDE-FACT-01 kept their original numbers intact
    preserved_ok = True
    preservation_notes: list[str] = []
    for s_idx, pairs in verified_before.items():
        after_pairs = set(verified_after.get(s_idx, []))
        for pair in pairs:
            if pair not in after_pairs:
                preserved_ok = False
                preservation_notes.append(f"slide {s_idx}: missing verified metric {pair}")

    for s_idx, nums_before in all_nums_before.items():
        if s_idx in fact_fixed_slides:
            continue
        nums_after = all_nums_after.get(s_idx, [])
        # Exclude newly added citation/footer numbers; ensure every pre-existing number remains
        for n in nums_before:
            if n not in nums_after:
                # Allow removal only if number belonged to a raw LaTeX shape replaced by PNG
                was_math = any(
                    f["rule_id"] == "SLIDE-MATH-02" and _parse_location(f["location"])[0] == s_idx
                    for f in applied_fixes
                )
                if not was_math:
                    preserved_ok = False
                    preservation_notes.append(f"slide {s_idx}: original number '{n}' not found after fix")

    # 5. Post-fix re-scan
    after_report = checker.check_slide_deck(target, style_id=resolved_style, evidence_path=ev_path, mode="FIX")
    checker.validate_against_schema(after_report)

    return {
        "status": "FIXED" if applied_fixes else "NO_CHANGES",
        "style_id": resolved_style,
        "target": str(target),
        "backup_path": str(backup_path),
        "backup_sha256": backup_sha,
        "after_sha256": after_sha,
        "findings_before_count": len(before_findings),
        "findings_after_count": len(after_report["findings"]),
        "score_before": before_report["score"],
        "score_after": after_report["score"],
        "applied_fixes": applied_fixes,
        "skipped_fixes": skipped_fixes,
        "source_numbers_preserved": preserved_ok,
        "preservation_notes": preservation_notes,
        "after_report": after_report,
    }


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(
        description="Fix detected slide-slop issues in-place on a .pptx file with mandatory .bak backup."
    )
    parser.add_argument("positional_target", nargs="?", default="", help="Path to target .pptx file.")
    parser.add_argument("--target", default="", help="Path to target .pptx file.")
    parser.add_argument("--style", "--style-id", dest="style_id", default="", help="Style ID (default: routing_plan or standard-clean).")
    parser.add_argument("--evidence", default="", help="Path to evidence CSV/JSON/YAML file or directory.")
    parser.add_argument("--rules", "--approved-rules", dest="rules", default="", help="Comma-separated rule IDs to fix (default: all).")
    parser.add_argument("--backup-dir", default=".anti-slop/backup", help="Directory for .bak backup (default: .anti-slop/backup).")
    parser.add_argument("--no-fact-edit", action="store_true", help="Do not modify numeric metrics even when --evidence is supplied.")
    parser.add_argument("--dry-run", action="store_true", help="Preview planned fixes without modifying the PPTX or creating .bak.")
    parser.add_argument("--report-out", default=".anti-slop/fix_report.json", help="Output path for fix report JSON.")
    parser.add_argument("--findings-out", default=".anti-slop/slop_findings.json", help="Output path for post-fix slop_findings.json.")
    parser.add_argument("--no-write", action="store_true", help="Do not write JSON report files.")
    args = parser.parse_args()

    target_str = args.target or args.positional_target
    if not target_str:
        parser.error("Provide a target .pptx file via --target or positional argument.")

    approved = {r.strip().upper() for r in args.rules.split(",") if r.strip()} if args.rules else None

    result = fix_pptx_inplace(
        target_path=target_str,
        style_id=args.style_id or None,
        evidence_path=args.evidence or None,
        approved_rules=approved,
        backup_dir=args.backup_dir,
        no_fact_edit=args.no_fact_edit,
        dry_run=args.dry_run,
    )

    after_report = result.pop("after_report", None)
    if not args.no_write:
        rep_path = Path(args.report_out)
        if not rep_path.is_absolute():
            rep_path = ROOT / rep_path
        rep_path.parent.mkdir(parents=True, exist_ok=True)
        rep_path.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        if after_report is not None:
            f_path = Path(args.findings_out)
            if not f_path.is_absolute():
                f_path = ROOT / f_path
            f_path.parent.mkdir(parents=True, exist_ok=True)
            f_path.write_text(json.dumps(after_report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(json.dumps(result, ensure_ascii=False, indent=2))

    if result.get("status") == "FIXED" and not result.get("source_numbers_preserved", True):
        sys.exit(2)


if __name__ == "__main__":
    main()
