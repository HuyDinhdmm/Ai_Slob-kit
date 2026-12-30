"""Extract content, tables, formulas, images, and speaker notes from an existing .pptx into slide_spec.json.

Implements the unified FIX -> extract -> GUARD architecture:
  existing .pptx -> extract_template.py (template/master/colors)
                 -> extract_spec_from_pptx.py (content/tables/images/notes -> slide_spec.json)
                 -> check_anti_fabrication.py -> pptx_adapter.py (+ html_adapter.py) -> visual check

Usage:
    python skills/slide-slop/scripts/extract_spec_from_pptx.py \\
      --input path/to/deck.pptx --style academic-defense \\
      --out-spec .anti-slop/extracted/slide_spec.json \\
      --assets-dir .anti-slop/extracted/assets \\
      --out-source .anti-slop/extracted/source.md
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[3]
SCHEMA_PATH = ROOT / "schemas" / "slide_spec.schema.json"

LATEX_BARE_CMDS = (
    "prod", "sum", "int", "lim", "log", "ln", "exp", "argmax", "argmin",
    "alpha", "beta", "gamma", "delta", "epsilon", "theta", "lambda", "mu",
    "pi", "rho", "sigma", "tau", "phi", "omega", "Gamma", "Delta", "Theta",
    "Lambda", "Pi", "Sigma", "Phi", "Omega",
)
RAW_MATH_LINE_RE = re.compile(
    r"(?:\\[A-Za-z]+|[A-Za-z0-9)\]}]+[_^]\{[^{}]+\}|(?:prod|sum|int)_\{)"
)
BARE_CMD_RE = re.compile(
    r"(?<!\\)\b(" + "|".join(LATEX_BARE_CMDS) + r")(?=\s*[_^(\s]|$)"
)
NUMBERED_HEADING_RE = re.compile(r"^\s*\d+[.)]\s+\S")


def normalize_latex_commands(expr: str) -> str:
    """Add missing backslashes for bare LaTeX commands (e.g. sum_{k=1}^K -> \\sum_{k=1}^K)."""
    s = expr.strip()
    if s.startswith(("•", "-", "*")):
        s = s.lstrip("•-* ").strip()
    # Keep only equation portion when prefixed by a short Vietnamese label ending with ':'
    if ":" in s:
        head, tail = s.split(":", 1)
        if len(head) <= 45 and RAW_MATH_LINE_RE.search(tail):
            s = tail.strip()
    return BARE_CMD_RE.sub(lambda m: "\\" + m.group(1), s)


def _split_clean_lines(raw: str) -> list[str]:
    text = raw.replace("\x0b", "\n").replace("\r\n", "\n").replace("\r", "\n")
    out: list[str] = []
    for ln in text.splitlines():
        s = re.sub(r"[ \t]+", " ", ln).strip()
        if s:
            out.append(s)
    return out


def _shape_font_pt(shape) -> float:
    best = 0.0
    if not shape.has_text_frame:
        return best
    for para in shape.text_frame.paragraphs:
        if para.font.size:
            best = max(best, float(para.font.size.pt))
        for run in para.runs:
            if run.font.size:
                best = max(best, float(run.font.size.pt))
    return best


def _is_page_number_only(text: str) -> bool:
    return bool(re.fullmatch(r"\d{1,3}", text.strip()))


def _export_slide_snapshots_via_powerpoint(pptx_path: Path, slide_indices: list[int], out_dir: Path) -> dict[int, Path]:
    """Optional Windows PowerPoint COM export for slides with complex vector diagrams."""
    if not slide_indices or sys.platform != "win32":
        return {}
    out_dir.mkdir(parents=True, exist_ok=True)
    jobs = json.dumps({
        "pptx": str(pptx_path.resolve()),
        "slides": slide_indices,
        "out_dir": str(out_dir.resolve()),
    })
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$cfg = '{jobs.replace("'", "''")}' | ConvertFrom-Json
$ppt = New-Object -ComObject PowerPoint.Application
try {{
  $pres = $ppt.Presentations.Open($cfg.pptx, $true, $false, $false)
  foreach ($sn in $cfg.slides) {{
    $png = Join-Path $cfg.out_dir ("slide{{0:D2}}_vector_snapshot.png" -f [int]$sn)
    $pres.Slides.Item([int]$sn).Export($png, 'PNG', 1280, 720)
  }}
  $pres.Close()
}} finally {{
  $ppt.Quit()
}}
"""
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=90,
        )
        if proc.returncode != 0:
            return {}
    except (OSError, subprocess.TimeoutExpired):
        return {}
    result: dict[int, Path] = {}
    for sn in slide_indices:
        p = out_dir / f"slide{sn:02d}_vector_snapshot.png"
        if p.exists():
            result[sn] = p
    return result


def extract_spec(
    pptx_path: Path,
    style_id: str,
    *,
    lang: str = "vi",
    assets_dir: Path | None = None,
    template_profile_path: Path | None = None,
    export_vector_slides: bool = False,
) -> tuple[dict[str, Any], str, list[str]]:
    """Return (slide_spec_dict, grounded_source_md, warnings)."""
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    warnings: list[str] = []
    if assets_dir is not None:
        assets_dir.mkdir(parents=True, exist_ok=True)

    vector_slide_indices: list[int] = []
    slides_raw: list[dict[str, Any]] = []
    md_lines: list[str] = [f"# Extracted Source: {pptx_path.name}", ""]

    for s_idx, slide in enumerate(prs.slides, start=1):
        text_items: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        images: list[dict[str, str]] = []
        vector_count = 0

        for sh_i, sh in enumerate(slide.shapes, start=1):
            if sh.shape_type == 13:  # PICTURE
                if assets_dir is not None:
                    try:
                        img = sh.image
                        ext = (img.ext or "png").lower()
                        if ext == "jpeg":
                            ext = "jpg"
                        if ext not in {"png", "jpg", "gif", "bmp", "webp"}:
                            ext = "png"
                        out_img = assets_dir / f"slide{s_idx:02d}_img{len(images) + 1:02d}.{ext}"
                        out_img.write_bytes(img.blob)
                        caption = sh.name if sh.name and not sh.name.startswith("Picture ") else ""
                        images.append({"path": str(out_img.resolve()), "caption": caption, "fit": "contain"})
                    except Exception as exc:
                        warnings.append(f"slide {s_idx}: failed to extract image {sh.name!r}: {exc}")
                continue
            if sh.has_table:
                rows = [[re.sub(r"\s+", " ", c.text).strip() for c in r.cells] for r in sh.table.rows]
                if len(rows) >= 2:
                    tables.append({"headers": rows[0], "rows": rows[1:]})
                continue
            if sh.has_text_frame:
                lines = _split_clean_lines(sh.text_frame.text)
                if not lines:
                    continue
                if len(lines) == 1 and _is_page_number_only(lines[0]):
                    continue
                text_items.append({
                    "name": sh.name or f"shape_{sh_i}",
                    "top": float(sh.top or 0),
                    "left": float(sh.left or 0),
                    "font_pt": _shape_font_pt(sh),
                    "lines": lines,
                })
                continue
            if sh.shape_type == 6:  # GROUP (often a native vector diagram/flowchart)
                vector_count += 3
                continue
            vector_count += 1

        if vector_count >= 3 and not images and not tables:
            vector_slide_indices.append(s_idx)

        # Sort text blocks top-to-bottom, left-to-right
        text_items.sort(key=lambda x: (round(x["top"] / 180000), x["left"]))

        section = ""
        title = ""
        subtitle = ""
        body_lines: list[str] = []
        if text_items:
            first = text_items[0]
            if len(first["lines"]) >= 2 and first["top"] < 1400000:
                section = first["lines"][0]
                title = first["lines"][1]
                body_lines.extend(first["lines"][2:])
                rest = text_items[1:]
            else:
                # Top kicker + separate title box (common academic/corporate pattern)
                if len(text_items) >= 2 and len(first["lines"]) == 1 and len(first["lines"][0]) <= 60 and text_items[1]["top"] < 1800000:
                    section = first["lines"][0]
                    title = " ".join(text_items[1]["lines"])
                    rest = text_items[2:]
                else:
                    title = first["lines"][0]
                    body_lines.extend(first["lines"][1:])
                    rest = text_items[1:]
            for item in rest:
                body_lines.extend(item["lines"])

        if not title:
            title = f"Slide {s_idx}"

        bullets: list[str] = []
        math_exprs: list[str] = []
        for ln in body_lines:
            clean = ln.lstrip("•·- ").strip()
            if not clean:
                continue
            if RAW_MATH_LINE_RE.search(clean) and not NUMBERED_HEADING_RE.match(clean):
                math_exprs.append(normalize_latex_commands(clean))
            # Keep every line intact as a bullet (never orphan "1." / "2." / "3.")
            bullets.append(clean)

        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()

        # Grounded markdown source
        md_lines.append(f"## Slide {s_idx}: {title}")
        if section:
            md_lines.append(f"_Section: {section}_")
        for b in bullets:
            md_lines.append(f"- {b}")
        for tbl in tables:
            md_lines.append("| " + " | ".join(tbl["headers"]) + " |")
            md_lines.append("| " + " | ".join("---" for _ in tbl["headers"]) + " |")
            for row in tbl["rows"]:
                md_lines.append("| " + " | ".join(row) + " |")
        if notes:
            md_lines.append(f"\n> Notes: {notes}")
        md_lines.append("")

        # Choose sensible base layout for GUARD adapter
        if s_idx == 1:
            layout = "cover"
        elif tables:
            layout = "table"
        elif images:
            layout = "two_col" if bullets else "single"
        else:
            layout = "bullets"

        slide_obj: dict[str, Any] = {
            "index": s_idx,
            "section": section,
            "layout": layout,
            "title": title,
            "subtitle": subtitle,
            "bullets": bullets,
            "speaker_notes": notes,
        }
        if tables:
            slide_obj["table"] = tables[0]
            if len(tables) > 1:
                warnings.append(f"slide {s_idx}: {len(tables)} tables found; kept first in slide.table")
        if images:
            slide_obj["images"] = images
        if math_exprs:
            slide_obj["math_latex"] = math_exprs[0]
            if len(math_exprs) > 1:
                warnings.append(f"slide {s_idx}: {len(math_exprs)} math expressions found; refine additional formulas when authoring final spec")
        if vector_count >= 3 and not images and not tables:
            warnings.append(f"slide {s_idx}: contains {vector_count} vector shapes (possible diagram/chart); pass --export-vector-slides to capture PNG")
        slides_raw.append(slide_obj)

    if export_vector_slides and vector_slide_indices and assets_dir is not None:
        snaps = _export_slide_snapshots_via_powerpoint(pptx_path, vector_slide_indices, assets_dir)
        for sn, snap_path in snaps.items():
            sl = slides_raw[sn - 1]
            sl.setdefault("images", []).append({"path": str(snap_path.resolve()), "caption": "", "fit": "contain"})
            if sl.get("layout") == "bullets":
                sl["layout"] = "two_col" if sl.get("bullets") else "single"
            warnings.append(f"slide {sn}: captured vector diagram snapshot -> {snap_path.name}")

    spec: dict[str, Any] = {
        "style_id": style_id,
        "aspect_ratio": "16:9",
        "language": lang,
        "meta": {
            "title": slides_raw[0]["title"] if slides_raw else pptx_path.stem,
            "subtitle": slides_raw[0].get("section", "") if slides_raw else "",
        },
        "slides": slides_raw,
    }
    if template_profile_path and template_profile_path.exists():
        prof = json.loads(template_profile_path.read_text(encoding="utf-8"))
        spec.setdefault("brand", {})["template_pptx"] = str(pptx_path.resolve())
        pal = (prof.get("colors") or {})
        if isinstance(pal, dict) and pal.get("palette"):
            spec["brand"]["palette_override"] = pal["palette"]

    # Validate output against repo slide_spec schema
    if SCHEMA_PATH.exists():
        import jsonschema
        schema = json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))
        jsonschema.validate(spec, schema)

    return spec, "\n".join(md_lines), warnings


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, type=Path, help="Existing .pptx file")
    parser.add_argument("--style", default="standard-clean", help="Target style_id")
    parser.add_argument("--lang", default="vi", choices=["vi", "en", "ja", "multi"])
    parser.add_argument("--out-spec", required=True, type=Path)
    parser.add_argument("--assets-dir", type=Path, default=None)
    parser.add_argument("--out-source", type=Path, default=None)
    parser.add_argument("--template-profile", type=Path, default=None)
    parser.add_argument("--export-vector-slides", action="store_true")
    args = parser.parse_args()

    assets_dir = args.assets_dir or (args.out_spec.parent / "assets")
    spec, md_src, warns = extract_spec(
        args.input,
        args.style,
        lang=args.lang,
        assets_dir=assets_dir,
        template_profile_path=args.template_profile,
        export_vector_slides=args.export_vector_slides,
    )
    args.out_spec.parent.mkdir(parents=True, exist_ok=True)
    args.out_spec.write_text(json.dumps(spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.out_source is not None:
        args.out_source.parent.mkdir(parents=True, exist_ok=True)
        args.out_source.write_text(md_src, encoding="utf-8")
    print(json.dumps({
        "status": "EXTRACTED",
        "slides": len(spec["slides"]),
        "out_spec": str(args.out_spec),
        "out_source": str(args.out_source) if args.out_source else None,
        "warnings": warns,
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
