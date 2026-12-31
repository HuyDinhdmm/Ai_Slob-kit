"""Automated checks for `academic-defense` (S1-13, owner: M2). Run it after every change of the layout:

    python skills/slide-slop/evals/academic_defense/verify_academic_defense.py

1. The three sample decks (one per `deck_type`): valid spec, dry-run, real .pptx, no warning, clean slides.
2. The deck with planted errors: it must not crash, and every planted error must be reported.
3. The kinds of slide that no sample uses: section divider, before/after, timeline.
4. Brand colour and logo; a school template with bars on its master; a school template that is a picture on every slide.
5. The look: readable colours in the three palettes and in the colours of a school; no column with the parts of the deck on the left.
6. Every `composition` with content that fits it, in the three kinds of deck; what the builder says when it does not fit.
7. The twelve drawings, the places marked on a picture, the lines from the signs of a formula; the hints about a dull deck.
8. A chart beside a picture and long names in a narrow page: whole words, numbers beside the bars.
9. The numbers of two sample decks against `evals/slide-slop/sample_source.md` and `sample_results.csv`.
"""

from __future__ import annotations

import csv
import json
import os
import re
import subprocess
import sys
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import jsonschema
from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[3]
SCRIPTS = ROOT / "skills" / "slide-slop" / "scripts"
SAMPLES = ROOT / "evals" / "slide-slop"
OUT = ROOT / ".anti-slop" / "academic_defense_eval"
SCHEMA = json.loads((ROOT / "schemas" / "slide_spec.schema.json").read_text(encoding="utf-8"))
MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
ENV = {**os.environ, "PYTHONUTF8": "1"}  # a Windows console with an old code page cannot print Vietnamese
MIN_PT = 14.5  # the name of the part, with a template; chart labels, references and appendix tables start at 16, everything else at 18
TITLE_PT = {"thesis_defense": 28, "research_talk": 28, "paper_review": 21}  # design, section 2; there the title stands in the margin of the reader

# What the planted deck must report: (slide or "deck", words of the warning).
PLANTED = [
    ("", "deck_type '' is missing or unknown"),
    ("slide 2", "field 'lead_message' does not exist in this style"),
    ("slide 2", "raw LaTeX left in text"),
    ("slide 2", "hint: content fills only"),
    ("slide 3", "text overflows at 20pt"),
    ("slide 3", "words, the limit is 110"),
    ("slide 3", "6 bullets, the limit is 5"),
    ("slide 4", "without source_citation"),
    ("slide 4", "rows are NOT on the slide"),
    ("slide 4", "the main part allows 8x7"),
    ("slide 5", "every row needs 2 cells"),
    ("slide 5", "highlight_rows/highlight_cells/bold_cells outside the table"),
    ("slide 6", "chart NOT on the slide"),
    ("slide 7", "chart needs `unit`"),
    ("slide 7", "bars differ by less than 2%"),
    ("slide 8", "formula is only"),
    ("slide 8", "without source_citation"),
    ("slide 9", "formula NOT on the slide"),
    ("slide 9", "hint: formula without `symbols`"),
    ("slide 10", "4 pictures: only the first 3 are on the slide"),
    ("slide 10", "a marked box is on the slide"),
    ("slide 12", "unrendered content: ['columns']"),
    ("slide 12", "the slide is empty"),
    ("slide 13", "table without explanation"),
    ("slide 13", "source ['7'] is only in the notes"),
    ("slide 14", "timeline NOT on the slide"),
    ("slide 15", "the title is a question"),
    ("slide 15", "is not academic wording"),
    ("slide 15", "composition 'blackboard2' does not exist"),
    ("slide 15", "tone 'xanh' does not exist"),
    ("slide 15", "`emphasis` does nothing any more"),
    ("slide 17", "a scatter point needs both `x` and `y`"),
    ("slide 17", "characters, the limit is 60"),
    ("slide 17", "subtitle is NOT on the slide"),
    ("deck", "needs at least one appendix slide"),
    ("deck", "cited but not in the references slide: ['7', '9']"),
    ("deck", "in the references slide but never cited: ['1']"),
    ("deck", "no slide stands out"),
]


def load(name: str) -> dict:
    return json.loads((HERE / f"sample_{name}_spec.json").read_text(encoding="utf-8"))


def adapter(spec: dict, name: str, dry_run: bool = False) -> tuple[dict, Path]:
    """Run pptx_adapter.py the way the agent does. Returns its JSON answer and the .pptx path."""
    jsonschema.validate(instance=spec, schema=SCHEMA)
    spec_path, out = OUT / f"{name}.json", OUT / f"{name}.pptx"
    spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    command = [sys.executable, str(SCRIPTS / "pptx_adapter.py"), "--spec", str(spec_path), "--out", str(out)]
    done = subprocess.run(command + ["--dry-run"] * dry_run, capture_output=True, text=True, encoding="utf-8", env=ENV)
    if done.returncode:
        raise RuntimeError(f"pptx_adapter.py: {done.stderr.strip()[-600:]}")
    return json.loads(done.stdout), out


def real_warnings(answer: dict) -> list[str]:
    """Warnings about the content. A missing logo, template or presenter is normal: the samples name nobody."""
    return [w for w in answer["warnings"] if not any(word in w for word in ("template_pptx", "logo", "meta.presenter"))]


def frames(shape):
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for one in shape.shapes:
            yield from frames(one)
        return
    if shape.has_text_frame:
        yield shape.text_frame
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                yield cell.text_frame


def words_of(slide) -> str:
    """Every word on the slide. The builder ties some words together with a space that cannot be broken."""
    return "\n".join(frame.text for shape in slide.shapes for frame in frames(shape)).replace("\u00a0", " ")


def overlaps(slide) -> list[str]:
    """Pairs of blocks of content that cover each other. Fields of colour, marks and the lines of a formula lie under or over others on purpose."""
    solid = [s for s in slide.shapes if s.width is not None and (s.has_chart or s.has_table or s.name == "Illustration" or s.has_text_frame and s.text_frame.text.strip())]
    found = []
    for k, one in enumerate(solid):
        for other in solid[k + 1:]:
            across = min(one.left + one.width, other.left + other.width) - max(one.left, other.left)
            down = min(one.top + one.height, other.top + other.height) - max(one.top, other.top)
            if across > Inches(0.08) and down > Inches(0.08):
                found.append(f"'{one.name}' và '{other.name}' đè lên nhau")
    return found


def _same(shown: str, asked: str) -> bool:
    return shown.replace("\u00a0", " ").strip() == asked.replace("**", "").strip()


def look_at(path: Path, spec: dict) -> list[str]:
    """Read the .pptx back and list everything that breaks the design rules."""
    errors = []
    with zipfile.ZipFile(path) as package:
        if package.testzip():
            errors.append("file .pptx bị hỏng")
        for name in package.namelist():
            if re.match(r"ppt/(slides|charts)/[^/]+\.xml", name) and b"gradFill" in package.read(name):
                errors.append(f"{name}: có màu chuyển (gradient)")
    prs = Presentation(str(path))
    if len(prs.slides) != len(spec["slides"]):
        errors.append(f"có {len(prs.slides)} slide, cần {len(spec['slides'])}")
    titles = []
    for number, (slide, data) in enumerate(zip(prs.slides, spec["slides"]), start=1):
        say = lambda text: errors.append(f"slide {number}: {text}")  # noqa: B023, E731 (used at once)
        title = slide.shapes.title
        titles.append(title.text_frame.text.strip() if title is not None else "")
        if not titles[-1]:
            say("không có tiêu đề thật (title placeholder)")
        for shape in slide.shapes:
            right, bottom = shape.left + shape.width, shape.top + shape.height
            if min(shape.left, shape.top) < 0 or right > prs.slide_width + 9525 or bottom > prs.slide_height + 9525:
                say(f"'{shape.name}' nằm ngoài slide")
            drawing = shape.shape_type == MSO_SHAPE_TYPE.GROUP
            if shape.shape_type is not None and (drawing or shape.has_chart or shape.has_table or shape._element.tag == qn("p:pic")):
                if not shape._element.xpath(".//p:cNvPr")[0].get("descr") and shape.name != "Template ornament":
                    say(f"'{shape.name}' thiếu mô tả thay thế (alt text)")
            for frame in frames(shape):
                for paragraph in frame.paragraphs:
                    if paragraph.text.lstrip().startswith(("• ", "- ")):
                        say(f"dấu đầu dòng gõ tay: '{paragraph.text[:30]}'")
                    for run in paragraph.runs:
                        if run.text.strip() and run.font.size is not None and run.font.size.pt < MIN_PT:
                            say(f"chữ {run.font.size.pt:g}pt: '{run.text[:30]}'")
                        if re.search(r"\\[a-zA-Z]+|\$[^\d\s]", run.text):
                            say(f"còn LaTeX dạng chữ: '{run.text[:30]}'")
        if data.get("math_latex") and not list(slide._element.iter(MATH)):
            say("công thức không sửa được trong PowerPoint")
        shown, citation = words_of(slide), data.get("source_citation")
        for text in overlaps(slide):
            say(text)
        if any(shape.name == "Parts" for shape in slide.shapes):
            say("có cột mục ở mép trái")
        if slide._element.xpath(".//a:fld[@type='slidenum']"):
            say("có số trang")
        if citation and citation in shown:
            say("có dòng nguồn trên slide")
        if citation and citation not in slide.notes_slide.notes_text_frame.text:
            say("nguồn không có trong ghi chú người nói")
        if len(data.get("images") or []) == 1 and data["images"][0].get("caption") and data["images"][0]["caption"] in shown:
            say("mô tả ảnh hiện trên slide")
        sizes = [run.font.size.pt for shape in slide.shapes for frame in frames(shape) for paragraph in frame.paragraphs for run in paragraph.runs
                 if run.font.size is not None and _same(frame.text, data.get("callout") if data.get("composition") == "statement" and data.get("callout") else data["title"])]
        least = TITLE_PT.get(spec.get("deck_type"), 28) - (2 if spec.get("brand") else 0)  # a template leaves less room
        if not sizes or max(sizes) < least:
            say(f"tiêu đề '{data['title'][:30]}' chỉ {max(sizes, default=0):g}pt, thấp nhất là {least}pt")
        if data.get("speaker_notes") and "[Nói]" not in slide.notes_slide.notes_text_frame.text:
            say("mất speaker_notes")
    errors += [f"tiêu đề trùng nhau: '{t}'" for t in {t for t in titles if titles.count(t) > 1}]
    return errors


def check_sample(name: str) -> list[str]:
    spec = load(name)
    plan, _ = adapter(spec, name, dry_run=True)
    answer, path = adapter(spec, name)
    errors = [f"cảnh báo không mong đợi: {w}" for w in real_warnings(answer)]
    if plan["status"] != "DRY_RUN" or len(plan.get("zone_plans") or []) != len(spec["slides"]):
        errors.append("--dry-run không trả về đủ zone_plans")
    if answer["layout_used"] != "academic_defense":
        errors.append(f"dựng bằng layout '{answer['layout_used']}'")
    return errors + look_at(path, spec)


def check_planted() -> list[str]:
    answer, path = adapter(load("planted_errors"), "planted_errors")
    Presentation(str(path))
    return [f"không báo lỗi đã cài: {where} {words}".strip() for where, words in PLANTED
            if not any(w.startswith(f"{where}:" if where else "") and words in w for w in answer["warnings"])]


def check_other_kinds() -> list[str]:
    spec = load("thesis_defense")
    spec["slides"][1:1] = [
        {"layout": "section_divider", "section": "1. Phần thử", "title": "Trang ngăn phần", "subtitle": "Câu giới thiệu phần này"},
        {"layout": "as_is_to_be", "title": "Trước và sau", "columns": [
            {"title": "Cách cũ", "bullets": ["Ý một của cách cũ, có thêm điều kiện đo", "Ý hai của cách cũ, có thêm lý do", "Ý ba của cách cũ, có thêm ví dụ"]},
            {"title": "Cách mới", "bullets": ["Ý một của cách mới, có thêm điều kiện đo", "Ý hai của cách mới, có thêm lý do", "Ý ba của cách mới, có thêm ví dụ"]}]},
        {"layout": "milestone_timeline", "title": "Các mốc", "milestones": [
            {"date": f"Mốc {k}", "title": f"Việc {k}", "detail": f"Mô tả ngắn của việc {k}", "highlight": k == 3} for k in range(1, 5)],
         "bullets": ["**Căn cứ:** Lý do của các mốc", "**Hàm ý:** Điều rút ra từ các mốc"]}]
    for number, slide in enumerate(spec["slides"], start=1):
        slide["index"] = number
    answer, path = adapter(spec, "other_kinds")
    errors = [f"cảnh báo không mong đợi: {w}" for w in real_warnings(answer)] + look_at(path, spec)
    for number, slide in enumerate(list(Presentation(str(path)).slides)[1:4], start=2):
        shown = words_of(slide)
        for text in re.findall(r'"(?:title|subtitle|detail|date)": "([^"]+)"', json.dumps(spec["slides"][number - 1], ensure_ascii=False)):
            if text not in shown:
                errors.append(f"slide {number}: thiếu chữ '{text}'")
    return errors


def bar(master, top: float, height: float) -> None:
    """A coloured bar across the slide, like the header and footer of a school template."""
    shape = etree.fromstring(
        '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<p:nvSpPr><p:cNvPr id="{9000 + int(top * 10)}" name="Bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="{Inches(top)}"/>'
        f'<a:ext cx="{Inches(13.333)}" cy="{Inches(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="1B4F72"/></a:solidFill></p:spPr></p:sp>')
    master.shapes._spTree.insert(2, shape)


def check_brand() -> list[str]:
    logo = OUT / "logo.png"
    Image.new("RGBA", (360, 100), (122, 31, 61, 255)).save(logo, dpi=(300, 300))
    spec = load("thesis_defense")
    spec["brand"] = {"logo_path": str(logo), "logo_position": "top_right", "palette_override": {"accent": "#7A1F3D"},
                     "show_page_number": True, "show_source_line": True}  # both do nothing here: this style has no footer
    answer, path = adapter(spec, "brand")
    errors = real_warnings(answer) + look_at(path, spec)
    if not all(any(s._element.tag == qn("p:pic") for s in slide.shapes) for slide in Presentation(str(path)).slides):
        errors.append("có slide thiếu logo")
    with zipfile.ZipFile(path) as package:
        if b"7A1F3D" not in package.read("ppt/slides/slide8.xml") or b"7A1F3D" not in package.read("ppt/theme/theme1.xml"):
            errors.append("màu thương hiệu không được dùng")
    return errors


def check_template() -> list[str]:
    """A school template: header and footer bars on the master, a dark cover, and one sample slide to throw away."""
    template, merged = OUT / "template.pptx", OUT / "template_merged.json"
    school = Presentation()
    school.slide_width, school.slide_height = Inches(13.333), Inches(7.5)
    bar(school.slide_master, 0, 0.8)
    bar(school.slide_master, 7.1, 0.4)
    cover = school.slide_layouts[0].background.fill
    cover.solid()
    cover.fore_color.rgb = RGBColor(0x12, 0x35, 0x52)
    school.slides.add_slide(school.slide_layouts[0]).shapes.title.text = "SLIDE MẪU CŨ"
    school.save(str(template))

    spec, base = load("thesis_defense"), OUT / "template_base.json"
    base.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    subprocess.run([sys.executable, str(SCRIPTS / "extract_template.py"), "--input", str(template), "--mode", "hybrid", "--out-dir",
                    str(OUT / "template_assets"), "--out-profile", str(OUT / "template_profile.json"), "--inject-spec", str(base),
                    "--out-spec", str(merged)], check=True, capture_output=True, env=ENV)
    spec = json.loads(merged.read_text(encoding="utf-8"))
    answer, path = adapter(spec, "template")
    errors, prs = [w for w in real_warnings(answer) if "hint:" not in w] + look_at(path, spec), Presentation(str(path))
    if "SLIDE MẪU CŨ" in "".join(f.text for slide in prs.slides for s in slide.shapes for f in frames(s)):
        errors.append("slide mẫu cũ của template còn sót lại")
    if prs.slides[0].slide_layout != prs.slide_layouts[0] or prs.slides[0].shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb != RGBColor(255, 255, 255):
        errors.append("bìa không dùng trang bìa của template, hoặc chữ tối trên nền tối")
    errors += [f"slide {n}: '{s.name}' đè lên dải màu của template" for n, slide in enumerate(prs.slides, start=1) if n > 1
               for s in slide.shapes if s.top < Inches(0.8) or s.top + s.height > Inches(7.1)]
    return errors


def check_picture_template() -> list[str]:
    """A school template that is one picture on every slide, as many schools make it: a dark cover, and content slides with an ornament at the bottom."""
    template, merged, base = OUT / "picture_template.pptx", OUT / "picture_merged.json", OUT / "template_base.json"
    school = Presentation()
    school.slide_width, school.slide_height = Inches(13.333), Inches(7.5)
    for k in range(5):
        picture = Image.new("RGB", (1600, 900), (12, 74, 110) if k in (0, 4) else (255, 255, 255))
        draw = ImageDraw.Draw(picture)
        draw.ellipse((-300, 760, 1900, 1500), fill=(245, 200, 40) if k in (0, 4) else (12, 74, 110))
        picture.save(OUT / "ground.png")
        school.slides.add_slide(school.slide_layouts[6]).shapes.add_picture(str(OUT / "ground.png"), 0, 0, school.slide_width, school.slide_height)
    school.save(str(template))
    errors = []
    base = OUT / "picture_base.json"
    for kind in ("thesis_defense", "research_talk", "paper_review"):
        base.write_text(json.dumps(load(kind), ensure_ascii=False), encoding="utf-8")
        subprocess.run([sys.executable, str(SCRIPTS / "extract_template.py"), "--input", str(template), "--mode", "hybrid", "--out-dir", str(OUT / "picture_assets"),
                        "--out-profile", str(OUT / "picture_profile.json"), "--inject-spec", str(base), "--out-spec", str(merged)], check=True, capture_output=True, env=ENV)
        spec = json.loads(merged.read_text(encoding="utf-8"))
        answer, path = adapter(spec, f"picture_{kind}")
        errors += [f"{kind}: {e}" for e in [*(w for w in real_warnings(answer) if "hint:" not in w), *look_at(path, spec)]]
        slides = list(Presentation(str(path)).slides)
        plain = [n for n, slide in enumerate(slides, start=1) if not slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill")]
        errors += [f"{kind}: slide {plain} không có ảnh nền của trường"] * bool(plain)
    return errors


def fill_of(shape) -> str:
    found = shape._element.xpath("./p:spPr/a:solidFill/a:srgbClr/@val")
    return found[0] if found else ""


# (words, ground): every pair of colours the builder uses for text.
LARGE = 4.0  # the labels on a solid field are bold and at least 18pt
PAIRS = [("on_accent", "accent"), ("key", "accent"), ("on_highlight", "highlight"), ("text", "highlight"), ("highlight_deep", "highlight"), ("text", "accent_mid"), ("text", "accent_soft"),
         *((ink, ground) for ink in ("text", "muted", "accent_ink", "highlight_ink", "third") for ground in ("background", "accent_tint", "highlight_tint"))]
SCHOOLS = [("#075289", "#FBDE06"), ("#7A1F3D", "#E2B457"), ("#B3122B", "#1B4F72"), ("#0A8F5A", "#F28C28"), ("#1A1A1A", "#D9A21B"), ("#F2B705", "#1B3A8A"), ("#6A2C91", "#6A2C91")]


def check_look() -> list[str]:
    sys.path[:0] = [str(SCRIPTS), str(SCRIPTS.parent / "layouts")]
    from academic_defense import contrast, from_school, full_palette
    import yaml
    style = yaml.safe_load((SCRIPTS.parent / "styles" / "academic-defense.yaml").read_text(encoding="utf-8"))
    looks = {kind: full_palette({**style["palette"], **(art.get("palette") or {})}) for kind, art in style["deck_types"].items()}
    for accent, second in SCHOOLS:
        looks[f"màu trường {accent} {second}"] = full_palette(from_school(style["palette"], {"accent": accent, "accent_secondary": second}))
    return [f"{name}: chữ {words} trên nền {ground}: tương phản {contrast(palette[words], palette[ground]):.1f}, cần {LARGE if words == 'key' else 4.5}"
            for name, palette in looks.items() for words, ground in PAIRS if contrast(palette[words], palette[ground]) < (LARGE if words == "key" else 4.45)]


def drawings() -> dict[str, dict]:
    """The twelve drawings, with small numbers that only test the builder."""
    return {
        "distributions": {"unit": "x", "note": "Test", "marker": {"x": 4, "label": "x = 4"},
                          "curves": [{"label": "A", "mean": 0, "sd": 2, "weight": 0.5}, {"label": "B", "mean": 5, "sd": 2, "weight": 0.5, "highlight": True}]},
        "series": {"rows": [{"name": "One", "missing": [3, 7]}, {"name": "Two", "values": [1, 2, None, 4, 3, 5]}]},
        "combine": {"parts": [{"name": "A", "text": "first question", "sketch": "mixture"}, {"name": "B", "text": "second question", "sketch": "chain"}, {"name": "C", "text": "the answer", "sketch": "mixtures"}]},
        "curves": {"panels": [{"title": "Sigmoid", "function": "sigmoid"}, {"title": "Points", "points": [{"x": 1, "y": 3}, {"x": 2, "y": 2}, {"x": 3, "y": 1.5}]}]},
        "mixtures": {"columns": ["t", "t+1", "t+2"], "rows": [{"name": "Static", "weights": [[1, 0.7], [1, 0.7], [1, 0.7]]}, {"name": "Dynamic", "weights": [[1, 0.3], [0.6, 0.7], [0.3, 1]]}]},
        "shift": {"labels": ["a", "b", "c"], "before": {"label": "Before", "values": [0, 1, 0]}, "after": {"label": "After", "values": [0.1, 0.7, 0.2]}},
        "proportion": {"unit": "%", "parts": [{"label": "Training", "value": 70}, {"label": "Validation", "value": 15}, {"label": "Test", "value": 15, "highlight": True}]},
        "ranges": {"rows": [{"name": "Parameters", "low": 768, "high": 1.5e9, "low_label": "768", "high_label": "1.5 B"}, {"name": "Tokens", "low": 2.2e7, "high": 2.3e10}]},
        "circles": {"items": [{"name": "Compute", "value": 10, "label": "×10"}, {"name": "Model", "value": 5.4, "label": "×5.4"}, {"name": "Data", "value": 1.9, "label": "×1.9"}]},
        "arcs": {"nodes": [{"name": "Day 1", "label": "20", "weight": 0.6}, {"name": "Day 2", "label": "?", "target": True}, {"name": "Day 3", "label": "26", "weight": 0.6}, {"name": "Day 4", "label": "30", "weight": 0.1}]},
        "grid": {"rows": ["a", "b"], "columns": ["1", "2", "3"], "cells": [[1, None, 3], [None, 5, 6]], "legend": {"observed": "seen", "missing": "missing"}},
        "exchange": {"blocks": [{"name": "One", "detail": ["reads the data"], "input": "data"}, {"name": "Two", "detail": "predicts", "output": "answer", "highlight": True}],
                     "links": [{"from": 0, "to": 1, "label": "state"}]}}


def check_compositions() -> list[str]:
    """The same content in every composition that can hold it. The words and numbers come from the samples."""
    base, errors, looks = load("research_talk"), [], {}
    cover, number, points, steps, formula, table, chart, ending = base["slides"][:8]
    halves = {"layout": "as_is_to_be", "section": points["section"], "columns": [
        {"title": pair[2:].split(":**")[0], "bullets": [pair.split(":** ")[1], points["bullets"][2].split(":** ")[1]]} for pair in points["bullets"][:2]]}
    asked = [(table, "margin"), (chart, "spotlight"), (table, "full"), (chart, "mirror"), (points, "ledger"), (ending, "statement"), (points, "pillars"), (steps, "stairs"),
             (halves, "versus"), (chart, "margin"), (number, "metrics"), (points, "numbered"), (chart, "full"), (table, "spotlight"), (formula, "anatomy"), (formula, "margin"),
             (points, "cards"), (table, "bento"), (formula, "blackboard")]  # the last three are old names
    sys.path[:0] = [str(SCRIPTS.parent / "layouts")]
    from academic_defense import COMPOSITIONS, RENAMED
    errors += [f"bố cục '{name}' chưa được thử" for name in {*COMPOSITIONS, *RENAMED} - {name for _, name in asked}]
    for kind in ("thesis_defense", "research_talk", "paper_review"):
        spec = {**base, "deck_type": kind, "slides": [cover]}
        for k, (data, name) in enumerate(asked, start=1):
            slide = {**data, "composition": name, "title": f"{name} {k}"}
            slide.pop("title_kind", None)
            if data is ending:
                slide["bullets"] = ending["bullets"][:3]
            if name in ("spotlight", "mirror") and data is chart:
                slide["bullets"] = chart["bullets"][1:]
            spec["slides"].append(slide)
        spec["slides"] += [{**points, "composition": "margin", "title": "Sai loại"}, *base["slides"][8:]]
        spec["slides"] = [{**slide, "index": k} for k, slide in enumerate(spec["slides"], start=1)]
        answer, path = adapter(spec, f"compositions_{kind}")
        said = [w for w in real_warnings(answer) if "hint:" not in w and "appendix" not in w]
        wrong = [w for w in said if "does not suit this content" in w]
        errors += [f"{kind}: {w}" for w in said if w not in wrong] + [f"{kind}: {e}" for e in look_at(path, spec)]
        if len(wrong) != 1:
            errors.append(f"{kind}: không báo bố cục sai loại nội dung")
        slides = list(Presentation(str(path)).slides)
        looks[kind] = [tuple(sorted((s.left, s.top, s.width, s.height, fill_of(s)) for s in slides[k].shapes)) for k in (0, 1, 11)]
        shapes = {name: tuple(sorted((s.left, s.top, s.width, s.height) for s in slide.shapes)) for (_, name), slide in zip(asked[:16], slides[1:])}
        if kind != "paper_review" and len({shapes[n] for n in ("margin", "full", "spotlight", "mirror", "ledger", "pillars", "numbered", "metrics", "stairs", "versus", "anatomy", "statement")}) != 12:
            errors.append(f"{kind}: hai bố cục khác tên nhưng vẽ giống nhau")
    if any(len({look[k] for look in looks.values()}) != 3 for k in range(3)):
        errors.append("ba kiểu slide trông giống nhau")
    return errors


def check_drawings() -> list[str]:
    """Drawings, marks and coloured signs reach the slide; a wrong value is reported and never stops the deck."""
    picture = OUT / "marks.png"
    Image.new("RGB", (1600, 1100), (225, 225, 225)).save(picture)
    sys.path[:0] = [str(SCRIPTS.parent / "layouts")]
    from academic_defense import ILLUSTRATIONS
    base, errors = load("research_talk"), [f"hình minh họa '{name}' chưa được thử" for name in ILLUSTRATIONS if name not in drawings()]
    points, formula, notes = base["slides"][2], base["slides"][4], ["**One:** The first place on the picture", "**Two:** The second place on the picture"]
    slide = {"layout": "two_col", "section": points["section"], "bullets": notes, "source_citation": "Paper, Section 9"}
    image = {"images": [{"path": str(picture), "caption": "A grey test picture"}]}
    slides = [base["slides"][0], *({**slide, "title": f"Drawing {kind}", "illustration": {"type": kind, **data}} for kind, data in drawings().items()),
              {**slide, **image, "title": "Marks", "marks": [{"x": 0.2, "y": 0.3}, {"x": 0.8, "y": 0.6}]}, {**formula, "title": "Signs"},
              {**slide, "title": "Wrong drawing", "illustration": {"type": "pie"}}, {**slide, "title": "Wrong data", "illustration": {"type": "grid", "rows": ["a"]}},
              {**slide, **image, "title": "Wrong marks", "marks": [{"x": 0.2, "y": 0.3}]}]
    last = len(drawings()) + 1
    for kind in ("research_talk", "thesis_defense", "paper_review"):
        spec = {**base, "deck_type": kind, "slides": [{**data, "index": k} for k, data in enumerate(slides, start=1)]}
        answer, path = adapter(spec, f"drawings_{kind}")
        planted = {last + 3: "illustration 'pie' NOT on the slide", last + 4: "grid needs `rows`", last + 5: "`marks` needs one"}
        errors += [f"{kind}: không báo: slide {n} {words}" for n, words in planted.items() if not any(w.startswith(f"slide {n}:") and words in w for w in answer["warnings"])]
        errors += [f"{kind}: {w}" for w in real_warnings(answer) if "hint:" not in w and "references" not in w and not any(w.startswith(f"slide {n}:") for n in planted)]
        errors += [f"{kind}: {e}" for e in look_at(path, spec)]
        built = list(Presentation(str(path)).slides)
        errors += [f"{kind}: slide {n}: thiếu hình minh họa" for n in range(2, last + 1) if not any(s.name == "Illustration" for s in built[n - 1].shapes)]
        if not {"1", "2"} <= {frame.text.strip() for s in built[last].shapes for frame in frames(s)}:
            errors.append(f"{kind}: thiếu số đánh trên hình")
        inks = {run.get("val") for math in built[last + 1]._element.iter(MATH) for run in math.iter(qn("a:srgbClr"))}
        lines = [s for s in built[last + 1].shapes if s.name == "Leader"]
        if len(inks) < 5 or len(lines) != len(formula["symbols"]):  # four signs and the plain colour
            errors.append(f"{kind}: ký hiệu của công thức: {len(inks)} màu, {len(lines)} đường dẫn")
    return errors


def check_narrow() -> list[str]:
    """A chart beside a picture, and rows in the narrow page of a paper_review: no broken word, no number on its bar, no lost name."""
    picture = OUT / "narrow.png"
    Image.new("RGB", (1600, 1100), (225, 225, 225)).save(picture)
    sys.path[:0] = [str(SCRIPTS.parent / "layouts")]
    from academic_defense import NUMBER_SHARE, _longest_word, _width
    base, errors = load("research_talk"), []
    chart = {**base["slides"][6]["chart"], "type": "bar"}
    slide = {"layout": "bullets", "section": base["slides"][2]["section"], "bullets": base["slides"][2]["bullets"][:2], "source_citation": "Paper, Table 4"}
    rows = ["**Generalisation:** Measured on data of another year", "**Cost:** Parameters and training time are reported"]
    slides = [base["slides"][0], {**slide, "title": "Chart and picture", "chart": chart, "images": [{"path": str(picture), "caption": "A grey test picture"}]},
              {**slide, "title": "Long names", "bullets": rows, "composition": "ledger"}]
    for kind in ("research_talk", "thesis_defense", "paper_review"):
        answer, path = adapter({**base, "deck_type": kind, "slides": [{**data, "index": k} for k, data in enumerate(slides, start=1)]}, f"narrow_{kind}")
        errors += [f"{kind}: {w}" for w in real_warnings(answer) if w.startswith(("slide 2:", "slide 3:")) and "hint:" not in w]
        built = list(Presentation(str(path)).slides)
        found = [s for s in built[1].shapes if s.has_chart]
        if len(found) != 1:
            errors.append(f"{kind}: {len(found)} biểu đồ, cần 1")
            continue
        plot = found[0].chart
        pt, wide = plot.plots[0].data_labels.font.size.pt, found[0].width / 914400
        number = max(_width(f"{v:,}", pt, True) for v in chart["values"])
        if number > NUMBER_SHARE * wide + 0.01:
            errors.append(f"{kind}: số dài {number:.2f} in trong biểu đồ rộng {wide:.2f} in, PowerPoint sẽ đè số lên cột")
        if plot.category_axis._element.find(qn("c:tickLblSkip")) is None:
            errors.append(f"{kind}: biểu đồ thấp có thể mất tên cột")
        names = [s for s in built[2].shapes if s.has_text_frame and s.text_frame.text.strip() == "Generalisation"]
        if len(names) != 1 or _longest_word("Generalisation", names[0].text_frame.paragraphs[0].runs[0].font.size.pt, True) > names[0].width / 914400:
            errors.append(f"{kind}: nhãn 'Generalisation' bị gãy chữ")
    return errors


def check_rhythm() -> list[str]:
    """A dull deck is reported, so the agent changes it."""
    base = load("research_talk")
    table, formula, words = base["slides"][5], base["slides"][4], base["slides"][2]
    cases = {"rhythm": ([*({**table, "composition": "margin", "title": f"Table {k}"} for k in range(1, 7)), *({**formula, "title": f"Formula {k}"} for k in range(1, 4))],
                        ("have the same composition and ground (margin", "main slides explain a formula")),
             "words": ([{**words, "title": f"Words {k}"} for k in range(1, 9)], ("main slides are text only", "no slide stands out"))}
    errors = []
    for name, (chosen, hints) in cases.items():
        slides = [base["slides"][0], *chosen, *base["slides"][8:]]
        answer, _ = adapter({**base, "slides": [{**data, "index": k} for k, data in enumerate(slides, start=1)]}, name)
        errors += [f"không gợi ý: {hint}" for hint in hints if not any(hint in w for w in answer["warnings"])]
    return errors


def check_numbers() -> list[str]:
    source = SAMPLES / "sample_source.md"
    text, errors = source.read_text(encoding="utf-8").replace(",", ""), []
    with open(SAMPLES / "sample_results.csv", encoding="utf-8", newline="") as file:
        for row in csv.DictReader(file):
            errors += [f"sample_results.csv: {row['metric']} = {row[k]} không có trong sample_source.md"
                       for k in list(row)[3:] if row[k] and not re.search(rf"(?<![\d.]){re.escape(row[k])}(?![\d.]*\d)", text)]
    sys.path.insert(0, str(SCRIPTS))
    from check_anti_fabrication import run_audit
    for name in ("thesis_defense", "research_talk"):
        report = run_audit(spec_path=str(HERE / f"sample_{name}_spec.json"), source_path=str(source),
                           evidence_path=str(SAMPLES / "sample_results.csv"), plan_path=None, pptx_path=None, final=True)
        errors += [f"{name}, {f['location']}: {f['message']}" for f in report["findings"] if f["severity"] == "CRITICAL"]
    return errors


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    OUT.mkdir(parents=True, exist_ok=True)
    cases = [
        ("Mẫu thesis_defense: đúng schema, không cảnh báo, slide sạch", lambda: check_sample("thesis_defense")),
        ("Mẫu research_talk: đúng schema, không cảnh báo, slide sạch", lambda: check_sample("research_talk")),
        ("Mẫu paper_review: đúng schema, không cảnh báo, slide sạch", lambda: check_sample("paper_review")),
        (f"Slide cài sẵn lỗi: báo đủ {len(PLANTED)} lỗi", check_planted),
        ("Trang ngăn phần, trước/sau, mốc thời gian: vẽ đủ chữ, không cảnh báo", check_other_kinds),
        ("Màu và logo của trường; không có số trang, dòng nguồn dù có yêu cầu", check_brand),
        ("Template của trường có dải màu ở trang chủ: giữ nền, tránh dải màu, bỏ slide mẫu cũ", check_template),
        ("Template của trường là ảnh nền: giữ ảnh ở mọi slide, cả ba kiểu", check_picture_template),
        ("Màu chữ đủ tương phản: ba kiểu slide và bảy cặp màu của trường", check_look),
        ("Mười hai bố cục (composition) ở cả ba kiểu slide: vẽ được, không cảnh báo, ba kiểu khác nhau", check_compositions),
        ("Mười hai loại hình minh họa, số đánh trên hình, đường dẫn từ ký hiệu; dữ liệu sai thì báo", check_drawings),
        ("Biểu đồ và nhãn trong chỗ hẹp: không gãy chữ, số không đè lên cột", check_narrow),
        ("Bộ slide đơn điệu: có gợi ý sửa", check_rhythm),
        ("Số trên slide khớp sample_source.md và sample_results.csv", check_numbers),
    ]
    def run(check) -> list[str]:
        try:
            return check()
        except Exception as error:  # one broken case must not hide the others
            return [f"{type(error).__name__}: {error}"]

    failed = 0
    with ThreadPoolExecutor(max_workers=4) as pool:  # every case writes its own files
        results = list(pool.map(run, [check for _, check in cases]))
    for (name, _), errors in zip(cases, results):
        failed += bool(errors)
        print(f"[{'FAIL' if errors else 'PASS'}] {name}")
        for text in errors:
            print(f"       - {text}")
    print(f"\n{len(cases) - failed}/{len(cases)} đạt. File đã dựng: {OUT.relative_to(ROOT).as_posix()}/")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
