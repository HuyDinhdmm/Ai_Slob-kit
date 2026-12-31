"""Layout for academic-defense (Owner: Lê Minh, ticket S1-13).

`build_plan` only answers `pptx_adapter.py --dry-run`. `render` draws the real slides, following
references/academic_defense/academic_defense_design.md:
- each deck_type has its own page: thesis_defense (title with a mark on the left edge, a solid half page for worked examples),
  research_talk (the whole page takes a light colour), paper_review (the reader's margin on the left, the paper on the right);
- a slide is one piece of evidence (formula, table, chart, picture, drawing, steps, numbers) and open text around it, without frames;
- twelve compositions say where the text stands (`composition`). Without it the builder tries several and keeps the best one;
- sizes are searched, not fixed: the text goes from 26 down to 20 points, and pictures and charts take the room that is left;
- a formula page draws a line from each sign to its meaning, in the same colour;
- with a template of a school, the colours come from the school and the page stays clear of its artwork;
- everything is native: equations, tables, charts and drawings can be edited in PowerPoint;
- no source line, no page number, no lead line under the title, no caption under a picture: the source goes to the speaker notes;
- text is measured before it is drawn. What does not fit, and what is in the spec but not on the slide, is reported as a warning.

Measures are pixels on a page of 1280 x 720. 96 pixels are one inch, so a size in points is the real size on a 13.33 inch slide.
A template with another size gets the same drawing, enlarged at the end (`_enlarge`).
"""

from __future__ import annotations

import colorsys
import io
import json
import math
import re
import sys
import unicodedata
from functools import lru_cache
from pathlib import Path
from typing import NamedTuple

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

for _folder in ("scripts", "layouts"):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / _folder))
from render_math_omml import NS_A14, MathRenderError, add_formula, formula_room, latex_to_omml, symbol_places  # noqa: E402
from pptx_adapter import ZonePlan, find_unrendered_keys, set_notes  # noqa: E402

EMU = 914400
PX = 1 / 96                 # one pixel of the design, in inches
LEAD, HEAD_LEAD = 1.3, 1.2  # line height of the text and of the labels, in points for each point of font size
SINGLE = 1.2                # height of a line of Arial with single spacing in PowerPoint, measured in the program
# Font sizes by role: (normal, minimum). `font_pt` of the style YAML replaces them (design, section 2).
SIZES = {"title": (32, 28), "section": (24, 16), "body": (26, 20), "table": (28, 18), "appendix_table": (22, 16), "chart": (20, 16),
         "cover_title": (43, 28), "cover_detail": (22, 18), "formula": (84, 26)}
TITLE_LINES = 2
TITLE_CHARS = {"topic_title": 60, "action_title": 90}
SCALES = (1.35, 1.2, 1.08, 0.98, 0.88, 0.78, 0.68, 0.58)  # how large the evidence is drawn, tried in this order
LEAST_FILLED = 0.68         # below this share of the height, the slide looks unfinished
LAST_RESORT_PT = 14
SAME_IN_A_ROW = 3           # so many slides with the same composition and ground, then a change

EVIDENCE = ("math_latex", "math_png_path", "table", "chart", "images", "code_block", "quote")
STRUCTURES = ("columns", "milestones", "stages", "steps", "symbols", "illustration", "metrics", "side_notes")  # drawn by this file only, not tracked by the adapter
NOT_CONTENT = ("cover", "closing", "section_divider", "references", "toc")
# Fields an agent may borrow from another style. They would disappear without a word, so they are reported.
BORROWED = {"lead_message": "bullets", "lead": "bullets", "body": "bullets", "text": "bullets", "content": "bullets", "description": "bullets",
            "left": "columns", "right": "columns", "timeline": "milestones", "cards": "bullets", "kpis": "metrics", "items": "bullets"}
COMPOSITIONS = ("margin", "mirror", "full", "spotlight", "anatomy", "metrics", "ledger", "numbered", "pillars", "stairs", "versus", "statement")
# Names of the first version of this style. They still work.
RENAMED = {"cards": "", "bento": "", "blackboard": "anatomy"}
TONES = ("plain", "tint", "sand")
PART_NUMBER = re.compile(r"\s*(?:phần|chương|mục|part|chapter|section)?\s*(\d{1,2}|[IVX]{1,4})(?=[.:)\s]|$)", re.I)
LABELLED = re.compile(r"^\s*\*\*(.+?)\*\*\s*[:：]?\s*(.*)$", re.S)
RAW_LATEX = re.compile(r"(?<!:)\\[A-Za-z]{2,}|[_^]\{|\\[()\[\]]|\$[A-Za-z(][^$]*\$")
FIRST_PERSON = re.compile(r"\b(chúng tôi|chúng em|nhóm em|em đề xuất|nhóm đề xuất|we propose|our (?:method|model|approach|results?))\b", re.I)
# Words of a chat or of an advertisement. An academic slide states facts and says whose they are (design, section 2.3).
INFORMAL = re.compile(r"\b(thấy gì|vì sao|tại sao|mấu chốt|là gì|nếu chỉ nhớ|cần nhớ|tôi nghĩ|theo tôi|vượt trội|ấn tượng|đột phá|tuyệt vời|đáng kinh ngạc|"
                      r"rất hay|rõ ràng là|hiển nhiên|why(?: [a-z]+){0,3}:|remarkabl[ey]|impressive|groundbreaking|obviously|amazing|i think|in my opinion)(?!\w)", re.I)
NUMBER = re.compile(r"^[<>≈~+\-−±]*\s*\d[\d.,\s]*(?:%|°?[A-Za-zµ/²³]{1,8}|[×x]\s*10\S*)?(?:\s*(?:±|\+/-)\s*[\d.,]+\s*%?)?$")
WORDS = {"vi": {"source": "Nguồn", "appendix": "Phụ lục", "up": "cao hơn là tốt hơn", "down": "thấp hơn là tốt hơn",
                "axis": "Trục tung không bắt đầu từ 0", "missing": "Thiếu ảnh", "pictures": "Hình trên slide", "symbols": "Ký hiệu", "figure": "Hình",
                "presenter": "Người trình bày", "paper_review": "Trình bày bài báo", "references": "Tài liệu tham khảo", "toc": "Mục lục",
                "past": "Quá khứ", "future": "Cần dự báo"},
         "en": {"source": "Source", "appendix": "Appendix", "up": "higher is better", "down": "lower is better",
                "axis": "The vertical axis does not start at 0", "missing": "Missing picture", "pictures": "Pictures on the slides", "symbols": "Symbols",
                "figure": "Figure", "presenter": "Presenter", "paper_review": "Paper review", "references": "References", "toc": "Contents",
                "past": "History", "future": "To forecast"}}


def build_plan(slide: dict, style: dict) -> ZonePlan:
    """Rough zones for --dry-run: which content is drawn, and where. `render` computes the real positions."""
    if slide.get("layout") in ("cover", "section_divider"):
        return ZonePlan(template="cover", slots={"title": "title", "subtitle": "subtitle", "meta": "meta"})
    if slide.get("layout") == "closing":
        return ZonePlan(template="closing", slots={"main": "title", "meta": "subtitle"})
    evidence = [key for key in EVIDENCE if slide.get(key)][:2]
    if slide.get("math_latex") and "math_png_path" in evidence:
        evidence.remove("math_latex")
    text = [key for key in ("hero_metric", "bullets", "callout") if slide.get(key)]
    if evidence and text:
        return ZonePlan(template="two_col", slots={"left": evidence, "right": text})
    return ZonePlan(template="single", slots={"main": evidence or text or ["bullets"]})


# ---------------------------------------------------------------------------
# 1. Measuring text
# ---------------------------------------------------------------------------

_WIDTHS = {ch: width for width, chars in {
    191: "'", 222: "ijl", 260: "|", 278: " !,./:;I[\\]ft", 333: "()-`r", 334: "{}", 355: '"', 389: "*", 469: "^",
    500: "cksvxyzJ", 556: "#$0123456789?_abdeghnopquLđ", 584: "+<=>~±×−", 611: "FTZ", 667: "&ABEKPSVXY",
    722: "CDHNRUwĐ", 778: "GOQ", 833: "Mm", 889: "%", 944: "W", 1000: "—…→←↑↓", 1015: "@"}.items() for ch in chars}
_WIDER_IN_BOLD = set("bcdfghijklmnopqrstuvwxyđABJK")


def _width(text: str, pt: float, bold: bool = False) -> float:
    """Width in inches, from the advance widths of Arial."""
    total = 0
    for ch in unicodedata.normalize("NFD", text):
        if unicodedata.combining(ch):
            total += 90 if ch == "\u031b" else 0  # the horn of ơ and ư
        else:
            total += _WIDTHS.get(ch, 1000 if ord(ch) >= 0x2E80 else 600) + (56 if bold and ch in _WIDER_IN_BOLD else 0)
    return total / 1000 * pt / 72


def _looks_like_math(text: str) -> bool:
    """`$N$`, `$L(N, D)$` and `$x_1$` are formulas. In "from $5 to $9" the text between the signs is not."""
    short = re.match(r"\s*[A-Za-z(]", text) and not re.search(r"[^\W\d_]{3}", text)
    return bool(re.search(r"[\\^_=]", text) or short and re.fullmatch(r"[\sA-Za-z0-9+\-*/(),.<>|']+", text))


def _tied(text: str) -> str:
    """No line break inside "8.8 × 10¹³", and no short word left alone on the last line of a sentence: those spaces cannot be broken."""
    text = re.sub(r"(?<=\d) (×) (?=\d)", "\u00a0\\1\u00a0", text)
    before, space, last = text.rpartition(" ")
    if space and before.count("$") % 2 == 0 and before.count(" ") >= 4 and len(re.sub(r"[*$\\{}_^]", "", last)) <= 6 and len(before.rpartition(" ")[2] + last) <= 9 and "$" not in last.strip("$.,;:?!)"):
        return f"{before}\u00a0{last}"
    return text


@lru_cache(maxsize=8192)
def _pieces(text: str, bold: bool = False) -> tuple[tuple[str, bool, bool], ...]:
    """Split `**bold**` and `$math$` into (text, bold, is_math)."""
    out, text = [], _tied(text)
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        for k, piece in enumerate(re.split(r"\$([^$\n]+)\$", part)):
            if k % 2 and re.fullmatch(r"\s*[-−+]?\d[\d\s.,/+×=()−-]*", piece):
                pass  # plain arithmetic between two signs, as in '$6/3$', needs no equation
            elif k % 2 and not _looks_like_math(piece):
                piece = f"${piece}$"  # an amount of money, not a formula
            elif k % 2:
                out.append((piece, bold or i % 2 == 1, True))
                continue
            if piece:
                out.append((piece, bold or i % 2 == 1, False))
    return tuple(out)


def _plain(text: str) -> str:
    return "".join(piece for piece, _, _ in _pieces(str(text))).replace("\u00a0", " ")


def _keep_together(omath) -> None:
    """PowerPoint may break a formula in a sentence after its "=". A box around it with `noBreak` moves it to the next line as a whole."""
    box = etree.Element(qn("m:box"))
    etree.SubElement(etree.SubElement(box, qn("m:boxPr")), qn("m:noBreak")).set(qn("m:val"), "1")
    inside = etree.SubElement(box, qn("m:e"))
    for child in list(omath):
        inside.append(child)
    omath.append(box)


@lru_cache(maxsize=4096)
def _math_size(latex: str, pt: float, inline: bool = True) -> tuple[float, float]:
    """(width, height) in inches of an equation, in a line of text or on its own."""
    try:
        return formula_room(latex, pt, inline)
    except MathRenderError:
        return _width(latex, pt), pt / 72


@lru_cache(maxsize=65536)
def _measure(text: str, width: float, pt: float, bold: bool = False, lead: float = 0.0) -> tuple[float, float]:
    """(height, widest line) in inches of one paragraph wrapped at `width`."""
    line = (lead or (HEAD_LEAD if bold else LEAD)) * pt / 72
    lines, x, widest, extra, here = 1, 0.0, 0.0, 0.0, 0.0
    full = 0.996 * width - 0.02  # PowerPoint breaks a line that fills its box exactly
    for piece, is_bold, is_math in _pieces(text, bold):
        words = [piece] if is_math else re.findall(r"\n|[ \t]+|[^ \t\n-]+-*|-+", piece)
        for word in words:
            if word == "\n":
                lines, x, extra, here = lines + 1, 0.0, extra + here, 0.0
                continue
            size, tall = _width(word, pt, is_bold), 0.0
            if is_math:
                size, tall = _math_size(word, pt)
                size = min(size, width)  # `write` makes a wider one smaller
            if x and x + size > full and word.strip():
                lines, x, extra, here = lines + 1, 0.0, extra + here, 0.0
            here = max(here, tall - 0.93 * line)
            while size > width:  # a word longer than the line is broken
                lines, size = lines + 1, size - width
            x += size
            if word.strip():
                widest = max(widest, x)
    return lines * line + extra + here, widest


def _stack(items, width: float, pt: float, gap: float = 0.0, bold: bool = False, lead: float = 0.0) -> float:
    """Height in inches of several paragraphs with `gap` points between them."""
    return sum(_measure(str(item), width, pt, bold, lead)[0] for item in items) + gap / 72 * max(0, len(items) - 1)


def _longest_word(text: str, pt: float, bold: bool = False) -> float:
    """The width a column needs so that no word is broken."""
    return 1.005 * max((_math_size(piece, pt)[0] if is_math else max((_width(w, pt, strong) for w in re.split(r"[ \t\n]+", piece)), default=0.0)
                        for piece, strong, is_math in _pieces(str(text), bold)), default=0.0) + 0.02


def _balanced(text: str, width: float, pt: float, lead: float = 0.0) -> float:
    """The narrowest width with the same number of lines, so that no word is left alone on the last line."""
    height, narrow = _measure(text, width, pt, True, lead)[0], width
    while narrow > 0.45 * width and _measure(text, narrow - 0.1, pt, True, lead)[0] <= height + 0.001:
        narrow -= 0.1
    return min(width, narrow + 0.12)


def _fit(height_at, room: float, sizes) -> tuple[float, bool]:
    """The first standard size that fits `room`. If none does, the largest smaller size, and False."""
    for pt in sizes:
        if height_at(pt) <= room + 0.01:
            return pt, True
    pt = sizes[-1]
    while pt > LAST_RESORT_PT and height_at(pt) > room:
        pt -= 0.5
    return pt, False


def _pair(text: str) -> tuple[str, str] | None:
    """('Label', 'text') of a bullet written as '**Label:** text'. None for a sentence that only starts in bold."""
    match = LABELLED.match(text)
    if not match or not match[2] or not re.match(r"\s*\*\*.+?(?:[:：?]\s*\*\*|\*\*\s*[:：])", text):
        return None
    return match[1].rstrip(":： "), match[2]


# ---------------------------------------------------------------------------
# 2. Colours
# ---------------------------------------------------------------------------

DARK_WORDS = "#0D1F2E"


def _rgb(color: str) -> tuple[int, int, int]:
    return tuple(int(color.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))


def _luminance(color: str) -> float:
    return sum(k * (c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4) for k, c in zip((0.2126, 0.7152, 0.0722), (v / 255 for v in _rgb(color))))


def contrast(one: str, other: str) -> float:
    light, dark = sorted((_luminance(one), _luminance(other)), reverse=True)
    return (light + 0.05) / (dark + 0.05)


def shade(color: str, light: float, strong: float = 1.0) -> str:
    """The same hue at another lightness (0 black, 1 white). `strong`: share of its strength that is kept."""
    hue, _, full = colorsys.rgb_to_hls(*(v / 255 for v in _rgb(color)))
    return "#" + "".join(f"{round(v * 255):02X}" for v in colorsys.hls_to_rgb(hue, light, min(1.0, full * strong)))


def _darker(color: str, ground: str, least: float) -> str:
    """The lightest version of a colour that can be read on `ground`."""
    light = colorsys.rgb_to_hls(*(v / 255 for v in _rgb(color)))[1]
    while light > 0.05 and contrast(shade(color, light), ground) < least:
        light -= 0.01
    return shade(color, light) if contrast(color, ground) < least else color


def _lighter(color: str, words: str, least: float) -> str:
    """The darkest version of a colour that carries these words."""
    light = colorsys.rgb_to_hls(*(v / 255 for v in _rgb(color)))[1]
    while light < 0.97 and contrast(shade(color, light), words) < least:
        light += 0.01
    return shade(color, light) if contrast(color, words) < least else color


def _hue_gap(one: str, other: str) -> float:
    a, b = (colorsys.rgb_to_hls(*(v / 255 for v in _rgb(c)))[0] for c in (one, other))
    return min(abs(a - b), 1 - abs(a - b))


def family(accent: str, highlight: str) -> dict[str, str]:
    """The colours of a page made from two colours of a school, in the same steps as the palettes of the YAML."""
    accent = _darker(accent, "#FFFFFF", 5.5)
    weak = min(1.0, 0.62 / max(0.05, colorsys.rgb_to_hls(*(v / 255 for v in _rgb(accent)))[2]))  # light grounds stay calm
    tint, sand, bright = shade(accent, 0.915, weak * 0.95), shade(highlight, 0.83), _lighter(highlight, DARK_WORDS, 4.6)  # a dark second colour becomes a field for dark words
    return {"accent": accent, "accent_ink": _darker(_darker(accent, tint, 4.6), sand, 4.6), "accent_soft": _lighter(shade(accent, 0.545, weak * 0.9), DARK_WORDS, 4.6),
            "accent_mid": shade(accent, 0.80, weak * 0.95), "accent_tint": tint, "highlight": bright, "highlight_ink": _darker(highlight, "#FFFFFF", 7.0), "highlight_tint": sand,
            "key": _lighter(shade(highlight, 0.68), accent, 4.2)}


def from_school(base: dict, school: dict) -> dict:
    """The colours of a deck with a template or a brand: made from the main and the second colour of the school, the rest from the style."""
    second = next((school[k] for k in ("highlight", "accent_secondary") if school.get(k)), base["highlight"])
    if _hue_gap(second, school["accent"]) < 0.06 and "highlight" not in school:
        second = base["highlight"]
    return {**base, "background": "#FFFFFF", "text": DARK_WORDS, "muted": "#384B5A", **family(school["accent"], second), **{k: v for k, v in school.items() if k in ("text", "background", "muted")}}


def full_palette(palette: dict) -> dict:
    """The colours of the YAML and the few that follow from them. Names, by what they are for (design, section 3):

    accent, on_accent            solid fields and the words on them; key: labels on a solid field
    accent_ink                   labels on a light ground
    accent_soft, accent_mid, accent_tint   shapes of a drawing; strips and lines; the ground of a page
    highlight, on_highlight      the thing to look at first and the words on it
    highlight_ink, highlight_tint, third   the second and the third colour of a text or a sign; the second ground of a page
    """
    white, ink = "#FFFFFF", palette["text"]
    readable = white if contrast(white, palette["accent"]) >= 4.5 else ink
    dark = palette.get("on_highlight") or "#13212C"
    made = {"surface": palette["accent_tint"], "border": palette["accent_mid"], "chart_context": palette["accent_soft"], "third": "#7A2F86",
            "highlight_deep": _darker(palette["highlight_ink"], palette["highlight"], 5.0), "white": white,
            "on_accent": readable, "on_highlight": dark if contrast(dark, palette["highlight"]) >= 4.5 else white}
    if readable != white and contrast(palette["key"], palette["accent"]) < 4:
        made["key"] = ink
    return {**palette, **{k: v for k, v in made.items() if k not in palette or k in ("on_highlight", "key")}}


# ---------------------------------------------------------------------------
# 3. One slide
# ---------------------------------------------------------------------------

class Para(NamedTuple):
    """One paragraph. `mark`: colour of a marker pen behind the words between ** **. `lead`: line height, 0 for the usual one."""
    text: str
    pt: float
    ink: str = "text"
    bold: bool = False
    align: str = "left"
    after: float = 0.0
    mark: str = ""
    lead: float = 0.0
    bullet: bool = False


class Note(NamedTuple):
    """A label and its text. `value`: a number shown in very large type between them."""
    label: str
    text: str
    value: str = ""


class _Page:
    """A slide being drawn: its data, the theme, and the content keys already drawn."""

    def __init__(self, slide, data: dict, deck: "_Deck"):
        self.slide, self.data, self.deck = slide, data, deck
        self.drawn: set[str] = set()
        self.swap: dict[str, str] = {}   # on a dark field, a colour gives its place to another one
        self.composition, self.tone = "", "plain"
        self.pt = 0.0                    # size of the body text that was found
        self.filled = 1.0                # share of the height of the body that is used
        self.left, self.wide, self.area = 0.0, 1.0, 1.0  # left side and width in inches, and area of the body
        self.margin = False              # are there notes in the margin of the reader?
        self.appendix = bool(data.get("is_appendix")) or data.get("layout") == "appendix"

    def warn(self, message: str) -> None:
        line = f"slide {self.data['index']}: {message}"
        if line not in self.deck.warnings:
            self.deck.warnings.append(line)

    def hint(self, message: str) -> None:
        """A house preference, not an academic rule: worth a look, never a fault."""
        self.warn(f"hint: {message}")

    def color(self, name: str) -> RGBColor:
        name = self.swap.get(name, name)
        value = self.deck.palette.get(name) or self.deck.palette["muted"]
        return RGBColor.from_string(value.lstrip("#").upper())

    # -- text ---------------------------------------------------------------

    def write(self, frame, paras: list[Para], anchor: str = "top", margins: tuple = (0, 0, 0, 0), room: float = 0.0, wrap: bool = True,
              colors: dict | None = None) -> None:
        frame.word_wrap, frame.auto_size = wrap, MSO_AUTO_SIZE.NONE
        frame.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        frame.margin_left, frame.margin_top, frame.margin_right, frame.margin_bottom = (Inches(m) for m in margins)
        for i, para in enumerate(paras):
            paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            paragraph.alignment = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}[para.align]
            lead = para.lead or (HEAD_LEAD if para.bold else LEAD)
            paragraph.line_spacing, paragraph.space_before = round(max(0.85, lead / SINGLE), 3), Pt(0)
            paragraph.space_after = Pt(para.after if i < len(paras) - 1 else 0)
            props = paragraph._p.get_or_add_pPr()
            hang = Inches(0.24) if para.bullet else 0
            props.set("marL", str(hang))
            props.set("indent", str(-hang))
            if para.bullet:
                etree.SubElement(props, qn("a:buFont")).set("typeface", "Arial")
                etree.SubElement(props, qn("a:buChar")).set("char", "•")
            else:
                etree.SubElement(props, qn("a:buNone"))
            pieces = _pieces(para.text, para.bold)
            marked = [strong for _, strong, _ in _pieces(para.text, False)] if para.mark else [False] * len(pieces)
            if pieces and all(is_math for *_, is_math in pieces):
                pieces, marked = (*pieces, (" ", para.bold, False)), [*marked, False]  # alone in its paragraph, an equation is centred by PowerPoint
            for (piece, strong, is_math), special in zip(pieces, marked):
                ink = "on_highlight" if special else para.ink
                if is_math:
                    try:
                        wide = _math_size(piece, para.pt)[0]
                        size = para.pt if not room or wide <= room else max(12, int(para.pt * room / wide))
                        if size < 16:
                            self.warn(f"formula in text is only {size:g}pt to fit its block: show it alone with math_latex, or shorten it")
                        omath = latex_to_omml(piece, size, "#" + str(self.color(ink)), colors)
                        if len(pieces) > 1:
                            _keep_together(omath)
                        etree.SubElement(paragraph._p, f"{{{NS_A14}}}m", nsmap={"a14": NS_A14}).append(omath)
                        continue
                    except MathRenderError as exc:
                        self.warn(f"raw LaTeX left in text: '${piece}$' ({exc})")
                        piece = f"${piece}$"
                run = paragraph.add_run()
                run.text = piece
                run.font.name, run.font.size, run.font.bold = self.deck.font, Pt(para.pt), strong
                run.font.color.rgb = self.color(ink)
                props = run._r.get_or_add_rPr()
                props.set("lang", self.deck.locale)
                if special:  # the marker pen comes right after the fill of the letters
                    pen = etree.Element(qn("a:highlight"))
                    etree.SubElement(pen, qn("a:srgbClr")).set("val", str(self.color(para.mark)))
                    props.find(qn("a:solidFill")).addnext(pen)

    def text(self, rect, paras: list[Para], anchor: str = "top", holder=None, **look):
        """Write paragraphs in `rect` (left, top, width, height). `holder`: a placeholder of the slide used in place of a new text box."""
        box = holder if holder is not None else self.slide.shapes.add_textbox(0, 0, 0, 0)
        if holder is not None:  # the placeholder is older than the colour fields: bring it in front of them
            self.slide.shapes._spTree.append(holder._element)
        box.left, box.top, box.width, box.height = (Inches(v) for v in rect)
        self.write(box.text_frame, paras, anchor, room=rect[2], **look)
        return box

    # -- shapes -------------------------------------------------------------

    def block(self, rect, fill: str = "surface", shape=MSO_SHAPE.RECTANGLE, line: str | None = None, round_px: float = 0):
        box = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if round_px else shape, *(Inches(v) for v in rect))
        if round_px:
            box.adjustments[0] = min(0.5, round_px * PX / max(0.01, min(rect[2], rect[3])))
        box.shadow.inherit = False
        box.fill.solid()
        box.fill.fore_color.rgb = self.color(fill)
        if line:
            box.line.color.rgb, box.line.width = self.color(line), Pt(1)
        else:
            box.line.fill.background()
        return box

    def rule(self, x1: float, y1: float, x2: float, y2: float, color: str = "border", pt: float = 1.0, arrow: bool = False, dash=None):
        line = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in (x1, y1, x2, y2)))
        line._element.remove(line._element.find(qn("p:style")))  # the theme style adds a shadow
        line.line.color.rgb, line.line.width = self.color(color), Pt(pt)
        if dash:
            line.line.dash_style = dash
        if arrow:
            etree.SubElement(line.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")
        return line

    def path(self, points: list[tuple[float, float]], color: str, pt: float = 2.25, fill: bool = False, alpha: float = 1.0, dash=None, arrow: bool = False):
        """A line through points given in inches. `fill`: the closed area inside it, in that colour and without a line."""
        start, *rest = [(Inches(x), Inches(y)) for x, y in points]
        builder = self.slide.shapes.build_freeform(*start)
        builder.add_line_segments(rest, close=fill)
        shape = builder.convert_to_shape()
        shape.shadow.inherit = False
        if fill:
            shape.fill.solid()
            shape.fill.fore_color.rgb = self.color(color)
            if alpha < 1:
                etree.SubElement(shape.fill._xPr.find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", str(round(alpha * 100000)))
            shape.line.fill.background()
            return shape
        shape.fill.background()
        shape.line.color.rgb, shape.line.width = self.color(color), Pt(pt)
        if dash:
            shape.line.dash_style = dash
        line = shape.line._get_or_add_ln()
        line.set("cap", "rnd")
        etree.SubElement(line, qn("a:round"))
        if arrow:
            etree.SubElement(line, qn("a:tailEnd")).set("type", "triangle")
        return shape

    def describe(self, shape, text: str) -> None:
        """Alternative text for screen readers."""
        shape._element.xpath(".//p:cNvPr")[0].set("descr", _plain(text)[:400])

    # -- words of the slide -------------------------------------------------

    @property
    def bullets(self) -> list[str]:
        items = [re.sub(r"^\s*[•·▪*-]\s+", "", str(b)).strip() for b in self.data.get("bullets") or [] if str(b).strip()]
        marks = _marks(self.data)
        if marks and len(marks) == len(items):  # the numbers on the picture lead to their explanation
            items = [f"**{k}. {pair[0]}:** {pair[1]}" if (pair := _pair(b)) else f"**{k}.** {b}" for k, b in enumerate(items, start=1)]
        return items

    def notes(self, items: list[str]) -> list[Note]:
        return [Note(*pair) if (pair := _pair(item)) else Note("", item) for item in items]


def _symbols(data: dict) -> list[tuple[str, str, str]]:
    """(sign, meaning, what is shown above the meaning) of every symbol: [{"symbol": "\\\\gamma", "meaning": "...", "shown_as": "..."}]"""
    found = []
    for one in data.get("symbols") or []:
        if isinstance(one, dict):
            sign, meaning, shown = (str(one.get(k) or "").strip().strip("$").strip() if k != "meaning" else str(one.get(k) or "").strip() for k in ("symbol", "meaning", "shown_as"))
            sign = sign or str(one.get("latex") or "").strip().strip("$").strip()
            if sign and meaning:
                found.append((sign, meaning, shown or sign))
    return found


def _marks(data: dict) -> list[tuple[float, float]]:
    """Places on the picture that the points explain, as shares of its width and height: `marks` of the slide, one for each bullet."""
    found = [(m.get("x"), m.get("y")) for m in data.get("marks") or [] if isinstance(m, dict)] if data.get("images") else []
    return [(x, y) for x, y in found if all(isinstance(v, (int, float)) and 0 <= v <= 1 for v in (x, y))]


# ---------------------------------------------------------------------------
# 4. Evidence: pictures, tables, charts, formulas
# ---------------------------------------------------------------------------
# Every piece of a slide is a box with the same four questions:
#   least(w, pt, f)   height it needs, when it is `w` inches wide, the text of the slide has `pt` points and the evidence is drawn `f` times larger
#   most(w, pt, f)    height up to which it can grow (a picture and a chart take the room that is left)
#   worth(w, h, pt, f)   how good it is to see it in this size: the search compares it with the size of the text
#   draw(rect, pt, f)
NEVER = 99.0  # the height of something that does not fit
NUMBER_SHARE = 0.195  # PowerPoint gives the number beside a bar a fifth of the chart; a longer one is drawn over its bar


class _Box:
    share = 0.0

    def __init__(self, page: _Page):
        self.page, self.deck = page, page.deck

    def least(self, w: float, pt: float, f: float) -> float:
        raise NotImplementedError

    def most(self, w: float, pt: float, f: float) -> float:
        return self.least(w, pt, f)

    def worth(self, w: float, h: float, pt: float, f: float) -> float:
        return 0.0

    def draw(self, rect, pt: float, f: float) -> None:
        raise NotImplementedError


def _area_worth(page: _Page, w: float, h: float, weight: float) -> float:
    """A picture is worth more the more of the page it covers, up to two thirds of it."""
    return weight * min(1.0, math.sqrt(w * h / (0.66 * page.area)))


@lru_cache(maxsize=64)
def _blank_edges(path: str) -> tuple[float, float, float, float]:
    """Shares (left, top, right, bottom) of a picture that are only empty paper. They are cropped away, so that the figure itself is larger."""
    from PIL import Image, ImageChops
    with Image.open(path) as image:
        image.draft("RGB", (1600, 1600))
        if image.mode in ("RGBA", "LA", "PA"):
            image = image.convert("RGBA")
            image = Image.alpha_composite(Image.new("RGBA", image.size, "white"), image)
        image = image.convert("RGB")
        image.thumbnail((1600, 1600))
    w, h = image.size
    corners = [image.getpixel(p) for p in ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))]
    if min(min(c) for c in corners) < 235 or max(max(abs(a - b) for a, b in zip(c, corners[0])) for c in corners) > 6:
        return 0.0, 0.0, 0.0, 0.0  # a photo, or a figure that fills its picture
    found = ImageChops.difference(image, Image.new("RGB", image.size, corners[0])).convert("L").point(lambda v: 255 if v > 10 else 0).getbbox()
    if not found:
        return 0.0, 0.0, 0.0, 0.0
    spare = 0.008 * max(w, h)
    return tuple(max(0.0, v) for v in ((found[0] - spare) / w, (found[1] - spare) / h, (w - found[2] - spare) / w, (h - found[3] - spare) / h))


def _picture_ratio(path: str | None) -> float | None:
    """Width divided by height without the empty edges, or None when the file is missing or is not a picture."""
    from PIL import Image
    if not path:
        return None
    try:
        with Image.open(path) as image:
            ratio = image.width / image.height
        left, top, right, bottom = _blank_edges(path)
        return ratio * (1 - left - right) / (1 - top - bottom)
    except OSError:
        return None


@lru_cache(maxsize=64)
def _see_through(path: str) -> bytes | None:
    """A figure on white paper, with its paper taken away: on a coloured ground there is no white box around it. None for a photo."""
    from PIL import Image
    try:
        import numpy
    except ImportError:
        return None
    with Image.open(path) as image:
        if image.mode in ("RGBA", "LA", "PA") and image.convert("RGBA").getchannel("A").getextrema()[0] < 250 or image.width * image.height > 12_000_000:
            return None
        pixels = numpy.asarray(image.convert("RGB")).astype("float32")
    border = numpy.concatenate([pixels[0], pixels[-1], pixels[:, 0], pixels[:, -1]])
    if (border.min(axis=1) > 244).mean() < 0.9:
        return None
    pixels = numpy.minimum(255.0, pixels * (255.0 / numpy.minimum(border[border.min(axis=1) > 244].min(axis=0), 253.0)))  # paper that is not quite white
    low = pixels.min(axis=2, keepdims=True)
    cover = 255.0 - low
    clean = numpy.where(cover > 0, (pixels - low) * 255.0 / numpy.maximum(cover, 1.0), 0.0)
    out = io.BytesIO()
    Image.fromarray(numpy.concatenate([clean, cover], axis=2).round().clip(0, 255).astype("uint8"), "RGBA").save(out, "PNG")
    return out.getvalue()


def _place_picture(page: _Page, path: str, rect, middle: bool = True):
    left, top, width, height = rect
    paper = page.tone == "plain" and not page.deck.backdrop and page.deck.palette["background"].upper() == "#FFFFFF"
    clear = None if paper else _see_through(path)
    picture = page.slide.shapes.add_picture(io.BytesIO(clear) if clear else path, Inches(left), Inches(top))
    x0, y0, x1, y1 = _blank_edges(path)
    picture.crop_left, picture.crop_top, picture.crop_right, picture.crop_bottom = x0, y0, x1, y1
    picture.width, picture.height = round(picture.width * (1 - x0 - x1)), round(picture.height * (1 - y0 - y1))
    scale = min(Inches(width) / picture.width, Inches(height) / picture.height)
    picture.width, picture.height = round(picture.width * scale), round(picture.height * scale)
    picture.left += round((Inches(width) - picture.width) / 2)
    picture.top += round((Inches(height) - picture.height) / 2) if middle else 0
    if page.tone != "plain" and not clear:  # a photo, or a picture that brings its own ground
        plate = page.block([v / EMU for v in (picture.left, picture.top, picture.width, picture.height)], "white")
        picture._element.addprevious(plate._element)
    return picture


class _Picture(_Box):
    """A picture. Its `caption` is read by screen readers only, except when two pictures need a name to be told apart.
    `marks` of the slide puts a number on each place that a bullet explains."""

    def __init__(self, page: _Page, image: dict, named: bool = False):
        super().__init__(page)
        self.image, self.ratio = image, _picture_ratio(image.get("path"))
        self.name = str(image.get("caption") or "").strip() if named else ""

    def _head(self, w: float) -> float:
        return _stack([self.name], w, 20, bold=True) + 6 * PX if self.name else 0.0

    def least(self, w, pt, f):
        return min(w / (self.ratio or 1.8), 400 * PX * f) + self._head(w)

    def most(self, w, pt, f):
        spare = (40 if abs(w - self.page.wide) < 0.02 else 20) * PX  # what `draw` may take of the margins
        return (w + spare) / (self.ratio or 1.8) + self._head(w)

    def worth(self, w, h, pt, f):
        h -= self._head(w)
        return _area_worth(self.page, min(w, h * (self.ratio or 1.8)), min(h, w / (self.ratio or 1.8)), 1.7)

    def draw(self, rect, pt, f):
        page, image, (left, top, width, height) = self.page, self.image, rect
        caption, path = str(image.get("caption") or "").strip(), image.get("path") or ""
        page.drawn.add("images")
        if not self.ratio:
            shape = page.block(rect, "surface")
            page.write(shape.text_frame, [Para(f"[{page.deck.words['missing']}: {caption or path or '?'}]", 18, "muted", align="center")], "middle", (0.2, 0.1, 0.2, 0.1))
            page.warn(f"picture '{path}' not found, or not a picture: a marked box is on the slide")
            return
        if self.name:
            page.text((left, top, width, self._head(width)), [Para(self.name, 20, "accent_ink", True, "center")])
            top, height = top + self._head(width), height - self._head(width)
        before = 20 * PX if abs(left - page.left) < 0.02 else 0.0  # a picture at the edge may use a little of the margin
        after = 20 * PX if abs(left + width - page.left - page.wide) < 0.02 else 0.0
        picture = _place_picture(page, path, (left - before, top, width + before + after, height))
        x0, y0, x1, y1 = _blank_edges(path)
        page.describe(picture, caption or page.data["title"])
        if not caption:
            page.warn(f"picture '{Path(path).name}' has no `caption`: describe it for screen readers (it is not drawn)")
        dpi = picture.image.size[0] * (1 - x0 - x1) / (picture.width / EMU) / page.deck.scale
        if dpi < 80:
            page.warn(f"picture '{Path(path).name}' is blurry at this size ({dpi:.0f} dpi): use a larger one")
        first = image is page.data["images"][0]
        marks = _marks(page.data) if first else []
        if first and len(marks) != len(page.data.get("marks") or []) or marks and len(marks) != len(page.data.get("bullets") or []):
            page.warn(f"picture '{Path(path).name}': `marks` needs one {{x, y}} from 0 to 1 for each bullet, in the same order")
        elif marks:
            side = 40 * PX
            for k, (x, y) in enumerate(marks, start=1):
                x, y = (x - x0) / (1 - x0 - x1), (y - y0) / (1 - y0 - y1)  # places are given on the whole picture
                at = (picture.left / EMU + x * picture.width / EMU - side / 2, picture.top / EMU + y * picture.height / EMU - side / 2)
                page.write(page.block((*at, side, side), "highlight", MSO_SHAPE.OVAL).text_frame, [Para(str(k), 18, "on_highlight", True, "center")], "middle")


class _Table(_Box):
    """A solid header, and rows with a thin line between them. No boxes. The cells to look at first take the highlight colour."""

    def __init__(self, page: _Page):
        super().__init__(page)
        table = self.table = page.data["table"]
        self.headers = [str(h) for h in table.get("headers") or []]
        self.rows = [["" if v is None else str(v) for v in row] for row in table.get("rows") or []]
        if any(len(row) != len(self.headers) for row in self.rows):
            page.warn(f"table: every row needs {len(self.headers)} cells")
            self.rows = [(row + [""] * len(self.headers))[:len(self.headers)] for row in self.rows]
        self.normal, self.floor = page.deck.sizes["appendix_table" if page.appendix else "table"]
        self.centred = [self._short(k) for k in range(len(self.headers))]

    def _short(self, k: int) -> bool:
        """Numbers, marks and one-word values stand in the middle of their column. Sentences and names start at the left."""
        cells = [_plain(row[k]).strip() for row in self.rows if row[k].strip()]
        if not cells:
            return True
        if sum(bool(NUMBER.match(c)) or c in "?-–—" or len(c) <= 3 for c in cells) >= 0.6 * len(cells):
            return True
        return k > 0 and all(len(c) <= 18 and len(c.split()) <= 2 for c in cells)

    def size(self, pt: float, f: float) -> float:
        wanted = round(pt * {1.35: 1.25, 1.2: 1.15, 1.08: 1.08, 0.98: 1.0, 0.88: 0.94, 0.78: 0.88}.get(f, 0.8))
        return max(self.floor, min(self.normal, wanted))

    @lru_cache(maxsize=512)  # noqa: B019
    def _natural(self, size: float) -> float:
        """Width of the table when no cell is broken."""
        return sum(max(_measure(v, 99, size, i == 0 or k == 0)[1] for i, v in enumerate(col)) + 0.37 for k, col in enumerate(zip(self.headers, *self.rows)))

    def _size_for(self, w: float, pt: float, f: float) -> float:
        """A little smaller when that keeps every cell on one line."""
        size = self.size(pt, f)
        sizes = [size - k for k in range(6) if size - k >= self.floor] or [size]
        names = [str(row[0]) for row in self.rows]
        return next((s for s in sizes if self._natural(s) <= w), 0) or next((s for s in sizes if max(_measure(v, 99, s, True)[1] for v in names) + 0.37 <= 0.5 * w), size)

    def _pads(self, size: float, f: float) -> tuple[float, float]:
        return 14 * PX, (12 if f > 0.9 else 8 if f > 0.7 else 5) * PX * size / 21

    @lru_cache(maxsize=512)  # noqa: B019 (a table lives as long as its slide)
    def _columns(self, w: float, size: float) -> list[float] | None:
        """Widths of the columns, or None when a word would be cut."""
        pad, columns = 2 * 14 * PX + 0.07, list(zip(self.headers, *self.rows))
        natural = [max(_measure(v, 99, size, i == 0 or k == 0)[1] for i, v in enumerate(col)) + pad for k, col in enumerate(columns)]
        least = [max(_longest_word(v, size, i == 0 or k == 0) for i, v in enumerate(col)) + pad for k, col in enumerate(columns)]
        if not self.centred[0] and natural[0] <= (0.5 if natural[0] + sum(least[1:]) <= w else 0.3) * w:
            least[0] = natural[0]  # the name of a row stays on one line
        if sum(natural) <= w:
            spare = w - sum(natural)
            return [n + spare * n / sum(natural) for n in natural]
        if sum(least) > w:
            return None
        limit = max(natural)
        while sum(max(low, min(n, limit)) for n, low in zip(natural, least)) > w:
            limit -= 0.05
        found = [max(low, min(n, limit)) for n, low in zip(natural, least)]
        return [c + (w - sum(found)) / len(found) for c in found]

    @lru_cache(maxsize=512)  # noqa: B019
    def _heights(self, w: float, size: float, f: float) -> list[float] | None:
        columns, (side, high) = self._columns(w, size), self._pads(size, f)
        if columns is None:
            return None
        return [max(_measure(v, c - 2 * side, size, i == 0 or k == 0 or self._ground(i - 1, k) != "", 1.2)[0] for k, (v, c) in enumerate(zip(row, columns))) + 2 * high
                for i, row in enumerate([self.headers, *self.rows])]

    def _ground(self, r: int, c: int) -> str:
        table = self.table
        if r < 0:
            return "accent"
        if r in (table.get("highlight_rows") or []) or [r, c] in [list(x) for x in table.get("highlight_cells") or []] or self.rows[r][c].strip() == "?" and c:
            return "highlight"
        return "accent_mid" if table.get("total_row") and r == len(self.rows) - 1 else ""

    def least(self, w, pt, f):
        if not self.headers or not self.rows:
            return 0.0
        heights = self._heights(round(w, 3), self._size_for(w, pt, f), f)
        return NEVER if heights is None else sum(heights)

    def most(self, w, pt, f):
        return self.least(w, pt, f) * 1.18

    def worth(self, w, h, pt, f):
        size = self._size_for(w, pt, f)
        return 0.55 * min(1.3, size / 20) * min(1.0, w / self._natural(size))  # words broken over many lines are hard to look up

    def draw(self, rect, pt, f):
        page, table, (left, top, width, height) = self.page, self.table, rect
        page.drawn.add("table")
        if not self.headers or not self.rows:
            page.warn("table needs `headers` and `rows`: nothing drawn")
            return
        size, total = self._size_for(width, pt, f), len(self.rows)
        heights = self._heights(round(width, 3), size, f)
        while (heights is None or sum(heights) > height + 0.03) and size > LAST_RESORT_PT - 2:
            size -= 1
            heights = self._heights(round(width, 3), size, f)
        if size < self.floor:
            page.warn(f"table of {total} rows overflows at {self.floor:g}pt, shrunk to {size:g}pt: split it or move it to the appendix")
        columns = self._columns(round(width, 3), size) or [width / len(self.headers)] * len(self.headers)
        heights = heights or [height / (total + 1)] * (total + 1)
        while len(self.rows) > 1 and sum(heights) > height + 0.03:
            self.rows, heights = self.rows[:-1], heights[:-1]
        if len(self.rows) < total:
            page.warn(f"table: the last {total - len(self.rows)} rows are NOT on the slide")
        if not page.appendix and (total > 7 or len(self.headers) > 7):
            page.warn(f"table is {total + 1}x{len(self.headers)}: the main part allows 8x7, put the full table in the appendix")
        cells = [tuple(c) for key in ("bold_cells", "highlight_cells") for c in table.get(key) or []]
        wrong = [r for r in table.get("highlight_rows") or [] if r not in range(total)] + [c for c in cells if c[0] not in range(total) or c[-1] not in range(len(self.headers))]
        if wrong:
            page.warn(f"table: highlight_rows/highlight_cells/bold_cells outside the table: {wrong} (rows and columns count from 0)")
        bold = {tuple(c) for c in table.get("bold_cells") or []}
        spare, level = max(0.0, height - sum(heights)), min(heights)
        while spare > 0.005:  # the low rows grow first, until all have the same height
            low = [i for i, h in enumerate(heights) if h <= level + 0.002]
            step = min(spare / len(low), min((h for h in heights if h > level + 0.002), default=99) - level)
            heights = [h + step if i in low else h for i, h in enumerate(heights)]
            spare, level = spare - step * len(low), level + step
        frame = page.slide.shapes.add_table(len(self.rows) + 1, len(self.headers), Inches(left), Inches(top), Inches(width), Inches(sum(heights)))
        page.describe(frame, f"{page.data['title']}. " + "; ".join(self.headers))
        grid, (side, high) = frame.table, self._pads(size, f)
        grid.horz_banding = False
        frame._element.xpath(".//a:tableStyleId")[0].text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # no style, no grid
        for k, w in enumerate(columns):
            grid.columns[k].width = Inches(w)
        for i, row in enumerate([self.headers, *self.rows]):
            grid.rows[i].height = Inches(heights[i])
            for k, value in enumerate(row):
                cell, ground = grid.cell(i, k), self._ground(i - 1, k)
                strong = bool(ground) or k == 0 or (i - 1, k) in bold
                ink = "on_accent" if ground == "accent" else "on_highlight" if ground == "highlight" else "text"
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                page.write(cell.text_frame, [Para(value, size, ink, strong, "center" if self.centred[k] else "left", lead=1.2)], "middle", room=columns[k] - 2 * side)
                cell.margin_left = cell.margin_right = Inches(side)
                cell.margin_top = cell.margin_bottom = Inches(high * 0.8)
                if ground:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = page.color(ground)
                else:
                    cell.fill.background()
                if i:
                    _line(cell, "a:lnB", page.color("accent_mid"), 1.25)


def _line(cell, side: str, color, pt: float) -> None:
    props = cell._tc.get_or_add_tcPr()
    line = etree.Element(qn(side), w=str(Pt(pt)))
    etree.SubElement(etree.SubElement(line, qn("a:solidFill")), qn("a:srgbClr")).set("val", str(color))
    props.insert(0, line)  # borders come before the fill, the top one before the bottom one


def _numbers(values) -> bool:
    def fine(v) -> bool:
        return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)
    return isinstance(values, list) and any(v is not None for v in values) and all(v is None or fine(v) for v in values)


def _decimals(values) -> int:
    return max((len(repr(v).split(".")[1]) for v in values if isinstance(v, float) and "e" not in repr(v) and not v.is_integer()), default=0)


def _tick(span: float) -> float:
    """A round step that gives at most 6 gridlines."""
    power = 10.0 ** math.floor(math.log10(span / 6)) if span > 0 else 1.0
    return float(f"{next(m for m in (1, 2, 5, 10) if span <= 6 * m * power) * power:.6g}")


def _chart_problem(kind: str, labels: list, series: list[dict], chart: dict) -> str | None:
    if kind not in ("column", "bar", "line", "scatter"):
        return f"unknown type '{kind}' (column, bar, line, scatter)"
    if not series:
        return "no `values` or `series`"
    for one in series:
        if not _numbers(one.get("y" if kind == "scatter" else "values")):
            return f"series '{one.get('name', '')}' needs numbers, not text"
        if kind == "scatter" and (not _numbers(one.get("x")) or len(one["x"]) != len(one["y"])):
            return "scatter needs `x` and `y` of the same length"
        if kind == "scatter" and None in (*one["x"], *one["y"]):
            return "a scatter point needs both `x` and `y`: remove the points without a value"
        if kind != "scatter" and len(one["values"]) != len(labels):
            return f"{len(labels)} labels but {len(one['values'])} values"
        if kind == "scatter" and any(chart.get(f"{axis}_log") and min(one[axis]) <= 0 for axis in "xy"):
            return "a log axis needs values above 0"
    return None


def _bar_axis_end(kind: str, labels: list[str], values: list, errors: list, pt: float, width: float, height: float) -> float:
    """End of the value axis that leaves room after the longest bar for its number, or for its error bar."""
    longest = max(values)
    if errors:
        return (longest + max(e or 0 for e in errors)) * 1.05
    if kind == "column":
        plot, label = max(1.0, height - 0.9), pt * HEAD_LEAD / 72 + 0.1
    else:
        names = min(width * 0.4, max(_width(text, pt) for text in labels))
        plot, label = max(1.0, width - names - 0.4), _width(f"{longest:,.{_decimals(values)}f}", pt, True) + 0.2
    return longest * plot / max(0.3 * plot, plot - label)


def _error_bars(page: _Page, series, errors: list, direction: str | None) -> None:
    bars = etree.Element(qn("c:errBars"))

    def add(parent, tag, **attributes):
        child = etree.SubElement(parent, qn(tag))
        for key, value in attributes.items():
            child.set(key, str(value))
        return child
    if direction:
        add(bars, "c:errDir", val=direction)
    add(bars, "c:errBarType", val="both")
    add(bars, "c:errValType", val="cust")
    add(bars, "c:noEndCap", val=0)
    for side in ("c:plus", "c:minus"):
        cache = add(add(bars, side), "c:numLit")
        add(cache, "c:formatCode").text = "General"
        add(cache, "c:ptCount", val=len(errors))
        for i, value in enumerate(errors):
            add(add(cache, "c:pt", idx=i), "c:v").text = repr(value or 0)
    line = add(add(bars, "c:spPr"), "a:ln", w=Pt(1.5))
    add(add(line, "a:solidFill"), "a:srgbClr", val=page.color("text"))
    element = series._element
    following = next(child for child in element if child.tag in (qn("c:cat"), qn("c:val"), qn("c:xVal")))
    following.addprevious(bars)


class _Chart(_Box):
    """A native chart. One thing to look at has the highlight colour, the others are quiet; equal groups get equal colours."""

    def __init__(self, page: _Page):
        super().__init__(page)
        chart = self.chart = page.data["chart"]
        self.labels = [str(v) for v in chart.get("labels") or []]
        self.kind = chart.get("type") or ("bar" if self.labels and max(map(len, self.labels)) > 14 else "column")
        self.unit = str(chart.get("unit") or "")
        self.series = [dict(one) for one in chart.get("series") or ([{"name": self.unit, "values": chart["values"], "errors": chart.get("errors")}] if chart.get("values") else [])]
        self.problem = _chart_problem(self.kind, self.labels, self.series, chart)

    def _narrowest(self, pt: float) -> float:
        """The width that keeps each name on one line, and the bars longer than their numbers."""
        if self.kind not in ("bar", "column"):
            return 3.0
        size = max(self.deck.sizes["chart"][1], min(self.deck.sizes["chart"][0], round(pt * 0.82)))
        name = max((_measure(v, 99, size)[1] for v in self.labels), default=0.0)
        if self.kind == "bar":
            number = self._number(self.deck.sizes["chart"][1])
            return max(min(min(name, 2.2) + number + 1.8, 4.6), min(number / NUMBER_SHARE, 5.9))
        return min(0.4 + len(self.labels) * len(self.series) * (self._number(size) + 0.08), 4.6)

    def _number(self, pt: float) -> float:
        """The width of the longest number beside a bar."""
        values = [v for s in self.series for v in s["values"] if v is not None]
        return max((_width(f"{v:,.{_decimals(values)}f}", pt, True) for v in values), default=0.0)

    def least(self, w, pt, f):
        if self.problem:
            return 0.0
        if w < self._narrowest(pt):
            return NEVER
        rows = max(1, len(self.labels)) * max(1, len(self.series))
        return max(2.0, min(w * 0.75, 400 * PX * f)) if self.kind != "bar" else max(1.3, 0.5 * rows + 0.45, min(0.62 * rows + 0.5, 400 * PX) * min(1.15, f))

    def most(self, w, pt, f):
        rows = max(1, len(self.labels)) * max(1, len(self.series))
        return 0.0 if self.problem else min(0.8 * w, 5.8) if self.kind != "bar" else min(5.8, 1.2 * rows + 0.6)

    def worth(self, w, h, pt, f):
        return _area_worth(self.page, w if self.kind == "bar" else min(w, 1.9 * h), h, 1.15)  # columns far apart are not easier to read

    def draw(self, rect, pt, f):
        page, chart, kind, labels, unit, words = self.page, self.chart, self.kind, self.labels, self.unit, self.deck.words
        page.drawn.add("chart")
        if self.problem:
            page.warn(f"chart NOT on the slide: {self.problem}")
            return
        series = self.series
        bars, values = kind in ("column", "bar"), [v for s in series for v in s.get("y" if kind == "scatter" else "values") if v is not None]
        if not unit:
            page.warn("chart needs `unit`: the name of the measure and its unit")
        if bars and (len(labels) > 8 or len(values) > 12) or not bars and len(series) > 4:
            page.warn("chart is crowded (over 8 groups, 12 bars or 4 lines): keep the main ones, put the rest in the appendix")
        if kind == "line" and len(labels) < 3:
            page.warn("a line through fewer than 3 points suggests a trend: use columns")
        if bars and len(values) > 1 and min(values) > 0 and max(values) - min(values) < 0.02 * max(values):
            page.warn("bars differ by less than 2% of the axis: a table shows this better")
        left, top, width, height = rect
        size = max(self.deck.sizes["chart"][1], min(self.deck.sizes["chart"][0], round(pt * 0.82)))
        note = [f"{unit} {'↑' if chart['better'] == 'up' else '↓'} ({words[chart['better']]})" if chart.get("better") in ("up", "down") else unit]
        for one in series:
            if one.get("errors") and not (_numbers(one["errors"]) and len(one["errors"]) == len(one.get("y") or labels)):
                page.warn(f"chart: `errors` needs one number for each value: {one['errors']} NOT on the slide")
                one["errors"] = None
        errors = [s["errors"] for s in series if s.get("errors")]
        if errors:
            note.append(str(chart.get("error_label") or "±"))
            if not chart.get("error_label"):
                page.warn("chart has error bars: say what they are in `error_label`")
        low = None if bars and min(values) < 0 else 0
        if kind == "line" and min(values) > 0.5 * max(values):
            step = _tick(max(values) - min(values) or abs(max(values)))
            low = max(0.0, float(f"{math.floor(min(values) / step - 0.2) * step:.6g}"))
            note += [words["axis"]] if low else []
        elif kind == "scatter":
            low = None
        head = " · ".join(n for n in note if n)
        if head:
            used = _stack([head], width, size)
            page.text((left, top, width, used), [Para(head, size, "muted")])
            top, height = top + used + 0.06, height - used - 0.06

        if kind == "scatter":
            data = XyChartData()
            for one in series:
                points = data.add_series(str(one.get("name") or unit))
                for x, y in zip(one["x"], one["y"]):
                    points.add_data_point(x, y)
            shape_type = XL_CHART_TYPE.XY_SCATTER_LINES if chart.get("lines") else XL_CHART_TYPE.XY_SCATTER
        else:
            data = CategoryChartData()
            data.categories = labels
            for one in series:
                data.add_series(str(one.get("name") or unit), one["values"])
            shape_type = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS}[kind]
        frame = page.slide.shapes.add_chart(shape_type, Inches(left), Inches(top), Inches(width), Inches(height), data)
        points = [(s.get("name") or "", zip(s["x"], s["y"]) if kind == "scatter" else zip(labels, s["values"])) for s in series]
        page.describe(frame, f"{page.data['title']}. {head}. " + "; ".join(f"{name}: " + ", ".join(f"{a} = {b}" for a, b in pairs) for name, pairs in points))
        plot = frame.chart
        plot.has_title = False
        plot.font.size, plot.font.name, plot.font.color.rgb = Pt(size), page.deck.font, page.color("text")
        plot.has_legend = len(series) > 1
        if plot.has_legend:
            plot.legend.position, plot.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False

        # Axes
        beside = size + (2 if len(values) <= 4 else 0)  # the numbers at the end of the bars
        while kind == "bar" and beside > self.deck.sizes["chart"][1] and self._number(beside) > NUMBER_SHARE * width:
            beside -= 1
        mixed = _decimals(values) and any(isinstance(v, int) for v in values)  # 44 must not become 44.0
        number_format = chart.get("number_format") or ("General" if mixed else "0." + "0" * _decimals(values) if _decimals(values) else "#,##0")
        show_values = bars or kind == "line" and len(series) == 1 and len(labels) <= 8
        value_axis, other_axis = plot.value_axis, plot.category_axis
        value_axis.minimum_scale = low
        if bars and low == 0 and max(values) > 0:
            value_axis.maximum_scale = _bar_axis_end(kind, labels, values, [e for one in errors for e in one], max(size, beside) if kind == "bar" else size, width, height)
        quiet = bars or show_values  # the values stand beside the points: no second scale
        value_axis.has_major_gridlines = not quiet
        value_axis.visible = not quiet
        for axis in (value_axis, other_axis):
            axis.major_tick_mark = axis.minor_tick_mark = XL_TICK_MARK.NONE
            axis.format.line.color.rgb = page.color("muted")
        if not quiet:
            value_axis.major_gridlines.format.line.color.rgb = page.color("border")
        if kind == "bar":
            other_axis.format.line.fill.background()
        if kind == "line":
            step = _tick(max(values) - (low or 0))
            value_axis.major_unit = step
            value_axis.tick_labels.number_format_is_linked = False
            value_axis.tick_labels.number_format = "0." + "0" * _decimals([step]) if _decimals([step]) else "#,##0"
        if low is None and bars:
            other_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        if kind == "bar":
            other_axis.reverse_order = True  # first label on top
            every = etree.Element(qn("c:tickLblSkip"))  # no name may be left out
            every.set("val", "1")
            last = other_axis._element.find(qn("c:noMultiLvlLbl"))
            last.addprevious(every) if last is not None else other_axis._element.append(every)
        if chart.get("x_label"):
            other_axis.has_title = True
            other_axis.axis_title.text_frame.text = str(chart["x_label"])
            run = other_axis.axis_title.text_frame.paragraphs[0].runs[0]
            run.font.size, run.font.bold, run.font.name, run.font.color.rgb = Pt(size), False, page.deck.font, page.color("muted")
        else:
            other_axis.has_title = False
        value_axis.has_title = False
        for axis, log in ((value_axis, chart.get("y_log")), (other_axis, chart.get("x_log"))):
            if kind == "scatter":
                axis.has_major_gridlines = axis is value_axis
            if kind == "scatter" and log:
                scaling = axis._element.find(qn("c:scaling"))
                base = etree.Element(qn("c:logBase"))
                base.set("val", "10")
                scaling.insert(0, base)
                points = [v for one in series for v in one["y" if axis is value_axis else "x"]]
                axis.minimum_scale, axis.maximum_scale = 10.0 ** math.floor(math.log10(min(points))), 10.0 ** math.ceil(math.log10(max(points)))
                axis.tick_labels.number_format, axis.tick_labels.number_format_is_linked = "0E+0", False
                axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW

        wanted = chart.get("highlight") or []
        wanted = {str(w) for w in (wanted if isinstance(wanted, list) else [wanted])}
        names = [str(s.get("name") or unit) for s in series]
        if wanted - set(labels) - set(names):
            page.warn(f"chart: highlight {sorted(wanted - set(labels) - set(names))} matches no label or series")
        by_series, context = bool(wanted & set(names)), 0
        groups = ("accent_soft", "highlight", "accent_ink", "accent_mid") if bars else ("accent", "highlight_ink", "accent_soft", "third")
        for k, drawn in enumerate(plot.plots[0].series):
            dashed = False
            if by_series and names[k] not in wanted:
                color, dashed, context = page.color("accent_soft" if bars else "muted"), context % 2 == 1, context + 1
            else:
                color = page.color("highlight" if by_series and bars else "highlight_ink" if by_series else groups[k % 4])
            if bars:
                drawn.format.fill.solid()
                drawn.format.fill.fore_color.rgb = color
                drawn.invert_if_negative = False
                for i, label in enumerate(labels):
                    if label in wanted:
                        drawn.points[i].format.fill.solid()
                        drawn.points[i].format.fill.fore_color.rgb = page.color("highlight" if len(series) == 1 else "accent_ink")
            else:
                single = kind == "line" and len(series) == 1
                drawn.smooth = False
                drawn.marker.style, drawn.marker.size = XL_MARKER_STYLE.CIRCLE, 15 if single else 9
                drawn.marker.format.fill.solid()
                drawn.marker.format.fill.fore_color.rgb = page.color("highlight") if single else color
                drawn.marker.format.line.color.rgb = page.color("accent_ink") if single else color
                drawn.marker.format.line.width = Pt(2.25 if single else 1)
                if kind == "line" or chart.get("lines"):
                    drawn.format.line.color.rgb, drawn.format.line.width = color, Pt(4.5 if single else 3)
                    if dashed:
                        drawn.format.line.dash_style = MSO_LINE.DASH
                else:
                    drawn.format.line.fill.background()
            if series[k].get("errors"):
                _error_bars(page, drawn, series[k]["errors"], "y" if kind != "bar" else None)
        if bars:
            plot.plots[0].gap_width, plot.plots[0].overlap = (70 if kind == "bar" else 90) if len(series) == 1 else 40, 0 if len(series) == 1 else -8
        if show_values:
            plot.plots[0].has_data_labels = True
            value_labels = plot.plots[0].data_labels
            value_labels.number_format, value_labels.number_format_is_linked = number_format, False
            value_labels.show_value, value_labels.font.size, value_labels.font.name = True, Pt(beside), page.deck.font
            value_labels.font.bold = True
            value_labels._element.find(qn("c:txPr")).find(qn("a:bodyPr")).set("wrap", "none")  # a long number stays on one line
            inside = bars and bool(errors)
            value_labels.font.color.rgb = page.color("on_highlight" if inside else "text")
            value_labels.position = XL_LABEL_POSITION.INSIDE_BASE if inside else XL_LABEL_POSITION.OUTSIDE_END if bars else XL_LABEL_POSITION.ABOVE


class _Formula(_Box):
    """The equation, as large as the page allows, in the colours of its signs. Falls back to the PNG when the LaTeX cannot be converted."""

    def __init__(self, page: _Page, latex: str = "", colors: dict | None = None, base: float = 50, own: bool = False):
        super().__init__(page)
        self.own = own  # an equation under a number, not the one of the slide
        self.latex, self.colors = latex or str(page.data.get("math_latex") or ""), colors or {}
        png = page.data.get("math_png_path") if not own else None
        self.png, self.base, self.problem = png if _picture_ratio(png) else None, base, ""
        if self.latex:
            try:
                latex_to_omml(self.latex)
            except MathRenderError as exc:
                self.problem = str(exc)
                page.warn(f"formula {'kept as a picture, not editable' if self.png else 'NOT on the slide'}: {exc}")

    @property
    def editable(self) -> bool:
        return bool(self.latex) and not self.problem

    def size(self, w: float, wanted: float) -> float:
        return min(wanted, 40 * w / max(0.01, _math_size(self.latex, 40, False)[0]))

    def _tall(self, pt: float) -> float:
        return _math_size(self.latex, 40, False)[1] * pt / 40

    def least(self, w, pt, f):
        if self.editable:
            return self._tall(self.size(w, self.base * f))
        return min(w / _picture_ratio(self.png), 2.2 * f) if self.png else 0.0

    def most(self, w, pt, f):
        if self.own:
            return self.least(w, pt, f)
        return self._tall(self.size(w, self.deck.sizes["formula"][0])) if self.editable else self.least(w, pt, f)

    def worth(self, w, h, pt, f):
        if self.own or not self.editable:
            return 0.0 if self.own else 0.2
        size = self.size(w, 70 * h / max(0.01, self._tall(70)))
        return 0.6 * min(1.4, size / 50) - (0.5 if size < self.deck.sizes["formula"][1] else 0)

    def draw(self, rect, pt, f) -> float:
        """Returns the size of the equation in points."""
        page, (left, top, width, height) = self.page, rect
        if not self.own:
            page.drawn.update(("math_latex", "math_png_path"))
        if not self.editable:
            if self.png:
                page.describe(_place_picture(page, self.png, rect), self.latex or page.data["title"])
            return 0.0
        most = self.size(width, self.deck.sizes["formula"][0] if not self.own else self.base * f)
        size = math.floor(min(most, most * height / max(0.01, self._tall(most))) * 2) / 2
        floor = 16 if self.own else self.deck.sizes["formula"][1]
        if size < floor:
            page.warn(f"formula is only {size:.0f}pt, the minimum is {floor}pt: break the line or split it")
        spare = 0.05 * width  # the width is an estimate: with a little room more, PowerPoint never breaks the line
        add_formula(page.slide, self.latex, (left - spare, top, width + 2 * spare, height), self.png, max(12, size), "#" + str(page.color("text")), center=True, colors=self.colors, fit=False)
        return size


SIGN_INKS = ("accent_ink", "highlight_ink", "third", "muted")


class _Signs(_Box):
    """A formula, a line from each of its signs down to the meaning, and the meanings side by side (up to 4). More signs: a list in two columns."""

    def __init__(self, page: _Page):
        super().__init__(page)
        self.signs = _symbols(page.data)
        inks = dict(zip([s for s, *_ in self.signs[:4]], SIGN_INKS))
        self.colors = {s: "#" + str(page.color(ink)) for s, ink in inks.items()}
        self.inks = inks
        self.formula = _Formula(page, colors=self.colors, base=54)
        places = symbol_places(self.formula.latex, 40, self.colors) if self.formula.editable else {}
        self.lined = len(self.signs) <= 4
        if self.lined:  # in the order of the formula, so that no line crosses another one
            self.signs.sort(key=lambda s: (lambda p: p[3][0] if p[3] else p[0])(places.get(s[0], (99, 0, 0, None))))
        lost = [s for s, *_ in self.signs[:4] if s not in places]
        if lost and self.formula.editable:
            page.warn(f"sign {lost} of `symbols` is not in the formula as written: no line leads to it. Copy it letter by letter from math_latex")

    def _column(self, w: float) -> float:
        n = len(self.signs) if self.lined else 2
        return (w - 34 * PX * (n - 1)) / n

    def _meanings(self, w: float, pt: float) -> float:
        column = self._column(w)
        if self.lined:
            return max(_measure(meaning, column, pt)[0] for _, meaning, _ in self.signs)
        rows = [self.signs[k:k + 2] for k in range(0, len(self.signs), 2)]
        return sum(max(_measure(m, column - 1.2, pt)[0] for _, m, _ in row) + 16 * PX for row in rows)

    def _parts(self, w: float, pt: float, f: float) -> tuple[float, float, float]:
        """(lines, signs, meanings) under the formula."""
        if not self.lined:
            return 30 * PX, 0.0, self._meanings(w, pt)
        tall = max(_math_size(shown, pt * 1.4)[1] for *_, shown in self.signs)
        return (28 + 16 * len(self.signs)) * PX, max(tall, 48 * PX * pt / 20), self._meanings(w, pt) + 4 * PX

    def least(self, w, pt, f):
        if self.lined and any(_longest_word(m, pt) > self._column(w) or _math_size(s, pt * 1.05)[0] > self._column(w) for _, m, s in self.signs):
            return NEVER
        return self.formula.least(w, pt, f) + sum(self._parts(w, pt, f))

    def most(self, w, pt, f):
        return self.formula.most(w, pt, f) + sum(self._parts(w, pt, f)) + (60 * PX if self.lined else 0)

    def worth(self, w, h, pt, f):
        return self.formula.worth(w, h - sum(self._parts(w, pt, f)), pt, f)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.add("symbols")
        lines, row, words = self._parts(width, pt, f)
        room = height - lines - row - words
        tall = min(room, self.formula.most(width, pt, f))
        lines += min(60 * PX, room - tall) if self.lined else 0
        size = self.formula.draw((left, top, width, tall), pt, f)
        y = top + tall + lines
        column = self._column(width)
        if not self.lined:
            for k, (sign, meaning, shown) in enumerate(self.signs):
                x, tall = left + k % 2 * (column + 34 * PX), max(_measure(m, column - 1.2, pt)[0] for _, m, _ in self.signs[k // 2 * 2:k // 2 * 2 + 2])
                page.text((x, y, 1.1, tall), [Para(f"${shown}$", pt * 1.1, self.inks.get(sign, "text"), True)])
                page.text((x + 1.2, y, column - 1.2, tall), [Para(meaning, pt)])
                y += tall + 16 * PX if k % 2 else 0
            return
        spots = symbol_places(self.formula.latex, size, self.colors) if size else {}
        centre, middle, ends = left + width / 2, top + tall / 2, top + tall
        bend = [s for s in self.signs if s[0] in spots]
        for k, (sign, meaning, shown) in enumerate(self.signs):
            x = left + k * (column + 34 * PX)
            ink = self.inks[sign]
            large = min(pt * 1.4, pt * 1.4 * column / _math_size(shown, pt * 1.4)[0])
            page.text((x, y, column, row), [Para(f"${shown}$", large, ink, align="center")], "middle")
            page.text((x + max(0.0, column - _balanced_text(meaning, column, pt)) / 2, y + row + 4 * PX, _balanced_text(meaning, column, pt), words), [Para(meaning, pt, align="center")])
            if sign in spots:
                n, (dx, dy, wide, way) = bend.index((sign, meaning, shown)), spots[sign]
                x0, y0, x1, y1 = centre + dx, min(ends, middle + dy) + 9 * PX, x + column / 2, y + 2 * PX
                start = [(x0, y0)]
                if way:  # a numerator: beside the fraction, not through it
                    high, x0 = middle + way[1], centre + way[0]
                    start = [(centre + dx + math.copysign(wide / 2 + 5 * PX, way[0] - dx), high)] if way[2] else [(centre + dx, high + 7 * PX), (centre + dx, high)]
                    start.append((x0, high))
                base = max(ends, max(middle + s[1] for s in spots.values())) + 12 * PX
                level = base + max(0.02, y1 - base - 10 * PX) * ((len(bend) - n if x0 < x1 else n + 1) / (len(bend) + 1))
                line = page.path([*start, (x0, level), (x1, level), (x1, y1)] if abs(x0 - x1) > 0.03 else [*start, (x0, y1)], ink, 2.25)
                line.name = "Leader"


def _balanced_text(text: str, width: float, pt: float) -> float:
    height, narrow = _measure(text, width, pt)[0], width
    while narrow > 0.5 * width and narrow - 0.1 > _longest_word(text, pt) and _measure(text, narrow - 0.1, pt)[0] <= height + 0.001:
        narrow -= 0.1
    return min(width, narrow + 0.1)


# ---------------------------------------------------------------------------
# 5. Drawings of an idea
# ---------------------------------------------------------------------------
# `illustration` holds what the drawing shows. The shapes are native, in one group. Every number in it comes from the report, or the
# heading `note` says that it is an example.

class _Canvas:
    """A place to draw, measured in pixels from its left top corner. Shapes follow the room that is there, words keep their size."""

    def __init__(self, page: _Page, rect, pt: float):
        self.page, (self.x, self.y, w, h) = page, rect
        self.w, self.h, self.pt = w / PX, h / PX, pt

    def at(self, x: float, y: float) -> tuple[float, float]:
        return self.x + x * PX, self.y + y * PX

    def text(self, x: float, y: float, words: str, pt: float = 0, ink: str = "text", align: str = "center", bold: bool = False, width: float = 0) -> None:
        """Words whose first line stands on `y`. `width`: they may wrap inside it."""
        pt = pt or self.pt
        wide = width or _measure(words, 99, pt, bold)[1] / PX + 16
        tall = _measure(words, wide * PX, pt, bold)[0]
        left = x - wide / 2 if align == "center" else x - wide if align == "right" else x
        self.page.text((*self.at(left, y - pt * 1.27), wide * PX, tall), [Para(words, pt, ink, bold, align)], wrap=bool(width))

    def fits(self, words: str, width: float, pt: float, bold: bool = True) -> float:
        """The largest size up to `pt` for words on one line of `width` pixels."""
        return max(14.0, min(pt, math.floor(pt * width / max(1.0, _measure(words, 99, pt, bold)[1] / PX + 6))))

    def rect(self, x: float, y: float, w: float, h: float, fill: str, rx: float = 0):
        return self.page.block((*self.at(x, y), max(w, 1) * PX, max(h, 1) * PX), fill, round_px=rx)

    def label(self, x: float, y: float, w: float, h: float, words: str, fill: str, ink: str = "text", pt: float = 0, rx: float = 0, bold: bool = True) -> None:
        """A field of colour with words in its middle."""
        shape = self.rect(x, y, w, h, fill, rx)
        inner = (w - 10 - 0.6 * rx) * PX - 0.02  # a round corner takes a part of the width
        size, _ = _fit(lambda s: _measure(words, inner, s, bold)[0] if _longest_word(words.replace("\n", " "), s, bold) <= inner else NEVER, (h - 10) * PX, [*range(int(pt or self.pt), 13, -1)])
        self.page.write(shape.text_frame, [Para(words, size, ink, bold, "center")], "middle", (0.05, 0, 0.05, 0))

    def circle(self, x: float, y: float, r: float, fill: str | None, line: str | None = None, pt: float = 1.5, dash=None, words: str = "", ink: str = "text", size: float = 0) -> None:
        box = self.page.slide.shapes.add_shape(MSO_SHAPE.OVAL, *(Inches(v) for v in (*self.at(x - r, y - r), 2 * r * PX, 2 * r * PX)))
        box.shadow.inherit = False
        if fill:
            box.fill.solid()
            box.fill.fore_color.rgb = self.page.color(fill)
        else:
            box.fill.background()
        if line:
            box.line.color.rgb, box.line.width = self.page.color(line), Pt(pt)
            if dash:
                box.line.dash_style = dash
        else:
            box.line.fill.background()
        if words:
            self.page.write(box.text_frame, [Para(words, size or self.pt, ink, True, "center", lead=1.1)], "middle", wrap=False)

    def line(self, x1, y1, x2, y2, ink: str = "accent_soft", px: float = 3, dash=None, arrow: bool = False):
        return self.page.rule(*self.at(x1, y1), *self.at(x2, y2), ink, px * 0.75, arrow, dash)

    def path(self, points, ink: str, px: float = 3, dash=None, arrow: bool = False):
        return self.page.path([self.at(x, y) for x, y in points], ink, px * 0.75, dash=dash, arrow=arrow)

    def field(self, points, ink: str, alpha: float = 0.75):
        return self.page.path([self.at(x, y) for x, y in points], ink, fill=True, alpha=alpha)

    def bell(self, x: float, y: float, w: float, h: float, weights, centres=None, sd: float = 0.1, inks=("accent_soft", "highlight", "accent_mid"), base: bool = True, outline: str = "accent_ink"):
        """A mixture of bell curves: each part as a field, their sum as a line."""
        n = len(weights)
        centres = centres or [0.32 + 0.36 * k / max(1, n - 1) if n < 3 else 0.2 + 0.6 * k / (n - 1) for k in range(n)]
        grid = [k / 60 for k in range(61)]

        def part(a, m, t):
            return a * math.exp(-0.5 * ((t - m) / sd) ** 2)

        def spot(t, v):
            return x + t * w, y + h - v * (h - 10)
        for a, m, ink in zip(weights, centres, inks):
            self.field([spot(t, part(a, m, t)) for t in grid], ink)
        self.path([spot(t, sum(part(a, m, t) for a, m in zip(weights, centres))) for t in grid], outline, 3)
        if base:
            self.line(x, y + h + 1, x + w, y + h + 1, "muted", 1.5)


def _words_of(data) -> list[str]:
    """Every text inside an illustration, for the alternative text and the word checks."""
    if isinstance(data, dict):
        return [w for key, value in data.items() if key not in ("type", "sketch", "function") for w in _words_of(value)]
    if isinstance(data, list):
        return [w for value in data for w in _words_of(value)]
    return [data] if isinstance(data, str) and data.strip() else []


def _dicts(value) -> list[dict]:
    return [v for v in value or [] if isinstance(v, dict)] if isinstance(value, list) else []


def _sketch_distributions(c: _Canvas, data: dict) -> str | None:
    """Bell curves on one axis: where each group lies, how wide it is, and where one value falls."""
    panels = _dicts(data.get("panels")) or [data]
    if len(panels) > 3:
        return "distributions takes at most 3 panels"
    every = []
    for panel in panels:
        curves = _dicts(panel.get("curves"))
        if not 1 <= len(curves) <= 3 or not all(_numbers([u.get("mean"), u.get("sd"), u.get("weight", 1)]) and u.get("mean") is not None and (u.get("sd") or 0) > 0 for u in curves):
            return "distributions needs 1 to 3 `curves`, each with `label`, `mean`, `sd` above 0, and maybe `weight`"
        every.append(curves)
    flat = [u for curves in every for u in curves]
    marker = data.get("marker") if isinstance(data.get("marker"), dict) and _numbers([data["marker"].get("x")]) else None
    low, high = min(u["mean"] - 3.4 * u["sd"] for u in flat), max(u["mean"] + 3.2 * u["sd"] for u in flat)
    if marker:
        low, high = min(low, marker["x"]), max(high, marker["x"])
    unit, gap = str(data.get("unit") or ""), 40
    wide, inks = (c.w - gap * (len(panels) - 1)) / len(panels), (("accent_soft", "accent_ink"), ("highlight", "highlight_ink"), ("accent_mid", "text"))
    grid = [low + (high - low) * k / 100 for k in range(101)]

    def density(u, x):
        return u.get("weight", 1) * math.exp(-0.5 * ((x - u["mean"]) / u["sd"]) ** 2) / u["sd"]
    total = data.get("sum", len(flat) > 1 and not marker)
    peak = max(sum(density(u, x) for u in curves) if total else max(density(u, x) for u in curves) for curves in every for x in grid)
    for k, (panel, curves) in enumerate(zip(panels, every)):
        x0, top = k * (wide + gap), 0.0
        if panel is not data and panel.get("title"):
            c.text(x0 + wide / 2, c.pt * 1.3, str(panel["title"]), c.pt + 3, "accent_ink", bold=True)
            top = c.pt * 1.9
        axis = c.h - c.pt * 1.75 - (c.pt * 1.6 if unit else 0)
        named = any(u.get("label") for u in curves)
        room = axis - top - (c.pt * 2.3 if named else 6)

        def spot(x, y):
            return x0 + (x - low) / (high - low) * wide, axis - y / peak * room  # noqa: B023 (used at once)
        for u, (fill, _) in zip(curves, inks):
            c.field([spot(x, density(u, x)) for x in grid], fill, 0.65)
        if total and len(curves) > 1:
            c.path([spot(x, sum(density(u, x) for u in curves)) for x in grid], "accent_ink", 3)
        # Names above the peaks, pushed apart when the peaks are close.
        order = sorted(range(len(curves)), key=lambda i: curves[i]["mean"])
        spans = {i: _measure(str(curves[i].get("label") or ""), 99, c.pt, True)[1] / PX + 12 for i in order}
        lefts, edge = {}, x0
        for i in order:
            lefts[i] = max(edge, spot(curves[i]["mean"], 0)[0] - spans[i] / 2 + (0 if len(order) == 1 else (order.index(i) - (len(order) - 1) / 2) * 60))
            edge = lefts[i] + spans[i] + 14
        over = max(0.0, edge - 14 - (x0 + wide))
        for i in order:
            if curves[i].get("label"):
                crest = max(density(curves[i], x) for x in grid)
                c.text(max(x0, lefts[i] - over), spot(0, crest)[1] - 12, str(curves[i]["label"]), c.pt, inks[i][1], "left", True)
        c.line(x0, axis + 1, x0 + wide, axis + 1, "muted", 1.5)
        ticks = [v for v in data.get("ticks") or [u["mean"] for u in curves] if isinstance(v, (int, float)) and low <= v <= high]
        here = marker if marker and (panel is data or marker.get("panel", k) == k) else None
        if here:
            x = spot(here["x"], 0)[0]
            words = str(here.get("label") or f"{here['x']:g}")
            c.line(x, top + (c.pt * 1.9 if named else 0), x, axis, "text", 3, MSO_LINE.ROUND_DOT)
            c.text(min(max(x, x0 + _width(words, c.pt, True) / PX / 2), x0 + wide - _width(words, c.pt, True) / PX / 2), axis + c.pt * 1.6, words, c.pt, bold=True)
            taken = _width(words, c.pt, True) / PX / 2 + 24
            ticks = [v for v in ticks if abs(spot(v, 0)[0] - x) > taken]
        for v in ticks:
            c.text(spot(v, 0)[0], axis + c.pt * 1.6, f"{v:g}", c.pt - 1, "muted")
        if unit:
            c.text(x0 + wide / 2, c.h - 4, unit, c.pt - 1, "muted")
    return None


def _sketch_exchange(c: _Canvas, data: dict) -> str | None:
    """Two or three parts and what they send to each other. A link says who gives what."""
    blocks = [b for b in _dicts(data.get("blocks")) if b.get("name")]
    pairs = [(k.get("from"), k.get("to"), str(k.get("label") or "")) for k in _dicts(data.get("links"))]
    if not 2 <= len(blocks) <= 3 or not pairs or not all(a in range(len(blocks)) and b in range(len(blocks)) and abs(a - b) == 1 for a, b, _ in pairs):
        return "exchange needs 2 or 3 `blocks` with `name`, and `links` between neighbours: {from: 0, to: 1, label: ...} (blocks count from 0)"
    words = max((_width(_plain(label), c.pt, True) / PX for *_, label in pairs), default=140)
    gap = min(max(170, words / 2 + 60), c.w * (0.28 if len(blocks) == 2 else 0.2))
    wide = (c.w - gap * (len(blocks) - 1)) / len(blocks)
    ends = [(str(b.get("input") or ""), str(b.get("output") or "")) for b in blocks]
    above, below = (c.pt * 1.7 + 40 if any(e[side] for e in ends) else 0.0 for side in (0, 1))
    y, tall = above, c.h - above - below
    head = max(_measure(str(b["name"]), (wide - 30) * PX, c.pt + 4, True)[0] / PX for b in blocks) + 26
    chosen = next((k for k, b in enumerate(blocks) if b.get("highlight")), None)
    said = [[str(d) for d in (b["detail"] if isinstance(b.get("detail"), list) else [b.get("detail")]) if d] for b in blocks]
    several = max(sum({a, b} == {k, k + 1} for a, b, _ in pairs) for k in range(len(blocks) - 1)) > 1
    used = min(tall, head + 28 + max(_stack(d, (wide - 24) * PX, c.pt + 3, 6) for d in said) / PX + (90 if several else 0))
    y, tall = y + (tall - used) / 2, used  # the arrows below follow the text
    for k, (block, details) in enumerate(zip(blocks, said)):
        x = k * (wide + gap)
        fill, ink = ("highlight", "on_highlight") if k == chosen else ("accent", "on_accent") if k % 2 == 0 else ("accent_mid", "text")
        c.label(x, y, wide, head, str(block["name"]), fill, ink, c.pt + 4)
        size, fits = _fit(lambda s: _stack(details, (wide - 24) * PX, s, 6), (tall - head - 14) * PX, [*range(int(c.pt) + 3, 15, -1)])  # noqa: B023
        if not fits:
            c.page.warn(f"illustration text overflows, shrunk to {size:g}pt: shorten `detail`")
        if details:
            c.page.text((*c.at(x + 12, y + head + 14), (wide - 24) * PX, (tall - head - 14) * PX), [Para(d, size, after=6) for d in details])
        middle = x + wide / 2
        if ends[k][0]:
            c.text(middle, y - above + c.pt * 1.35, ends[k][0], ink="accent_ink", bold=True)
            c.line(middle, y - above + c.pt * 1.8, middle, y - 4, "accent_ink", 3, arrow=True)
        if ends[k][1]:
            c.line(middle, y + tall + 4, middle, y + tall + 34, "accent_ink", 3, arrow=True)
            c.text(middle, y + tall + 40 + c.pt * 1.2, ends[k][1], ink="accent_ink", bold=True)
    for k in range(len(blocks) - 1):
        here = [p for p in pairs if {p[0], p[1]} == {k, k + 1}]
        for n, (a, b, label) in enumerate(here):
            x0, x1 = k * (wide + gap) + wide + 8, (k + 1) * (wide + gap) - 8
            level = y + head / 2 if len(here) == 1 else y + head / 2 + n * (tall - head) / (len(here) - 1) * 0.8
            tall_label = _measure(label, (gap - 24) * PX, c.pt, True)[0] / PX
            level = max(level, tall_label + 10)
            c.line(*((x0, level, x1, level) if b > a else (x1, level, x0, level)), "highlight_ink", 4, arrow=True)
            c.page.text((*c.at(x0 + 4, level - tall_label - 6), (gap - 24) * PX, tall_label * PX), [Para(label, c.pt, "highlight_ink", True, "center")])
    return None


def _sketch_grid(c: _Canvas, data: dict) -> str | None:
    """Observed and missing values, one cell each: null is a missing value."""
    names, times = [str(v) for v in data.get("rows") or []], [str(v) for v in data.get("columns") or []]
    cells = data.get("cells") or []
    if not (1 <= len(names) <= 7 and 2 <= len(times) <= 12 and len(cells) == len(names) and all(isinstance(r, list) and len(r) == len(times) for r in cells)):
        return "grid needs `rows` (1 to 7 names), `columns` (2 to 12 names) and `cells`: one list for each row, one value for each column, null when it is missing"
    ask = min(max(_width(_plain(n), c.pt + 1, True) / PX for n in names) + 24, c.w * 0.3)
    legend = data.get("legend") if isinstance(data.get("legend"), dict) else {}
    head, foot, gap = c.pt * 1.9, c.pt * 2.4 if legend else 0, 6
    wide = (c.w - ask - gap * (len(times) - 1)) / len(times)
    tall = min((c.h - head - foot - gap * (len(names) - 1)) / len(names), 96)
    if wide < 42 or tall < 34:
        return "grid has too many rows or columns for this place: show a part of it"
    for k, name in enumerate(times):
        c.text(ask + k * (wide + gap) + wide / 2, c.pt * 1.3, name, c.pt, "muted")
    for i, (name, row) in enumerate(zip(names, cells)):
        y = head + i * (tall + gap)
        c.text(0, y + tall / 2 + c.pt * 0.45, name, c.pt + 1, "accent_ink", "left", True)
        for k, value in enumerate(row):
            c.label(ask + k * (wide + gap), y, wide, tall, "?" if value is None else str(value), "highlight" if value is None else "accent_mid",
                    "on_highlight" if value is None else "text", c.pt + (4 if value is None else 0), bold=value is None)
    x, y = ask, head + len(names) * (tall + gap) + 8
    for key, fill in (("observed", "accent_mid"), ("missing", "highlight")):
        if legend.get(key):
            c.rect(x, y + 4, 22, 22, fill)
            c.text(x + 32, y + c.pt * 1.25, str(legend[key]), c.pt, align="left")
            x += 32 + _width(str(legend[key]), c.pt) / PX + 40
    return None


def _bar_row(c: _Canvas, x: float, y: float, w: float, h: float, labels: list[str], values: list[float], fills: list[str], most: float) -> None:
    step, low = w / len(labels), y + h - c.pt * 1.9
    room = low - y - c.pt * 1.7
    digits = max(_decimals(values), 1 if any(isinstance(v, float) for v in values) else 0)
    for n, (label, value, fill) in enumerate(zip(labels, values, fills)):
        tall, left = room * value / most, x + step * (n + 0.17)
        if tall > 0:
            c.rect(left, low - tall, step * 0.66, max(tall, 2), fill, 4)
        c.text(left + step * 0.33, low - tall - 8, f"{value:.{digits}f}", c.pt + 1, bold=True)
        c.text(x + step * (n + 0.5), y + h - c.pt * 0.4, label, c.pt)


def _sketch_shift(c: _Canvas, data: dict) -> str | None:
    """The same groups before and after a step, as bars on one scale."""
    labels = [str(v) for v in data.get("labels") or []]
    sides = [data.get(k) if isinstance(data.get(k), dict) else {} for k in ("before", "after")]
    if not 2 <= len(labels) <= 6 or not all(_numbers(s.get("values") or [None]) and len(s.get("values") or []) == len(labels) and None not in s["values"] and min(s["values"]) >= 0 for s in sides):
        return "shift needs `labels` (2 to 6), and `before` and `after`, each with `label` and one value from 0 up for each label"
    between, most = 120, max(max(s["values"]) for s in sides) or 1
    half, head = (c.w - between) / 2, c.pt * 2.2
    for k, side in enumerate(sides):
        x, best = k * (half + between), max(side["values"])
        c.text(x + half / 2, c.pt * 1.5, str(side.get("label") or ""), c.pt + 5, "accent_ink", bold=True)
        fills = ["highlight" if k == 0 and v == best else "accent_soft" for v in side["values"]]
        _bar_row(c, x, head, half, c.h - head, labels, [float(v) for v in side["values"]], fills, most)
    middle = head + (c.h - head) / 2
    c.line(half + 12, middle, half + between - 12, middle, "accent_ink", 5, arrow=True)
    if data.get("label"):
        c.text(half + between / 2, middle + 14 + c.pt * 1.3, str(data["label"]), c.pt, "muted", width=between)
    return None


def _sketch_proportion(c: _Canvas, data: dict) -> str | None:
    """One bar cut in parts: how a whole is divided (days of a series, train and test, share of errors)."""
    parts = _dicts(data.get("parts"))
    if not 2 <= len(parts) <= 5 or not all(isinstance(p.get("value"), (int, float)) and p["value"] > 0 and p.get("label") for p in parts):
        return "proportion needs 2 to 5 `parts`, each with `label` and a `value` above 0"
    unit, total, gap = str(data.get("unit") or ""), sum(p["value"] for p in parts), 6
    words = [(" ".join(x for x in (f"{p['value']:g}", unit) if x), str(p["label"])) for p in parts]
    least = [max(_width(_plain(w), c.pt + 1, True) / PX for w in pair) + 26 for pair in words]  # on two lines
    spans = [max((c.w - gap * (len(parts) - 1)) * p["value"] / total, need) for p, need in zip(parts, least)]
    largest = max(range(len(parts)), key=spans.__getitem__)
    spans[largest] -= sum(spans) + gap * (len(parts) - 1) - c.w  # the largest part gives the room
    if spans[largest] < least[largest]:
        return "proportion has no room for its labels: shorten them"
    chosen, x = next((k for k, p in enumerate(parts) if p.get("highlight")), len(parts) - 1), 0.0
    tall = min(c.h, 150)
    for k, (pair, span) in enumerate(zip(words, spans)):
        word = " ".join(pair) if _width(_plain(" ".join(pair)), c.pt + 5, True) / PX + 26 < span else "\n".join(pair)
        c.label(x, (c.h - tall) / 2, span, tall, word, "highlight" if k == chosen else ("accent_mid", "accent_soft")[k % 2], "on_highlight" if k == chosen else "text", c.pt + 5, 12)
        x += span + gap
    return None


def _sketch_series(c: _Canvas, data: dict) -> str | None:
    """A history with holes, and the forecast after it. With `values` the points are true; without them the lines are a pattern that shows the idea."""
    rows = [r for r in _dicts(data.get("rows")) if r.get("name")]
    if not 1 <= len(rows) <= 4:
        return "series needs 1 to 4 `rows`, each with `name`, and `values` (null when missing) or `missing` (places of the holes)"
    for r in rows:
        if r.get("values") is not None and not _numbers(r["values"]):
            return "series: `values` holds numbers, or null for a missing value"
    words = c.page.deck.words
    past, future = str(data.get("past_label") or words["past"]), str(data.get("future_label") or words["future"])
    left = max(_width(_plain(str(r["name"])), c.pt + 1, True) / PX for r in rows) + 30
    ahead = data.get("forecast", True) is not False
    cut, top = c.w * 0.76 if ahead else c.w, c.pt * 2.2
    if ahead:
        c.rect(cut, 0, c.w - cut, c.h, "highlight")
        c.text((cut + c.w) / 2, c.pt * 1.5, future, c.pt + 1, "on_highlight", bold=True)
    c.text((left + cut) / 2, c.pt * 1.5, past, c.pt + 1, bold=True)
    inks, step = ("accent", "highlight_ink", "accent_soft", "third"), (c.h - top) / len(rows)
    for r, (row, ink) in enumerate(zip(rows, inks)):
        middle, swing, dot = top + step * (r + 0.5), min(step * 0.27, 34), min(9, step * 0.11)
        c.text(0, middle + c.pt * 0.45, str(row["name"]), c.pt + 1, align="left", bold=True)
        values = row.get("values")
        if values:
            known = [v for v in values if v is not None]
            low, span = min(known), (max(known) - min(known)) or 1
            heights, holes = [0 if v is None else 1 - 2 * (v - low) / span for v in values], {k for k, v in enumerate(values) if v is None}
        else:
            heights = [0.7 * math.sin(k * 0.8 + r) + 0.3 * math.sin(k * 2.1) for k in range(18)]
            holes = {k for k in row.get("missing") or [] if isinstance(k, int)}
        n = len(heights)
        points = [(left + 14 + k * (cut - left - 40) / max(1, n - 1), middle + swing * h) for k, h in enumerate(heights)]
        run: list = []
        for k, spot in enumerate([*points, None]):
            if spot is not None and k not in holes:
                run.append(spot)
                continue
            if len(run) > 1:
                c.path(run, ink, 4)
            run = []
        for k, (x, y) in enumerate(points):
            if k in holes:
                c.circle(x, y, 14, None, "text", 1.5, MSO_LINE.ROUND_DOT, "?", "text", 15)
            else:
                c.circle(x, y, dot, ink)
        if ahead:
            c.path([(cut + 22 + k * (c.w - cut - 44) / 5, middle + swing * 0.8 * math.sin((k + n) * 0.8 + r)) for k in range(6)], "on_highlight", 5, MSO_LINE.DASH)
    return None


def _part_sketch(c: _Canvas, kind: str, x: float, y: float, w: float, h: float) -> None:
    if kind == "mixture":
        c.bell(x, y, w, h, (1, 0.6))
    elif kind == "mixtures":
        for k, weights in enumerate(((1, 0.3), (0.65, 0.65), (0.3, 1))):
            c.bell(x + k * w / 3 + 3, y, w / 3 - 6, h, weights, sd=0.12)
    elif kind in ("chain", "network", "steps"):
        r = min(23, w / 13)
        for k in range(4):
            c.circle(x + w * (0.13 + 0.247 * k), y + h * 0.55, r, "highlight" if k == 2 else "accent_soft")
            if k < 3:
                c.line(x + w * (0.13 + 0.247 * k) + r + 3, y + h * 0.55, x + w * (0.13 + 0.247 * (k + 1)) - r - 3, y + h * 0.55, "accent_ink", 3, arrow=True)
    elif kind == "curve":
        c.path([(x + w * k / 40, y + h * (0.95 - 0.85 / (1 + math.exp(-(k - 20) / 4)))) for k in range(41)], "accent", 5)
    elif kind == "bars":
        for k, v in enumerate((0.45, 0.8, 0.6, 1.0)):
            c.rect(x + w * (0.14 + 0.19 * k), y + h * (1 - v), w * 0.14, h * v, "highlight" if k == 3 else "accent_soft", 4)
        c.line(x + w * 0.08, y + h, x + w * 0.92, y + h, "muted", 1.5)


PART_SKETCHES = ("mixture", "mixtures", "chain", "curve", "bars")


def _sketch_combine(c: _Canvas, data: dict) -> str | None:
    """Two parts that give a third one: A + B = C, each with a small picture, its name and what it answers."""
    parts = [p for p in _dicts(data.get("parts")) if p.get("name")]
    if len(parts) != 3 or any(p.get("sketch") not in (None, *PART_SKETCHES) for p in parts):
        return f"combine needs exactly 3 `parts` (A, B and their result), each with `name`, `text`, and maybe `sketch`: {' | '.join(PART_SKETCHES)}"
    gap = max(44, min(70, 0.075 * c.w))
    wide = (c.w - 2 * gap) / 3
    texts = [str(p.get("text") or "") for p in parts]
    size, _ = _fit(lambda s: NEVER if any(_longest_word(t, s) > (wide - 14) * PX for t in texts) else max(_measure(t, (wide - 10) * PX, s)[0] for t in texts), 0.5 * c.h * PX, [*range(int(c.pt) + 4, 15, -1)])
    foot = max(_measure(t, (wide - 10) * PX, size)[0] for t in texts) / PX
    name = (size + 4) * 1.75
    tall = max(60, c.h - foot - name)
    signs = data.get("signs") or ["+", "="]
    for k, (part, text) in enumerate(zip(parts, texts)):
        x = k * (wide + gap)
        if part.get("sketch"):
            _part_sketch(c, part["sketch"], x + wide * 0.02, 4, wide * 0.96, tall - 12)
        c.text(x + wide / 2, tall + name * 0.72, str(part["name"]), size + 4, "accent_ink", bold=True)
        c.page.text((*c.at(x + 5, tall + name), (wide - 10) * PX, foot * PX), [Para(text, size, align="center")])
        if k < 2:
            c.text(x + wide + gap / 2, tall * 0.5 + 26, str(signs[k]), 54, "highlight_ink")
    return None


FUNCTIONS = {"sigmoid": (lambda x: 1 / (1 + math.exp(-x)), 0, 1), "tanh": (math.tanh, -1, 1), "relu": (lambda x: max(0.0, x) / 5, 0, 1),
             "exp_decay": (lambda x: math.exp(-(x + 5) / 2.5), 0, 1), "gaussian": (lambda x: math.exp(-x * x / 3), 0, 1), "log": (lambda x: math.log(1 + (x + 5)) / math.log(11), 0, 1)}


def _sketch_curves(c: _Canvas, data: dict) -> str | None:
    """One or two known functions, or a line through points of the report, each in its own colour."""
    panels = _dicts(data.get("panels"))
    if not 1 <= len(panels) <= 3 or not all(p.get("function") in FUNCTIONS or _dicts(p.get("points")) for p in panels):
        return f"curves needs 1 to 3 `panels`, each with `function` ({' | '.join(FUNCTIONS)}) or `points` [{{x, y}}], and maybe `title`, `low`, `high`"
    gap = 60
    wide = (c.w - gap * (len(panels) - 1)) / len(panels)
    large = min((c.fits(str(p["title"]), wide, c.pt + 4) for p in panels if p.get("title")), default=0)
    show = lambda given, value: str(given) if given else _amount(value).replace("-", "−")  # noqa: E731
    for k, (panel, ink) in enumerate(zip(panels, ("accent_ink", "highlight_ink", "third"))):
        x0, top = k * (wide + gap), 0.0
        if panel.get("title"):
            c.text(x0, large * 1.3, str(panel["title"]), large, "accent_ink", "left", True)
            top = c.pt * 2
        points = [(p["x"], p["y"]) for p in _dicts(panel.get("points")) if _numbers([p.get("x"), p.get("y")])]
        if panel.get("function"):
            rule, low, high = FUNCTIONS[panel["function"]]
            points = [(-5 + n / 8, rule(-5 + n / 8)) for n in range(81)]
        else:
            low, high = min(y for _, y in points), max(y for _, y in points)
        a, b, span = min(x for x, _ in points), max(x for x, _ in points), (high - low) or 1
        floor, ceil = c.h - c.pt * 1.9, top + c.pt * 1.9

        def spot(x, y):
            return x0 + (x - a) / ((b - a) or 1) * wide, floor - (y - low) / span * (floor - ceil)  # noqa: B023 (used at once)
        zero = spot(a, 0 if low <= 0 <= high else low)[1]
        c.line(x0, zero, x0 + wide, zero, "muted", 1.5)
        c.path([spot(x, y) for x, y in points], ink, 6)
        rises = points[0][1] <= points[-1][1]  # the two labels stand at the two ends of the line
        c.text(x0 + wide if rises else x0, ceil - 10, show(panel.get("high"), high), c.pt + 1, ink, "right" if rises else "left", True)
        c.text(x0 if rises else x0 + wide, floor + c.pt * 1.55, show(panel.get("low"), low), c.pt + 1, ink, "left" if rises else "right", True)
    return None


def _sketch_mixtures(c: _Canvas, data: dict) -> str | None:
    """The same mixture of groups at several moments, one row for each model: what stays, and what changes."""
    rows, times = [r for r in _dicts(data.get("rows")) if r.get("name")], [str(v) for v in data.get("columns") or []]
    if not (1 <= len(rows) <= 3 and 2 <= len(times) <= 5 and all(len(r.get("weights") or []) == len(times) and all(_numbers(w) and 1 <= len(w) <= 3 for w in r["weights"]) for r in rows)):
        return "mixtures needs `columns` (2 to 5 moments) and 1 to 3 `rows`, each with `name` and one list of 1 to 3 `weights` for each moment"
    ask = max(_measure(str(r["name"]), 99, c.pt + 5, True)[1] / PX for r in rows) + 34
    gap, head = 26, c.pt * 2
    wide, tall = (c.w - ask - gap * (len(times) - 1)) / len(times), (c.h - head) / len(rows) - 18
    most = max(max(w) for r in rows for w in r["weights"]) or 1
    for k, name in enumerate(times):
        c.text(ask + k * (wide + gap) + wide / 2, c.pt * 1.3, name, c.pt + 1)
    for i, row in enumerate(rows):
        y = head + i * (tall + 18)
        c.text(0, y + tall * 0.72, str(row["name"]), c.pt + 5, "accent_ink", "left", True)
        for k, weights in enumerate(row["weights"]):
            c.bell(ask + k * (wide + gap), y, wide, tall, [w / most for w in weights])
    return None


def _amount(value: float) -> str:
    """768, 1.5 × 10⁹"""
    if abs(value) < 1e6 and (abs(value) >= 1e-3 or not value):
        return f"{value:,.6g}" if value % 1 else f"{value:,.0f}"
    power = math.floor(math.log10(abs(value)))
    return f"{value / 10 ** power:.3g} × 10" + str(power).translate(str.maketrans("-0123456789", "⁻⁰¹²³⁴⁵⁶⁷⁸⁹"))


def _sketch_ranges(c: _Canvas, data: dict) -> str | None:
    """From the smallest to the largest value that was tried, on one scale. The scale is logarithmic when the values cover many orders."""
    rows = [r for r in _dicts(data.get("rows")) if r.get("name") and _numbers([r.get("low"), r.get("high")]) and None not in (r.get("low"), r.get("high"))]
    if not 1 <= len(rows) <= 5 or any(r["low"] >= r["high"] for r in rows):
        return "ranges needs 1 to 5 `rows`, each with `name`, `low` below `high`, and maybe `low_label`, `high_label`"
    a, b = min(r["low"] for r in rows), max(r["high"] for r in rows)
    log = a > 0 and b / a > 100
    ticks = [t for t in _dicts(data.get("ticks")) if _numbers([t.get("value")]) and (not log or t["value"] > 0)]
    a, b = min([a, *(t["value"] for t in ticks)]), max([b, *(t["value"] for t in ticks)])
    ask = min(max(_measure(str(r["name"]), 99, c.pt + 2, True)[1] / PX for r in rows) + 40, c.w * 0.32)

    def spot(v):
        share = (math.log10(v) - math.log10(a)) / ((math.log10(b) - math.log10(a)) or 1) if log else (v - a) / ((b - a) or 1)
        return ask + 16 + share * (c.w - ask - 40)
    foot = c.pt * 2 if ticks else 0
    step = (c.h - foot) / len(rows)
    tall = min(64, step - 18)
    for t in ticks:
        c.line(spot(t["value"]), 0, spot(t["value"]), c.h - foot, "muted", 1.25, MSO_LINE.ROUND_DOT)
        c.text(spot(t["value"]), c.h - c.pt * 0.5, str(t.get("label") or _amount(t["value"])), c.pt, "muted")
    for k, r in enumerate(rows):
        y, x0, x1 = k * step + (step - tall) / 2, spot(r["low"]), spot(r["high"])
        fill, ink = (("accent_soft", "text"), ("highlight", "on_highlight"), ("accent_mid", "text"))[k % 3]
        c.text(0, y + tall / 2 + c.pt * 0.45, str(r["name"]), c.pt + 2, "accent_ink", "left", True)
        c.rect(x0, y, x1 - x0, tall, fill, tall / 2)
        names = [str(r.get("low_label") or _amount(r["low"])), str(r.get("high_label") or _amount(r["high"]))]
        spans = [_width(n, c.pt + 1, True) / PX for n in names]
        if sum(spans) + 60 < x1 - x0:
            c.text(x0 + 18, y + tall / 2 + c.pt * 0.45, names[0], c.pt + 1, ink, "left", True)
            c.text(x1 - 18, y + tall / 2 + c.pt * 0.45, names[1], c.pt + 1, ink, "right", True)
        elif sum(spans) + 40 < x1 - x0:
            c.text((x0 + x1) / 2, y + tall / 2 + c.pt * 0.45, " – ".join(names), c.pt + 1, ink, bold=True)
        else:  # a short bar: the words stand beside it
            right = x1 + sum(spans) + 50 < c.w
            c.text(x1 + 12 if right else x0 - 12, y + tall / 2 + c.pt * 0.45, " – ".join(names), c.pt + 1, "accent_ink", "left" if right else "right", True)
    return None


def _sketch_circles(c: _Canvas, data: dict) -> str | None:
    """Two to four amounts as circles. The area is true to the value."""
    items = [i for i in _dicts(data.get("items")) if i.get("name") and _numbers([i.get("value")]) and (i.get("value") or 0) > 0]
    if not 2 <= len(items) <= 4:
        return "circles needs 2 to 4 `items`, each with `name`, a `value` above 0, and maybe `label`"
    foot, step = c.pt * 2.2, c.w / len(items)
    most = max(i["value"] for i in items)
    largest = min((c.h - foot - 6) / 2, step * 0.46)
    fills = (("accent_soft", "text"), ("accent", "on_accent"), ("highlight", "on_highlight"), ("accent_mid", "text"))
    for k, (item, (fill, ink)) in enumerate(zip(items, fills)):
        r, x, words = largest * math.sqrt(item["value"] / most), step * (k + 0.5), str(item.get("label") or f"{item['value']:g}")
        size = next((s for s in (30, 26, 22, 19, 16) if _width(words, s, True) / PX < 1.7 * r), 0)
        c.circle(x, (c.h - foot) / 2, r, fill, words=words if size else "", ink=ink, size=size)
        if not size:
            c.text(x + r + 8, (c.h - foot) / 2 + c.pt * 0.45, words, c.pt + 2, align="left", bold=True)
        c.text(x, c.h - c.pt * 0.55, str(item["name"]), c.pt + 3, "accent_ink", bold=True)
    return None


def _sketch_arcs(c: _Canvas, data: dict) -> str | None:
    """Points in time and how much each of them gives to one of them: the line is thicker when the weight is larger."""
    nodes = [n for n in _dicts(data.get("nodes")) if n.get("name")]
    aim = next((k for k, n in enumerate(nodes) if n.get("target")), None)
    weights = [n.get("weight") for k, n in enumerate(nodes) if k != aim]
    if not 3 <= len(nodes) <= 7 or aim is None or not _numbers(weights) or None in weights:
        return "arcs needs 3 to 7 `nodes` with `name` and `label`: one has `target: true`, the others have `weight`"
    step, most = c.w / len(nodes), max(weights) or 1
    foot, r = c.pt * 1.9, min(56, step * 0.3, (c.h - c.pt * 1.9) * 0.3)
    y = c.h - foot - r - 6
    for k, node in enumerate(nodes):
        x, share = step * (k + 0.5), 1.0 if k == aim else (node["weight"] / most)
        size = r * (0.72 + 0.28 * share)
        if k != aim:
            x1 = step * (aim + 0.5) + (r * 0.45 if k > aim else -r * 0.45) * (1 + 0.45 * (abs(k - aim) - 1))
            y0, y1, peak = y - size - 4, y - r - 6, max(c.pt * 1.8, y - r - (0.55 + 0.25 * abs(k - aim)) * (y - r))
            bend = [((1 - t) ** 2 * x + 2 * t * (1 - t) * (x + x1) / 2 + t * t * x1, (1 - t) ** 2 * y0 + 2 * t * (1 - t) * (2 * peak - (y0 + y1) / 2) + t * t * y1) for t in (n / 24 for n in range(25))]
            c.path(bend, "accent_ink", 2 + 3.5 * share, arrow=True)
            c.text((x + x1) / 2 + (step * 0.24 * (abs(k - aim) - 1) if k > aim else -step * 0.24 * (abs(k - aim) - 1)), peak - 9, f"{node['weight']:g}", c.pt + 1, "accent_ink", bold=True)
        c.circle(x, y, size, "highlight" if k == aim else "accent_soft", words=str(node.get("label") or ("?" if k == aim else "")), ink="on_highlight" if k == aim else "text", size=min(c.pt + 3, 22))
        c.text(x, c.h - 6, str(node["name"]), c.pt + 1, bold=True)
    return None


class _Kind(NamedTuple):
    """How a drawing behaves: its function, does it want the whole width?, height in pixels: at least, usual, at most."""
    draw: object
    wide: bool
    least: int
    usual: int
    most: int


ILLUSTRATIONS = {"distributions": _Kind(_sketch_distributions, False, 220, 420, 520), "series": _Kind(_sketch_series, True, 220, 300, 400), "combine": _Kind(_sketch_combine, True, 210, 270, 380),
                 "curves": _Kind(_sketch_curves, True, 170, 260, 360), "mixtures": _Kind(_sketch_mixtures, True, 210, 280, 400), "shift": _Kind(_sketch_shift, True, 210, 300, 420),
                 "proportion": _Kind(_sketch_proportion, True, 70, 96, 130), "ranges": _Kind(_sketch_ranges, True, 130, 210, 330), "circles": _Kind(_sketch_circles, True, 210, 300, 420),
                 "arcs": _Kind(_sketch_arcs, True, 190, 240, 330), "grid": _Kind(_sketch_grid, False, 210, 380, 520), "exchange": _Kind(_sketch_exchange, True, 220, 320, 440)}


class _Drawing(_Box):
    """The `illustration` of the slide."""

    def __init__(self, page: _Page):
        super().__init__(page)
        data = page.data["illustration"]
        self.data = data if isinstance(data, dict) else {}
        self.kind = ILLUSTRATIONS.get(str(self.data.get("type") or ""))
        self.note = str(self.data.get("note") or "").strip()
        self.few = self.data.get("type") == "ranges" and len(self.data.get("rows") or []) or 0

    def _pt(self, pt: float) -> float:
        return max(16, min(20, round(pt * 0.8)))

    def _head(self, w: float, pt: float) -> float:
        return _stack([self.note], w, self._pt(pt)) + 0.08 if self.note else 0.0

    def least(self, w, pt, f):
        if not self.kind:
            return 0.0
        least, usual = (self.kind.least, self.kind.usual) if not self.few else (40 + 50 * self.few, 48 + 80 * self.few)
        return max(least, min(usual * f, w / PX * 0.8 if not self.kind.wide else 9999)) * PX + self._head(w, pt)

    def most(self, w, pt, f):
        if not self.kind:
            return 0.0
        most = self.kind.most if not self.few else 48 + 110 * self.few
        return max(self.least(w, pt, f), min(most, w / PX * 0.85) * PX + self._head(w, pt))

    def worth(self, w, h, pt, f):
        squeezed = self.kind and self.kind.wide and w < 0.8 * self.page.wide
        return _area_worth(self.page, w, h, 0.75) * (0.45 if squeezed else 1.0)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.add("illustration")
        if not self.kind:
            page.warn(f"illustration '{self.data.get('type') or ''}' NOT on the slide: `type` is {' | '.join(ILLUSTRATIONS)}")
            return
        before, head = len(page.slide.shapes), self._head(width, pt)
        if self.note:
            page.text((left, top, width, head), [Para(self.note, self._pt(pt), "muted")])
        problem = self.kind.draw(_Canvas(page, (left, top + head, width, height - head), self._pt(pt)), self.data)
        if problem:
            page.warn(f"illustration NOT on the slide: {problem}")
            return
        group = page.slide.shapes.add_group_shape(list(page.slide.shapes)[before:])
        group.name = "Illustration"
        page.describe(group, f"{page.data['title']}. {self.note} " + ", ".join(dict.fromkeys(map(_plain, _words_of(self.data)))))


# ---------------------------------------------------------------------------
# 6. Open text: notes, rows, steps, numbers
# ---------------------------------------------------------------------------

BARS = ("accent", "highlight", "accent_soft", "accent")
BIG_VALUE = re.compile(r"^[≈~<>=≤≥±+\-−\s]*\d[\d.,]*\s*(?:%|°?[A-Za-zµ/²³×]{0,6})\.?$")


class _Notes(_Box):
    """Labels, each with its text. In a column they are one text box; side by side (`row`) each has a bar of colour above it.
    A text that is only a number is shown in very large type."""

    def __init__(self, page: _Page, items: list[Note], row: bool = False, spread: bool = False, size: float = 1.0, floor: float = 0.0):
        super().__init__(page)
        self.items = [n._replace(text="", value=n.text.strip("* ")) if n.label and not n.value and len(_plain(n.text)) <= 11 and BIG_VALUE.match(_plain(n.text)) else n for n in items]
        self.row, self.spread, self.scale, self.floor = row, spread, size, floor

    def _paras(self, note: Note, width: float, pt: float) -> list[Para]:
        found = [Para(note.label, round(pt * 1.05 * 2) / 2, "accent_ink", True, after=5)] if note.label else []
        if note.value:
            large = min(2.4 * pt, 2.4 * pt * (width - 0.1) / max(0.1, _width(_plain(note.value), 2.4 * pt, True)))
            found.append(Para(note.value, math.floor(large), "highlight_ink", True, after=4, lead=1.12))
        return [*found, *([Para(note.text, pt)] if note.text else [])]

    def _tall(self, note: Note, width: float, pt: float) -> float:
        paras = self._paras(note, width, pt)
        return sum(_measure(p.text, width, p.pt, p.bold, p.lead)[0] for p in paras) + sum(p.after for p in paras[:-1]) / 72

    def _column(self, w: float) -> float:
        n = len(self.items)
        return (w - 38 * PX * (n - 1)) / n if self.row else w

    def _gap(self, pt: float) -> float:
        return 26 * PX * pt / 20

    def least(self, w, pt, f):
        if not self.items:
            return 0.0
        pt, wide = max(self.floor, pt * self.scale), self._column(w)
        if any(_longest_word(n.label, pt * 1.05, True) > wide or _longest_word(n.text, pt) > wide * 1.02 for n in self.items):
            return NEVER
        tall = [self._tall(n, wide, pt) for n in self.items]
        return max(tall) + 21 * PX if self.row else sum(tall) + self._gap(pt) * (len(tall) - 1)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        if not self.items:
            return
        pt, wide = max(self.floor, pt * self.scale), self._column(width)
        if self.row:
            for k, note in enumerate(self.items):
                x = left + k * (wide + 38 * PX)
                page.block((x, top, wide, 8 * PX), BARS[k % 4])
                page.text((x, top + 21 * PX, wide, height - 21 * PX), self._paras(note, wide, pt))
            return
        tall = [self._tall(n, wide, pt) for n in self.items]
        spare = height - sum(tall)
        gap = min(spare / (len(tall) + 1), 100 * PX) if self.spread else min(spare / max(1, len(tall) - 1), 1.7 * self._gap(pt)) if len(tall) > 1 else 0.0
        used, paras = sum(tall) + gap * (len(tall) - 1), []
        for note in self.items:
            one = self._paras(note, wide, pt)
            paras += [*one[:-1], one[-1]._replace(after=max(0.0, gap * 72))]
        page.text((left, top + max(0.0, height - used) / 2, width, used), paras)


class _Rows(_Box):
    """A name on the left, its text on the right, and a thin line between two rows."""

    def __init__(self, page: _Page, items: list[Note]):
        super().__init__(page)
        self.items, self.named = items, any(n.label for n in items)

    def _sizes(self, pt: float) -> tuple[float, float]:
        return min(round(pt * 1.2), 32 if pt > 26 else 30), min(round(pt * 1.05), 30)

    def _name(self, w: float, pt: float) -> float:
        if not self.named:
            return 0.0
        large = self._sizes(pt)[0]
        natural = max(_measure(n.label, 99, large, True)[1] for n in self.items)
        word = max(_longest_word(n.label, large, True) for n in self.items)
        return max(min(natural + 0.05, 0.31 * w), min(word + 0.05, 0.42 * w)) + 44 * PX  # a word is never broken

    def _heights(self, w: float, pt: float) -> list[float]:
        name, (large, usual) = self._name(w, pt), self._sizes(pt)
        if any(_longest_word(n.label, large, True) > name - 44 * PX for n in self.items):
            return [NEVER]
        return [max(_measure(n.label, name - 44 * PX, large, True)[0] if n.label else 0, _measure(n.text or n.value, w - name, usual)[0]) + 34 * PX for n in self.items]

    def least(self, w, pt, f):
        return sum(self._heights(w, pt))

    def most(self, w, pt, f):
        return self.least(w, pt, f) + 46 * PX * len(self.items)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        name, (large, usual), heights = self._name(width, pt), self._sizes(pt), self._heights(width, pt)
        more = max(0.0, height - sum(heights)) / len(heights)
        for k, (note, tall) in enumerate(zip(self.items, heights)):
            tall += more
            if note.label:
                page.text((left, top, name - 44 * PX, tall), [Para(note.label, large, "accent_ink", True)], "middle")
            page.text((left + name, top, width - name, tall), [Para(note.text or note.value, usual)], "middle")
            top += tall
            if k < len(heights) - 1:
                page.rule(left, top, left + width, top, "accent_mid", 1.5)


class _Numbered(_Box):
    """A number in a circle, and what it stands for. `marks`: other words in the circles, as [1]. `split`: the names have their own column."""

    def __init__(self, page: _Page, items: list[Note], marks: list[str] | None = None, split: bool = False, small: bool = False):
        super().__init__(page)
        self.items, self.marks, self.split, self.small = items, marks or [str(k) for k in range(1, len(items) + 1)], split, small

    def _sizes(self, pt: float) -> tuple[float, float, float]:
        """(name, text, circle in pixels)"""
        return (pt, pt * 0.92, 2.75 * pt) if self.small else (min(round(pt * 1.2), 30), round(pt * 1.05), 3.2 * pt)

    def _parts(self, note: Note, w: float, pt: float) -> list[Para]:
        name, usual, _ = self._sizes(pt)
        ink = "text" if self.small else "accent_ink"
        return ([Para(note.label, name, ink, True, after=4)] if note.label else []) + ([Para(note.text, usual)] if note.text else [])

    def _name(self, w: float, pt: float) -> float:
        return min(max(_measure(n.label, 99, self._sizes(pt)[0], True)[1] for n in self.items) + 0.08, 0.34 * w)

    def _heights(self, w: float, pt: float) -> list[float]:
        name, usual, disc = self._sizes(pt)
        wide = w - disc * PX - 34 * PX
        if self.split:
            column = self._name(w, pt)
            return [max(disc * PX, _measure(n.label, column, name, True)[0], _measure(n.text, wide - column - 40 * PX, usual)[0] if n.text else 0) for n in self.items]
        return [max(disc * PX, sum(_measure(p.text, wide, p.pt, p.bold)[0] for p in self._parts(n, w, pt)) + 4 / 72) for n in self.items]

    def least(self, w, pt, f):
        return sum(self._heights(w, pt)) + 14 * PX * (len(self.items) - 1)

    def most(self, w, pt, f):
        return self.least(w, pt, f) + 34 * PX * (len(self.items) - 1)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        heights, (name, usual, disc) = self._heights(width, pt), self._sizes(pt)
        gap = (height - sum(heights)) / max(1, len(heights) - 1)
        for note, mark, tall in zip(self.items, self.marks, heights):
            circle = mark and page.block((left, top + (tall - disc * PX) / 2, disc * PX, disc * PX), "accent", MSO_SHAPE.OVAL)
            if mark:
                page.write(circle.text_frame, [Para(mark, round(disc * (0.42 if len(mark) < 2 else 0.33)), "on_accent", True, "center", lead=1.1)], "middle", wrap=False)
            x = left + (disc + 34) * PX
            if self.split:
                column = self._name(width, pt)
                page.text((x, top, column, tall), [Para(note.label, name, "accent_ink", True)], "middle")
                if note.text:
                    page.text((x + column + 40 * PX, top, left + width - x - column - 40 * PX, tall), [Para(note.text, usual)], "middle")
            else:
                page.text((x, top, left + width - x, tall), self._parts(note, width, pt), "middle")
            top += tall + gap


class _Steps(_Box):
    """Heads that point to the next one, and open text below each. Over five steps take two rows. `highlight` marks the steps to look at."""

    def __init__(self, page: _Page):
        super().__init__(page)
        self.stages = _stages(page.data)
        n = len(self.stages)
        self.lines = [self.stages] if n <= 5 else [self.stages[:math.ceil(n / 2)], self.stages[math.ceil(n / 2):]]
        self.across = len(self.lines[0])

    def _column(self, w: float) -> float:
        return (w - 16 * PX * (self.across - 1)) / self.across

    def _heads(self, w: float, pt: float) -> float:
        inner = self._column(w) - 56 * PX
        if any(_longest_word(str(s["name"]), pt, True) > inner or any(_longest_word(d, pt) > self._column(w) - 24 * PX for d in self.details(s)) for s in self.stages):
            return NEVER
        return max(62 * PX * pt / 20, max(_measure(str(s["name"]), inner, pt, True, 1.1)[0] for s in self.stages) + 26 * PX)

    @staticmethod
    def details(stage: dict) -> list[str]:
        raw = [stage.get("detail"), *(stage["bullets"] if isinstance(stage.get("bullets"), list) else []), stage.get("tags")]
        return [str(x) for one in raw if one for x in (one if isinstance(one, list) else [one])]

    def _texts(self, line: list[dict], w: float, pt: float) -> float:
        return max(_stack(self.details(s), self._column(w) - 24 * PX, pt, 9) for s in line)

    def least(self, w, pt, f):
        texts = [self._texts(line, w, pt) for line in self.lines]
        return len(self.lines) * (self._heads(w, pt) + 16 * PX) + sum(texts) + 26 * PX * (len(self.lines) - 1)

    def most(self, w, pt, f):
        return self.least(w, pt, f) + 24 * PX

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.update(("stages", "steps"))
        head, wide = self._heads(width, pt), self._column(width)
        grow = max(0.0, height - self.least(width, pt, f)) / (2 * len(self.lines))
        chosen = any(s.get("highlight") for s in self.stages)
        for line in self.lines:
            for k, stage in enumerate(line):
                x, on = left + k * (wide + 16 * PX), bool(stage.get("highlight")) or not chosen
                shape = page.block((x, top, wide, head + grow), "accent" if on else "accent_mid", MSO_SHAPE.CHEVRON)
                shape.adjustments[0] = 20 * PX / (head + grow)
                page.write(shape.text_frame, [Para(str(stage["name"]), pt, "on_accent" if on else "text", True, "center", lead=1.1)], "middle", (5 * PX, 0, 3 * PX, 0))  # PowerPoint keeps the point and the notch free by itself
            texts = self._texts(line, width, pt)
            for k, stage in enumerate(line):
                if self.details(stage):
                    page.text((left + k * (wide + 16 * PX) + 12 * PX, top + head + grow + 16 * PX, wide - 24 * PX, texts), [Para(d, pt, after=9) for d in self.details(stage)])
            top += head + grow + 16 * PX + texts + 26 * PX + grow


class _StepRows(_Steps):
    """The same steps one under the other, for a narrow page: the head on the left, its text on the right, a small arrow down to the next one."""

    def _name(self, w: float, pt: float) -> float:
        return min(max(_measure(str(s["name"]), 99, pt * 1.1, True)[1] for s in self.stages) + 48 * PX, 0.4 * w)

    def _lines(self, w: float, pt: float) -> list[float]:
        name = self._name(w, pt)
        return [max(_measure(str(s["name"]), name - 40 * PX, pt * 1.1, True, 1.1)[0] + 26 * PX, _stack(self.details(s), w - name - 30 * PX, pt * 1.05, 6)) for s in self.stages]

    def least(self, w, pt, f):
        name = self._name(w, pt)
        if any(_longest_word(str(s["name"]), pt * 1.1, True) > name - 40 * PX for s in self.stages):
            return NEVER
        return sum(self._lines(w, pt)) + 24 * PX * (len(self.stages) - 1)

    def most(self, w, pt, f):
        return self.least(w, pt, f) + 34 * PX * len(self.stages)

    def worth(self, w, h, pt, f):
        return -0.15  # side by side is the usual way, this one is for a page that would stay half empty

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.update(("stages", "steps"))
        name, gap, chosen = self._name(width, pt), 24 * PX, any(s.get("highlight") for s in self.stages)
        more = max(0.0, height - self.least(width, pt, f)) / len(self.stages)
        for k, (stage, tall) in enumerate(zip(self.stages, self._lines(width, pt))):
            tall, on = tall + more, bool(stage.get("highlight")) or not chosen
            shape = page.block((left, top, name, tall), "accent" if on else "accent_mid")
            page.write(shape.text_frame, [Para(str(stage["name"]), pt * 1.1, "on_accent" if on else "text", True, "center", lead=1.1)], "middle", (16 * PX, 0, 16 * PX, 0))
            if self.details(stage):
                page.text((left + name + 30 * PX, top, width - name - 30 * PX, tall), [Para(d, pt * 1.05, after=6) for d in self.details(stage)], "middle")
            if k + 1 < len(self.stages):
                page.block((left + name / 2 - 13 * PX, top + tall + 5 * PX, 26 * PX, 14 * PX), "accent_soft", MSO_SHAPE.FLOWCHART_MERGE)
            top += tall + gap


def _metrics(data: dict, alone: bool = True) -> list[dict]:
    found = [m for m in data.get("metrics") or [] if isinstance(m, dict) and str(m.get("value") or "").strip()]
    hero = data.get("hero_metric") or {}
    return found or ([{"value": hero["value"], "label": hero.get("label") or ""}] if alone and hero.get("value") else [])


class _Metrics(_Box):
    """One to four main numbers in very large type, each with its name, what it says, and maybe its formula."""

    def __init__(self, page: _Page):
        super().__init__(page)
        self.items = _metrics(page.data)
        self.formulas = [_Formula(page, str(m["math_latex"]), base=25, own=True) if m.get("math_latex") else None for m in self.items]

    def _column(self, w: float) -> float:
        n = max(2, len(self.items)) if len(self.items) > 1 else 1
        return (w - 60 * PX * (n - 1)) / n

    def _value(self, w: float, pt: float, f: float) -> float:
        wide, usual = self._column(w), max(60, min(110, 4.4 * pt * min(1.1, max(0.75, f))))
        return math.floor(min(usual, *(usual * (wide - 0.1) / max(0.1, _width(_plain(str(m["value"])), usual, True)) for m in self.items)))

    @staticmethod
    def _words(metric: dict) -> str:
        label, text = str(metric.get("label") or "").strip(), str(metric.get("text") or metric.get("detail") or "").strip()
        return " ".join(x for x in (f"**{label}**" if label and text and "**" not in label else label, text) if x)

    def _foot(self, w: float, pt: float) -> float:
        return max(_measure(self._words(m), self._column(w), round(pt * 1.05))[0] if self._words(m) else 0 for m in self.items)

    def _signs(self, w: float, pt: float, f: float) -> float:
        return max((x.least(self._column(w), pt, pt / 20 * min(1.1, max(0.8, f))) + 22 * PX for x in self.formulas if x), default=0.0)

    def least(self, w, pt, f):
        return self._value(w, pt, f) * 1.14 / 72 + 10 * PX + self._foot(w, pt) + self._signs(w, pt, f)

    def worth(self, w, h, pt, f):
        return 0.3 * self._value(w, pt, f) / 88

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.update(("metrics", "hero_metric"))
        wide, large, foot = self._column(width), self._value(width, pt, f), self._foot(width, pt)
        tall = large * 1.14 / 72
        for k, (metric, formula) in enumerate(zip(self.items, self.formulas)):
            x = left + k * (wide + 60 * PX)
            page.text((x, top, wide, tall), [Para(str(metric["value"]), large, ("accent_ink", "highlight_ink")[k % 2], True, lead=1.05)], wrap=False)
            if self._words(metric):
                page.text((x, top + tall + 10 * PX, wide, foot), [Para(self._words(metric), round(pt * 1.05))])
            if formula:
                formula.draw((x, top + tall + 32 * PX + foot, wide, self._signs(width, pt, f) - 22 * PX), pt, pt / 20 * min(1.1, max(0.8, f)))


class _Versus(_Box):
    """Two or three blocks of the same rank: a strip of colour with the name of each, and its points below."""

    def __init__(self, page: _Page):
        super().__init__(page)
        self.sides = _sides(page.data)[:3]
        if len(page.data.get("columns") or []) != len(self.sides):
            page.warn(f"`columns` takes 2 or 3 blocks with `title` and `bullets`: {len(page.data['columns']) - len(self.sides)} NOT on the slide")

    def _column(self, w: float) -> float:
        return (w - 44 * PX * (len(self.sides) - 1)) / len(self.sides)

    def _head(self, w: float, pt: float) -> float:
        return max(_measure(s["title"], self._column(w) - 40 * PX, pt * 1.15, True)[0] for s in self.sides) + 24 * PX

    def _point(self, side: dict, k: int, pt: float) -> list[Para]:
        """One point: "**Label:** text" gets its label on a line of its own."""
        if k >= len(side["bullets"]):
            return []
        note = self.page.notes([side["bullets"][k]])[0]
        if note.label:
            return [Para(note.label, round(pt * 1.08), "accent_ink", True, after=3), Para(note.text, pt)]
        return [Para(side["bullets"][k], pt, bullet=len(side["bullets"]) > 1)]

    def _rows(self, w: float, pt: float) -> list[float]:
        """Heights of the points: those of the same rank start at the same height in every block."""
        wide = self._column(w)
        return [max(sum(_measure(p.text, wide - 0.24 * p.bullet, p.pt, p.bold)[0] + p.after / 72 for p in self._point(s, k, pt)) for s in self.sides)
                for k in range(max(len(s["bullets"]) for s in self.sides))]

    def least(self, w, pt, f):
        if any(_longest_word(b, pt) > self._column(w) for s in self.sides for b in s["bullets"]):
            return NEVER
        rows = self._rows(w, pt)
        return self._head(w, pt) + 20 * PX + sum(rows) + 14 * PX * max(0, len(rows) - 1)

    def most(self, w, pt, f):
        return self.least(w, pt, f) + 24 * PX * max(len(s["bullets"]) for s in self.sides)

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.add("columns")
        wide, head = self._column(width), self._head(width, pt)
        rows = self._rows(width, pt)
        gap = min(48 * PX, 14 * PX + max(0.0, height - self.least(width, pt, f)) / max(1, len(rows) - 1))
        for k, (side, (fill, ink)) in enumerate(zip(self.sides, (("accent", "on_accent"), ("highlight", "on_highlight"), ("accent_mid", "text")))):
            x = left + k * (wide + 44 * PX)
            page.write(page.block((x, top, wide, head), fill).text_frame, [Para(side["title"], round(pt * 1.15), ink, True)], "middle", (20 * PX, 0, 20 * PX, 0))
            y = top + head + 20 * PX
            for n, tall in enumerate(rows):
                if point := self._point(side, n, pt):
                    page.text((x, y, wide, tall), point)
                y += tall + gap


class _Milestones(_Box):
    """A line with a dot for each date, and open text below each dot. `highlight` marks the point that matters."""

    def __init__(self, page: _Page):
        super().__init__(page)
        self.points = _milestones(page.data)
        self.bad = not 2 <= len(self.points) <= 6

    def _column(self, w: float) -> float:
        return (w - 24 * PX * (len(self.points) - 1)) / len(self.points)

    def _parts(self, point: dict, pt: float) -> list[Para]:
        return [p for p in (Para(str(point.get("date") or ""), round(pt * 1.4), "accent_ink", True, after=5), Para(str(point.get("title") or ""), pt * 1.05, "text", True, after=4),
                            Para(str(point.get("detail") or ""), pt)) if p.text]

    def least(self, w, pt, f):
        if self.bad:
            return 0.0
        wide = self._column(w)
        if any(_longest_word(p.text, p.pt, p.bold) > wide for m in self.points for p in self._parts(m, pt)):
            return NEVER
        return 56 * PX + max(sum(_measure(p.text, wide, p.pt, p.bold)[0] + p.after / 72 for p in self._parts(m, pt)) for m in self.points)

    def draw(self, rect, pt, f):
        page, (left, top, width, _) = self.page, rect
        page.drawn.add("milestones")
        if self.bad:
            page.warn(f"timeline NOT on the slide: it takes 2 to 6 milestones with `date` and `title`, not {len(self.points)}")
            return
        wide, axis = self._column(width), top + 18 * PX
        page.rule(left, axis, left + width, axis, "accent_mid", 6)
        for k, point in enumerate(self.points):
            x, on = left + k * (wide + 24 * PX), bool(point.get("highlight") or point.get("filled"))
            page.block((x, top, 36 * PX, 36 * PX), "highlight" if on else "accent", MSO_SHAPE.OVAL)
            page.text((x, top + 56 * PX, wide, self.least(width, pt, f) - 56 * PX), self._parts(point, pt))


class _Diagram(_Box):
    """A diagram_* layout drawn by the shared engine of the skill."""

    def least(self, w, pt, f):
        return min(5.0, 3.6 * min(1.1, f))

    def most(self, w, pt, f):
        return 5.6

    def draw(self, rect, pt, f):
        from diagram_engine import render_diagram_body
        page = self.page
        before = len(page.slide.shapes)
        if not render_diagram_body(page.slide, None, page.data, {**self.deck.brand, "language": self.deck.lang}, *rect):
            page.warn(f"diagram '{page.data['layout']}' NOT on the slide: its data is missing")
            return
        sizes = [run.font.size.pt for shape in list(page.slide.shapes)[before:] if shape.has_text_frame
                 for paragraph in shape.text_frame.paragraphs for run in paragraph.runs if run.font.size and run.text.strip()]
        if sizes and min(sizes) < 16:
            page.warn(f"diagram text is {min(sizes):g}pt, the minimum is 16pt: shorten the labels or use `stages`")
        page.drawn.update(k for k in ("chart", "table", "callout") if page.data.get(k))


class _Code(_Box):
    def _pt(self, w: float, pt: float) -> float:
        longest = max(map(len, self.page.data["code_block"].rstrip().split("\n")))
        return max(12.0, min(pt, math.floor((w - 0.5) * 72 / 0.55 / longest)))

    def least(self, w, pt, f):
        return len(self.page.data["code_block"].rstrip().split("\n")) * self._pt(w, pt) * HEAD_LEAD / 72 + 0.44

    def draw(self, rect, pt, f):
        page, size = self.page, self._pt(rect[2], pt)
        if size < 16:
            page.warn(f"code is only {size:g}pt: keep the key lines only")
        frame = page.block(rect, "surface").text_frame
        frame.word_wrap, frame.vertical_anchor, frame.margin_left, frame.margin_top = False, MSO_ANCHOR.MIDDLE, Inches(0.25), Inches(0.2)
        for i, line in enumerate(page.data["code_block"].rstrip().split("\n")):
            paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            paragraph.alignment = PP_ALIGN.LEFT
            run = paragraph.add_run()
            run.text, run.font.name, run.font.size, run.font.color.rgb = line, "Consolas", Pt(size), page.color("text")
        page.drawn.add("code_block")


class _Quote(_Box):
    """Words of someone else, larger than the text, beside a bar of colour."""

    def _parts(self, pt: float) -> list[Para]:
        quote = self.page.data["quote"]
        return [Para(f"“{str(quote.get('text') or '').strip('“”')}”", round(pt * 1.4), "text", after=10), *([Para(f"— {quote['author']}", pt, "accent_ink", True)] if quote.get("author") else [])]

    def least(self, w, pt, f):
        return sum(_measure(p.text, w - 50 * PX, p.pt, p.bold)[0] + p.after / 72 for p in self._parts(pt))

    def draw(self, rect, pt, f):
        page, (left, top, width, height) = self.page, rect
        page.drawn.add("quote")
        page.block((left, top, 12 * PX, height), "highlight")
        page.text((left + 50 * PX, top, width - 50 * PX, height), self._parts(pt), "middle")


def _stages(data: dict) -> list[dict]:
    """The steps of a method, in order."""
    raw = data.get("stages") or data.get("steps") or []
    return [s for s in (s if isinstance(s, dict) else {"name": str(s)} for s in raw) if str(s.get("name") or "").strip()]


def _sides(data: dict) -> list[dict]:
    """The blocks of `columns`: [{"title": ..., "bullets": [...]}, ...]"""
    found = [c for c in data.get("columns") or [] if isinstance(c, dict)]
    return [{"title": str(c.get("title") or ""), "bullets": [str(b) for b in c.get("bullets") or [] if str(b).strip()]} for c in found]


def _milestones(data: dict) -> list[dict]:
    return [m for m in data.get("milestones") or [] if isinstance(m, dict) and (m.get("title") or m.get("date"))]


class _Flow(_Box):
    """Boxes one above the other. What can grow takes the room that is left, the rest of it goes between the boxes."""
    GAP = 22

    def __init__(self, page: _Page, boxes: list[_Box]):
        super().__init__(page)
        self.boxes = boxes

    def _gaps(self, pt: float) -> float:
        return self.GAP * PX * pt / 20 * (len(self.boxes) - 1)

    def least(self, w, pt, f):
        return sum(b.least(w, pt, f) for b in self.boxes) + self._gaps(pt)

    def most(self, w, pt, f):
        return sum(max(b.least(w, pt, f), b.most(w, pt, f)) for b in self.boxes) + 2.2 * self._gaps(pt)

    def share_out(self, w: float, h: float, pt: float, f: float) -> list[float]:
        heights = [b.least(w, pt, f) for b in self.boxes]
        growth = [max(0.0, b.most(w, pt, f) - low) for b, low in zip(self.boxes, heights)]
        spare = h - sum(heights) - self._gaps(pt) * (1.35 if len(self.boxes) > 1 else 1)
        if spare > 0 and sum(growth) > 0:
            part = min(1.0, spare / sum(growth))
            heights = [low + g * part for low, g in zip(heights, growth)]
        return heights

    def worth(self, w, h, pt, f):
        return sum(b.worth(w, one, pt, f) for b, one in zip(self.boxes, self.share_out(w, h, pt, f)))

    def filled(self, w: float, h: float, pt: float, f: float) -> float:
        return (sum(self.share_out(w, h, pt, f)) + self._gaps(pt)) / h

    def draw(self, rect, pt, f):
        left, top, width, height = rect
        heights = [min(tall, height) for tall in self.share_out(width, height, pt, f)]
        if sum(heights) > height + 0.01:  # nothing fits: a table drops rows and a picture gets smaller, nothing covers the title
            heights = [tall * height / sum(heights) for tall in heights]
        n, spare = len(heights), height - sum(heights)
        gap = spare / (n + 1)
        if n > 1:
            gap = max(gap, min(self._gaps(pt) / (n - 1), spare / (n - 1)))
            gap = min(gap, 64 * PX)
        y = top + (height - sum(heights) - gap * (n - 1)) / 2
        for box, tall in zip(self.boxes, heights):
            box.draw((left, y, width, tall), pt, f)
            y += tall + gap


class _Side(_Box):
    """Two boxes side by side, each in the middle of the height. `share`: how many times wider the first one is."""

    def __init__(self, page: _Page, one: _Box, other: _Box, share: float, gap: float = 52, swap: dict | None = None, span: tuple[float, float] | None = None, high: float = 0.0):
        """`span`: (top, height) in inches for the second box when it may use more of the page than the body, which is `high` inches high."""
        super().__init__(page)
        self.one, self.other, self.share, self.gap, self.swap = one, other, share, gap * PX, swap
        self.span, self.over = span, max(0.0, span[1] - high) if span else 0.0

    def _widths(self, w: float) -> tuple[float, float]:
        first = (w - self.gap) * self.share / (1 + self.share)
        return first, w - self.gap - first

    def least(self, w, pt, f):
        a, b = self._widths(w)
        return max(self.one.least(a, pt, f), self.other.least(b, pt, f) - self.over)

    def most(self, w, pt, f):
        a, b = self._widths(w)
        return max(self.one.most(a, pt, f), self.other.most(b, pt, f))

    def worth(self, w, h, pt, f):
        a, b = self._widths(w)
        return self.one.worth(a, min(h, self.one.most(a, pt, f)), pt, f) + self.other.worth(b, min(h, self.other.most(b, pt, f)), pt, f)

    def filled(self, w: float, h: float, pt: float, f: float) -> float:
        a, b = self._widths(w)
        return min(1.0, max(self.one.most(a, pt, f), self.other.most(b, pt, f) + 0.3) / h)

    def draw(self, rect, pt, f):
        left, top, width, height = rect
        a, b = self._widths(width)
        for box, x, wide, swap in ((self.one, left, a, None), (self.other, left + a + self.gap, b, self.swap)):
            tall = min(height, max(box.least(wide, pt, f), box.most(wide, pt, f)))
            y, room = (self.span if self.span and box is self.other else (top, height))
            if isinstance(box, _Notes):
                tall = min(room, max(box.least(wide, pt, f), box.most(wide, pt, f)) * 1.2 + 0.2)
            self.page.swap = swap or {}
            box.draw((x, y + (room - tall) / 2, wide, tall), pt, f)
            self.page.swap = {}


# ---------------------------------------------------------------------------
# 7. Compositions
# ---------------------------------------------------------------------------
# A slide is a tree of boxes. For each composition that suits the content, the builder tries several trees, sizes of the evidence and sizes
# of the text, and keeps the best one: readable text first, then a large picture, then a page that is full.

ON_PANEL = {"text": "on_accent", "accent_ink": "key", "highlight_ink": "key", "muted": "on_accent"}
ON_SAND_PANEL = {"accent_ink": "highlight_deep", "highlight_ink": "text", "muted": "text"}


def _evidence(page: _Page) -> list[_Box]:
    """What the slide shows, the widest first. A second formula or a third table does not exist: one slide, one idea."""
    data, layout, found = page.data, str(page.data["layout"]), []
    if data.get("milestones"):
        found.append(_Milestones(page))
    if _stages(data):
        found.append(_Steps(page))
    elif layout.startswith("diagram_"):
        found.append(_Diagram(page))
    if len(_sides(data)) > 1:
        found.append(_Versus(page))
    if data.get("illustration"):
        found.append(_Drawing(page))
    if data.get("table"):
        found.append(_Table(page))
    images = data["images"]
    if len(images) > 3:
        page.warn(f"{len(images)} pictures: only the first 3 are on the slide")
    found += [_Picture(page, image, len(images) > 1) for image in images[:3]]
    if data.get("chart") and not layout.startswith("diagram_"):
        found.append(_Chart(page))
    if _metrics(data, not found and not data.get("math_latex")):
        found.append(_Metrics(page))
    if data.get("code_block"):
        found.append(_Code(page))
    if data.get("quote"):
        found.append(_Quote(page))
    if data.get("math_latex") or data.get("math_png_path"):
        found.append(_Signs(page) if _symbols(data) else _Formula(page))
    return found


def _kind_of_content(page: _Page) -> str:
    """Which list of `deck_types` in the style YAML gives the order of the compositions."""
    data = page.data
    if data["layout"] in NOT_CONTENT:
        return ""
    if len(_sides(data)) > 1:
        return "compare"
    if _stages(data) or data.get("milestones"):
        return "steps"
    if any(data.get(k) for k in ("table", "chart", "images", "illustration", "code_block", "quote")) or str(data["layout"]).startswith("diagram_"):
        return "evidence"
    if data.get("math_latex") or data.get("math_png_path"):
        return "formula"
    return "number" if _metrics(data) else "text"


SUITS = {"evidence": ("margin", "mirror", "full", "spotlight", "pillars", "ledger"), "formula": ("anatomy", "full", "margin", "spotlight"), "steps": ("stairs", "full"), "compare": ("versus",),
         "number": ("metrics", "margin", "full"), "text": ("ledger", "numbered", "pillars", "statement")}
USUAL_ORDER = {"evidence": ["margin", "full", "mirror", "spotlight"], "formula": ["anatomy", "full", "margin"], "steps": ["stairs"], "compare": ["versus"], "number": ["metrics"],
               "text": ["ledger", "numbered", "pillars"]}


def _candidates(page: _Page) -> list[str]:
    """The compositions to try, the preferred one first."""
    kind, data = _kind_of_content(page), page.data
    if not kind:
        return []
    order = [n for n in page.deck.art.get(kind) or [] if n in SUITS[kind]] or USUAL_ORDER[kind]
    if kind == "formula" and not _symbols(data):
        order = [n for n in order if n != "anatomy"] or ["full", "margin"]
    wanted = str(data.get("composition") or "").strip()
    wanted = RENAMED.get(wanted, wanted)
    if wanted and wanted not in COMPOSITIONS:
        page.warn(f"composition '{wanted}' does not exist, chosen by the builder: {' | '.join(COMPOSITIONS)}")
    elif wanted == "statement" and kind in ("text", "number") or wanted in SUITS[kind] and (wanted != "anatomy" or _symbols(data)):
        return [wanted, *[n for n in order if n != wanted]]
    elif wanted:
        page.warn(f"composition '{wanted}' does not suit this content ({kind}), chosen by the builder: {' | '.join(SUITS[kind])}")
    return order


def _own_notes(page: _Page) -> tuple[list[Note], list[Note]]:
    """(notes for the margin of the reader, notes of the slide). Only paper_review has a margin; elsewhere both stand together."""
    data = page.data
    side = [Note(*pair) if (pair := _pair(str(x))) else Note("", str(x)) for x in data.get("side_notes") or [] if str(x).strip()]
    notes, hero = page.notes(page.bullets), data.get("hero_metric") or {}
    if hero.get("value") and not (_metrics(data) and _kind_of_content(page) == "number"):
        notes.insert(0, Note(str(hero.get("label") or ""), "", str(hero["value"])))
    return side, notes


class Plan(NamedTuple):
    name: str
    tree: _Box
    score: float
    pt: float
    f: float
    frame: "Frame"


LARGER_TEXT = (30, 28)


def _solve(page: _Page, tree: _Box, w: float, h: float) -> tuple[float, float, float]:
    """(score, size of the text, scale of the evidence) of the best way to draw `tree` in this room."""
    normal, least = page.deck.sizes["body"]
    best = (-9.0, 0.0, 0.0)
    for f in SCALES:
        for pt in (*range(int(normal), int(least) - 1, -1), *((least - 1, least - 2, least - 3, least - 4) if best[1] == 0 and f == SCALES[-1] else ())):
            if tree.least(w, pt, f) <= h + 0.005:
                filled = tree.filled(w, h, pt, f) if hasattr(tree, "filled") else 1.0
                score = min(pt / 20, 1.24) + tree.worth(w, h, pt, f) - 0.8 * max(0.0, 0.8 - filled) - (0.35 * (least - pt) if pt < least else 0)
                best = max(best, (score, pt, f))
                break
    if best[1] == normal and _kind_of_content(page) == "text" and tree.filled(w, h, *best[1:]) < 0.76:  # few words: larger type rather than an empty page
        larger = next((pt for pt in LARGER_TEXT if tree.least(w, pt, best[2]) <= h), 0)
        best = (best[0] + 0.04, larger, best[2]) if larger else best
    return best


def _trees(page: _Page, name: str, boxes: list[_Box], notes: list[Note], tone: str, frame: "Frame") -> list[_Box]:
    """The ways to draw one composition, as trees of boxes."""
    def column(size=1.0):
        return _Notes(page, notes, size=size)
    row = [_Notes(page, notes, row=True)] if 0 < len(notes) <= 4 else [_Rows(page, notes)] if notes else []
    evidence = _Flow(page, boxes) if boxes else None
    if len(boxes) == 3 and all(isinstance(b, _Picture) for b in boxes):
        evidence = _Flow(page, [_Side(page, boxes[0], _Side(page, boxes[1], boxes[2], 1, 30), 0.5, 30)])
    elif len(boxes) == 2 and all(isinstance(b, _Picture) for b in boxes):
        evidence = _Flow(page, [_Side(page, *boxes, max(0.5, min(2.0, (boxes[0].ratio or 1) / (boxes[1].ratio or 1))), 36)])
    pictures = len(boxes) > 1 and all(isinstance(b, _Picture) for b in boxes)
    if name in ("margin", "mirror", "spotlight"):
        if not evidence or not notes or len(boxes) > 1 and not pictures:
            return []
        if name == "spotlight":
            swap = ON_SAND_PANEL if tone == "sand" else {} if page.deck.mode == "picture" else ON_PANEL
            return [_Side(page, evidence, column(), 1.72, 76, swap, frame.span, frame.body[3])]
        if name == "mirror":
            return [_Side(page, column(), evidence, 1 / s) for s in (1.9, 2.4, 1.5)]
        found = [_Side(page, evidence, column(), s) for s in (1.72, 2.3, 1.35)]
        return found
    if name in ("full", "stairs", "metrics", "versus", "anatomy", "pillars") and boxes:
        found = [_Flow(page, [*(evidence.boxes if pictures else boxes), *row])]
        if type(boxes[0]) is _Steps and len(boxes[0].stages) <= 5:
            found.append(_Flow(page, [_StepRows(page), *boxes[1:], *row]))
        if len(boxes) == 2 and not pictures:
            one, two = boxes
            if notes:
                found += [_Flow(page, [one, _Side(page, column(), two, 1 / s)]) for s in (1.2, 1.6)]
                found += [_Side(page, one, _Flow(page, [two, column()]), s) for s in (1.72, 1.3)]
            found += [_Flow(page, [_Side(page, one, two, s), *row]) for s in (2.0, 1.4, 1.0)]
        return found
    items = notes or [Note("", str(page.data.get("subtitle") or ""))] * bool(page.data.get("subtitle"))
    if not items:
        return [evidence] if evidence else []
    if name == "numbered":
        return [_Flow(page, [*boxes, _Numbered(page, items)])]
    if name == "pillars" and len(items) <= 4:
        return [_Flow(page, [*boxes, _Notes(page, items, row=True)])]
    return [_Flow(page, [*boxes, _Rows(page, items)])]


def _tone(page: _Page, name: str) -> str:
    """The ground of the page. `tone` of the slide decides; without it, the kind of content does (design, section 4.3)."""
    data, deck = page.data, page.deck
    wanted = str(data.get("tone") or "").strip()
    if wanted and wanted not in TONES:
        page.warn(f"tone '{wanted}' does not exist, chosen by the builder: {' | '.join(TONES)}")
    if deck.kind == "paper_review" or deck.mode == "master" or page.appendix and not wanted:
        return "sand" if name == "spotlight" and wanted == "sand" else "plain"
    if wanted in TONES:
        return wanted
    if name == "spotlight":
        return "plain"
    drawn = str((data.get("illustration") or {}).get("type") or "") if isinstance(data.get("illustration"), dict) else ""
    if deck.kind == "research_talk":
        if name in ("anatomy", "metrics") or data.get("math_latex"):
            return "sand" if name == "metrics" else "tint"
        return "plain" if name in ("ledger", "numbered") else ("sand", "plain", "tint")[deck.part_number(data) % 3]
    if name in ("anatomy", "metrics") or _kind_of_content(page) == "formula":
        return "sand"
    return "tint" if drawn in ("combine", "curves", "exchange") or name == "stairs" and not page.bullets else "plain"


def _plan(page: _Page) -> Plan | None:
    """The best composition for this slide, with the size of its text and of its evidence."""
    deck, data, best = page.deck, page.data, None
    names = _candidates(page)
    boxes = _evidence(page) if names else []
    side, notes = _own_notes(page)
    review = deck.kind == "paper_review"
    wanted = RENAMED.get(str(data.get("composition") or ""), str(data.get("composition") or "")) == (names[0] if names else "-")
    if not review:
        notes = side + notes
    for k, name in enumerate(names):
        if name == "statement":
            continue
        tone, inside, margin = _tone(page, name), notes, []
        callout = str(data.get("callout") or "").strip()
        if review:
            if name in ("margin", "mirror", "spotlight"):
                name = "full"
            free = bool(boxes)
            margin = side or (notes if free else [])
            inside = notes if side or not free else []
            if not margin and callout:
                margin, callout = page.notes([callout]), ""
        elif name == "spotlight" and callout:
            inside, callout = [*notes, *page.notes([callout])], ""
        frame = _frame(page, name, tone, callout, margin)
        while frame is None and len(margin) > 1:  # too much for the margin of the reader: the last notes go under the evidence
            margin, inside = margin[:-1], [margin[-1], *inside]
            frame = _frame(page, name, tone, callout, margin)
        if frame is None:
            continue
        x, y, w, h = frame.body
        for tree in _trees(page, name, boxes, inside, tone, frame):
            score, pt, f = _solve(page, tree, w, h)
            score -= 0.07 * k + (0.16 if deck.used[-1:] == [name] and not wanted and not review else 0) + (0.1 if deck.used[-2:] == [name] * 2 and not review else 0) + frame.cost
            if wanted and k == 0 and pt >= deck.sizes["body"][1]:
                score += 5
            if pt and (best is None or score > best.score):
                best = Plan(name, tree, score, pt, f, frame)
    if best is None and names and "statement" not in names[:1]:  # nothing fits: the last resort is the first tree, with text that is too small
        frame = _frame(page, names[0], "plain", str(data.get("callout") or "").strip(), side if review else [])
        trees = _trees(page, "full" if boxes else "ledger", boxes, notes, "plain", frame) if frame else []
        if trees:
            return Plan("full" if boxes else "ledger", trees[0], -9, LAST_RESORT_PT, SCALES[-1], frame)
    return best


# ---------------------------------------------------------------------------
# 8. The deck and its background
# ---------------------------------------------------------------------------

def _bare(image, share: int = 64):
    """How far each pixel is from white paper, as an 8-bit picture: 0 is white."""
    from PIL import ImageChops
    red, green, blue = image.convert("RGB").split()
    return ImageChops.invert(ImageChops.darker(ImageChops.darker(red, green), blue))


class _Backdrop:
    """The picture that a school puts behind its content slides: soft ground, strong ornament, and the area where nothing strong is drawn."""

    def __init__(self, path: str, width: float):
        from PIL import Image
        self.size = (1920, 1080 if abs(width - 1280) < 2 else round(1920 * 720 / width))
        with Image.open(path) as image:
            self.image = image.convert("RGB").resize(self.size, Image.LANCZOS)
        self.unit = width / self.size[0]                       # pixels of the design for one pixel of the picture
        self.across, self.down = 160, round(160 * self.size[1] / self.size[0])
        cells = _bare(self.image).point([0 if v < 96 else 255 for v in range(256)]).resize((self.across, self.down), Image.BOX)
        self.strong = [[cells.getpixel((x, y)) / 255 for x in range(self.across)] for y in range(self.down)]
        self.cell = width / self.across
        self.zone = self._calm()
        self.grounds: dict[str, bytes] = {}
        self.mask = None

    def _calm(self) -> tuple[float, float, float, float]:
        """The largest rectangle without strong ornament, in pixels of the design (left, top, right, bottom)."""
        heights, best = [0] * self.across, (0, 0, 0, 0, 0)
        for y, line in enumerate(self.strong):
            heights = [h + 1 if v < 0.16 else 0 for h, v in zip(heights, line)]
            stack: list[tuple[int, int]] = []
            for x, h in enumerate([*heights, 0]):
                start = x
                while stack and stack[-1][1] >= h:
                    start, tall = stack.pop()
                    if tall * (x - start) > best[0]:
                        best = (tall * (x - start), start, y - tall + 1, x, y + 1)
                stack.append((start, h))
        return tuple(v * self.cell for v in best[1:])

    def bottom(self, left: float, right: float, share: float) -> float:
        """The first height, from the middle of the page down, where strong ornament covers more than `share` of the line."""
        a, b = int(left / self.cell), max(int(left / self.cell) + 1, int(right / self.cell))
        for y in range(self.down // 2, self.down):
            if sum(self.strong[y][a:b]) / (b - a) > share:
                return y * self.cell
        return self.down * self.cell

    def free(self, top: float, bottom: float) -> tuple[float, float]:
        """The widest stretch without strong ornament between two heights."""
        rows, best, start = range(int(top / self.cell), min(self.down, math.ceil(bottom / self.cell))), (0.0, 0.0), 0
        for x in range(self.across + 1):
            if x == self.across or any(self.strong[y][x] > 0.12 for y in rows):
                if (x - start) * self.cell > best[1] - best[0]:
                    best = (start * self.cell, x * self.cell)
                start = x + 1
        return best

    def ground(self, color: str, soft: float) -> bytes:
        """The page in one colour, with the picture of the school under it as a watermark, and its ornament at full strength."""
        from PIL import Image, ImageChops
        if color not in self.grounds:
            paper = Image.new("RGB", self.size, color)
            faint = Image.blend(Image.new("RGB", self.size, "#FFFFFF"), self.image, soft)
            page = ImageChops.multiply(paper, faint)
            page.paste(self.image, (0, 0), self._mask())
            out = io.BytesIO()
            page.save(out, "PNG")
            self.grounds[color] = out.getvalue()
        return self.grounds[color]

    def _mask(self):
        """Where the ornament is: every strong colour, and what it encloses, such as a white logo on a dark corner."""
        from PIL import Image, ImageChops, ImageDraw
        if self.mask is None:
            strong = _bare(self.image).point([0 if v < 64 else 255 if v > 130 else round((v - 64) / 66 * 255) for v in range(256)])
            small = strong.resize((self.size[0] // 4, self.size[1] // 4), Image.BOX).point([0 if v < 90 else 255 for v in range(256)])
            x0, y0, x1, y1 = (v / self.unit / 4 for v in self.zone)
            ImageDraw.floodfill(small, (int((x0 + x1) / 2), int((y0 + y1) / 2)), 128)
            enclosed = small.point([255 if v == 0 else 0 for v in range(256)]).resize(self.size, Image.BILINEAR)
            self.mask = ImageChops.lighter(strong, enclosed)
        return self.mask

    @property
    def ornament(self) -> tuple[bytes, float]:
        """(the strong part of the picture alone, its top in pixels of the design): it goes above the fields of colour, as printed paper would."""
        if "ornament" not in self.grounds:
            image, mask = self.image.convert("RGBA"), self._mask()
            image.putalpha(mask)
            top = max(0, int(self.zone[3] / self.unit) - 40)
            out = io.BytesIO()
            image.crop((0, top, *self.size)).save(out, "PNG")
            self.grounds["ornament"], self.grounds["top"] = out.getvalue(), top * self.unit
        return self.grounds["ornament"], self.grounds["top"]


def _calm_text(path: str, width: float) -> tuple[tuple[float, float, float, float], bool]:
    """Where words can stand on a cover picture, in pixels of the design (left, top, right, bottom), and whether it is dark there."""
    from PIL import Image, ImageStat
    across, down = 64, round(64 * 720 / width)
    with Image.open(path) as image:
        small = image.convert("RGB").resize((across * 6, down * 6), Image.LANCZOS)
    light = small.convert("L")
    usual = sorted(light.resize((across, down), Image.BOX).getdata())[across * down // 2]
    strong = light.point([255 if abs(v - usual) > 60 else 0 for v in range(256)]).resize((across, down), Image.BOX)  # a quiet drawing may stay under the words
    fine = [[strong.getpixel((x, y)) < 10 for x in range(across)] for y in range(down)]
    heights, best, cell = [0] * across, (0, 0, 0, across, down), width / across
    for y in range(1, down - 1):
        heights = [h + 1 if ok else 0 for h, ok in zip(heights, fine[y])]
        for x in range(1, across - 1):
            tall = heights[x]
            for left in range(x, 0, -1):
                tall = min(tall, heights[left])
                if tall < 8:
                    break
                size = (min(tall, 0.5 * (x - left + 1)) + 0.1 * tall) * (x - left + 1)  # lines of text need width
                if size > best[0]:
                    best = (size, left, y - tall + 1, x + 1, y + 1)
    zone = tuple(v * cell for v in best[1:])
    box = [round(v / width * small.width) for v in zone]
    return zone, ImageStat.Stat(small.convert("L").crop(box)).mean[0] < 128


class _Deck:
    def __init__(self, prs, spec: dict, style: dict):
        brand = spec["brand"]
        self.prs, self.spec, self.brand, self.meta = prs, spec, brand, spec["meta"]
        self.font, self.with_template = brand["font_family"], bool(brand.get("template_pptx"))
        self.lang = "en" if spec.get("language") == "en" else "vi"
        self.locale, self.words = {"en": "en-US", "vi": "vi-VN"}[self.lang], WORDS[self.lang]
        self.warnings: list[str] = []
        self.scale = prs.slide_height / EMU / 7.5   # everything is drawn on a page 7.5 inches high, then enlarged
        self.width, self.height = prs.slide_width / EMU / self.scale, 7.5
        self.w, self.h = self.width / PX, 720.0
        self.sizes = {role: tuple((style.get("font_pt") or {}).get(role) or usual) for role, usual in SIZES.items()}
        self.template = self._template()
        kinds = style.get("deck_types") or {}
        self.kind = spec.get("deck_type")
        if self.kind not in kinds:
            self.warnings.append(f"deck_type '{self.kind or ''}' is missing or unknown ({' | '.join(kinds)}) -> thesis_defense")
            self.kind = "thesis_defense"
        self.art = {**USUAL_ORDER, **(kinds.get(self.kind) or {})}
        self.palette = full_palette(self._palette(brand))
        self.images = {k: str(v) for k, v in (brand.get("backgrounds") or self.template.get("backgrounds") or {}).items() if k in ("cover", "content", "divider", "section", "closing") and Path(str(v)).is_file()}
        if self.images.get("section"):
            self.images.setdefault("divider", self.images["section"])  # the name `extract_template.py` gives it for a .pptx
        self.backdrop = _Backdrop(self.images["content"], self.w) if self.images.get("content") else None
        self.mode, self.zone = self._mode()
        self.used: list[str] = []  # compositions of the slides already drawn
        self.needs_appendix = (kinds.get(self.kind) or {}).get("require_appendix", bool(style.get("require_appendix")))
        self.needs_citation, self.max_words = bool(style.get("require_citation")), style.get("max_words_per_slide")
        self.show_section = brand["layout"].get("show_header_section", True)
        self.main_total = len([s for s in spec["slides"] if not (s.get("is_appendix") or s.get("layout") == "appendix")])
        if any(s["layout"] == "cover" for s in spec["slides"]) and not str(self.meta.get("presenter") or "").strip():
            self.warnings.append("cover: `meta.presenter` is missing, the cover does not say who is speaking: ask the user")

    def _palette(self, brand: dict) -> dict:
        """The colours of the style, those of the deck_type, or a family made from the colours of the school."""
        school, own = dict(brand.get("palette_override") or {}), self.art.get("palette") or {}
        base = {**{k: v for k, v in brand["palette"].items() if k not in school}, **own}
        if "accent" not in school:
            return {**base, **school}
        return from_school(base, school)

    def _mode(self) -> tuple[str, tuple[float, float, float, float]]:
        """How much of the page belongs to this style, and the area for it, in pixels (left, top, right, bottom).

        open     all of it: no template, or a template without any drawing on its slides
        picture  a picture of the school lies behind, open on the left, the top and the right: fields of colour go under its ornament
        master   the template draws a header, a footer or a frame: everything stays inside the area that is left
        """
        whole = (0.0, 0.0, self.w, self.h)
        if self.backdrop:
            zone, near = self.backdrop.zone, 0.05 * self.w
            if (zone[2] - zone[0]) * (zone[3] - zone[1]) < 0.4 * self.w * self.h:
                self.warnings.append("the picture behind the content slides of the template is busy: the content stands on a light panel over it")
                return "master", (56.0, 40.0, self.w - 56, self.h - 40)
            if zone[0] <= near and zone[1] <= near and zone[2] >= self.w - near:
                return "picture", zone
            return "master", (zone[0] + 34, zone[1] + 14, zone[2] - 34, zone[3] - 14)
        if not self.with_template:
            return "open", whole
        zone = self.template.get("safe_zones", {}).get("content")
        if self.template and not self.template.get("master_has_chrome") and (not zone or zone[1] / self.scale < 0.45):
            return "open", whole
        if not zone:
            return "master", (56.0, 40.0, self.w - 56, self.h - 40)
        left, top, wide, tall = (v / self.scale / PX for v in zone)
        return "master", (max(left, 40), top, min(left + wide, self.w - 40), top + tall)

    def _template(self) -> dict:
        """What extract_template.py measured on the user's .pptx template."""
        if not self.brand.get("template_pptx"):
            return {}
        path = Path(self.brand.get("template_profile") or "")
        if not path.is_file():
            self.warnings.append("template_pptx without template_profile: run extract_template.py --inject-spec first, "
                                 "or the text may cover the header of the template")
            return {}
        profile = json.loads(path.read_text(encoding="utf-8"))
        content = profile.get("pptx_layout_map", {}).get("content")
        if any(one.get("index") == content and one.get("is_dark") for one in profile.get("pptx_layouts_summary", [])) and not (profile.get("backgrounds") or {}).get("content"):
            self.warnings.append("the template has dark content slides: this style writes dark text, choose a light template")
        return profile

    @staticmethod
    def part_key(data: dict) -> str:
        if data.get("is_appendix") or data["layout"] == "appendix":
            return "appendix"
        name = str(data.get("section") or "").strip()
        number = PART_NUMBER.match(name)
        return number[1] if number else name.split(":")[0].strip().casefold()

    def sections(self) -> list[str]:
        """The parts of the talk in order, without the appendix."""
        found: dict[str, str] = {}
        for data in self.spec["slides"]:
            name = str(data.get("section") or "").strip()
            if name and not data.get("is_appendix") and data["layout"] not in ("cover", "closing", "toc", "references", "appendix"):
                found.setdefault(self.part_key(data), name)
        return list(found.values())

    def part_number(self, data: dict) -> int:
        keys = [self.part_key({"section": name, "layout": ""}) for name in self.sections()]
        return keys.index(self.part_key(data)) if self.part_key(data) in keys else 0

    def logo_room(self) -> float:
        """Pixels kept free for a logo in the corner beside the title."""
        return 150.0 if self.brand.get("logo_path") and self.brand["logo_position"] in ("top_right", "top_left") else 0.0


# ---------------------------------------------------------------------------
# 9. Frame of the slide: ground, title, margin, key line
# ---------------------------------------------------------------------------

class Frame:
    """Where everything stands on one content slide. All numbers are pixels, `body` is in inches."""

    def __init__(self):
        self.fields: list[tuple[tuple, str]] = []  # fields of colour, under the ornament of the school
        self.marks: list[tuple[tuple, str]] = []   # small marks above it
        self.tone, self.callout, self.margin, self.margin_rect, self.margin_pt = "plain", "", [], (0.0,) * 4, 20.0
        self.cost, self.section, self.title, self.key = 0.0, None, None, None
        self.body: tuple[float, float, float, float] = (0.0,) * 4
        self.span: tuple[float, float] | None = None  # height for the notes on a solid half page


def _head(page: _Page, frame: Frame, x: float, y: float, wide: float, sizes: tuple, least: float, inks: tuple[str, str], lines: int = TITLE_LINES, room_pt: float = 16, gap: float = 4, highest: float = 8) -> float:
    """Place the title from `y` down, in the middle of `least` pixels, under `room_pt` points for the name of the part. The name is larger than
    that: it grows upwards, to `highest` at most, so the title and the content stay where they are. Returns the end of the block."""
    deck, data = page.deck, page.data
    crumb = str(data.get("section") or (deck.words["appendix"] if page.appendix else "")).strip()
    if not deck.show_section or _plain(crumb).strip().lower() == _plain(data["title"]).strip().lower():
        crumb = ""
    over = _measure("A", wide * PX, room_pt, True)[0] / PX + gap if crumb else 0.0
    title = str(data["title"])
    pt = next((s for s in sizes if _measure(title, wide * PX, s, True, 1.14)[0] <= (lines * s * 1.14 + 1) / 72 and _longest_word(title, s, True) <= wide * PX), 0)
    if not pt:
        pt = sizes[-1]
        frame.cost += 1.0
    tall = _measure(title, wide * PX, pt, True, 1.14)[0] / PX
    used = over + tall
    start = y + max(0.0, least - used) / 2
    if crumb:
        most, least_pt = deck.sizes["section"]
        small = next((s for s in range(int(min(most, pt - 2)), int(least_pt), -1) if _measure(crumb, 99, s, True)[1] <= wide * PX), least_pt)  # one line, below the title
        high = _measure(crumb, wide * PX, small, True)[0] / PX
        start = max(start, highest + high + gap - over)
        frame.section = ((x, start + over - gap - high, wide, high), crumb, small, inks[0])
    frame.title = ((x, start + over, wide, tall), title, pt, inks[1])
    return max(y + least, start + used)


def _frame(page: _Page, name: str, tone: str, callout: str, margin: list[Note]) -> Frame | None:
    """The frame of this deck_type for one composition. None when the composition has no place in it."""
    deck, frame = page.deck, Frame()
    frame.tone, frame.callout, frame.margin = tone, callout, margin
    build = {"open": _frame_open, "picture": _frame_picture, "master": _frame_master}[deck.mode]
    left, top, right, bottom = build(page, frame, name)
    if bottom - top < 150:
        return None
    frame.body = (left * PX, top * PX, (right - left) * PX, (bottom - top) * PX)
    page.left, page.wide, page.area = left * PX, (right - left) * PX, (right - left) * (bottom - top) * PX * PX
    if margin:
        frame.margin_pt = _margin_size(page, frame)
        if not frame.margin_pt:
            return None
    return frame


def _margin_size(page: _Page, frame: Frame) -> float:
    """Size of the notes in the margin of the reader, 0 when they do not fit."""
    x, y, w, h = frame.margin_rect
    box = _Notes(page, frame.margin)
    return next((pt for pt in (22, 21, 20, 19, 18) if box.least(w * PX, pt, 1.0) <= h * PX), 0)


def _key_height(page: _Page, frame: Frame, wide: float, sizes: tuple, lead: float = 1.2) -> tuple[float, int]:
    """(size, lines) of the key line: one line when it fits, else two."""
    for lines in (1, 2):
        for pt in sizes:
            if _measure(frame.callout, wide * PX, pt, True, lead)[0] <= (lines * pt * lead + 1) / 72:
                return pt, lines
    page.warn(f"callout of {len(frame.callout)} characters does not fit on two lines: shorten it")
    return sizes[-1], 3


def _frame_open(page: _Page, frame: Frame, name: str) -> tuple[float, float, float, float]:
    deck, kind = page.deck, page.deck.kind
    W, H, low, logo = deck.w, deck.h, 30.0, deck.logo_room()
    if kind == "paper_review":
        panel, head = 400.0, 196.0
        head = _head(page, frame, 34, 20, panel - 68, (27, 25, 23, 21), head - 40, ("key", "on_accent"), lines=4, gap=6) + 20
        frame.fields = [((0, 0, panel, H), "accent_tint"), ((0, 0, panel, head), "accent")]
        frame.margin_rect = (34, head + 26, panel - 62, H - head - 52 - (70 if deck.brand.get("logo_path") else 0))
        if frame.callout:
            pt, lines = _key_height(page, frame, W - panel - 80, (20, 19, 18))
            tall = 78 if lines == 1 else 92
            frame.key, low = ((panel, H - tall, W - panel, tall), pt, "highlight", "on_highlight", 0, "left", 40), tall + 22
        return panel + 40, 34, W - 40, H - low
    half = name == "spotlight"
    panel = min(496.0, 0.39 * W) if half else 0.0
    if kind == "research_talk":
        ink = "on_accent" if frame.tone == "deep" else "text"
        room = W - panel - 118 - (0 if half else logo)
        sizes = (41, 38, 36, 34, 32, 30)
        one = next((s for s in sizes if _measure(page.data["title"], room * PX, s, True, 1.14)[0] < 1.5 * s * 1.14 / 72), 0)
        end = _head(page, frame, 62, 36, room, (one,) if one else (34, 32, 30, 28), 90, ("accent_ink", ink), gap=2)
        top = max(152, end + 24)
        if frame.callout:
            pt, lines = _key_height(page, frame, W - 124, (22, 21, 20))
            tall = 78 if lines == 1 else 94
            frame.key, low = ((0, H - tall, W, tall), pt, *(("accent", "on_accent") if frame.tone == "sand" else ("highlight", "on_highlight")), 0, "left", 62), tall + 22
    else:
        end = _head(page, frame, 62, 34, W - panel - 118 - (0 if half else logo), (32, 30, 28), 86, ("accent_ink", "text"))
        first = min(34, frame.section[0][1] + 4) if frame.section else 34
        frame.marks = [((0, first, 26, end - first), "highlight")]
        top = max(138, end + 18)
        if frame.callout:
            pt, lines = _key_height(page, frame, W - 124, (22, 21, 20))
            tall = 78 if lines == 1 else 94
            frame.key, low = ((0, H - tall, W, tall), pt, "accent", "on_accent", 0, "left", 62), tall + 22
    if half:
        top = max(top, 158)
        frame.fields = [((W - panel, 0, panel, H), "highlight" if frame.tone == "sand" else "accent")]
        frame.span = (56 * PX, (H - 100) * PX)
        frame.tone = "plain"
    return 62, top, W - 62, H - low


def _frame_picture(page: _Page, frame: Frame, name: str) -> tuple[float, float, float, float]:
    """Over the picture of a school: fields of colour under its ornament, the text above the ornament, the key line in a pill."""
    deck, kind, W, H = page.deck, page.deck.kind, page.deck.w, page.deck.h
    back, logo = deck.backdrop, deck.logo_room()
    calm = back.bottom(56, W - 56, 0.03)              # the ornament begins here
    low = min(H - 30, calm - 14)
    review, side = kind == "paper_review", 426.0 if kind == "paper_review" else 56.0
    if frame.callout:
        for lines, tall in ((1, 48), (2, 74)):        # one line beside the ornament, then two, then above the ornament
            over = min(H - tall - 14, calm + 46 - tall)
            a, b = back.free(over, over + 0.6 * tall)  # its lower edge may touch the ornament
            a, b = max(a + 16, side if review else 100), min(b - 16, W - 56)
            sizes = [s for s in (18.5, 18, 17.5, 17) if b - a > 480 and _measure(frame.callout, (b - a - 64) * PX, s, True, 1.2)[0] <= (lines * s * 1.2 + 1) / 72]
            if sizes:
                pt = sizes[0]
                break
        else:
            a, b = side, W - 56
            pt, lines = _key_height(page, frame, b - a - 64, (18.5, 18, 17.5, 17))
            tall = 48 if lines == 1 else 74
            over = calm - 12 - tall
        wide = _measure(frame.callout, (b - a - 64) * PX, pt, True, 1.2)[1] / PX * 1.03 + 72
        middle, wide = (a + b) / 2, min(b - a, max(wide, 0.8 * (b - a)))
        frame.key = ((middle - wide / 2, over, wide, tall), pt, *(("highlight", "on_highlight") if review else ("accent", "on_accent")), 24, "center", 26)
        low = min(low, over - 16)
    if review:
        panel, foot = 392.0, H - 100
        end = _head(page, frame, 40, 24, panel - 74, (25, 23, 21, 19), 0, ("key", "on_accent"), lines=4)
        frame.fields = [((0, 0, panel, foot), "accent")]
        frame.margin_rect = (40, end + 20, panel - 66, back.bottom(0, panel, 0.04) - 12 - end - 20)
        return side, 30, W - 44, low
    if kind == "research_talk":
        room = W - 112 - logo
        one = next((s for s in (36, 34, 32, 30) if _measure(page.data["title"], room * PX, s, True, 1.14)[0] < 1.5 * s * 1.14 / 72), 0)
        end = _head(page, frame, 56, 22, room, (one,) if one else (30, 28, 26), 84, ("accent_ink", "accent"), gap=2)
        top = max(122, end + 16)
    else:
        end = _head(page, frame, 62, 4, W - 118 - logo, (29, 27, 25), 90, ("key", "on_accent"), room_pt=15, gap=2, highest=3)
        end += 4
        frame.fields = [((0, 0, W, end), "accent"), ((0, 0, 34, end), "highlight")]
        top = end + 14
    if name == "spotlight":
        panel = min(486.0, 0.38 * W)
        frame.fields.append(((W - panel, top - 14 if kind != "research_talk" else top - 8, panel, 480), "highlight" if frame.tone == "sand" else "accent_mid"))
        frame.tone = "plain"
    return 56, top, W - 56, low


def _frame_master(page: _Page, frame: Frame, name: str) -> tuple[float, float, float, float]:
    """Inside the frame of a template: the same parts, but nothing touches the edges of the page."""
    deck, kind, (x0, y0, x1, y1) = page.deck, page.deck.kind, page.deck.zone
    logo, low = deck.logo_room(), y1
    if kind == "paper_review":
        panel = 350.0
        end = _head(page, frame, x0 + 24, y0 + 14, panel - 48, (24, 22, 20, 18), 0, ("key", "on_accent"), lines=4, highest=y0 + 10)
        frame.fields = [((x0, y0, panel, y1 - y0), "accent_tint"), ((x0, y0, panel, end + 16 - y0), "accent")]
        frame.margin_rect = (x0 + 24, end + 36, panel - 46, y1 - end - 50)
        left, top = x0 + panel + 34, y0 + 4
    else:
        talk, bar = kind == "research_talk", 0 if kind == "research_talk" else 26
        room = x1 - x0 - bar - logo
        end = _head(page, frame, x0 + bar, y0, room, (34, 32, 30, 28, 26) if talk else (30, 28, 26), 0, ("accent_ink", "accent" if talk else "text"), highest=y0)
        frame.marks = [] if talk else [((x0, y0, 10, end - y0), "highlight")]
        left, top = x0, end + 18
    if frame.callout:
        pt, lines = _key_height(page, frame, x1 - left - 52, (20, 19, 18))
        tall = 50 if lines == 1 else 76
        frame.key = ((left, y1 - tall, x1 - left, tall), pt, *(("highlight", "on_highlight") if kind != "thesis_defense" else ("accent", "on_accent")), 12, "left", 26)
        low = y1 - tall - 18
    if name == "spotlight" and kind != "paper_review":
        panel = 0.395 * (x1 - x0)
        frame.fields.append(((x1 - panel, top, panel, y1 - top), "highlight" if frame.tone == "sand" else "accent"))
        frame.tone = "plain"
        return left, top + 10, x1 - 30, low - 10
    return left, top, x1, low


def _ground(page: _Page, tone: str) -> None:
    """The colour of the whole page."""
    deck, slide = page.deck, page.slide
    name = {"tint": "accent_tint", "sand": "highlight_tint", "deep": "accent"}.get(tone, "background")
    if deck.mode == "picture" and tone != "deep":
        _picture_ground(page, io.BytesIO(deck.backdrop.ground(deck.palette[name], 0.42 if tone != "plain" else 0.6)))
    elif deck.backdrop and tone != "deep":
        _picture_ground(page, deck.images["content"])
        if (deck.backdrop.zone[2] - deck.backdrop.zone[0]) * (deck.backdrop.zone[3] - deck.backdrop.zone[1]) < 0.4 * deck.w * deck.h:
            page.block((24 * PX, 20 * PX, deck.width - 48 * PX, deck.height - 40 * PX), "background")
    elif deck.mode != "master" and (tone != "plain" or not deck.with_template and deck.palette["background"].upper() != "#FFFFFF"):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = page.color(name)


def _picture_ground(page: _Page, image) -> None:
    """A picture as the background of the slide: nobody moves it by accident, and it does not count as a shape."""
    _, relation = page.slide.part.get_or_add_image_part(image)
    fill = page.slide.background.fill
    fill.solid()
    props = page.slide._element.cSld.find(qn("p:bg")).find(qn("p:bgPr"))
    props.remove(props.find(qn("a:solidFill")))
    blip = etree.Element(qn("a:blipFill"), dpi="0", rotWithShape="1")
    etree.SubElement(blip, qn("a:blip")).set(qn("r:embed"), relation)
    etree.SubElement(etree.SubElement(blip, qn("a:stretch")), qn("a:fillRect"))
    props.insert(0, blip)


def _px(rect) -> tuple:
    return tuple(v * PX for v in rect)


def _draw_frame(page: _Page, frame: Frame, holder) -> None:
    """Ground, fields, ornament, title, notes in the margin and key line, from the back to the front."""
    deck = page.deck
    _ground(page, frame.tone)
    for rect, fill in frame.fields:
        page.block(_px(rect), fill).name = "Field"
    if deck.mode == "picture" and frame.fields and any(r[1] + r[3] > deck.backdrop.zone[3] - 10 for r, _ in frame.fields):
        image, top = deck.backdrop.ornament
        picture = page.slide.shapes.add_picture(io.BytesIO(image), 0, Inches(top * PX), Inches(deck.width), Inches((deck.h - top) * PX))
        picture.name = "Template ornament"
        picture._element.xpath(".//p:cNvPr")[0].set("descr", "")
    for rect, fill in frame.marks:
        page.block(_px(rect), fill).name = "Mark"
    if frame.section:
        rect, words, pt, ink = frame.section
        page.text(_px(rect), [Para(words, pt, ink, True)]).name = "Section"
    rect, words, pt, ink = frame.title
    x, y, w, h = _px(rect)
    page.text((x, y, _balanced(words, w, pt, 1.14) if h > 1.5 * pt * 1.14 / 72 else w, h), [Para(words, pt, ink, True, lead=1.14)], holder=holder)
    if frame.margin:
        page.swap = ON_PANEL if deck.mode == "picture" else {}
        _Notes(page, frame.margin, spread=True).draw(_px(frame.margin_rect), frame.margin_pt, 1.0)
        page.swap = {}
        page.drawn.update(("side_notes", "bullets", "hero_metric"))
    if frame.key:
        rect, pt, fill, ink, round_px, align, pad = frame.key
        band = page.block(_px(rect), fill, round_px=round_px)
        band.name = "Key"
        page.write(band.text_frame, [Para(frame.callout, pt, ink, True, align, lead=1.2)], "middle", (pad * PX, 0, pad * PX, 0))
        page.drawn.add("callout")


# ---------------------------------------------------------------------------
# 10. Slides without evidence: covers, parts, contents, references, the sentence to remember
# ---------------------------------------------------------------------------


def _date(text: str, lang: str) -> str:
    match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text or "")
    if not match:
        return text or ""
    year, month, day = match.groups()
    names = "January February March April May June July August September October November December".split()
    return f"{day}/{month}/{year}" if lang == "vi" else f"{int(day)} {names[int(month) - 1]} {year}"


def _cover_details(lines: list[str], first: str) -> list[tuple[str, str]]:
    """'Supervisor: Dr. A' gives ('Supervisor', 'Dr. A'). A line without a name belongs to the one before it."""
    found: list[tuple[str, str]] = []
    for line in lines:
        match = re.match(r"\**([^:：*]{2,32})\**\s*[:：]\s*\**\s*(.+)$", line)
        if match:
            found.append((match[1].strip(), match[2].strip()))
        elif found:
            found[-1] = (found[-1][0], f"{found[-1][1]}\n{line}")
        else:
            found.append((first, line))
    return found


ON_DARK = {"text": "on_accent", "accent_ink": "on_accent", "highlight_ink": "key", "accent": "on_accent", "accent_soft": "accent_mid", "accent_mid": "accent_soft", "muted": "on_accent", "third": "key"}


def _art(page: _Page, rect, data) -> None:
    """The drawing of a cover: `illustration` of the cover slide, or a quiet pattern that says nothing about the content."""
    before = len(page.slide.shapes)
    data = data if isinstance(data, dict) else {}
    kind, page.swap = str(data.get("type") or "tiles"), ON_DARK
    c = _Canvas(page, rect, 18)
    if kind == "waves":
        for k, weights in enumerate(((1, 0.3), (0.65, 0.65), (0.3, 1))):
            c.bell(0, k * c.h / 3, c.w, c.h / 3 - 12, weights, sd=0.12, inks=("accent_mid", "highlight"), base=False, outline="on_accent")
    elif kind == "lines":
        page.swap = {}
        for k, ink in enumerate(("on_accent", "highlight", "accent_mid", "highlight", "accent_mid", "on_accent")):
            c.path([(c.w * (0.02 + 0.06 * k), c.h * (0.08 + 0.026 * k)), (c.w - 10, c.h * (0.58 + 0.072 * k))], ink, 11 - 1.3 * k)
        for t in (0.02, 0.22, 0.42, 0.62, 0.82, 0.98):
            c.circle(c.w * 0.02 + t * (c.w * 0.98 - 10), c.h * (0.08 + 0.5 * t), 12, "accent", "on_accent", 4)
    elif kind in ILLUSTRATIONS:
        problem = ILLUSTRATIONS[kind].draw(c, data)
        if problem:
            page.warn(f"illustration NOT on the slide: {problem}")
    else:
        if kind != "tiles":
            page.warn(f"cover illustration '{kind}' does not exist, a quiet pattern is drawn: waves | lines | {' | '.join(ILLUSTRATIONS)}")
        page.swap = {}
        across = max(2, round(c.w / 150))
        side = c.w / across
        down = max(1, int(c.h / side))
        top = (c.h - down * side) / 2
        for r in range(down):
            for k in range(across):
                look, x, y = (r * 5 + k * 3 + r * k) % 6, k * side, top + r * side
                fill = ("accent_mid", "highlight", "accent_soft", "accent_mid", "accent_soft", "key")[look]
                if look in (0, 4):
                    c.circle(x + side / 2, y + side / 2, side * 0.42, fill)
                elif look in (1, 3):
                    shape = page.block((*c.at(x + 5, y + 5), (side - 10) * PX, (side - 10) * PX), fill, MSO_SHAPE.ROUND_1_RECTANGLE)
                    shape.adjustments[0] = 0.5
                    shape.rotation = 90 * ((r + k) % 4)
                else:
                    c.rect(x + 5, y + 5, side - 10, side - 10, fill, 12)
    page.swap = {}
    if len(page.slide.shapes) > before:
        group = page.slide.shapes.add_group_shape(list(page.slide.shapes)[before:])
        group.name = "Illustration"
        page.describe(group, "Hình trang trí" if deck_lang(page) == "vi" else "Decoration")
    page.drawn.add("illustration")


def deck_lang(page: _Page) -> str:
    return page.deck.lang


def _title_size(text: str, wide: float, tall: float, sizes, lead: float = 1.14) -> float:
    return _fit(lambda s: _measure(text, wide * PX, s, True, lead)[0] if _longest_word(text, s, True) <= wide * PX else NEVER, tall * PX, sizes)[0]


def _cover_words(page: _Page) -> tuple[str, str, list[Para]]:
    """(line above the title, line below it, who speaks) of a cover or of a closing slide."""
    deck, data, meta = page.deck, page.data, page.deck.meta
    if data["layout"] == "closing":
        return "", str(data.get("subtitle") or ""), [Para(b, 20, after=6) for b in page.bullets]
    school = "\u00a0· ".join(part for part in (*re.split(r"\s+·\s+|\n", str(meta.get("organization") or "")), _date(meta.get("date_stamp"), deck.lang)) if part)
    lines = [line.strip() for line in str(meta.get("presenter") or "").split("\n") if line.strip()]
    people = _cover_details([*lines, *page.bullets], deck.words["presenter"] if lines else "")
    paras = []
    for name, value in people:
        paras += [Para(name, 21, "accent_ink", True, after=4)] if name else []
        paras += [Para(line, 20, after=2) for line in value.split("\n")]
        paras[-1] = paras[-1]._replace(after=14)
    return school, str(data.get("subtitle") or meta.get("subtitle") or ""), paras


def _paras_height(paras: list[Para], wide: float) -> float:
    """Pixels."""
    return sum(_measure(p.text, wide * PX, p.pt, p.bold, p.lead)[0] / PX + p.after / 72 / PX for p in paras) - (paras[-1].after / 72 / PX if paras else 0)


def _shrunk(paras: list[Para], wide: float, tall: float) -> list[Para]:
    share = 1.0
    while _paras_height(paras, wide) > tall and share > 0.7:
        share -= 0.05
        paras = [p._replace(pt=round(p.pt * share * 2) / 2, after=p.after * 0.85) for p in paras]
    return paras


def _cover(page: _Page, title) -> None:
    """Who speaks, about what, for whom and when. Each deck_type has its own cover; a school brings its own picture."""
    deck, data, meta = page.deck, page.data, page.deck.meta
    page.drawn.add("bullets")
    closing, name = data["layout"] == "closing", str(data["title"])
    small, under, people = _cover_words(page)
    W, H, kind = deck.w, deck.h, deck.kind
    picture = next((i for i in data["images"] if _picture_ratio(i.get("path"))), None)
    if deck.images.get("closing" if closing else "cover") or deck.mode == "master" and deck.with_template:
        return _cover_of_template(page, title, small, under, people)
    if closing:
        _ground(page, "deep")
        pt = _title_size(name, W - 200, 260, (60, 54, 48, 42, 36, 32))
        page.text(_px((62, 150, W - 200, 260)), [Para(name, pt, "on_accent", True, lead=1.14)], "bottom", holder=title)
        page.block(_px((62, 436, 120, 10)), "highlight")
        page.swap = ON_DARK
        page.text(_px((62, 470, W - 200, 200)), [*([Para(under, 24, after=12)] if under else []), *people])
        page.swap = {}
    elif kind == "research_talk":
        _ground(page, "deep")
        pt = _title_size(name, W - 130, 250, (62, 58, 54, 50, 46, 42, 38, 34))
        tall = _measure(name, (W - 130) * PX, pt, True, 1.1)[0] / PX
        page.text(_px((62, 52, _balanced(name, (W - 130) * PX, pt, 1.1) / PX, tall)), [Para(name, pt, "on_accent", True, lead=1.1)], holder=title)
        paras = [*([Para(under, 22, "key", True, after=12)] if under else []), *people, *([Para(small, 20, "on_accent")] if small else [])]
        page.swap = ON_PANEL
        wide = 360.0
        paras = _shrunk([p._replace(pt=p.pt + 1) for p in paras], wide, H - tall - 150)
        page.text(_px((62, H - 44 - _paras_height(paras, wide) - 6, wide, _paras_height(paras, wide) + 6)), paras)
        page.swap = {}
        top = max(52 + tall + 36, H - 400)
        if picture:
            box = _place_picture(page, picture["path"], _px((W - 62 - 780, top, 780, H - 44 - top)))
            page.describe(box, str(picture.get("caption") or name))
            page.drawn.add("images")
        else:
            _art(page, _px((W - 62 - 780, top, 780, H - 44 - top)), data.get("illustration"))
    elif kind == "paper_review":
        low = 280.0
        page.block(_px((0, 0, W, H - low)), "accent").name = "Field"
        page.text(_px((62, 40, W - 124, 34)), [Para(deck.words["paper_review"], 21, "key", True)])
        pt = _title_size(name, W - 140, 220, (50, 46, 42, 39, 37, 34, 31, 28))
        page.text(_px((62, 92, _balanced(name, (W - 140) * PX, pt, 1.14) / PX, 236)), [Para(name, pt, "on_accent", True, lead=1.14)], "middle", holder=title)
        authors = under or str(meta.get("subtitle") or "")
        if authors:
            page.text(_px((62, 340, W - 124, 78)), [Para(authors, _fit(lambda s: _measure(authors, (W - 124) * PX, s)[0], 78 * PX, (21, 20, 19, 18, 17, 16))[0], "on_accent")], "middle")
        paras = [*people, *([Para(small, 20)] if small else [])]
        wide = 440.0 if picture or data.get("illustration") else W - 124
        paras = _shrunk(paras, wide, low - 56)
        page.text(_px((62, H - low + 28, wide, low - 56)), paras, "middle")
        if picture:
            box = _place_picture(page, picture["path"], _px((W - 50 - 720, H - low + 22, 720, low - 44)))
            page.describe(box, str(picture.get("caption") or name))
            page.drawn.add("images")
        elif data.get("illustration"):
            _art(page, _px((W - 62 - 640, H - low + 34, 640, low - 68)), data["illustration"])
    else:
        panel = 496.0
        _ground(page, "plain")
        page.block(_px((W - panel, 0, panel, H)), "accent").name = "Field"
        wide = W - panel - 62 - 52
        logo = 70.0 if deck.brand.get("logo_path") else 0.0
        head = [p for p in (Para(small, 22, "accent_ink", True),) if p.text]
        high = _paras_height(head, wide)
        paras = _shrunk(people, wide - 40, 300)
        low = _paras_height(paras, wide - 40)
        below = _paras_height([Para(under, 22)], wide) + 14 if under else 0
        pt = _title_size(name, wide, max(180, H - logo - high - low - below - 170), (43, 41, 39, 37, 35, 33, 30, 28))
        tall = _measure(name, wide * PX, pt, True, 1.14)[0] / PX
        gap = (H - logo - high - tall - below - low) / 4
        y = logo + gap
        if head:
            page.text(_px((62, y, wide, high)), head)
        y += high + gap
        page.text(_px((62, y, _balanced(name, wide * PX, pt, 1.14) / PX, tall)), [Para(name, pt, "text", True, lead=1.14)], holder=title)
        y += tall
        if under:
            page.text(_px((62, y + 14, wide, below)), [Para(under, 22, "muted")])
        y += below + gap
        if paras:
            page.block(_px((62, y, 12, low)), "highlight")
            page.text(_px((96, y, wide - 34, low + 4)), paras)
        if picture:
            box = _place_picture(page, picture["path"], _px((W - panel + 28, 60, panel - 56, H - 120)))
            page.describe(box, str(picture.get("caption") or name))
            page.drawn.add("images")
        else:
            _art(page, _px((W - panel + 28, 90, panel - 56, H - 180)), data.get("illustration"))


def _cover_of_template(page: _Page, title, small: str, under: str, people: list[Para]) -> None:
    """The template of a school brings its own cover: only the words are ours, in the part of it where nothing is drawn."""
    deck, data, name = page.deck, page.data, str(page.data["title"])
    role = "closing" if data["layout"] == "closing" else "cover"
    if deck.images.get(role):
        _picture_ground(page, deck.images[role])
        (x0, y0, x1, y1), dark = _calm_text(deck.images[role], deck.w)
        x0, y0, x1, y1 = x0 + 34, y0 + 26, min(x1 - 26, deck.w - 40), y1 - 26
    else:
        left, top, wide, tall = (v / deck.scale / PX for v in deck.template.get("safe_zones", {}).get(role) or (0.65 * deck.scale, 0.6 * deck.scale, (deck.width - 1.3) * deck.scale, 6.2 * deck.scale))
        x0, y0, x1, y1 = max(left, 56), max(top, 56), min(left + wide, deck.w - 56), min(top + tall, deck.h - 56)
        used = page.slide.slide_layout.name
        dark = bool(deck.template.get(f"{role}_is_dark")) or any(one.get("name") == used and one.get("is_dark") for one in deck.template.get("pptx_layouts_summary", []))
    page.swap = {"text": "white", "accent_ink": "highlight", "muted": "white"} if dark else {}
    if deck.kind == "paper_review" and role == "cover":
        small = " · ".join(x for x in (deck.words["paper_review"], small) if x)
    wide = x1 - x0
    head = [Para(small, 23, "accent_ink", True)] if small else []
    words = _shrunk([*([Para(under, 21, "muted", after=10)] if under else []), *people], wide, 0.45 * (y1 - y0))
    high, low = _paras_height(head, wide), _paras_height(words, wide)
    pt = _title_size(name, wide, y1 - y0 - high - low - 70, (42, 40, 38, 36, 34, 31, 28), 1.16)
    tall = _measure(name, wide * PX, pt, True, 1.16)[0] / PX
    gap = max(14.0, (y1 - y0 - high - tall - low) / (4 if head else 3))
    y = y0 + gap
    if head:
        page.text(_px((x0, y, wide, high)), head)
        y += high + gap
    page.text((x0 * PX, y * PX, _balanced(name, wide * PX, pt, 1.16), tall * PX), [Para(name, pt, "text", True, lead=1.16)], holder=title)
    if words:
        page.swap = {**page.swap, "accent_ink": "white"} if dark else {}
        page.text(_px((x0, y + tall + gap, wide, low + 4)), words)
    page.swap = {}


def _divider(page: _Page, title) -> None:
    """The talk stops for a second and a new part begins: a very large number, the name, and what comes."""
    deck, data = page.deck, page.data
    part, W, H, items = str(data.get("section") or "").strip(), deck.w, deck.h, [*([str(data["subtitle"])] if data.get("subtitle") else []), *page.bullets]
    number = PART_NUMBER.match(part)
    known = [deck.part_key({"section": s, "layout": ""}) for s in deck.sections()]
    mark = number[1] if number else str(known.index(deck.part_key(data)) + 1) if deck.part_key(data) in known else ""
    name, page_points = str(data["title"]), [Para(i, 21, "text", True) for i in items]
    page.drawn.update(("bullets", "section"))
    picture = deck.images.get("divider") or deck.images.get("closing")
    if picture or deck.mode == "master":
        if picture:
            _picture_ground(page, picture)
            (x0, y0, x1, y1), dark = _calm_text(picture, W)
            x0, y0, x1, y1 = x0 + 34, y0 + 30, min(x1 - 26, W - 40), y1 - 26
        else:
            _ground(page, "plain")
            (x0, y0, x1, y1), dark = deck.zone, False
        page.swap = {"text": "white", "accent_ink": "highlight"} if dark else {}
        left = 0.6 * (x1 - x0) if items else x1 - x0
        pt = _title_size(name, left - 30, 0.55 * (y1 - y0), (46, 43, 40, 36, 32, 28))
        tall, high = _measure(name, (left - 30) * PX, pt, True, 1.14)[0] / PX, 170.0 if mark else 0.0
        y = y0 + max(0, (y1 - y0 - tall - high) / 2)
        if mark:
            page.text(_px((x0, y, left, high)), [Para(mark, 120 if len(mark) < 2 else 96, "accent_ink", True, lead=1.0)], wrap=False)
        page.text(_px((x0, y + high, left - 30, tall)), [Para(name, pt, "text", True, lead=1.14)], holder=title)
        if items:
            paras = _shrunk([p._replace(after=22) for p in page_points], x1 - x0 - left, y1 - y0)
            page.text(_px((x0 + left, y0, x1 - x0 - left, y1 - y0)), paras, "middle")
        page.swap = {}
        return
    _ground(page, "deep")
    x = 62.0
    if mark:
        page.text(_px((52, 0, 420, H)), [Para(mark, 330 if len(mark) < 2 else 200, "highlight", True, lead=0.95)], "middle", wrap=False)
        x = 480.0
    wide = W - x - 62
    pt = _title_size(name, wide, 230, (56, 52, 48, 44, 40, 36, 32))
    tall = _measure(name, wide * PX, pt, True, 1.1)[0] / PX
    size = 24 if sum(_measure(i, wide * PX, 24)[0] / PX + 28 for i in items) < 330 else 20
    rows = [_measure(i, wide * PX, size)[0] / PX + 28 for i in items]
    y = max(50.0, (H - tall - 40 - sum(rows)) / 2)
    page.text(_px((x, y, wide, tall)), [Para(name, pt, "on_accent", True, lead=1.1)], holder=title)
    y += tall + 40
    page.swap = ON_PANEL
    for item, high in zip(items, rows):
        page.rule(x * PX, y * PX, (x + wide) * PX, y * PX, "accent_soft", 1.5)
        page.text(_px((x, y, wide, high)), [Para(item, size)], "middle")
        y += high
    page.swap = {}


def _statement(page: _Page, title) -> None:
    """The sentence to remember, on the full page. Words between ** ** get a marker pen."""
    deck, data = page.deck, page.data
    sentence, small = (str(data["callout"]), str(data["title"])) if data.get("callout") else (str(data["title"]), str(data.get("section") or ""))
    side, notes = _own_notes(page)
    notes, W, H = [*side, *notes], deck.w, deck.h
    page.drawn.update(("callout", "bullets", "side_notes", "hero_metric"))
    sentence = re.sub(r"\*\*(.{3,30}?)\*\*", lambda m: m[0].replace(" ", "\u00a0"), sentence)  # the marked words stay on one line
    picture = deck.images.get("closing") or deck.images.get("divider")
    first, second = (title, None) if data.get("callout") else (None, title)

    def fill(small_rect, small_para, rect, para, anchor="top"):
        if small:
            page.text(_px(small_rect), [small_para], holder=first)
        elif first is not None:
            first._element.getparent().remove(first._element)
        page.text(_px(rect), [para], anchor, holder=second)
    if picture or deck.mode == "master":
        if picture:
            _picture_ground(page, picture)
            (x0, y0, x1, y1), dark = _calm_text(picture, W)
            x0, y0, x1, y1 = x0 + 34, y0 + 26, min(x1 - 26, W - 40), y1 - 22
        else:
            _ground(page, "plain")
            (x0, y0, x1, y1), dark = deck.zone, False
        page.swap = {"text": "white", "accent_ink": "highlight", "highlight_ink": "highlight"} if dark else {}
        sentence = sentence.replace("**", "").replace("\u00a0", " ")  # no marker pen on a picture
        left = 0.6 * (x1 - x0) if notes else x1 - x0
        pt = _title_size(sentence, left - 36, y1 - y0 - 80, (43, 41, 39, 37, 35, 33, 30, 28, 26), 1.18)
        tall = _measure(sentence, (left - 36) * PX, pt, True, 1.18)[0] / PX
        y = y0 + max(0, (y1 - y0 - 52 - tall) / 2)
        fill((x0, y - 4, left - 36, 38), Para(small, 24, "text", True), (x0, y + 52, left - 36, tall), Para(sentence, pt, "accent_ink", True, lead=1.18))
        if notes:
            page.rule((x0 + left - 24) * PX, y0 * PX, (x0 + left - 24) * PX, y1 * PX, "highlight", 3.5)
            box = _Notes(page, notes)
            size = next((s for s in (22, 21, 20, 19, 18, 17, 16) if box.least((x1 - x0 - left) * PX, s, 1) <= (y1 - y0) * PX), 16)
            box.draw(_px((x0 + left, y0, x1 - x0 - left, y1 - y0)), size, 1)
        page.swap = {}
        return
    _ground(page, "deep")
    wide = W - 124
    low = 0.0
    page.swap = {**ON_PANEL, "accent": "highlight", "accent_soft": "highlight"}
    box, size = _Notes(page, notes, row=len(notes) <= 4), 22
    if notes:
        size = next((s for s in (24, 23, 22, 21, 20, 19, 18) if box.least(wide * PX, s, 1) <= 290 * PX), 18)
        low = box.least(wide * PX, size, 1) / PX
    pt = _title_size(sentence, wide, H - 112 - 50 - low - 40, (54, 50, 46, 43, 40, 37, 34, 32), 1.18)
    tall = _measure(sentence, wide * PX, pt, True, 1.18)[0] / PX
    y = 56 + max(0, (H - 112 - 50 - tall - low) / 3)
    if notes:
        box.draw(_px((62, H - 56 - low - max(0, (y - 56) / 2), wide, low)), size, 1)
    page.swap = {}
    fill((62, y - 4, wide, 38), Para(small, 24, "key", True), (62, y + 50, _balanced(sentence, wide * PX, pt, 1.18) / PX, tall), Para(sentence, pt, "on_accent", True, mark="highlight" if "**" in sentence else "", lead=1.18))


def _listing(page: _Page, title) -> _Box | None:
    """Contents and references: a number in a circle for each line."""
    deck, data, items = page.deck, page.data, page.bullets
    page.drawn.add("bullets")
    if data["layout"] == "toc":
        notes = page.notes(items) or [Note(re.sub(r"^\s*\d+\s*[.):]\s*", "", s), "") for s in deck.sections()]
        notes = [n if n.label else Note(re.sub(r"^\s*\d+\s*[.):]\s*", "", n.text), "") for n in notes]
        return _Numbered(page, notes, split=True) if notes else None
    notes, marks = [], []
    for item in [*items, *_picture_credits(deck, items)]:
        found = re.match(r"\s*\[([^\]]{1,6})\]\s*(.+)$", item, re.S)
        marks.append(f"[{found[1]}]" if found else "")
        rest = found[2] if found else item
        bold = re.match(r"\*\*(.+?)\*\*[.:]?\s*(.*)$", rest, re.S)
        notes.append(Note(bold[1].rstrip("."), bold[2]) if bold else Note("", rest))
    if not notes:
        return None
    if len(notes) > 6:
        half = math.ceil(len(notes) / 2)
        return _Side(page, _Numbered(page, notes[:half], marks[:half], small=True), _Numbered(page, notes[half:], marks[half:], small=True), 1, 40)
    return _Numbered(page, notes, marks, small=True)


def _source_line(deck: _Deck, data: dict) -> str:
    citation = str(data.get("source_citation") or "").strip()
    return citation if not citation or re.match(r"(nguồn|source)\s*:", citation, re.I) else f"{deck.words['source']}: {citation}"


def _notes(deck: _Deck, data: dict) -> str:
    """The speaker notes, followed by the source of the slide: it is not on the slide, but the speaker can still answer."""
    notes, source = str(data.get("speaker_notes") or "").rstrip(), _source_line(deck, data)
    return "\n".join(part for part in (notes, "" if source in notes else f"[{source}]") if part)


def _picture_credits(deck: _Deck, listed: list[str]) -> list[str]:
    """One line for the references slide: which pictures come from which work. Pictures of the speaker need none."""
    found: dict[str, list[str]] = {}
    for data in deck.spec["slides"]:
        source = str(data.get("source_citation") or "")
        if data["images"]:
            for number in re.findall(r"\[(\d+)\]", source)[:1]:
                found.setdefault(number, [])
                found[number] += [n for n in re.findall(r"(?:Hình|Figure|Fig\.)\s*(\d+)", source) if n not in found[number]]
    if not found or any(line.startswith(deck.words["pictures"]) for line in listed):
        return []
    parts = [f"{deck.words['figure']} {', '.join(sorted(n, key=int))} [{k}]" if n else f"[{k}]" for k, n in found.items()]
    return [f"{deck.words['pictures']}: {'; '.join(parts)}."]


def _logo(page: _Page) -> None:
    deck, brand, layout = page.deck, page.deck.brand, page.data["layout"]
    path, place = brand.get("logo_path"), brand["logo_position"]
    if not path or place == "hidden" or not Path(str(path)).is_file():
        return
    picture = page.slide.shapes.add_picture(path, 0, 0, height=Inches(brand["logo_height_in"]))
    if picture.width > Inches(1.4):
        picture.height, picture.width = round(picture.height * Inches(1.4) / picture.width), Inches(1.4)
    x0, y0, x1, y1 = deck.zone if deck.mode == "master" else (62.0, 34.0, deck.w - 56, deck.h - 24)
    x, y = (x1 * PX - picture.width / EMU if place.endswith("right") else x0 * PX), (y1 * PX - picture.height / EMU if place.startswith("bottom") else y0 * PX)
    content = layout not in ("cover", "closing", "section_divider") and page.composition != "statement"
    if deck.mode == "open" and content and deck.kind == "paper_review":        # at the foot of the margin
        x, y = 34 * PX, deck.height - 26 * PX - picture.height / EMU
    elif deck.mode == "open" and layout == "cover" and deck.kind == "thesis_defense":
        x, y = 62 * PX, 34 * PX
    picture.left, picture.top = Inches(x), Inches(y)
    dark = not content and not (layout == "cover" and deck.kind == "thesis_defense" and deck.mode == "open") or page.composition == "spotlight" or deck.mode == "picture" and deck.kind == "thesis_defense"
    if dark and deck.mode != "master":
        plate = page.block((x - 0.08, y - 0.08, picture.width / EMU + 0.16, picture.height / EMU + 0.16), "white", round_px=8)
        picture._element.addprevious(plate._element)
    page.describe(picture, "Logo")


# ---------------------------------------------------------------------------
# 11. Checks that need the words, or the whole deck
# ---------------------------------------------------------------------------

def _texts(data: dict) -> list[str]:
    hero, quote = data.get("hero_metric") or {}, data.get("quote") or {}
    return [str(t) for t in (data["title"], data.get("subtitle"), data.get("section"), *(data.get("bullets") or []), *(data.get("side_notes") or []), data.get("callout"),
                             hero.get("value"), hero.get("label"), quote.get("text"), *(i.get("caption") for i in data["images"] if len(data["images"]) > 1),
                             *(m.get(k) for m in _metrics(data, False) for k in ("value", "label", "text", "detail")),
                             *(t for s in _stages(data) for t in (s["name"], *_Steps.details(s))),
                             *(text for s in _sides(data) for text in (s["title"], *s["bullets"])),
                             *(meaning for _, meaning, _ in _symbols(data)),
                             *(m.get(k) for m in _milestones(data) for k in ("date", "title", "detail"))) if t]


def _cells(data: dict) -> list[str]:
    """Words of a table or of a drawing: they are looked up, not read, so they do not count towards the longest text."""
    table = data.get("table") or {}
    return [str(cell) for row in [table.get("headers") or [], *(table.get("rows") or [])] for cell in row] + _words_of(data.get("illustration"))


def _check_words(page: _Page) -> None:
    data, deck = page.data, page.deck
    for text in [*_texts(data), *_cells(data), str(data.get("source_citation") or "")]:
        rest = "".join(piece for piece, _, is_math in _pieces(text) if not is_math)
        found = RAW_LATEX.search(re.sub(r"\b[A-Za-z]:\\\S+", "", rest))
        if found:
            page.warn(f"raw LaTeX left in text: '{rest[max(0, found.start() - 10):found.end() + 15].strip()}': write it as $...$")
    if deck.kind == "paper_review":
        for text in _texts(data):
            if FIRST_PERSON.search(text) and not data.get("quote"):
                page.warn(f"'{FIRST_PERSON.search(text)[0]}' in a paper_review: the work belongs to its authors, name them")
                break
    if data["layout"] in NOT_CONTENT or page.appendix:
        return
    kind, title = data.get("title_kind") or "topic_title", _plain(data["title"])
    if len(title) > TITLE_CHARS.get(kind, 90) and page.composition != "statement":
        advice = "shorten it, or set title_kind 'action_title' when it states a conclusion" if kind == "topic_title" else "shorten it"
        page.warn(f"title of {len(title)} characters, the limit is {TITLE_CHARS.get(kind, 90)}: {advice}")
    if data.get("subtitle") and "subtitle" not in page.drawn:
        page.warn("subtitle is NOT on the slide: a content slide has no lead line. Put a condition in a bullet, or drop it")
    if title.rstrip().endswith("?") and deck.kind != "research_talk":
        page.hint("the title is a question: naming the topic or stating the finding is usually clearer")
    if not data.get("quote") and data["layout"] != "qa":  # a research question may ask why
        for text in _texts(data):
            if INFORMAL.search(text):
                page.warn(f"'{INFORMAL.search(text)[0]}' is not academic wording: use a neutral label or state the measured fact (design, 2.3)")
                break
    count = sum(len(_plain(t).split()) for t in _texts(data) if t != data.get("section"))
    if deck.max_words and count > deck.max_words:
        page.warn(f"{count} words, the limit is {deck.max_words}: cut or split")
    if data.get("math_latex") and not data.get("symbols") and not any(data.get(k) for k in ("table", "illustration", "images", "chart")):
        page.hint("formula without `symbols`: give the meaning of each sign, [{\"symbol\": \"\\\\gamma\", \"meaning\": ...}], so a line leads from the sign to its meaning")
    if len(page.bullets) > 5 and data["layout"] != "qa":
        page.warn(f"{len(page.bullets)} bullets, the limit is 5: group or split them")
    evidence = any(data.get(k) for k in ("table", "chart", "hero_metric", "math_latex", "math_png_path")) or any(re.search(r"\d", str(m.get("value"))) for m in data.get("metrics") or [] if isinstance(m, dict))
    already = data["layout"] in ("chart", "metric_chart")  # the adapter reports these
    if deck.needs_citation and evidence and not data.get("source_citation") and not already:
        page.warn("numbers, formula or table without source_citation")


def _check_content(page: _Page) -> None:
    """Report what would make the slide look unfinished: something that is not drawn, a page half empty, or evidence that nobody explains."""
    data = page.data
    missing = find_unrendered_keys(data, page.drawn) + [k for k in STRUCTURES if data.get(k) and k not in page.drawn]
    if str(data["layout"]).startswith("diagram_") and not _stages(data):
        missing = [k for k in missing if k not in ("stages", "steps", "chart", "table")]
    if data["layout"] in ("cover", "closing", "section_divider"):
        if "images" in missing and page.deck.with_template:
            page.hint("the cover of the template has its own picture: `images` of this slide is not used")
        missing = [k for k in missing if k != "illustration" and not (k == "images" and page.deck.with_template)]
    if missing:
        page.warn(f"unrendered content: {missing}")
    for key in [k for k in BORROWED if data.get(k)] if not str(data["layout"]).startswith("diagram_") else []:
        page.warn(f"field '{key}' does not exist in this style, NOT on the slide: use `{BORROWED[key]}`")
    if "emphasis" in data:
        page.hint("`emphasis` does nothing any more: use `tone`, `highlight` of a step, or `highlight_cells` of a table")
    if data["layout"] in NOT_CONTENT or page.appendix or page.composition == "statement":
        return
    widest = page.data["images"] and page.composition == "full" and (_picture_ratio(page.data["images"][0].get("path")) or 0) > 1.7  # it already takes the whole width
    if page.filled < LEAST_FILLED and not widest:
        page.hint(f"content fills only {page.filled:.0%} of the height: add the reason, the condition or an example from the report, or a larger picture")
    if page.deck.kind == "paper_review" and not page.margin:
        page.hint("the margin of the reader is empty: put one or two remarks in `side_notes`")
    shown = [k for k in ("table", "chart", "math_latex", "math_png_path") if data.get(k)]
    if shown and not (page.bullets or data.get("callout") or data.get("side_notes") or data.get("symbols")):
        page.warn(f"{shown[0]} without explanation: state the finding, and the explanation given by the report (bullets or callout)")


def _check_rhythm(deck: _Deck, main: list[tuple[dict, str, str]]) -> None:
    """Hints about the order of the slides: the eye needs a change, and a place where it stops (design, section 4.5)."""
    def hint(text):
        deck.warnings.append(f"deck: hint: {text}")
    looks = [(name, tone) for _, name, tone in main]
    index = [data["index"] for data, *_ in main]
    if deck.kind != "paper_review":  # there the margin changes on every slide, the page does not
        run = 1
        for k in range(1, len(main) + 1):
            if k < len(main) and looks[k] == looks[k - 1]:
                run += 1
                continue
            if run > SAME_IN_A_ROW:
                hint(f"slides {index[k - run]}-{index[k - 1]} have the same composition and ground ({looks[k - 1][0]}, {looks[k - 1][1]}): change one with `composition` or `tone`")
            run = 1
    if len(main) >= 8:
        names = [name for name, _ in looks]
        formulas = [data["index"] for data, *_ in main if data.get("math_latex") and data.get("symbols")]
        if deck.kind == "research_talk" and len(formulas) > len(main) / 4:
            hint(f"{len(formulas)} of {len(main)} main slides explain a formula {formulas}: a talk keeps the few that matter, the others go to the appendix")
        if not set(names) & {"statement", "spotlight", "metrics", "versus"}:
            hint("no slide stands out: say the main result with `metrics`, or the conclusion with composition statement")
        plain = [i for i, (data, *_) in zip(index, main) if _kind_of_content_of(data) == "text"]
        if len(plain) > len(main) / 3:
            hint(f"{len(plain)} of {len(main)} main slides are text only {plain}: show evidence, a drawing or steps")


def _kind_of_content_of(data: dict) -> str:
    shown = ("table", "chart", "images", "illustration", "code_block", "quote", "math_latex", "math_png_path", "columns", "stages", "steps", "milestones", "metrics", "hero_metric")
    return "" if any(data.get(k) for k in shown) or str(data["layout"]).startswith("diagram_") else "text"


def _check_deck(deck: _Deck, shown: list[tuple[dict, str, str]]) -> None:
    slides, warn = deck.spec["slides"], deck.warnings.append
    if deck.needs_appendix and len(slides) > 2 and deck.main_total == len(slides):
        warn(f"deck: hint: {deck.kind} usually needs at least one appendix slide (is_appendix: true) for the questions of the committee")
    if any(d["images"] and re.search(r"\[\d+\]", str(d.get("source_citation") or "")) for d in slides) and all(d["layout"] != "references" for d in slides):
        warn("deck: pictures of another work without a references slide: nothing on the slides credits them")
    for data in slides:  # the source line is not on the slide, so a borrowed number must carry its [n] itself
        texts = " ".join([*_texts(data), *_cells(data)])
        hidden = {n for n in re.findall(r"\[(\d+)\]", str(data.get("source_citation") or "")) if f"[{n}]" not in texts}
        if deck.kind == "paper_review":
            hidden.discard("1")  # the paper of the whole deck: the cover names it
        if hidden and data["layout"] not in NOT_CONTENT:
            warn(f"slide {data['index']}: source {sorted(hidden, key=int)} is only in the notes: put [n] next to the borrowed content")
    listed, cited = set(), set()
    for data in slides:
        target = listed if data["layout"] == "references" else cited
        for text in [*_texts(data), *_cells(data), str(data.get("source_citation") or "")]:
            for group in re.findall(r"\[(\d+(?:\s*[,–-]\s*\d+)*)\]", text):
                numbers = re.findall(r"\d+", group)
                if "0" not in numbers and (target is cited or text.lstrip().startswith(f"[{group}]")):  # [0, 1] is a range
                    target.update(numbers)
    if cited - listed:
        warn(f"deck: cited but not in the references slide: {sorted(cited - listed, key=int)}")
    if listed - cited:
        warn(f"deck: in the references slide but never cited: {sorted(listed - cited, key=int)}")
    _check_rhythm(deck, [one for one in shown if one[1] and one[0]["layout"] not in NOT_CONTENT and not one[0].get("is_appendix") and one[0]["layout"] != "appendix"])


# ---------------------------------------------------------------------------
# 12. Entry point
# ---------------------------------------------------------------------------

def _prepare_master(deck: _Deck) -> None:
    """Blank deck only: fit the default 4:3 master to the slide, and give it the font and the colours of the style."""
    master, ratio = deck.prs.slide_master, deck.width / 10
    for holder in (master, *master.slide_layouts):
        for transform in holder._element.xpath(".//p:sp/p:spPr/a:xfrm"):
            transform.off.x, transform.ext.cx = round(transform.off.x * ratio), round(transform.ext.cx * ratio)
    for level in master._element.xpath("./p:txStyles/p:titleStyle/a:lvl1pPr"):
        level.set("algn", "l")
        for run in level.findall(qn("a:defRPr")):
            run.set("sz", str(round(deck.sizes["title"][0] * 100)))
            run.set("b", "1")
    theme = master.part.part_related_by(RELATIONSHIP_TYPE.THEME)
    xml = theme.blob.decode("utf-8")
    xml = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + deck.font, xml)
    slots = {"dk2": "text", "lt2": "accent_tint", "accent1": "accent", "accent2": "highlight", "accent3": "accent_soft", "accent4": "accent_mid", "accent5": "highlight_ink", "accent6": "third"}
    for slot, name in slots.items():
        color = (deck.palette.get(name) or deck.palette["muted"]).lstrip("#").upper()
        xml = re.sub(rf"(<a:{slot}>).*?(</a:{slot}>)", rf'\g<1><a:srgbClr val="{color}"/>\g<2>', xml, flags=re.S)
    theme._blob = xml.encode("utf-8")


def _drop_old_slides(prs) -> None:
    """A template often holds sample slides: keep its master and layouts only."""
    slides = prs.slides._sldIdLst
    for item in list(slides):
        prs.part.drop_rel(item.rId)
        slides.remove(item)
    for sections in prs.part._element.xpath(".//*[local-name()='sectionLst']"):  # they point to the old slides
        sections.getparent().getparent().remove(sections.getparent())


def _new_slide(prs, chosen: int | None = None):
    """Add a slide with a real title placeholder and nothing else on it."""
    skip = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}
    titles = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
    ranked = []
    for order, layout in enumerate(prs.slide_layouts):
        types = [p.placeholder_format.type for p in layout.placeholders if p.placeholder_format.type not in skip]
        ranked.append((not any(t in titles for t in types), len([t for t in types if t not in titles]), order, layout))
    layout = min(ranked, key=lambda r: r[:3])[-1]
    if chosen is not None and chosen < len(prs.slide_layouts) and any(p.placeholder_format.type in titles for p in prs.slide_layouts[chosen].placeholders):
        layout = prs.slide_layouts[chosen]
    slide, title = prs.slides.add_slide(layout), None
    for shape in list(slide.placeholders):
        if shape.placeholder_format.type in titles and title is None:
            title = shape
        else:
            shape._element.getparent().remove(shape._element)
    return slide, title


def _enlarge(slide, k: float) -> None:
    """Multiply every length and every font size of a slide by `k`: a school may use slides of 20 x 11.25 inches."""
    def scaled(element, names):
        for name in names:
            if (value := element.get(name)) and re.fullmatch(r"-?\d+", value):
                element.set(name, str(round(int(value) * k)))
    roots = [slide._element, *(rel.target_part._element for rel in slide.part.rels.values() if rel.reltype == RELATIONSHIP_TYPE.CHART)]
    plan = {"off": ("x", "y"), "chOff": ("x", "y"), "ext": ("cx", "cy"), "chExt": ("cx", "cy"), "rPr": ("sz",), "endParaRPr": ("sz",), "defRPr": ("sz",), "ln": ("w",), "lnB": ("w",),
            "bodyPr": ("lIns", "tIns", "rIns", "bIns"), "pPr": ("marL", "indent"), "spcPts": ("val",), "gridCol": ("w",), "tr": ("h",), "tcPr": ("marL", "marR", "marT", "marB")}
    for root in roots:
        for element in root.iter(etree.Element):
            tag = etree.QName(element)
            if tag.localname in plan and "math" not in tag.namespace:
                scaled(element, plan[tag.localname])
            elif tag.localname == "size" and "chart" in tag.namespace:
                element.set("val", str(min(72, round(int(element.get("val")) * k))))


CLOSING_PART = re.compile(r"(kết luận|tổng kết|conclusion|summary)", re.I)


def _is_statement(page: _Page) -> bool:
    """The one sentence of the conclusion gets a full page: asked for with `composition`, or a conclusion with a callout and up to three points."""
    data, wanted = page.data, str(page.data.get("composition") or "")
    if _kind_of_content(page) not in ("text", "number"):
        return False
    if wanted == "statement":
        return True
    return not wanted and not page.appendix and bool(data.get("callout")) and len(page.bullets) <= 3 and bool(CLOSING_PART.match(_plain(data["title"]).strip()))


def _draw_slide(page: _Page, title) -> None:
    """One slide, from its ground to its last word."""
    data, deck = page.data, page.deck
    layout = data["layout"]
    if layout in ("cover", "closing"):
        return _cover(page, title)
    if layout == "section_divider":
        return _divider(page, title)
    if _is_statement(page):
        page.composition, page.tone = "statement", "deep"
        return _statement(page, title)
    if layout in ("toc", "references"):
        box = _listing(page, title)
        frame = _frame(page, "ledger", "plain", str(data.get("callout") or ""), [Note(*pair) if (pair := _pair(str(x))) else Note("", str(x)) for x in data.get("side_notes") or []])
        _draw_frame(page, frame, title)
        if box is None:
            page.warn("the slide is empty: only its title is there")
            return None
        x, y, w, h = frame.body
        pt = next((s for s in ((23, 22, 21, 20) if layout == "toc" else (24, 23, 22, 21, 20, 19, 18, 17, 16)) if box.least(w, s, 1) <= h), 0)
        if not pt:
            pt = 14
            page.warn(f"{layout} overflows, shrunk to {pt}pt: split it")
        tall = min(h, box.most(w, pt, 1) if layout == "toc" else box.least(w, pt, 1) + 30 * PX * max(0, len(data.get("bullets") or []) - 1))
        box.draw((x, y + (h - tall) * (0.5 if layout == "toc" else 0.35), w, tall), pt, 1)
        page.drawn.update(("bullets", "side_notes"))
        return None
    plan = _plan(page)
    if plan is None:
        _draw_frame(page, _frame(page, "ledger", "plain", str(data.get("callout") or ""), []) or Frame(), title)
        page.warn("the slide is empty: only its title is there" if not (page.bullets or _evidence(page)) else "the content does not fit: split the slide")
        return None
    page.composition, page.pt = plan.name, plan.pt
    page.margin, page.tone = bool(plan.frame.margin), plan.frame.tone if not (plan.name == "spotlight" and plan.frame.tone == "plain") else "plain"
    page.filled = plan.tree.filled(plan.frame.body[2], plan.frame.body[3], plan.pt, plan.f) if hasattr(plan.tree, "filled") else 1.0
    _draw_frame(page, plan.frame, title)
    if plan.pt < deck.sizes["body"][1]:
        page.warn(f"text overflows at {deck.sizes['body'][1]:g}pt, shrunk to {plan.pt:g}pt: shorten it or split the slide")
    plan.tree.draw(plan.frame.body, plan.pt, plan.f)
    page.drawn.update(("bullets", "side_notes", "hero_metric"))
    if plan.frame.callout == "" and data.get("callout"):
        page.drawn.add("callout")
    deck.used.append(plan.name)
    return None


def render(prs, spec: dict, style: dict) -> list[str]:
    deck, shown = _Deck(prs, spec, style), []
    if deck.with_template:
        _drop_old_slides(prs)
    else:
        _prepare_master(deck)
    places = deck.template.get("pptx_layout_map", {})
    for data in spec["slides"]:
        layout = data["layout"]
        chosen = None
        if deck.with_template and deck.mode != "picture":
            chosen = places.get(layout, places.get("cover") if layout == "section_divider" else None)
        slide, title = _new_slide(prs, chosen)
        page = _Page(slide, data, deck)
        _draw_slide(page, title)
        _logo(page)
        shown.append((data, page.composition, page.tone))
        _check_content(page)
        _check_words(page)
        set_notes(slide, _notes(deck, data))
        if abs(deck.scale - 1) > 0.001:
            _enlarge(slide, deck.scale)
    _check_deck(deck, shown)
    return deck.warnings
