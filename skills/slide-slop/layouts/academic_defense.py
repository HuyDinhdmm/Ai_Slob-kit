"""Layout for academic-defense (Owner: Lê Minh, ticket S1-13).

`build_plan` only answers `pptx_adapter.py --dry-run`. `render` draws the real slides, following
references/academic_defense/academic_defense_design.md:
- one block of evidence (formula, table, chart, picture, diagram, drawing) leads the slide, text explains it;
- twelve compositions arrange the blocks of a slide (section 4). The agent asks for one with `composition`; without it, or when the
  content does not fit, the builder chooses, in the order of the deck_type and without repeating what the audience has just seen;
- blocks are large fields of colour that touch and reach the edges of the slide. No frames, no thin rules;
- `highlight` is the one bright colour: it marks what to look at first (a number, a row of a table, a place on a picture);
- a formula page explains every sign (`symbols`), in the same colour in the formula and beside it;
- five drawings (`illustration`) show an idea with native shapes: distributions, exchange, grid, shift, proportion;
- each deck_type has its own cover, colours and order of compositions: `deck_types` in styles/academic-defense.yaml;
- a bullet is written as '**Label:** text'. The colour of its label tells the kind of statement: what was measured, why, or where
  it stops being true. One block at most is dark: it is the first thing to read;
- thesis_defense has a strip on the left edge with one cell for each part. A click on a cell jumps to that part;
- a slide that is empty, half empty, says too little, or shows evidence without explaining it is reported, and so is a dull rhythm;
- text is measured before it is drawn. It never leaves its frame: when the standard size does not fit,
  the text shrinks as a last resort and a warning says so;
- `$...$` inside any text becomes an equation that can be edited in PowerPoint;
- the slide shows no source line, no page number, no lead line under the title and no caption under a picture:
  the source goes to the speaker notes, and the pictures are credited once, on the references slide;
- whatever is in the spec but not on the slide is reported in the returned warnings.
"""

from __future__ import annotations

import colorsys
import json
import math
import re
import sys
import unicodedata
from pathlib import Path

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
from render_math_omml import NS_A14, MathRenderError, add_formula, formula_size, latex_to_omml  # noqa: E402
from pptx_adapter import ZonePlan, find_unrendered_keys, set_notes  # noqa: E402

# Font sizes by role: (normal, minimum). `font_pt` of the style YAML replaces them (design, section 2).
SIZES = {"title": (32, 28), "section": (22, 20), "body": (24, 20), "table": (20, 18), "appendix_table": (18, 16), "chart": (18, 16),
         "diagram": (24, 18), "references": (20, 16), "cover_title": (44, 32), "cover_detail": (22, 18), "rail": (16, 16)}
HERO_PT, FORMULA_PT, FORMULA_MIN_PT, LAST_RESORT_PT = 54, 36, 24, 9
LEAST_FILLED = 0.6  # below this share of the content height, the slide looks unfinished
LEAST_USED = 0.42   # below this share of their height used by text, the coloured blocks look empty
WHITE_RUN = 4       # so many mostly white slides in a row, then a coloured or a dark one
TITLE_CHARS = {"topic_title": 50, "action_title": 90}
PAIR_LABEL_PT = 18  # name of each picture when two stand side by side
GAP = 0.3          # between two blocks
NEAR = 0.2         # between two cards that stand one above the other
CARD_PAD = 0.2     # left and right margin inside a card
TILE_PAD = 0.28    # left and right margin inside a coloured block
CHAIN_TIP = 0.24   # how far the point of a step reaches into the next one
TILE_TOP, TILE_LOW = 0.22, 0.24  # above and below the text of a coloured block
HEAD = 4           # the label of a block is this many points larger than its text
RAIL = 0.36        # width of the strip on the left edge, one cell for each part of the talk
COVER_SPLIT = 0.65 # share of the width taken by the dark part of the `split` cover
TINT, CALM = 0.15, 0.65  # a light colour keeps the hue of the strong one, this share of its lightness and of its strength
LINE = 1.2 / 72    # line height in inches for each point of font size
FORMULA_PAGES = ("anatomy", "blackboard")  # these explain the signs of a formula one by one (`symbols`)
EMU = 914400

EVIDENCE = ("math_latex", "math_png_path", "table", "chart", "images", "code_block", "quote")
STRUCTURES = ("columns", "milestones", "stages", "steps", "symbols", "illustration")  # drawn by this file only, not tracked by the adapter
NOT_CONTENT = ("cover", "closing", "section_divider", "references", "toc")
# Fields an agent may borrow from another style. They would disappear without a word, so they are reported.
BORROWED = {"lead_message": "bullets", "lead": "bullets", "body": "bullets", "text": "bullets", "content": "bullets", "description": "bullets",
            "left": "columns", "right": "columns", "timeline": "milestones", "cards": "bullets", "kpis": "table", "items": "bullets"}
DIAGRAMS_WITH_OWN_TEXT = {"diagram_flywheel", "diagram_pillars"}
# What a card says, from the words of its label. Any other label is neutral (design, section 3).
ROLES = {"result": re.compile(r"kết quả|kết luận|phát hiện|results?\b|findings?\b|conclusions?\b", re.I),
         "limit": re.compile(r"hạn chế|giới hạn|phạm vi|ngoại lệ|điều kiện|độ chắc chắn|thiếu|chưa|rủi ro|limit|scope|conditions?\b|exceptions?\b|caveat|threat|"
                             r"remaining|missing", re.I),
         "explain": re.compile(r"giải thích|giả thuyết|cơ chế|nguyên nhân|lý do|hàm ý|ý nghĩa|vai trò|mục đích|đóng góp|minh họa|ví dụ|explanation|hypothesis|"
                               r"mechanism|reason|implication|purpose|contribution|example|illustration", re.I)}
PART_NUMBER = re.compile(r"\s*(?:phần|chương|mục|part|chapter|section)?\s*(\d{1,2}|[IVX]{1,4})(?=[.:)\s]|$)", re.I)
LABELLED = re.compile(r"^\s*\*\*(.+?)\*\*\s*[:：]?\s*(.*)$", re.S)
RAW_LATEX = re.compile(r"(?<!:)\\[A-Za-z]{2,}|[_^]\{|\\[()\[\]]|\$[A-Za-z(][^$]*\$")
FIRST_PERSON = re.compile(r"\b(chúng tôi|chúng em|nhóm em|em đề xuất|nhóm đề xuất|we propose|our (?:method|model|approach|results?))\b", re.I)
# Words of a chat or of an advertisement. An academic slide states facts and says whose they are (design, section 2.3).
INFORMAL = re.compile(r"\b(thấy gì|vì sao|tại sao|mấu chốt|là gì|nếu chỉ nhớ|cần nhớ|tôi nghĩ|theo tôi|vượt trội|ấn tượng|đột phá|tuyệt vời|đáng kinh ngạc|"
                      r"rất hay|rõ ràng là|hiển nhiên|why(?: [a-z]+){0,3}:|remarkabl[ey]|impressive|groundbreaking|obviously|amazing|i think|in my opinion)(?!\w)", re.I)
NUMBER = re.compile(r"^[<>≈~+\-−±]*\s*\d[\d.,\s]*(?:%|[A-Za-zµ/²³]{1,8}|[×x]\s*10\S*)?(?:\s*(?:±|\+/-)\s*[\d.,]+\s*%?)?$")
WORDS = {"vi": {"source": "Nguồn", "appendix": "Phụ lục", "up": "cao hơn là tốt hơn", "down": "thấp hơn là tốt hơn",
                "axis": "Trục tung không bắt đầu từ 0", "missing": "Thiếu ảnh",
                "pictures": "Hình trên slide", "symbols": "Ký hiệu", "figure": "Hình", "appendix_mark": "PL",
                "presenter": "Người trình bày", "date": "Ngày", "paper_review": "Trình bày bài báo"},
         "en": {"source": "Source", "appendix": "Appendix", "up": "higher is better", "down": "lower is better",
                "axis": "The vertical axis does not start at 0", "missing": "Missing picture",
                "pictures": "Pictures on the slides", "symbols": "Symbols", "figure": "Figure", "appendix_mark": "A",
                "presenter": "Presenter", "date": "Date", "paper_review": "Paper review"}}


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


def _pieces(text: str, bold: bool = False) -> list[tuple[str, bool, bool]]:
    """Split `**bold**` and `$math$` into (text, bold, is_math)."""
    out = []
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", str(text))):
        for k, piece in enumerate(re.split(r"\$([^$\n]+)\$", part)):
            if k % 2 and re.fullmatch(r"\s*[-−+]?\d+(?:[.,]\d+)?\s*", piece):
                pass  # a number between two signs, as in '$0$', needs no equation
            elif k % 2 and not _looks_like_math(piece):
                piece = f"${piece}$"  # an amount of money, not a formula
            elif k % 2:
                out.append((piece, bold or i % 2 == 1, True))
                continue
            if piece:
                out.append((piece, bold or i % 2 == 1, False))
    return out


def _plain(text: str) -> str:
    return "".join(piece for piece, _, _ in _pieces(text))


def _measure(text: str, width: float, pt: float, bold: bool = False) -> tuple[float, float]:
    """(height, widest line) in inches of one paragraph wrapped at `width`."""
    lines, x, widest, extra = 1, 0.0, 0.0, 0.0
    for piece, is_bold, is_math in _pieces(text, bold):
        words = [piece] if is_math else re.findall(r"\n|[ \t]+|[^ \t\n-]+-*|-+", piece)
        for word in words:
            if word == "\n":
                lines, x = lines + 1, 0.0
                continue
            size = _width(word, pt, is_bold)
            if is_math:
                try:
                    size, height = formula_size(word, pt)
                    size = min(size, width)  # `fill` makes a wider one smaller
                    extra += max(0.0, height - 1.6 * pt / 72)
                except MathRenderError:
                    pass
            if x and x + size > width and word.strip():
                lines, x = lines + 1, 0.0
            while size > width:  # a word longer than the line is broken
                lines, size = lines + 1, size - width
            x += size
            if word.strip():
                widest = max(widest, x)
    return lines * pt * LINE + extra, widest


def _balanced(text: str, width: float, pt: float) -> float:
    """The narrowest width with the same number of lines, so that no word is left alone on the last line."""
    height = _measure(text, width, pt, True)[0]
    narrow = width
    while narrow > 4 and _measure(text, narrow - 0.1, pt, True)[0] <= height:
        narrow -= 0.1
    return min(width, narrow + 0.15)


def _stack(items: list[str], width: float, pt: float, gap: float = 0.0, bold: bool = False) -> float:
    """Height in inches of several paragraphs with `gap` points between them."""
    return sum(_measure(item, width, pt, bold)[0] for item in items) + gap / 72 * max(0, len(items) - 1)


def _fit(height_at, room: float, sizes: list[float]) -> tuple[float, bool]:
    """The first standard size that fits `room`. If none does, the largest smaller size, and False."""
    for pt in sizes:
        if height_at(pt) <= room + 0.01:
            return pt, True
    pt = sizes[-1]
    while pt > LAST_RESORT_PT and height_at(pt) > room:
        pt -= 0.5
    return pt, False


def _roomy(height_at, room: float, sizes: list[float], base: float) -> tuple[float, bool]:
    """Like `_fit`, but a size above `base` is used only when it leaves some air."""
    for pt in sizes:
        if height_at(pt) <= room * (0.85 if pt > base else 1.0) + 0.01:
            return pt, True
    return _fit(height_at, room, sizes[-1:])


def _role(label: str) -> str:
    """'result', 'explain', 'limit', or '' for a neutral label. The word that comes first decides. A long question has no role."""
    name = _plain(label)
    found = [(match.start(), role) for role, words in ROLES.items() if (match := words.search(name)) and match.start() < 12]
    return min(found)[1] if found and len(name.split()) <= 5 else ""


def _pair(text: str) -> tuple[str, str] | None:
    """('Label', 'text') of a bullet written as '**Label:** text'. None for a sentence that only starts in bold."""
    match = LABELLED.match(text)
    if not match or not match[2] or not re.match(r"\s*\*\*.+?(?:[:：?]\s*\*\*|\*\*\s*[:：])", text):
        return None
    return match[1].rstrip(":： "), match[2]


# ---------------------------------------------------------------------------
# 2. One slide
# ---------------------------------------------------------------------------

class _Page:
    """A slide being drawn: its data, the theme, and the content keys already drawn."""

    def __init__(self, slide, data: dict, deck: "_Deck"):
        self.slide, self.data, self.deck = slide, data, deck
        self.drawn: set[str] = set()
        self.callout: list = []  # its shape, moved up when the text above is short
        self.focus = False  # True once something dark is on the slide: a second one would compete with it
        self.bare = self.on_band = False  # evidence without its frame; steps of a pipeline on a coloured band
        self.composition = "cards"
        self.boxed, self.plan_pt = True, deck.body_pt  # explanation in cards, and the size they are planned with
        self.ends: dict[int, float] = {}  # where the text of a box really ends, by shape id
        self.air: list[tuple[float, float]] = []  # (area of a coloured block, share of its height that the text uses)
        self.appendix = bool(data.get("is_appendix")) or data.get("layout") == "appendix"

    def warn(self, message: str) -> None:
        line = f"slide {self.data['index']}: {message}"
        if line not in self.deck.warnings:
            self.deck.warnings.append(line)

    def hint(self, message: str) -> None:
        """A house preference, not an academic rule: worth a look, never a fault."""
        self.warn(f"hint: {message}")

    def color(self, name: str) -> RGBColor:
        value = self.deck.palette.get(name) or self.deck.palette["muted"]
        return RGBColor.from_string(value.lstrip("#").upper())

    # -- text ---------------------------------------------------------------

    def fill(self, frame, items: list[str], pt: float, color: str = "text", bold: bool = False, align: str = "left",
             bullets: bool = False, gap: float = 0.0, anchor: str = "top", margins: tuple = (0, 0, 0, 0), room: float = 0.0,
             head: str | None = None, head_pt: float = 0, mark: str | None = None, colors: dict | None = None) -> None:
        """`head`: colour of the first item, which is the label of the others. `mark`: colour of the words between ** **."""
        frame.word_wrap, frame.auto_size = True, MSO_AUTO_SIZE.NONE
        frame.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        frame.margin_left, frame.margin_top, frame.margin_right, frame.margin_bottom = (Inches(m) for m in margins)
        for i, item in enumerate(items):
            label = bool(head) and i == 0
            now, ink, strong, listed = (head_pt or pt) if label else pt, head if label else color, bold or label, bullets and not label
            paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            paragraph.alignment = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}[align]
            paragraph.line_spacing, paragraph.space_before = 1.0, Pt(0)
            paragraph.space_after = Pt((4 if label else gap) if i < len(items) - 1 else 0)
            props = paragraph._p.get_or_add_pPr()
            props.set("marL", str(Inches(0.28) if listed else 0))
            props.set("indent", str(-Inches(0.28) if listed else 0))
            if listed:
                etree.SubElement(props, qn("a:buFont")).set("typeface", "Arial")
                etree.SubElement(props, qn("a:buChar")).set("char", "•")
            else:
                etree.SubElement(props, qn("a:buNone"))
            pieces = _pieces(item, strong)
            marked = [is_bold for _, is_bold, _ in _pieces(item, False)] if mark else [False] * len(pieces)
            if pieces and all(is_math for *_, is_math in pieces):
                pieces, marked = [*pieces, (" ", strong, False)], [*marked, False]  # alone in its paragraph, an equation is centred by PowerPoint
            for (piece, is_bold, is_math), special in zip(pieces, marked):
                tone = mark if special else ink
                if is_math:
                    try:
                        wide = formula_size(piece, now)[0]
                        size = now if not room or wide <= room else max(12, int(now * room / wide))
                        if size < 16:
                            self.warn(f"formula in text is only {size:g}pt to fit its block: show it alone with math_latex, or shorten it")
                        omath = latex_to_omml(piece, size, "#" + str(self.color(tone)), colors)
                        etree.SubElement(paragraph._p, f"{{{NS_A14}}}m", nsmap={"a14": NS_A14}).append(omath)
                        continue
                    except MathRenderError as exc:
                        self.warn(f"raw LaTeX left in text: '${piece}$' ({exc})")
                        piece = f"${piece}$"
                run = paragraph.add_run()
                run.text = piece
                run.font.name, run.font.size, run.font.bold = self.deck.font, Pt(now), is_bold
                run.font.color.rgb = self.color(tone)
                run._r.get_or_add_rPr().set("lang", self.deck.locale)

    def text(self, rect, items: list[str], sizes: list[float], what: str = "text", bold: bool = False,
             gap: float = 0.0, bullets: bool = False, holder=None, **look) -> float:
        """Write `items` in `rect` (left, top, width, height) and return the height used."""
        left, top, width, height = rect
        inner = width - (0.28 if bullets else 0)
        pt, fits = _fit(lambda size: _stack(items, inner, size, gap, bold), height, sizes)
        if not fits:
            self.warn(f"{what} overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
        box = holder if holder is not None else self.slide.shapes.add_textbox(0, 0, 0, 0)
        box.left, box.top, box.width, box.height = (Inches(v) for v in rect)
        self.fill(box.text_frame, items, pt, bold=bold, gap=gap, bullets=bullets, room=inner, **look)
        used = _stack(items, inner, pt, gap, bold)
        if look.get("anchor", "top") == "top":
            self.ends[box.shape_id] = top + used
        return used

    def look(self, label: str) -> tuple[str, str]:
        """(ground of a card, colour of its label). The first result is dark, unless the slide already has a dark block."""
        role = _role(label)
        if role == "result" and not self.focus:
            self.focus = True
            return "accent", "key"
        return {"explain": ("explain_tint", "explain"), "limit": ("limit_tint", "limit")}.get(role, ("accent_tint", "accent"))

    def card(self, rect, label: str, items: list[str], pt: float, band: float, look: tuple[str, str] | None = None, **text) -> None:
        """A block of one colour: its label, then its text. Without a label, the quiet background. `band`: height kept for the label."""
        left, top, width, height = rect
        fill, ink = (look or self.look(label)) if label else ("surface", "accent")
        words = "on_accent" if fill == "accent" else "text"
        shape = self.block(rect, fill)
        self.fill(shape.text_frame, [label, *items] if label else items, pt, words, margins=(CARD_PAD, 0.16, CARD_PAD, 0.1),
                  room=width - 2 * CARD_PAD - 0.05, head=ink if label else None, head_pt=pt + 2 if label else None, **text)
        self.air.append((width * height, min(1.0, ((band if label else 0) + _stack(items, width - 2 * CARD_PAD, pt) + 0.3) / height)))

    def framed(self, rect) -> tuple[float, float, float, float]:
        """Room for a picture or a chart: plain white, no line around it."""
        return rect

    def block(self, rect, fill: str = "surface", line: str | None = None):
        shape = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *(Inches(v) for v in rect))
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.color(fill)
        shape.shadow.inherit = False
        if line:
            shape.line.color.rgb, shape.line.width = self.color(line), Pt(0.75)
        else:
            shape.line.fill.background()
        return shape

    def rule(self, x1: float, y1: float, x2: float, y2: float, color: str = "border", pt: float = 1.0, arrow: bool = False) -> None:
        line = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in (x1, y1, x2, y2)))
        line._element.remove(line._element.find(qn("p:style")))  # the theme style adds a shadow
        line.line.color.rgb, line.line.width = self.color(color), Pt(pt)
        if arrow:
            etree.SubElement(line.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")

    def describe(self, shape, text: str) -> None:
        """Alternative text for screen readers."""
        shape._element.xpath(".//p:cNvPr")[0].set("descr", _plain(text)[:400])

    # -- text blocks ----------------------------------------------------------

    @property
    def bullets(self) -> list[str]:
        items = [re.sub(r"^\s*[•·▪*-]\s+", "", str(b)).strip() for b in self.data.get("bullets") or [] if str(b).strip()]
        marks = _marks(self.data)
        if marks and len(marks) == len(items):  # the numbers on the picture lead to their explanation
            items = [f"**{k}. {pair[0]}:** {pair[1]}" if (pair := _pair(b)) else f"**{k}.** {b}" for k, b in enumerate(items, start=1)]
        if self.data.get("symbols") and self.composition not in FORMULA_PAGES:
            named = "; ".join(f"${latex}$: {meaning}" for latex, meaning in _symbols(self.data))
            items.append(f"**{self.deck.words['symbols']}:** {named}.")
        return items

    def draw_bullets(self, rect, sizes: list[float] | None = None, gap: float = 10, holder=None) -> float:
        self.drawn.add("bullets")
        return self.text(rect, self.bullets, sizes or self.deck.text_sizes(), "bullets", gap=gap, bullets=True, holder=holder)

    @property
    def points(self) -> tuple[list[str], list[tuple[str, str]]]:
        """(plain bullets, labelled ones). A long list stays a list."""
        pairs = [_pair(b) for b in self.bullets]
        if sum(p is not None for p in pairs) > 5:
            return self.bullets, []
        return [b for b, p in zip(self.bullets, pairs) if p is None], [p for p in pairs if p is not None]

    def points_height(self, width: float, pt: float, across: bool = False) -> float:
        """Height of the explanation. `across`: under the evidence, where labelled points stand side by side."""
        plain, pairs = self.points
        if self.boxed:
            listed = _stack(plain, width - 2 * CARD_PAD - 0.28, pt, 10) + 0.3 if plain else 0.0
            if across and pairs and plain:
                half = (width - GAP) / 2
                return max(_stack(plain, half - 2 * CARD_PAD - 0.28, pt, 10) + 0.3, sum(_card_height(p, half, pt) for p in pairs) + NEAR * (len(pairs) - 1))
            if across and pairs:
                wide = (width - NEAR * (len(pairs) - 1)) / len(pairs)
                return max(_band(p[0], wide, pt) for p in pairs) + max(_card_body([p[1]], wide, pt) for p in pairs)
            parts = [listed] * bool(plain) + [_card_height(p, width, pt) for p in pairs]
            return sum(parts) + NEAR * max(0, len(parts) - 1)
        if across and pairs and plain:
            half = (width - 0.5) / 2
            return max(_stack(plain, half - 0.28, pt, 10), sum(_pair_height(p, half, pt) for p in pairs) + 0.2 * (len(pairs) - 1))
        if across and pairs:
            wide = (width - 0.4 * (len(pairs) - 1)) / len(pairs)
            return max(_pair_height(p, wide, pt) for p in pairs)
        parts = [_stack(plain, width - 0.28, pt, 10)] if plain else []
        parts += [_pair_height(p, width, pt) for p in pairs]
        return sum(parts) + GAP * max(0, len(parts) - 1)

    def draw_points(self, rect, across: bool = False, larger: int = 0) -> float:
        """The explanation, up to `larger` points above the standard size when there is room. Returns where it ends."""
        width, height = rect[2:]
        sizes = self.deck.text_sizes(larger)
        pt, fits = _roomy(lambda size: self.points_height(width, size, across), height, sizes, self.deck.body_pt)
        if not fits and self.boxed:  # without the cards there is a little more room
            self.boxed = False
            pt, fits = _roomy(lambda size: self.points_height(width, size, across), height, sizes, self.deck.body_pt)
        if not fits:
            self.warn(f"bullets overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
        self.drawn.add("bullets")
        return (self._draw_cards if self.boxed else self._draw_open)(rect, pt, across)

    def _draw_cards(self, rect, pt: float, across: bool) -> float:
        left, top, width, height = rect
        plain, pairs = self.points
        need = self.points_height(width, pt, across)
        spare = min(max(0.0, height - need), 0.35 * need)  # the cards reach further down, without looking hollow
        if across and pairs:
            columns, between = (2, GAP) if plain else (len(pairs), NEAR)
            wide, tall = (width - between * (columns - 1)) / columns, need + min(spare, 0.9)
            if not plain:
                band = max(_band(label, wide, pt) for label, _ in pairs)
                for i, (label, body) in enumerate(pairs):
                    self.card((left + i * (wide + between), top, wide, tall), label, [body], pt, band)
                return top + tall
            self.card((left, top, wide, tall), "", plain, pt, 0, bullets=True, gap=10)
            left, width, need = left + wide + between, wide, sum(_card_height(p, wide, pt) for p in pairs) + NEAR * (len(pairs) - 1)
            spare, plain = tall - need, []
        parts = len(pairs) + bool(plain)
        y = top
        if plain:
            tall = _stack(plain, width - 2 * CARD_PAD - 0.28, pt, 10) + 0.3 + spare / parts
            self.card((left, y, width, tall), "", plain, pt, 0, bullets=True, gap=10)
            y += tall + NEAR
        for label, body in pairs:
            tall = _card_height((label, body), width, pt) + spare / parts
            self.card((left, y, width, tall), label, [body], pt, _band(label, width, pt))
            y += tall + NEAR
        return y - NEAR

    def _draw_open(self, rect, pt: float, across: bool) -> float:
        """The same points without cards, for a slide that has little room left."""
        left, top, width, height = rect
        plain, pairs = self.points
        if across and pairs:
            columns = 2 if plain else len(pairs)
            between = 0.5 if plain else 0.4
            wide = (width - between * (columns - 1)) / columns
            if plain:
                self.text((left, top, wide, _stack(plain, wide - 0.28, pt, 10)), plain, [pt], "bullets", gap=10, bullets=True)
            y = top
            for i, pair in enumerate(pairs):
                tall = _pair_height(pair, wide, pt)
                self.open_pair((left + (wide + between) * (1 if plain else i), y, wide, tall), pair, pt)
                y += tall + 0.2 if plain else 0
            return top + self.points_height(width, pt, True)
        parts = len(pairs) + bool(plain)
        spare = min(0.35, max(0.0, height - self.points_height(width, pt)) / max(1, parts)) if pairs else 0.0
        y = top
        if plain:
            y += self.text((left, y, width, _stack(plain, width - 0.28, pt, 10)), plain, [pt], "bullets", gap=10, bullets=True) + GAP + spare
        for i, pair in enumerate(pairs):
            tall = _pair_height(pair, width, pt)
            self.open_pair((left, y, width, tall), pair, pt)
            y += tall + GAP + spare
        return y - GAP - spare

    def open_pair(self, rect, pair: tuple[str, str], pt: float) -> None:
        used = self.text((*rect[:3], _stack([pair[0]], rect[2], pt, bold=True)), [pair[0]], [pt], bold=True, color=_role_ink(pair[0])) + 3 / 72
        self.text((rect[0], rect[1] + used, rect[2], rect[3] - used), [pair[1]], [pt])

    def hero_height(self, width: float, largest: float = HERO_PT) -> float:
        hero = self.data["hero_metric"]
        return self.hero_size(width, largest) * LINE + 0.05 + _stack([str(hero.get("label") or "")], width, self.deck.body_pt - 2)

    def hero_size(self, width: float, largest: float = HERO_PT) -> float:
        value = str(self.data["hero_metric"].get("value", ""))
        return next((pt for pt in range(int(largest), 32, -2) if _width(value, pt, True) <= width), 32)

    def draw_hero(self, rect, largest: float = HERO_PT, ink: str = "accent", soft: str = "muted") -> float:
        left, top, width, height = rect
        hero, pt = self.data["hero_metric"], self.hero_size(rect[2], largest)
        used = self.text((left, top, width, pt * LINE), [str(hero.get("value", ""))], [pt], "hero_metric", bold=True, color=ink)
        used += 0.05 + self.text((left, top + used + 0.05, width, max(0.3, height - used - 0.05)), [str(hero.get("label") or "")],
                                 [self.deck.body_pt - 2], "hero_metric label", color=soft)
        self.drawn.add("hero_metric")
        return used

    def side_height(self, width: float, across: bool = False) -> float:
        parts = [self.hero_height(width)] if self.data.get("hero_metric") else []
        parts += [self.points_height(width, self.plan_pt, across)] if self.bullets else []
        return sum(parts) + GAP * max(0, len(parts) - 1)

    def draw_side(self, rect, across: bool = False) -> float:
        """The number and the explanation that go with the evidence. Returns where they end."""
        left, top, width, height = rect
        if self.data.get("hero_metric"):
            boxed = self.hero_height(width - 2 * CARD_PAD) + 0.4
            rest = GAP + self.points_height(width, self.plan_pt, across) if self.bullets else 0
            if not self.focus and boxed + rest <= height:  # the number is what the eye should find first
                self.focus = True
                self.block((left, top, width, boxed), "accent")
                self.draw_hero((left + CARD_PAD, top + 0.2, width - 2 * CARD_PAD, boxed - 0.3), ink="on_accent", soft="on_accent_soft")
                used = boxed
            else:
                used = self.draw_hero(rect)
            if not self.bullets:
                return top + used
            top, height = top + used + GAP, height - used - GAP
        return self.draw_points((left, top, width, max(0.4, height)), across) if self.bullets else top

    def tile(self, rect, tile: tuple[str, list[str], bool], pt: float, ground: tuple[str, str, str], pads: tuple | None = None, head: float = HEAD,
             body_pt: float = 0, bold: bool = False, anchor: str = "top", colors: dict | None = None) -> None:
        """A coloured block that touches its neighbours. `ground`: (its colour, colour of the label, colour of the text). `pads`: left, top, right, bottom."""
        label, items, listed = tile
        fill, ink, words = ground
        left, top, width, height = rect
        pads = pads or (TILE_PAD, TILE_TOP, TILE_PAD, TILE_LOW)
        shape = self.block(rect, fill)
        inner = width - pads[0] - pads[2]
        head = self.head(tile, pt, inner) if head == HEAD else head
        self.fill(shape.text_frame, [label, *items] if label else items, pt, words, bold=bold, bullets=listed, gap=8, anchor=anchor, margins=pads,
                  room=inner, head=ink if label else None, head_pt=pt + head, mark=ink if label else None, colors=colors)
        used = _tile_height(tile, inner, pt, head) + pads[1] + pads[3]
        self.air.append((width * height, min(1.0, used / height)))

    @property
    def tiles(self) -> list[tuple[str, list[str], bool]]:
        """The explanation as blocks: (label, lines of text, is it a list?). Bullets without a label share one block."""
        plain, pairs = self.points
        found = [("", plain, len(plain) > 1)] * bool(plain) + [(label, [body], False) for label, body in pairs]
        hero = self.data.get("hero_metric") if self.composition in WITH_TILES and _evidence(self) else None
        if hero:  # the number is the first block, in very large type
            found.insert(0, (str(hero.get("value", "")), [str(hero.get("label") or "")], False))
        if self.data.get("callout") and self.composition in WITH_TILES:
            found.append(("", [f"**{self.data['callout']}**"], False))
        return found

    def head(self, tile: tuple, pt: float, width: float) -> float:
        """How much larger the label of a block is than its text. A single number is as large as its block allows."""
        hero = self.data.get("hero_metric") or {}
        return self.hero_size(width, HERO_PT) - pt if hero and tile[0] == str(hero.get("value", "")) else HEAD

    def strongest(self, tiles: list) -> int | None:
        """The block to see first: the one named by `emphasis` in the spec, else the single number, the callout, or the first result."""
        asked, hero, labels = self.data.get("emphasis"), self.data.get("hero_metric") or {}, [label for label, *_ in tiles]
        if asked is not None:
            if asked in range(1, len(self.bullets) + 1):
                label = _pair(self.bullets[asked - 1])
                return labels.index(label[0]) if label and label[0] in labels else None
            self.warn(f"emphasis {asked}: it is the number of a bullet, from 1 to {len(self.bullets)}")
        if hero and str(hero.get("value", "")) in labels:
            return labels.index(str(hero.get("value", "")))
        if self.data.get("callout") and self.composition in WITH_TILES:
            return len(tiles) - 1
        return next((k for k, label in enumerate(labels) if _role(label) == "result"), None)

    def grounds(self, tiles: list, dark: bool = True, usual: int | None = None) -> list[tuple[str, str, str]]:
        """Colours of blocks that stand side by side. Neighbours always differ. One block at most is dark: the strongest, else the number `usual`."""
        found, strongest = [], self.strongest(tiles) if dark else None
        strongest = usual if strongest is None else strongest
        for k, (label, *_) in enumerate(tiles):
            if k == strongest and dark and not self.focus:
                self.focus = True
                found.append(("accent", "key", "on_accent"))
                continue
            role = {"explain": "explain", "limit": "limit"}.get(_role(label), "accent")
            ground = (f"{role}_tint", role, "text")
            if found and found[-1][0] == ground[0]:
                ground = ("surface", "accent", "text") if role == "accent" else (f"{role}_mid", "text", "text")
            found.append(ground)
        return found


def _tile_height(tile: tuple[str, list[str], bool], width: float, pt: float, head: float = HEAD) -> float:
    """Height of the text of a coloured block, without its margins."""
    label, items, listed = tile
    used = _stack([label], width, pt + head, bold=True) + 4 / 72 if label else 0.0
    return used + _stack(items, width - (0.28 if listed else 0), pt, 8)


def _band(label: str, width: float, pt: float) -> float:
    """Height kept for the label of a card."""
    return _stack([label], width - 2 * CARD_PAD, pt + 2, bold=True) + 0.16


def _card_body(items: list[str], width: float, pt: float) -> float:
    return _stack(items, width - 2 * CARD_PAD, pt) + 0.24


def _symbols(data: dict) -> list[tuple[str, str]]:
    """(LaTeX, meaning) of every symbol that the slide explains: [{"symbol": "\\\\gamma", "meaning": "..."}]"""
    found = [s for s in data.get("symbols") or [] if isinstance(s, dict)]
    pairs = [(str(s.get("symbol") or s.get("latex") or "").strip().strip("$").strip(), str(s.get("meaning") or "").strip()) for s in found]
    return [(latex, meaning) for latex, meaning in pairs if latex and meaning]


def _marks(data: dict) -> list[tuple[float, float]]:
    """Places on the picture that the points explain, as shares of its width and height: `marks` of the slide, one for each bullet."""
    found = [(m.get("x"), m.get("y")) for m in data.get("marks") or [] if isinstance(m, dict)] if data.get("images") else []
    return [(x, y) for x, y in found if all(isinstance(v, (int, float)) and 0 <= v <= 1 for v in (x, y))]


def _card_height(pair: tuple[str, str], width: float, pt: float) -> float:
    return _band(pair[0], width, pt) + _card_body([pair[1]], width, pt)


def _pair_height(pair: tuple[str, str], width: float, pt: float) -> float:
    return _stack([pair[0]], width, pt, bold=True) + 3 / 72 + _stack([pair[1]], width, pt)


def tint(color: str) -> str:
    """The light version of a colour, used behind text."""
    hue, light, strong = colorsys.rgb_to_hls(*(int(color.lstrip("#")[i:i + 2], 16) / 255 for i in (0, 2, 4)))
    return "#" + "".join(f"{round(v * 255):02X}" for v in colorsys.hls_to_rgb(hue, light * TINT + 1 - TINT, strong * CALM))


def bright(color: str) -> str:
    """The version of a colour that can be read on the dark ground."""
    hue, _, strong = colorsys.rgb_to_hls(*(int(color.lstrip("#")[i:i + 2], 16) / 255 for i in (0, 2, 4)))
    return "#" + "".join(f"{round(v * 255):02X}" for v in colorsys.hls_to_rgb(hue, 0.8, min(0.8, strong + 0.2)))


def contrast(one: str, other: str) -> float:
    light, dark = sorted((_luminance(one), _luminance(other)), reverse=True)
    return (light + 0.05) / (dark + 0.05)


def mix(color: str, base: str, share: float) -> str:
    """`share` of one colour laid over another, as #RRGGBB."""
    top, under = ([int(c.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)] for c in (color, base))
    return "#" + "".join(f"{round(a * share + b * (1 - share)):02X}" for a, b in zip(top, under))


def full_palette(palette: dict) -> dict:
    """The colours of the YAML, and those made from them. Names, by what they are for (design, section 3):

    <role>_tint, <role>_mid   ground of a block, light and a little stronger; role: accent, explain, limit
    accent_deep               second dark ground, under the accent one
    highlight, on_highlight   the one thing to see first, and the words on it
    on_accent, on_accent_soft, key, key_explain, key_limit   words on the dark ground: usual, quiet, and the three that stand out
    """
    ground, ink, accent = (palette[name] for name in ("background", "text", "accent"))
    readable = ground if contrast(ground, accent) >= contrast(ink, accent) else ink  # the user may bring a light accent
    highlight = palette.get("highlight") or "#F2B84B"
    made = {f"{name}_tint": tint(palette[name]) for name in ("accent", "explain", "limit", "muted")}
    made |= {f"{name}_mid": mix(palette[name], ground, 0.26) for name in ("accent", "explain", "limit")}
    dark = {"key": highlight, "key_explain": bright(palette["explain"]), "key_limit": bright(palette["limit"])}
    made |= {name: value if contrast(value, accent) >= 4.5 else readable for name, value in dark.items()}
    return {**made, "highlight": highlight, "highlight_tint": mix(highlight, ground, 0.45), **palette,
            "on_highlight": ink if contrast(ink, highlight) >= contrast(ground, highlight) else ground,
            "on_accent": readable, "on_accent_soft": mix(readable, accent, 0.86), "accent_soft": mix(readable, accent, 0.16),
            "accent_line": mix(readable, accent, 0.45), "accent_deep": mix(accent, "#000000" if readable == ground else ground, 0.74)}


class _Deck:
    def __init__(self, prs, spec: dict, style: dict):
        brand = spec["brand"]
        self.prs, self.spec, self.brand, self.meta = prs, spec, brand, spec["meta"]
        self.font, self.with_template = brand["font_family"], bool(brand.get("template_pptx"))
        self.lang = "en" if spec.get("language") == "en" else "vi"
        self.locale, self.words = {"en": "en-US", "vi": "vi-VN"}[self.lang], WORDS[self.lang]
        self.warnings: list[str] = []
        self.width, self.height = prs.slide_width / EMU, prs.slide_height / EMU
        layout = brand["layout"]
        self.sizes = {role: tuple((style.get("font_pt") or {}).get(role) or usual) for role, usual in SIZES.items()}
        self.x, self.top, self.bottom = layout["x_in"], layout["top_in"], self.height - layout["footer_in"]
        self.inner = self.width - 2 * self.x
        self.template = self._template()
        zone = self.template.get("safe_zones", {}).get("content")
        if zone:  # stay clear of the header and footer drawn by the template
            self.x, self.top, self.inner, self.bottom = zone[0], zone[1], zone[2], zone[1] + zone[3]
        self.body_pt, self.title_sizes = self.sizes["body"][0], list(self.sizes["title"])
        self.show_section = layout["show_header_section"]
        self.kind = spec.get("deck_type")
        kinds = style.get("deck_types") or {}
        if self.kind not in kinds:
            known = " | ".join(kinds)
            self.warnings.append(f"deck_type '{self.kind or ''}' is missing or unknown ({known}) -> thesis_defense")
            self.kind = "thesis_defense"
        self.art = {**USUAL_ORDER, **(kinds.get(self.kind) or {})}  # cover, rail, and the order in which compositions are tried
        school = brand.get("palette_override") or {}  # a school that brings its own accent gets it on the common palette
        self.palette = full_palette({**brand["palette"], **({} if "accent" in school else self.art.get("palette") or {}), **school})
        self.used: list[str] = []  # compositions of the slides already drawn
        self.loud = False          # was the slide before this one dark?
        self.needs_appendix = (kinds.get(self.kind) or {}).get("require_appendix", bool(style.get("require_appendix")))
        self.needs_citation, self.max_words, self.min_words = bool(style.get("require_citation")), style.get("max_words_per_slide"), style.get("min_words_per_slide") or 0
        main = [s for s in spec["slides"] if not (s.get("is_appendix") or s.get("layout") == "appendix")]
        self.main_total = len(main)
        # One title size for the whole deck, so titles do not jump from slide to slide.
        titles = [s["title"] for s in spec["slides"] if s["layout"] not in ("cover", "closing", "section_divider")]
        room = self.inner - self.logo_room()
        self.title_pt = next((pt for pt in self.steps("title") if all(_measure(t, room, pt, True)[0] <= 2 * pt * LINE + 0.01 for t in titles)),
                             self.title_sizes[-1])
        self.head = self.sizes["section"][0] * LINE + 0.04 if self.show_section else 0.0  # the same on every slide, so the titles stay in line
        self.start = self.top + self.head + self.title_pt * LINE + 0.3  # where the content begins under a title of one line
        self.parts = [] if self.with_template or not self.art["rail"] else self._parts()
        if any(s["layout"] == "cover" for s in spec["slides"]) and not str(self.meta.get("presenter") or "").strip():
            self.warnings.append("cover: `meta.presenter` is missing, the cover does not say who is speaking: ask the user")

    def _parts(self) -> list[tuple[str, str, int]]:
        """(mark, name, position of its first slide) of every part, in order. '4. Results: speed' and '4. Results: cost' are one part."""
        found: dict[str, tuple[str, str, int]] = {}
        for k, data in enumerate(self.spec["slides"]):
            name = str(data.get("section") or "").strip()
            if data.get("is_appendix") or data["layout"] == "appendix":
                found.setdefault("appendix", (self.words["appendix_mark"], self.words["appendix"], k))
            elif name and data["layout"] not in ("cover", "closing", "toc", "references"):
                number = PART_NUMBER.match(name)
                found.setdefault(self.part_key(data), (number[1] if number else str(len(found) + 1), name, k))
        return list(found.values()) if 2 <= len(found) <= 10 else []

    @staticmethod
    def part_key(data: dict) -> str:
        if data.get("is_appendix") or data["layout"] == "appendix":
            return "appendix"
        name = str(data.get("section") or "").strip()
        number = PART_NUMBER.match(name)
        return number[1] if number else name.split(":")[0].strip().casefold()

    def steps(self, role: str) -> list[float]:
        """The sizes a role may take, from the normal one down to its minimum."""
        normal, least = self.sizes[role]
        return [*range(int(normal), int(least), -2), least] if normal > least else [least]

    def text_sizes(self, larger: int = 0) -> list[float]:
        """Sizes of the body text. Few words may be larger, but always smaller than the title."""
        most = min(self.body_pt + larger, self.title_pt - 4)
        return [pt for pt in range(int(most), int(self.body_pt), -2)] + self.steps("body")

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
        if any(one.get("index") == content and one.get("is_dark") for one in profile.get("pptx_layouts_summary", [])):
            self.warnings.append("the template has dark content slides: this style writes dark text, choose a light template")
        return profile

    def logo_room(self) -> float:
        return 1.5 if self.brand.get("logo_path") and self.brand["logo_position"] in ("top_right", "top_left") else 0.0

    def sections(self) -> list[str]:
        """The parts of the talk in order, without the appendix. Empty when there are too few or too many to show."""
        found = {}
        for data in self.spec["slides"]:
            name = str(data.get("section") or "").strip()
            if name and not data.get("is_appendix") and data["layout"] not in ("cover", "closing", "toc", "references", "appendix"):
                found.setdefault(self.part_key(data), name)
        return list(found.values()) if 3 <= len(found) <= 7 else []


def _luminance(color: str) -> float:
    parts = [int(color.lstrip("#")[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    return sum(k * (c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4) for k, c in zip((0.2126, 0.7152, 0.0722), parts))


# ---------------------------------------------------------------------------
# 3. Evidence
# ---------------------------------------------------------------------------

def _draw_formula(page: _Page, rect, dark: bool = False, largest: float = FORMULA_PT) -> bool:
    """The equation, in its own colours when the slide explains its symbols. Falls back to the PNG when the LaTeX cannot be converted."""
    data, latex, png = page.data, page.data.get("math_latex"), page.data.get("math_png_path")
    png = png if _picture_ratio(png) else None
    left, top, width, height = rect
    inside = (left + 0.25, top + 0.15, width - 0.5, height - 0.3)
    if latex:
        try:
            latex_to_omml(latex)
            if not page.bare:
                page.block(rect)
            placed = add_formula(page.slide, latex, inside, png, largest, page.deck.palette["on_accent" if dark else "text"], center=True,
                                 colors=_symbol_colors(page, dark))
            page.drawn.update(("math_latex", "math_png_path"))
            if not placed["fits"]:
                page.warn(f"formula is too large for its zone at {placed['font_pt']:.0f}pt: split it")
            elif placed["font_pt"] < FORMULA_MIN_PT:
                page.warn(f"formula is only {placed['font_pt']:.0f}pt, the minimum is {FORMULA_MIN_PT}pt: break the line or split it")
            return True
        except MathRenderError as exc:
            page.warn(f"formula {'kept as a picture, not editable' if png else 'NOT on the slide'}: {exc}")
            page.drawn.add("math_latex")  # reported just above
    if png is None:
        return False
    if dark:  # the picture has dark signs
        page.block(inside, "background")
    picture = _place_picture(page, png, inside, middle=True)
    page.describe(picture, latex or data["title"])
    page.drawn.add("math_png_path")
    return True


def _symbol_inks(dark: bool) -> tuple[str, str, str]:
    """Three colours at most: with more, nobody can match a sign with its explanation."""
    return ("key", "key_explain", "key_limit") if dark else ("accent", "limit", "explain")


def _symbol_colors(page: _Page, dark: bool) -> dict[str, str]:
    if page.composition not in FORMULA_PAGES:
        return {}
    return {latex: page.deck.palette[ink] for (latex, _), ink in zip(_symbols(page.data), _symbol_inks(dark))}


def _place_picture(page: _Page, path: str, rect, middle: bool = False):
    left, top, width, height = rect
    picture = page.slide.shapes.add_picture(path, Inches(left), Inches(top))
    scale = min(Inches(width) / picture.width, Inches(height) / picture.height)
    picture.width, picture.height = round(picture.width * scale), round(picture.height * scale)
    picture.left += round((Inches(width) - picture.width) / 2)
    picture.top += round((Inches(height) - picture.height) / 2) if middle else 0
    return picture


def _picture_ratio(path: str | None) -> float | None:
    """Width divided by height, or None when the file is missing or is not a picture."""
    from PIL import Image
    if not path:
        return None
    try:
        with Image.open(path) as image:
            return image.width / image.height
    except OSError:
        return None


def _image_height(image: dict, width: float, room: float) -> float:
    """Height of the picture when it is as wide as `width` allows."""
    ratio = _picture_ratio(image.get("path"))
    return min(room, width / ratio) if ratio else room


def _draw_image(page: _Page, rect, image: dict, paired: bool = False) -> bool:
    """A picture. Its `caption` is read by screen readers only, except when two pictures need a name to be told apart.
    `marks` of the slide puts a number on each place that a bullet explains."""
    left, top, width, height = rect
    caption, path = str(image.get("caption") or "").strip(), image.get("path") or ""
    least = page.deck.sizes["chart"][1]
    if not _picture_ratio(path):
        shape = page.block(rect, line="border")
        page.fill(shape.text_frame, [f"[{page.deck.words['missing']}: {caption or path or '?'}]"], least, "muted", align="center", anchor="middle")
        page.warn(f"picture '{path}' not found, or not a picture: a marked box is on the slide")
        return True
    if paired and caption:
        used = page.text((left, top, width, 2 * PAIR_LABEL_PT * LINE), [caption], [PAIR_LABEL_PT, least], "name of a picture", bold=True, align="center")
        top, height = top + used + 0.08, height - used - 0.08
    picture = _place_picture(page, path, page.framed((left, top, width, height)), middle=True)
    page.describe(picture, caption or page.data["title"])
    if not caption:
        page.warn(f"picture '{Path(path).name}' has no `caption`: describe it for screen readers (it is not drawn)")
    dpi = picture.image.size[0] / (picture.width / EMU)
    if dpi < 96:
        page.warn(f"picture '{Path(path).name}' is blurry at this size ({dpi:.0f} dpi): use a larger one")
    marks = _marks(page.data) if image is page.data["images"][0] else []
    if image is page.data["images"][0] and len(marks) != len(page.data.get("marks") or []) or marks and len(marks) != len(page.data.get("bullets") or []):
        page.warn(f"picture '{Path(path).name}': `marks` needs one {{x, y}} from 0 to 1 for each bullet, in the same order")
    elif marks:
        side = 0.42
        for k, (x, y) in enumerate(marks, start=1):
            at = [picture.left / EMU + x * picture.width / EMU - side / 2, picture.top / EMU + y * picture.height / EMU - side / 2]
            page.fill(page.block((*at, side, side), "highlight").text_frame, [str(k)], 18, "on_highlight", bold=True, align="center", anchor="middle")
    return True


def _table_shape(page: _Page, table: dict) -> tuple[list[str], list[list[str]]]:
    headers = [str(h) for h in table.get("headers") or []]
    rows = [["" if v is None else str(v) for v in row] for row in table.get("rows") or []]
    if any(len(row) != len(headers) for row in rows):
        page.warn(f"table: every row needs {len(headers)} cells")
        rows = [(row + [""] * len(headers))[:len(headers)] for row in rows]
    return headers, rows


def _natural_widths(headers, rows, pt: float) -> list[float]:
    """Width of each column when nothing wraps."""
    return [max(_measure(v, 99, pt, i == 0)[1] for i, v in enumerate(col)) + 0.32 for col in zip(headers, *rows)]


def _table_columns(headers, rows, pt: float, width: float) -> tuple[list[float], list[bool]]:
    """Column widths in inches, and which columns hold numbers."""
    columns = list(zip(headers, *rows))
    numeric = [all(NUMBER.match(v.strip()) or v.strip() in ("", "-", "–", "—") for v in map(_plain, col[1:]))
               and any(NUMBER.match(_plain(v).strip()) for v in col[1:]) for col in columns]
    natural = [n + indent for n, indent in zip(_natural_widths(headers, rows, pt), _table_indents(numeric))]
    if sum(natural) <= width:  # spread the spare room: the strip of a row leads the eye across it
        spare = width - sum(natural)
        return [n + spare * n / sum(natural) for n in natural], numeric
    # Too wide: the longest texts wrap, short columns keep their size.
    limit = max(natural)
    while limit > 0.9 and sum(min(n, limit) for n in natural) > width:
        limit -= 0.05
    capped = [min(n, limit) for n in natural]
    return [c * width / sum(capped) for c in capped], numeric


def _table_indents(numeric: list[bool]) -> list[float]:
    """Text right after a column of numbers starts further in: the numbers end where the text would begin."""
    return [0.3 if k and numeric[k - 1] and not numeric[k] else 0.0 for k in range(len(numeric))]


def _table_heights(headers, rows, pt: float, columns: tuple[list[float], list[bool]]) -> list[float]:
    room = [w - 0.24 - indent for w, indent in zip(columns[0], _table_indents(columns[1]))]
    return [max(_measure(v, w, pt, i == 0)[0] for v, w in zip(row, room)) + 0.14 for i, row in enumerate([headers, *rows])]


def _table_height(page: _Page, width: float, pt: float) -> float:
    headers, rows = _table_shape(page, page.data["table"])
    return 0.0 if not headers else sum(_table_heights(headers, rows, pt, _table_columns(headers, rows, pt, width)))


def _draw_table(page: _Page, rect) -> bool:
    """A solid header, and one quiet strip for each row. The highlighted rows take the colour that says: look here first."""
    table = page.data["table"]
    headers, rows = _table_shape(page, table)
    if not headers or not rows:
        page.warn("table needs `headers` and `rows`: nothing drawn")
        return False
    left, top, width, height = rect
    normal, floor = page.deck.sizes["appendix_table" if page.appendix else "table"]
    pt, fits = _roomy(lambda size: sum(_table_heights(headers, rows, size, _table_columns(headers, rows, size, width))),
                      height, [normal + 2, *range(int(normal), int(floor) - 1, -1)], normal)
    if not fits:
        page.warn(f"table of {len(rows)} rows overflows at {floor}pt, shrunk to {pt:g}pt: split it or move it to the appendix")
    total = len(rows)
    while len(rows) > 1 and sum(_table_heights(headers, rows, pt, _table_columns(headers, rows, pt, width))) > height + 0.01:
        rows = rows[:-1]
    if len(rows) < total:
        page.warn(f"table: the last {total - len(rows)} rows are NOT on the slide")
    if not page.appendix and (total > 6 or len(headers) > 6):
        page.warn(f"table is {total + 1}x{len(headers)}: the main part allows 7x6, put the full table in the appendix")
    widths, numeric = _table_columns(headers, rows, pt, width)
    heights, indents = _table_heights(headers, rows, pt, (widths, numeric)), _table_indents(numeric)
    stretch = min(max(0.0, height - sum(heights)) / len(heights), 0.36)  # airy rows when there is room
    frame = page.slide.shapes.add_table(len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(sum(widths)),
                                        Inches(sum(heights) + stretch * len(heights)))
    page.describe(frame, f"{page.data['title']}. " + "; ".join(headers))
    grid = frame.table
    grid.horz_banding = False
    frame._element.xpath(".//a:tableStyleId")[0].text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # no style, no grid
    highlighted, bold = set(table.get("highlight_rows") or []), {tuple(c) for c in table.get("bold_cells") or []}
    wrong = [r for r in highlighted if r not in range(total)] + [c for c in bold if c[0] not in range(total) or c[-1] not in range(len(headers))]
    if wrong:
        page.warn(f"table: highlight_rows/bold_cells outside the table: {wrong} (rows and columns count from 0)")
    for k, w in enumerate(widths):
        grid.columns[k].width = Inches(w)
    header = ("accent_mid", "text") if page.composition == "spotlight" else ("accent", "on_accent")  # beside the dark column the header steps back
    for i, row in enumerate([headers, *rows]):
        grid.rows[i].height = Inches(heights[i] + stretch)
        for k, value in enumerate(row):
            cell, special = grid.cell(i, k), i - 1 in highlighted
            strong = i == 0 or (i - 1, k) in bold or special
            cell.margin_left, cell.margin_right = Inches(0.14 + indents[k]), Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.05)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            ink = header[1] if i == 0 else "on_highlight" if special else "accent" if k == 0 and not numeric[0] or (i - 1, k) in bold else "text"
            page.fill(cell.text_frame, [value], pt, ink, bold=strong or i > 0 and k == 0 and not numeric[0],
                      align="right" if numeric[k] else "left", anchor="middle", margins=(0.14 + indents[k], 0.05, 0.12, 0.05))
            cell.fill.solid()
            cell.fill.fore_color.rgb = page.color(header[0] if i == 0 else "highlight" if special else "surface")
            _line(cell, "a:lnB", page.color("background"), 3)
    page.drawn.add("table")
    return True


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
        plot, label = max(1.0, height - 0.9), pt * LINE + 0.1
    else:
        names = min(width * 0.4, max(_width(text, pt) for text in labels))
        plot, label = max(1.0, width - names - 0.4), _width(f"{longest:,.{_decimals(values)}f}", pt, True) + 0.2
    return longest * plot / max(0.3 * plot, plot - label)


def _draw_chart(page: _Page, rect) -> bool:
    chart, words = page.data["chart"], page.deck.words
    labels = [str(v) for v in chart.get("labels") or []]
    kind = chart.get("type") or ("bar" if labels and max(map(len, labels)) > 14 else "column")
    unit = str(chart.get("unit") or "")
    series = chart.get("series") or ([{"name": unit, "values": chart["values"], "errors": chart.get("errors")}] if chart.get("values") else [])
    problem = _chart_problem(kind, labels, series, chart)
    if problem:
        page.warn(f"chart NOT on the slide: {problem}")
        page.drawn.add("chart")
        return False
    bars, values = kind in ("column", "bar"), [v for s in series for v in s.get("y" if kind == "scatter" else "values") if v is not None]
    if not unit:
        page.warn("chart needs `unit`: the name of the measure and its unit")
    if bars and (len(labels) > 8 or len(values) > 12) or not bars and len(series) > 4:
        page.warn("chart is crowded (over 8 groups, 12 bars or 4 lines): keep the main ones, put the rest in the appendix")
    if kind == "line" and len(labels) < 3:
        page.warn("a line through fewer than 3 points suggests a trend: use columns")
    if bars and len(values) > 1 and min(values) > 0 and max(values) - min(values) < 0.02 * max(values):
        page.warn("bars differ by less than 2% of the axis: a table shows this better")

    left, top, width, height = page.framed(rect)
    note = [f"{unit} {'↑' if chart['better'] == 'up' else '↓'} ({words[chart['better']]})" if chart.get("better") in ("up", "down") else unit]
    series = [dict(one) for one in series]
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
        used = page.text((left, top, width, 0.6), [head], page.deck.steps("chart"), "chart heading", color="muted")
        top, height = top + used + 0.1, height - used - 0.1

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
    size = Pt(page.deck.sizes["chart"][0 if len(labels) <= 8 else 1])
    plot.font.size, plot.font.name, plot.font.color.rgb = size, page.deck.font, page.color("text")
    plot.has_legend = len(series) > 1
    if plot.has_legend:
        plot.legend.position, plot.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False

    # Axes
    mixed = _decimals(values) and any(isinstance(v, int) for v in values)  # 44 must not become 44.0
    number_format = chart.get("number_format") or ("General" if mixed else "0." + "0" * _decimals(values) if _decimals(values) else "#,##0")
    show_values = bars or kind == "line" and len(series) == 1 and len(labels) <= 8
    value_axis, other_axis = plot.value_axis, plot.category_axis
    value_axis.minimum_scale = low
    if bars and low == 0 and max(values) > 0:
        value_axis.maximum_scale = _bar_axis_end(kind, labels, values, [e for one in errors for e in one], size.pt, width, height)
    value_axis.has_major_gridlines = not bars
    value_axis.visible = not bars
    for axis in (value_axis, other_axis):
        axis.major_tick_mark = axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.format.line.color.rgb = page.color("border")
    if not bars:
        value_axis.major_gridlines.format.line.color.rgb = page.color("border")
    if kind == "line":
        step = _tick(max(values) - (low or 0))
        value_axis.major_unit = step
        value_axis.tick_labels.number_format_is_linked = False
        value_axis.tick_labels.number_format = "0." + "0" * _decimals([step]) if _decimals([step]) else "#,##0"
    if low is None and bars:
        other_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    if kind == "bar":
        other_axis.reverse_order = True  # first label on top
    if chart.get("x_label"):
        other_axis.has_title = True
        other_axis.axis_title.text_frame.text = str(chart["x_label"])
        run = other_axis.axis_title.text_frame.paragraphs[0].runs[0]
        run.font.size, run.font.bold, run.font.name, run.font.color.rgb = size, False, page.deck.font, page.color("muted")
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

    # Colours: one highlighted thing in the accent colour, or up to three equal groups.
    wanted = chart.get("highlight") or []
    wanted = {str(w) for w in (wanted if isinstance(wanted, list) else [wanted])}
    names = [str(s.get("name") or unit) for s in series]
    if wanted - set(labels) - set(names):
        page.warn(f"chart: highlight {sorted(wanted - set(labels) - set(names))} matches no label or series")
    by_series, context = bool(wanted & set(names)), 0
    for k, drawn in enumerate(plot.plots[0].series):
        dashed = False
        if by_series and names[k] not in wanted:
            color, dashed, context = page.color("chart_context"), context % 2 == 1, context + 1
        else:
            color = page.color("accent" if by_series else ("accent", "chart_2", "chart_3", "chart_context")[k % 4])
        if bars:
            drawn.format.fill.solid()
            drawn.format.fill.fore_color.rgb = color
            drawn.invert_if_negative = False
            for i, label in enumerate(labels):
                if wanted & set(labels) and label not in wanted:
                    drawn.points[i].format.fill.solid()
                    drawn.points[i].format.fill.fore_color.rgb = page.color("chart_context")
        else:
            drawn.smooth = False
            drawn.marker.style, drawn.marker.size = XL_MARKER_STYLE.CIRCLE, 8
            drawn.marker.format.fill.solid()
            drawn.marker.format.fill.fore_color.rgb = color
            drawn.marker.format.line.color.rgb = color
            if kind == "line" or chart.get("lines"):
                drawn.format.line.color.rgb, drawn.format.line.width = color, Pt(2.5)
                if dashed:
                    drawn.format.line.dash_style = MSO_LINE.DASH
            else:
                drawn.format.line.fill.background()
        if series[k].get("errors"):
            _error_bars(page, drawn, series[k]["errors"], "y" if kind != "bar" else None)
    if bars:
        plot.plots[0].gap_width, plot.plots[0].overlap = (120 if len(labels) < 4 else 60) if len(series) == 1 else 70, 0
    if show_values:
        plot.plots[0].has_data_labels = True
        value_labels = plot.plots[0].data_labels
        value_labels.number_format, value_labels.number_format_is_linked = number_format, False
        value_labels.show_value, value_labels.font.size, value_labels.font.name = True, size, page.deck.font
        value_labels.font.bold = bars
        value_labels._element.find(qn("c:txPr")).find(qn("a:bodyPr")).set("wrap", "none")  # a long number stays on one line
        inside = bars and bool(errors)
        value_labels.font.color.rgb = page.color("background" if inside else "text")
        value_labels.position = XL_LABEL_POSITION.INSIDE_BASE if inside else XL_LABEL_POSITION.OUTSIDE_END if bars else XL_LABEL_POSITION.ABOVE
    page.drawn.add("chart")
    return True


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


def _stages(data: dict) -> list[dict]:
    """The steps of a pipeline. The builder numbers them, so a number typed in the name ('1. Filter') is dropped."""
    raw = data.get("stages") or data.get("steps") or []
    found = [s for s in (s if isinstance(s, dict) else {"name": str(s)} for s in raw) if str(s.get("name") or "").strip()]
    return [{**s, "name": re.sub(rf"^\s*{k}\s*[.):]\s+", "", str(s["name"]))} for k, s in enumerate(found, start=1)]


def _own_pipeline(data: dict) -> bool:
    return data.get("layout") == "diagram_pipeline" and 2 <= len(_stages(data)) <= 8 and not data.get("pipeline")


def _pipeline_sizes(page: _Page, width: float) -> list[float]:
    """The standard sizes that keep every step name on one line. All of them when none does."""
    sizes, stages = page.deck.steps("diagram"), _stages(page.data)
    box = _pipeline_height(page, width, sizes[0])[2] - (0.2 + 2 * CHAIN_TIP if len(stages) <= 5 else 0.36)
    names = [_stage_text(stage, i, len(stages))[-1] for i, stage in enumerate(stages)]
    return [pt for pt in sizes if all(_width(name, pt, True) <= box for name in names)] or sizes


def _pipeline_height(page: _Page, width: float, pt: float) -> tuple[float, int, float]:
    """(height of one box, boxes in a row, width of one box). A single row is a chain of arrows that touch."""
    stages = _stages(page.data)
    per_row = len(stages) if len(stages) <= 5 else math.ceil(len(stages) / 2)
    box = (width - 0.42 * (per_row - 1)) / per_row if len(stages) > 5 else width / per_row
    return max(_stage_height(s, _stage_text(s, i, len(stages)), box, pt) for i, s in enumerate(stages)), per_row, box


def _pipeline_least(rows: int) -> float:
    """A box is never lower than this, so a short pipeline still carries the slide."""
    return 2.2 if rows == 1 else 1.6


def _stage_text(stage: dict, number: int, total: int) -> list[str]:
    """The bold lines of a box. In a single row the number has its own line, so the name can be larger."""
    name = str(stage["name"])
    return [str(number + 1), name] if total <= 5 else [f"{number + 1}. {name}"]


def _stage_details(stage: dict) -> list[str]:
    return [str(stage[k]) for k in ("detail", "tags") if stage.get(k)]


def _stage_height(stage: dict, head: list[str], box: float, pt: float) -> float:
    details, chain = _stage_details(stage), len(head) == 2
    inner = box - (0.36 if not chain else 0.2 + 2 * CHAIN_TIP)
    return ((pt + 12) * LINE + 0.1 if chain else 0) + _stack(head[-1:], inner, pt, bold=True) + (0.08 + _stack(details, inner, pt - 2, 5) if details else 0) + 0.44


def _draw_pipeline(page: _Page, rect) -> bool:
    """Up to five steps: a chain of arrows that touch, from light to dark. More: two rows of boxes, the second from right to left."""
    left, top, width, height = rect
    stages = _stages(page.data)
    rows = 1 if len(stages) <= 5 else 2
    sizes = _pipeline_sizes(page, width)
    pt, fits = _fit(lambda size: rows * _pipeline_height(page, width, size)[0] + 0.45 * (rows - 1), height, sizes)
    if not fits:
        page.warn(f"pipeline text overflows at {sizes[-1]}pt, shrunk to {pt:g}pt: shorten `detail`")
    tall, per_row, box = _pipeline_height(page, width, pt)
    tall = min(max(tall, _pipeline_least(rows), height / rows - 0.45 * (rows - 1)), (height - 0.45 * (rows - 1)) / rows)
    ramp = ("accent_tint", "accent_mid")
    for i, stage in reversed(list(enumerate(stages))):  # from the last one, so that every tip lies on the step after it
        row, k = divmod(i, per_row)
        x = left + (k if row == 0 else per_row - 1 - k) * (box + 0.42 * (rows > 1))
        y = top + row * (tall + 0.45)
        strong = bool(stage.get("highlight")) and not page.focus
        page.focus = page.focus or strong
        ink, fill = ("on_accent", "accent") if strong else ("text", ramp[i % 2])
        head = _stage_text(stage, i, len(stages))
        if rows == 1:
            first = i == 0
            wide = box + (CHAIN_TIP if i + 1 < len(stages) else 0)
            shape = page.block((x, y, wide, tall), fill)
            if i + 1 < len(stages):
                shape._element.spPr.find(qn("a:prstGeom")).set("prst", "homePlate")
                shape.adjustments[0] = min(1.0, CHAIN_TIP / min(wide, tall))
            lines = [head[0], head[1], *_stage_details(stage)]
            page.fill(shape.text_frame, lines, pt, ink, gap=5, margins=(0.22 if first else 0.2 + CHAIN_TIP, 0.2, CHAIN_TIP + (0.0 if i + 1 < len(stages) else 0.15), 0.1),
                      head="key" if strong else "accent", head_pt=pt + 12)
            for n, paragraph in enumerate(shape.text_frame.paragraphs):
                for run in paragraph.runs:
                    run.font.bold = n < 2 or bool(run.font.bold)
                    run.font.size = Pt((pt + 12, pt)[n] if n < 2 else pt - 2)
            continue
        shape = page.block((x, y, box, tall), fill)
        page.fill(shape.text_frame, [head[-1], *_stage_details(stage)], pt, ink, gap=5, margins=(0.18, 0.16, 0.15, 0.1), head="key" if strong else "accent")
        for paragraph in shape.text_frame.paragraphs[1:]:
            for run in paragraph.runs:
                run.font.size = Pt(pt - 2)
        if i + 1 < len(stages):
            if k + 1 == per_row:
                page.rule(x + box / 2, y + tall, x + box / 2, y + tall + 0.45, "accent", 3, arrow=True)
            elif row == 0:
                page.rule(x + box, y + tall / 2, x + box + 0.42, y + tall / 2, "accent", 3, arrow=True)
            else:
                page.rule(x, y + tall / 2, x - 0.42, y + tall / 2, "accent", 3, arrow=True)
    page.drawn.update(("stages", "steps"))
    return True


def _sides(data: dict) -> list[dict]:
    """The blocks of `columns`: [{"title": ..., "bullets": [...]}, ...]"""
    found = [c for c in data.get("columns") or [] if isinstance(c, dict)]
    return [{"title": str(c.get("title") or ""), "bullets": [str(b) for b in c.get("bullets") or [] if str(b).strip()]} for c in found]


def _sides_height(sides: list[dict], wide: float, pt: float) -> float:
    return max(_band(s["title"], wide, pt) for s in sides) + max(_stack(s["bullets"], wide - 2 * CARD_PAD - 0.28, pt, 10) for s in sides) + 0.35


def _draw_sides(page: _Page, rect) -> bool:
    """Two or three cards side by side. In `as_is_to_be` an arrow leads to the last one, which is the dark one."""
    left, top, width, height = rect
    sides, base = _sides(page.data), page.deck.body_pt
    page.drawn.add("columns")
    if not 2 <= len(sides) <= 3 or not all(s["title"] and s["bullets"] for s in sides):
        page.warn("columns NOT on the slide: it takes 2 or 3 blocks, each with `title` and `bullets`")
        return False
    change = page.data["layout"] == "as_is_to_be"
    gap = 0.75 if change else NEAR
    wide = (width - gap * (len(sides) - 1)) / len(sides)
    sizes = page.deck.text_sizes(2)
    pt, fits = _roomy(lambda size: _sides_height(sides, wide, size), height, sizes, base)
    if not fits:
        page.warn(f"columns overflow at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten them")
    need, band = _sides_height(sides, wide, pt), max(_band(s["title"], wide, pt) for s in sides)
    tall = min(height, max(0.62 * height, need * 1.15))
    for i, side in enumerate(sides):
        x, last = left + i * (wide + gap), change and i == len(sides) - 1
        look = None
        if change:
            look = ("accent", "key") if last and not page.focus else ("accent_tint", "accent") if last else ("muted_tint", "muted")
            page.focus = page.focus or last
        page.card((x, top, wide, tall), side["title"], side["bullets"], pt, band, look, bullets=True, gap=10)
        if change and not last:
            _arrow_tile(page, x + wide + gap / 2, top + tall / 2)
    return True


def _arrow_tile(page: _Page, x: float, y: float, side: float = 0.62) -> None:
    """A small square with an arrow, centred on (x, y): from here to there."""
    mark = page.block((x - side / 2, y - side / 2, side, side), "highlight")
    page.rule(x - side * 0.28, y, x + side * 0.28, y, "on_highlight", 3, arrow=True)
    page.ends[mark.shape_id] = y


def _milestones(data: dict) -> list[dict]:
    return [m for m in data.get("milestones") or [] if isinstance(m, dict) and (m.get("title") or m.get("date"))]


def _milestone_body(point: dict, wide: float, pt: float) -> float:
    inner = wide - 2 * CARD_PAD
    return _stack([str(point.get("title") or "")], inner, pt, bold=True) + (0.07 + _stack([str(point["detail"])], inner, pt - 2) if point.get("detail") else 0) + 0.3


def _milestones_height(points: list[dict], wide: float, pt: float) -> float:
    return 0.5 + pt * LINE + 0.16 + max(_milestone_body(m, wide, pt) for m in points)


def _draw_milestones(page: _Page, rect) -> bool:
    """A line with a dot for each date, and a card below each dot. `highlight` (or `filled`) marks the point that matters."""
    left, top, width, height = rect
    points = _milestones(page.data)
    page.drawn.add("milestones")
    if not 2 <= len(points) <= 6:
        page.warn(f"timeline NOT on the slide: it takes 2 to 6 milestones with `date` and `title`, not {len(points)}")
        return False
    gap = 0.2
    wide = (width - gap * (len(points) - 1)) / len(points)
    pt, fits = _fit(lambda size: _milestones_height(points, wide, size), height, page.deck.steps("diagram"))
    if not fits:
        page.warn(f"timeline text overflows at {page.deck.sizes['diagram'][1]}pt, shrunk to {pt:g}pt: shorten `detail`")
    axis, band = top + 0.14, pt * LINE + 0.16
    need = max(_milestone_body(m, wide, pt) for m in points)
    body = min(need * 1.4, height - 0.5 - band)
    page.rule(left, axis, left + width, axis, "chart_context", 2.5, arrow=True)
    for i, point in enumerate(points):
        x, strong = left + i * (wide + gap), bool(point.get("highlight") or point.get("filled"))
        dot = page.slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(axis - 0.13), Inches(0.26), Inches(0.26))
        dot.shadow.inherit = False
        dot.fill.solid()
        dot.fill.fore_color.rgb = page.color("accent" if strong else "background")
        dot.line.color.rgb, dot.line.width = page.color("accent"), Pt(2.5)
        look = ("accent_tint", "accent")
        if strong and not page.focus:
            page.focus, look = True, ("accent", "on_accent")
        lines = [str(point.get("title") or ""), *([str(point["detail"])] if point.get("detail") else [])]
        page.card((x, top + 0.5, wide, band + body), str(point.get("date") or "") or str(i + 1), lines, pt, band, look, gap=5)
        paragraphs = page.slide.shapes[-1].text_frame.paragraphs
        for n, paragraph in enumerate(paragraphs):
            for run in paragraph.runs:
                run.font.bold, run.font.size = n == 0 or bool(run.font.bold), Pt(pt if n == 0 else pt - 2)
    return True


def _draw_diagram(page: _Page, rect) -> bool:
    if _own_pipeline(page.data):
        return _draw_pipeline(page, rect)
    from diagram_engine import render_diagram_body
    before = len(page.slide.shapes)
    context = {**page.deck.brand, "language": page.deck.lang}
    if not render_diagram_body(page.slide, None, page.data, context, *rect):
        page.warn(f"diagram '{page.data['layout']}' NOT on the slide: its data is missing")
        return False
    sizes = [run.font.size.pt for shape in list(page.slide.shapes)[before:] if shape.has_text_frame
             for paragraph in shape.text_frame.paragraphs for run in paragraph.runs if run.font.size and run.text.strip()]
    least = page.deck.sizes["chart"][1]
    if sizes and min(sizes) < least:
        page.warn(f"diagram text is {min(sizes):g}pt, the minimum is {least}pt: shorten the labels or use diagram_pipeline")
    page.drawn.update(k for k in ("chart", "table", "callout") if page.data.get(k))
    return True


def _draw_code(page: _Page, rect) -> bool:
    lines = page.data["code_block"].rstrip().split("\n")
    longest = max(map(len, lines))
    left, top, width, height = rect
    pt, fits = _fit(lambda size: max(len(lines) * size * LINE + 0.3 - height, longest * 0.55 * size / 72 + 0.4 - width), 0, [20, 18, 16])
    if not fits:
        page.warn(f"code overflows at 16pt, shrunk to {pt:g}pt: keep the key lines only")
    shape = page.block((left, top, width, min(height, len(lines) * pt * LINE + 0.4)))
    frame = shape.text_frame
    frame.word_wrap, frame.vertical_anchor = False, MSO_ANCHOR.TOP
    frame.margin_left = frame.margin_top = Inches(0.2)
    for i, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.alignment = PP_ALIGN.LEFT
        run = paragraph.add_run()
        run.text, run.font.name, run.font.size = line, "Consolas", Pt(pt)
        run.font.color.rgb = page.color("text")
    page.drawn.add("code_block")
    return True


def _quote_items(quote: dict) -> list[str]:
    return [f"“{quote.get('text', '')}”"] + ([f"— {quote['author']}"] if quote.get("author") else [])


def _draw_quote(page: _Page, rect) -> bool:
    left, top, width, height = rect
    items = _quote_items(page.data["quote"])
    page.block((left, top, width, min(height, _stack(items, width - 0.8, 24, 10) + 0.6)), "accent_tint")
    page.text((left + 0.4, top + 0.3, width - 0.8, height - 0.6), items, page.deck.steps("body"), "quote", gap=10)
    page.drawn.add("quote")
    return True


# -- drawings of an idea -------------------------------------------------------
# `illustration` holds what the drawing shows. The shapes are native, in one group. Every number in it comes from the report, or the
# heading `note` says that it is an example.

def _draw_illustration(page: _Page, rect) -> bool:
    data = page.data["illustration"]
    kind = str(data.get("type") or "") if isinstance(data, dict) else ""
    page.drawn.add("illustration")
    if kind not in ILLUSTRATIONS:
        page.warn(f"illustration '{kind}' NOT on the slide: `type` is {' | '.join(ILLUSTRATIONS)}")
        return False
    left, top, width, height = rect
    before = len(page.slide.shapes)
    note = str(data.get("note") or "").strip()
    if note:
        used = page.text((left, top, width, 0.65), [note], page.deck.steps("chart"), "illustration note", color="muted")
        top, height = top + used + 0.12, height - used - 0.12
    problem = ILLUSTRATIONS[kind][0](page, data, (left, top, width, height))
    if problem:
        page.warn(f"illustration NOT on the slide: {problem}")
        return False
    drawn = list(page.slide.shapes)[before:]
    group = page.slide.shapes.add_group_shape(drawn)
    group.name = "Illustration"
    page.describe(group, f"{page.data['title']}. {note} " + ", ".join(dict.fromkeys(_words_of(data))))
    return True


def _words_of(data) -> list[str]:
    """Every text inside an illustration, for the alternative text and the word checks."""
    if isinstance(data, dict):
        return [w for key, value in data.items() if key != "type" for w in _words_of(value)]
    if isinstance(data, list):
        return [w for value in data for w in _words_of(value)]
    return [data] if isinstance(data, str) and data.strip() else []


def _small(page: _Page) -> tuple[float, float]:
    return page.deck.sizes["chart"]


def _outline(page: _Page, points: list[tuple[float, float]], color: str, fill: str | None = None, pt: float = 2.5, dashed: bool = False):
    """A free line through points given in inches, closed and filled when `fill` is a colour."""
    start, *rest = [(Inches(x), Inches(y)) for x, y in points]
    builder = page.slide.shapes.build_freeform(*start)
    builder.add_line_segments(rest, close=bool(fill))
    shape = builder.convert_to_shape()
    shape.shadow.inherit = False
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = page.color(fill)
        etree.SubElement(shape.fill._xPr.find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", "55000")  # the curves behind stay visible
        shape.line.fill.background()
    else:
        shape.fill.background()
        shape.line.color.rgb, shape.line.width = page.color(color), Pt(pt)
        if dashed:
            shape.line.dash_style = MSO_LINE.DASH
    return shape


def _sketch_distributions(page: _Page, data: dict, rect) -> str | None:
    """Bell curves on one axis: where each group lies, how wide it is, and where one value falls."""
    panels = [p for p in data.get("panels") or [] if isinstance(p, dict)] or [data]
    if len(panels) > 3:
        return "distributions takes at most 3 panels"
    every = []
    for panel in panels:
        curves = [c for c in panel.get("curves") or [] if isinstance(c, dict)]
        if not 1 <= len(curves) <= 4 or not all(_numbers([c.get("mean"), c.get("sd"), c.get("weight", 1)]) and c.get("mean") is not None and (c.get("sd") or 0) > 0 for c in curves):
            return "distributions needs 1 to 4 `curves`, each with `label`, `mean`, `sd` above 0, and maybe `weight`"
        every.append(curves)
    flat = [c for curves in every for c in curves]
    low, high = min(c["mean"] - 3.2 * c["sd"] for c in flat), max(c["mean"] + 3.2 * c["sd"] for c in flat)
    marker = data.get("marker") if isinstance(data.get("marker"), dict) and _numbers([data["marker"].get("x")]) else None
    if marker:
        low, high = min(low, marker["x"]), max(high, marker["x"])
    left, top, width, height = rect
    pt, tick = _small(page)
    gap, tall = 0.45, height
    wide = (width - gap * (len(panels) - 1)) / len(panels)
    grid = [low + (high - low) * k / 120 for k in range(121)]

    def density(c, x):
        return c.get("weight", 1) * math.exp(-0.5 * ((x - c["mean"]) / c["sd"]) ** 2) / c["sd"]
    peak = max(sum(density(c, x) for c in curves) for curves in every for x in grid)
    for panel, curves, k in zip(panels, every, range(len(panels))):
        x0 = left + k * (wide + gap)
        y0 = top
        if panel is not data and panel.get("title"):
            y0 += page.text((x0, y0, wide, 0.7), [str(panel["title"])], [pt + 2, pt], "panel title", bold=True, color="accent") + 0.05
        axis = top + tall - tick * LINE - (tick * LINE if data.get("unit") else 0) - 0.12
        room = axis - y0 - (0.95 if marker else 0.45)

        def at(x, y):
            return x0 + (x - low) / (high - low) * wide, axis - y / peak * room  # noqa: B023 (used at once)
        inks = ("chart_context", "accent", "chart_2", "chart_3")
        chosen = [("accent" if c.get("highlight") else "chart_context") if any(c.get("highlight") for c in curves) else inks[(i + 1) % 4] for i, c in enumerate(curves)]
        for c, ink in zip(curves, chosen):
            line = [at(x, density(c, x)) for x in grid]
            _outline(page, [(line[0][0], axis), *line, (line[-1][0], axis)], ink, fill=ink)
            _outline(page, line, ink, pt=2.75)
        if len(curves) > 1 and data.get("sum", True):
            _outline(page, [at(x, sum(density(c, x) for c in curves)) for x in grid], "text", pt=2, dashed=True)
        page.rule(x0, axis, x0 + wide, axis, "muted", 1.5)
        # Names above the peaks: pushed apart when the peaks are close.
        names = [str(c.get("label") or "") for c in curves]
        widths = [min(_width(n, pt, True) + 0.15, wide / len(curves)) for n in names]
        order = sorted(range(len(curves)), key=lambda i: curves[i]["mean"])
        spots, edge = {}, x0
        for i in order:
            spots[i] = max(edge, at(curves[i]["mean"], 0)[0] - widths[i] / 2)
            edge = spots[i] + widths[i] + 0.1
        over = max(0.0, edge - 0.1 - (x0 + wide))
        for i in reversed(order):
            spots[i] -= over
            before = order[order.index(i) - 1] if order.index(i) else None
            over = max(0.0, spots[before] + widths[before] + 0.1 - spots[i]) if before is not None else 0
        if marker and (panel is data or marker.get("panel", k) == k):  # a name never lies on the line of the marker
            cut = at(marker["x"], 0)[0]
            for i, c in enumerate(curves):
                if spots[i] - 0.1 < cut < spots[i] + widths[i] + 0.1:
                    spots[i] = min(cut + 0.12, x0 + wide - widths[i]) if c["mean"] >= marker["x"] else max(cut - 0.12 - widths[i], x0)
        for i, c in enumerate(curves):
            crest = min(at(x, sum(density(o, x) for o in curves))[1] for x in grid if abs(x - c["mean"]) <= c["sd"])
            if names[i]:
                rows = _measure(names[i], widths[i], pt, True)[0]
                page.text((spots[i], crest - rows - 0.08, widths[i], rows), [names[i]], [pt], "name of a curve", bold=True, align="center",
                          color="text" if chosen[i] == "chart_context" else chosen[i] if chosen[i] != "chart_3" else "explain")
            x = at(c["mean"], 0)[0]
            page.rule(x, axis, x, axis + 0.08, "muted", 1.5)
            page.text((x - 0.6, axis + 0.08, 1.2, tick * LINE), [f"{c['mean']:g}"], [tick], align="center")
        if marker and (panel is data or marker.get("panel", k) == k):
            x, words = at(marker["x"], 0)[0], str(marker.get("label") or f"{marker['x']:g}")
            span = _width(words, pt, True) + 0.3
            spot = min(max(x - span / 2, x0), x0 + wide - span)
            page.rule(x, y0 + 0.4, x, axis, "limit", 2.5)
            page.fill(page.block((spot, y0, span, 0.42), "highlight").text_frame, [words], pt, "on_highlight", bold=True, align="center", anchor="middle")
        if data.get("unit"):
            page.text((x0, axis + 0.1 + tick * LINE, wide, tick * LINE), [str(data["unit"])], [tick], align="center", color="muted")
    return None


def _sketch_exchange(page: _Page, data: dict, rect) -> str | None:
    """Two or three blocks and what they send to each other. A link says who gives what."""
    blocks = [b for b in data.get("blocks") or [] if isinstance(b, dict) and b.get("name")]
    links = [k for k in data.get("links") or [] if isinstance(k, dict)]
    pairs = [(k.get("from"), k.get("to"), str(k.get("label") or "")) for k in links]
    if not 2 <= len(blocks) <= 3 or not pairs or not all(a in range(len(blocks)) and b in range(len(blocks)) and abs(a - b) == 1 for a, b, _ in pairs):
        return "exchange needs 2 or 3 `blocks` with `name`, and `links` between neighbours: {from: 0, to: 1, label: ...} (blocks count from 0)"
    left, top, width, height = rect
    small, least = _small(page)
    words = max((_width(_plain(label), small, True) for *_, label in pairs), default=1.5)
    gap = min(max(1.7, words / 2 + 0.7), width * (0.26 if len(blocks) == 2 else 0.18))
    wide = (width - gap * (len(blocks) - 1)) / len(blocks)
    ends = [(str(b.get("input") or ""), str(b.get("output") or "")) for b in blocks]
    above, below = (0.62 + 0.36 if any(e[side] for e in ends) else 0.0 for side in (0, 1))
    y, tall = top + above, height - above - below
    details = [[str(d) for d in (b["detail"] if isinstance(b.get("detail"), list) else [b.get("detail")]) if d] for b in blocks]

    def need(pt):
        return max(_tile_height((str(b["name"]), d, len(d) > 1), wide - 0.5, pt) for b, d in zip(blocks, details)) + 0.4
    pt, fits = _fit(need, tall, page.deck.text_sizes())
    if not fits:
        page.warn(f"illustration text overflows, shrunk to {pt:g}pt: shorten `detail`")
    chosen = next((k for k, b in enumerate(blocks) if b.get("highlight")), None)
    for k, (block, lines) in enumerate(zip(blocks, details)):
        x = left + k * (wide + gap)
        strong = k == chosen and not page.focus
        page.focus = page.focus or strong
        ground = ("accent", "key", "on_accent") if strong else (("accent_tint", "accent", "text"), ("explain_tint", "explain", "text"), ("surface", "accent", "text"))[k]
        page.tile((x, y, wide, tall), (str(block["name"]), lines, len(lines) > 1), pt, ground, (0.25, 0.2, 0.25, 0.2), anchor="middle")
        for text, place, line in ((ends[k][0], top, (top + 0.62, y)), (ends[k][1], y + tall + 0.36, (y + tall, y + tall + 0.36))):
            if text:
                shape = page.block((x + 0.3, place, wide - 0.6, 0.62), "surface", "accent_mid")
                size, _ = _fit(lambda s: _stack([text], wide - 0.8, s), 0.6, [small, least])  # noqa: B023
                page.fill(shape.text_frame, [text], size, align="center", anchor="middle", margins=(0.1, 0, 0.1, 0))
                page.rule(x + wide / 2, line[0], x + wide / 2, line[1], "accent", 3, arrow=True)
    for k in range(len(blocks) - 1):
        here = [p for p in pairs if {p[0], p[1]} == {k, k + 1}]
        for n, (a, b, label) in enumerate(here):
            x0, x1 = left + k * (wide + gap) + wide + 0.08, left + (k + 1) * (wide + gap) - 0.08
            level = y + tall * (n + 1) / (len(here) + 1) + 0.15
            page.rule(*((x0, level, x1, level) if b > a else (x1, level, x0, level)), "accent", 4, arrow=True)
            rows = _measure(label, gap - 0.2, small, True)[0]
            page.text((x0, level - rows - 0.08, gap - 0.16, rows), [label], [small], "label of a link", bold=True, align="center", color="accent")
    return None


def _sketch_grid(page: _Page, data: dict, rect) -> str | None:
    """Observed and missing values, one cell each: null is a missing value."""
    names, times = [str(v) for v in data.get("rows") or []], [str(v) for v in data.get("columns") or []]
    cells = data.get("cells") or []
    if not (1 <= len(names) <= 7 and 2 <= len(times) <= 12 and len(cells) == len(names) and all(isinstance(r, list) and len(r) == len(times) for r in cells)):
        return "grid needs `rows` (1 to 7 names), `columns` (2 to 12 names) and `cells`: one list for each row, one value for each column, null when it is missing"
    left, top, width, height = rect
    pt, least = _small(page)
    pt += 2
    ask = min(max(_width(n, pt, True) for n in names) + 0.25, width * 0.3)
    legend = data.get("legend") if isinstance(data.get("legend"), dict) else {}
    foot = 0.55 if legend else 0.0
    gap, head = 0.08, least * LINE + 0.12
    wide = (width - ask - gap * (len(times) - 1)) / len(times)
    tall = min((height - head - foot - gap * (len(names) - 1)) / len(names), 1.25)
    if wide < 0.45 or tall < 0.4:
        return "grid has too many rows or columns for this place: show a part of it"
    longest = max((_width(_plain(str(v)), pt) for row in cells for v in row if v is not None), default=0)
    size = pt if longest <= wide - 0.1 else least
    for k, name in enumerate(times):
        page.text((left + ask + k * (wide + gap), top, wide, head), [name], [least], "column of the grid", align="center", color="muted")
    for i, (name, row) in enumerate(zip(names, cells)):
        y = top + head + i * (tall + gap)
        page.text((left, y, ask, tall), [name], [pt], "row of the grid", bold=True, color="accent", anchor="middle")
        for k, value in enumerate(row):
            shape = page.block((left + ask + k * (wide + gap), y, wide, tall), "highlight" if value is None else "accent_tint")
            page.fill(shape.text_frame, ["?" if value is None else str(value)], pt + 4 if value is None else size, "on_highlight" if value is None else "text",
                      bold=value is None, align="center", anchor="middle")
    x, y = left + ask, top + head + len(names) * (tall + gap) + 0.12
    for key, fill in (("observed", "accent_tint"), ("missing", "highlight")):
        if legend.get(key):
            page.block((x, y + 0.04, 0.26, 0.26), fill)
            span = _width(str(legend[key]), least) + 0.2
            page.text((x + 0.36, y, span, 0.34), [str(legend[key])], [least], "legend", anchor="middle")
            x += 0.36 + span + 0.4
    return None


def _sketch_shift(page: _Page, data: dict, rect) -> str | None:
    """The same groups before and after a step, as bars on one scale."""
    labels = [str(v) for v in data.get("labels") or []]
    sides = [data.get(k) if isinstance(data.get(k), dict) else {} for k in ("before", "after")]
    if not 2 <= len(labels) <= 6 or not all(_numbers(s.get("values") or [None]) and len(s.get("values") or []) == len(labels) and None not in s["values"] and min(s["values"]) >= 0 for s in sides):
        return "shift needs `labels` (2 to 6), and `before` and `after`, each with `label` and one value from 0 up for each label"
    left, top, width, height = rect
    pt, least = _small(page)
    between, most = 1.3, max(max(s["values"]) for s in sides) or 1
    half = (width - between) / 2
    head = max(_measure(str(s.get("label") or ""), half - 0.4, pt + 2, True)[0] for s in sides) + 0.35
    for k, side in enumerate(sides):
        x = left + k * (half + between)
        page.block((x, top, half, height), "surface" if k == 0 else "accent_tint")
        page.text((x + 0.2, top + 0.15, half - 0.4, head), [str(side.get("label") or "")], [pt + 2, pt], "name of a side", bold=True, color="muted" if k == 0 else "accent")
        slot = (half - 0.4) / len(labels)
        base = top + height - least * LINE - 0.25
        room = base - top - head - pt * LINE - 0.2
        best = max(range(len(labels)), key=lambda n: side["values"][n])  # noqa: B023
        for n, (label, value) in enumerate(zip(labels, side["values"])):
            bar, spot = max(0.03, room * value / most), x + 0.2 + n * slot
            page.block((spot + slot * 0.16, base - bar, slot * 0.68, bar), ("accent" if n == best else "chart_context") if k else "chart_context")
            page.text((spot, base - bar - pt * LINE - 0.04, slot, pt * LINE), [f"{value:g}"], [pt], "value", bold=True, align="center")
            page.text((spot, base + 0.08, slot, least * LINE), [label], [least], "label of a bar", align="center")
    _arrow_tile(page, left + half + between / 2, top + height / 2, 0.8)
    if data.get("label"):
        rows = _measure(str(data["label"]), between - 0.1, least)[0]
        page.text((left + half + 0.05, top + height / 2 + 0.5, between - 0.1, rows), [str(data["label"])], [least], "label of the step", align="center", color="muted")
    return None


def _sketch_proportion(page: _Page, data: dict, rect) -> str | None:
    """One bar cut in parts: how a whole is divided (days of a series, train and test, share of errors)."""
    parts = [p for p in data.get("parts") or [] if isinstance(p, dict)]
    if not 2 <= len(parts) <= 5 or not all(isinstance(p.get("value"), (int, float)) and p["value"] > 0 and p.get("label") for p in parts):
        return "proportion needs 2 to 5 `parts`, each with `label` and a `value` above 0"
    left, top, width, height = rect
    pt, least = _small(page)
    unit, total = str(data.get("unit") or ""), sum(p["value"] for p in parts)
    words = [max(_width(word, pt + 2, True) for word in str(p["label"]).split() or [""]) + 0.25 for p in parts]
    spans = [max(width * p["value"] / total, 1.25, word) for p, word in zip(parts, words)]  # a small part stays readable
    largest = max(range(len(parts)), key=spans.__getitem__)
    spans[largest] -= sum(spans) - width  # the largest part gives the room
    if spans[largest] < words[largest]:
        return "proportion has no room for its labels: shorten them"
    labels = [max(_measure(str(p["label"]), s - 0.15, pt + 2, True)[0], 0) for p, s in zip(parts, spans)]
    tall = min(1.9, height - max(labels) - 0.2)
    if tall < 0.7:
        return "proportion has no room for its labels: shorten them"
    chosen = next((k for k, p in enumerate(parts) if p.get("highlight")), None)
    x = left
    y = top + min(0.4, max(0.0, height - tall - max(labels) - 0.2) / 2)
    for k, (part, span) in enumerate(zip(parts, spans)):
        ground = ("highlight", "on_highlight") if k == chosen else (("accent_mid", "text"), ("accent_tint", "text"), ("surface", "text"))[k % 3]
        shape = page.block((x, y, span, tall), ground[0])
        words = f"{part['value']:g}" + (f" {unit}" if unit else "")
        size = next((s for s in (44, 36, 30, 24, 20) if _width(words, s, True) <= span - 0.2), 18)
        page.fill(shape.text_frame, [words], size, ground[1], bold=True, align="center", anchor="middle")
        page.text((x + 0.05, y + tall + 0.12, span - 0.1, max(labels) + 0.05), [str(part["label"])], [pt + 2, pt], "label of a part", bold=True, align="center",
                  color="accent")
        x += span
    return None


# type: (how to draw it, does it need the whole width?, least height in inches)
ILLUSTRATIONS = {"distributions": (_sketch_distributions, False, 2.8), "exchange": (_sketch_exchange, True, 2.3), "grid": (_sketch_grid, False, 2.2),
                 "shift": (_sketch_shift, True, 2.5), "proportion": (_sketch_proportion, True, 1.5)}


def _sketch(data: dict) -> tuple[bool, float]:
    """(does it need the whole width?, least height) of the illustration of this slide."""
    kind = data["illustration"].get("type") if isinstance(data.get("illustration"), dict) else ""
    return ILLUSTRATIONS[kind][1:] if kind in ILLUSTRATIONS else (False, 2.0)


# ---------------------------------------------------------------------------
# 4. Putting a slide together
# ---------------------------------------------------------------------------

def _evidence(page: _Page) -> list[tuple[str, dict | None]]:
    data = page.data
    found: list[tuple[str, dict | None]] = []
    if data.get("milestones"):
        found.append(("milestones", None))
    elif str(data["layout"]).startswith("diagram_"):
        found.append(("diagram", None))
        return found + [("image", image) for image in data["images"]]
    if data.get("columns"):
        found.append(("columns", None))
    if data.get("math_latex") or data.get("math_png_path"):
        found.append(("formula", None))
    found += [(key, None) for key in ("table", "chart", "illustration") if data.get(key)]
    found += [("image", image) for image in data["images"]]
    found += [(key, None) for key in ("code_block", "quote") if data.get(key)]
    return found


def _draw(page: _Page, kind: str, image: dict | None, rect, paired: bool = False) -> bool:
    if kind == "image":
        return _draw_image(page, rect, image, paired)
    return {"formula": _draw_formula, "table": _draw_table, "chart": _draw_chart, "diagram": _draw_diagram,
            "code_block": _draw_code, "quote": _draw_quote, "illustration": _draw_illustration, "columns": _draw_sides, "milestones": _draw_milestones}[kind](page, rect)


def _formula_band(page: _Page, room: float, width: float) -> float:
    try:
        wide, tall = formula_size(page.data.get("math_latex") or "", FORMULA_PT)
        return min(room, max(1.5, tall * min(1.0, (width - 0.5) / wide) + 0.6))
    except MathRenderError:
        return min(room, 2.0)


def _columns(area, share: float) -> tuple[tuple, tuple]:
    left, top, width, height = area
    first = (width - GAP) * share
    return (left, top, first, height), (left + first + GAP, top, width - GAP - first, height)


def _callout_height(page: _Page, width: float) -> float:
    """Height of the dark band that holds the conclusion, down to the bottom edge of the slide."""
    return min(1.6, _stack([page.data["callout"]], width, page.deck.body_pt, bold=True) + 0.3 + _shelf_low(page))


def _draw_callout(page: _Page, area) -> tuple[float, float, float, float]:
    """One conclusion on a dark band along the bottom edge. Returns the area above it."""
    left, top, width, height = area
    x0, x1, low = _edges(page)
    room = _callout_height(page, width)
    y = low - room
    page.callout, page.focus = [page.block((x0, y, x1 - x0, room), "accent")], True
    pad = max(0.0, TILE_PAD - (left - x0))  # inside a school template the band starts at the text margin
    box = page.slide.shapes.add_textbox(*(Inches(v) for v in (left + pad, y, width - 2 * pad, room)))
    pt, fits = _fit(lambda size: _stack([page.data["callout"]], width - 2 * pad, size, bold=True), room - 0.2, page.deck.steps("body"))
    if not fits:
        page.warn(f"callout overflows, shrunk to {pt:g}pt: shorten it")
    page.fill(box.text_frame, [page.data["callout"]], pt, "on_accent", bold=True, anchor="middle", mark="key")
    page.callout.append(box)
    page.drawn.add("callout")
    return left, top, width, y - GAP - top


def _body(page: _Page, area, holder) -> str:
    """Draw everything between the title and the footer. Returns a short name of the composition."""
    data, deck = page.data, page.deck
    left, top, width, height = area
    layout, kind = data["layout"], _kind_of_content(page)
    evidence = _evidence(page)
    if page.composition in PANEL and page.composition != "anatomy":
        return _draw_panel(page, page.composition)
    if page.composition == "anatomy":
        return _draw_anatomy(page)
    if page.composition == "blackboard":
        return _draw_blackboard(page)
    if page.composition == "statement":
        return _draw_statement(page, area)
    if page.composition == "full":
        return _draw_full(page, area)
    if page.composition == "bento":
        return _draw_bento(page, area, kind)
    own_callout = layout.startswith("diagram_") and not _own_pipeline(data) and not data.get("milestones")
    if data.get("callout") and not own_callout:
        area = _draw_callout(page, area)
        left, top, width, height = area

    if page.composition == "versus":
        return _draw_versus(page, area)
    if page.composition in ("ledger", "pillars", "stairs"):
        pairs = [_pair(item) for item in page.bullets]
        x0, x1, low = _edges(page)
        low = page.callout[0].top / EMU if page.callout else low
        if page.composition == "ledger":
            _draw_ledger(page, pairs, x0, x1, top, low)
        else:
            _draw_pillars(page, pairs, top, low, STAIR if page.composition == "stairs" else 0.0)
        return page.composition

    if len(evidence) > 2:
        page.warn(f"{len(evidence) - 2} more block(s) of evidence NOT on the slide ({', '.join(k for k, _ in evidence[2:])}): split the slide")
        page.drawn.update({"image": "images"}.get(k, k) for k, _ in evidence[2:])
        evidence = evidence[:2]
    page.drawn.update("images" for kind, _ in evidence if kind == "image")
    if data.get("symbols"):
        page.drawn.add("symbols")  # among the notes
    if layout in DIAGRAMS_WITH_OWN_TEXT:
        page.drawn.add("bullets")
    text = bool(page.bullets) and "bullets" not in page.drawn
    side = text or bool(data.get("hero_metric"))

    if not evidence:
        if data.get("hero_metric"):
            panel, beside = _columns(area, 0.42) if text else (area, None)
            inside = panel[2] - 0.6
            need = max(page.hero_height(inside, 80) + 0.7, page.points_height(beside[2], deck.body_pt) if beside else 0)
            tall = min(height, max(0.8 * height, need))
            dark, page.focus = not page.focus, True
            page.block((*panel[:3], tall), "accent" if dark else "surface")
            page.draw_hero((left + 0.3, top + (tall - page.hero_height(inside, 80)) / 2, inside, tall - 0.5), 80, *(("key", "on_accent") if dark else ()))
            if beside:
                page.draw_points((*beside[:3], tall), larger=2)
            _raise_callout(page, top + tall)
            return "number"
        name, bottom = _text_only(page, area, holder)
        _raise_callout(page, bottom)
        return name

    if len(evidence) == 2:
        page.boxed = page.side_height(width, True) <= height * 0.45
        room = min(page.side_height(width, True) + 0.05, height * 0.45) + GAP if side else 0
        halves = _columns((left, top, width, height - room), 0.5)
        if all(kind in ("image", "formula") for kind, _ in evidence):  # the text follows them closely
            tall = max(_image_height(image, halves[0][2], height - room) if kind == "image" else _formula_band(page, height - room, halves[0][2])
                       for kind, image in evidence)
            height = tall + room
            halves = _columns((left, top, width, tall), 0.5)
        for (kind, image), rect in zip(evidence, halves):
            if kind == "formula" and not all(kind in ("image", "formula") for kind, _ in evidence):
                rect = (*rect[:3], _formula_band(page, rect[3], rect[2]))
            _draw(page, kind, image, rect, paired=all(kind == "image" for kind, _ in evidence))
        if side:
            start = top + height - room + GAP
            page.draw_side((left, start, width, area[1] + area[3] - start), across=True)
        return "two blocks"

    kind, image = evidence[0]
    if not side:
        if kind == "formula":
            band = _formula_band(page, height, width)
            area = (left, top + min(0.6, (height - band) / 2), width, band)
        before = len(page.slide.shapes)
        _draw(page, kind, image, area)
        _raise_callout(page, max(_shape_ends(page, before), default=top))
        return kind

    # One block of evidence and text: in cards when the evidence keeps its size, else without them.
    for page.boxed, page.plan_pt in ((True, deck.body_pt), (True, deck.body_pt - 2), (False, deck.body_pt)):
        stacked, beside, enough = _arrange(page, area, kind, image)
        if enough:
            break
    if stacked:
        below = page.side_height(width, True) + 0.05
        room = max(height - below - GAP, height * 0.4)
        if kind == "formula":
            band = _formula_band(page, room, width)
            room = min(band + 0.9, band + max(0.0, room - band) * 0.5)
        elif kind == "table":
            room = min(room, _table_height(page, width, deck.body_pt) * 1.4)
        elif kind == "image":
            room = _image_height(image, width, room)
        elif kind == "quote":
            room = min(room, _stack(_quote_items(data["quote"]), width - 0.8, 24, 10) + 0.6)
        elif _own_pipeline(data):
            usual = _pipeline_need(page, width)
            room = min(room, usual + max(0.0, room - usual) * 0.4, usual * 1.3)
        before = len(page.slide.shapes)
        _draw(page, kind, image, (left, top, width, room))
        if kind in ("columns", "milestones", "table"):
            room = max(_shape_ends(page, before), default=top) - top
        end = page.draw_side((left, top + room + GAP, width, height - room - GAP), across=True)
        _raise_callout(page, end)
        return f"{kind} above text"
    first, second = _columns(area, beside or 0.5)
    if kind == "image" and layout == "bullets":  # a concept: read first, then look (design B7)
        second, first = _columns(area, 1 - (beside or 0.5))
    if kind == "table":
        first = (*first[:3], min(first[3], _table_height(page, first[2], deck.body_pt) * 1.4))
    elif kind == "image" and _picture_ratio(image.get("path")):  # the frame follows the picture, but never ends far above the text
        first = (*first[:3], min(height, max(_image_height(image, first[2], height), page.side_height(second[2]))))
        second = (*second[:3], first[3])
    before = len(page.slide.shapes)
    _draw(page, kind, image, first)
    page.draw_side(second)
    if kind != "chart":
        _raise_callout(page, max(_shape_ends(page, before), default=top))
    return f"{kind} beside text"


def _pipeline_need(page: _Page, width: float) -> float:
    rows = 1 if len(_stages(page.data)) <= 5 else 2
    return rows * max(_pipeline_least(rows), _pipeline_height(page, width, _pipeline_sizes(page, width)[0])[0]) + 0.45 * (rows - 1)


def _arrange(page: _Page, area, kind: str, image: dict | None) -> tuple[bool, float | None, bool]:
    """(text below the evidence?, share of the width for the evidence when the text stands beside it, does the evidence keep a good size?)"""
    data, deck = page.data, page.deck
    width, height = area[2:]
    room = height - page.side_height(width, True) - 0.05 - GAP
    fitting = [s for s in (0.675, 0.587, 0.5) if page.side_height(_columns(area, s)[1][2]) <= height]
    beside = fitting[0] if fitting else None
    stacked = kind in ("formula", "diagram", "quote", "columns", "milestones") or kind == "illustration" and _sketch(data)[0]
    least = _sketch(data)[1] if kind == "illustration" else 0.5 * height
    if kind == "table":
        usual, floor = deck.sizes["appendix_table" if page.appendix else "table"]
        least = _table_height(page, width, floor)
        fits_beside = [s for s in fitting if _table_height(page, _columns(area, s)[0][2], floor) <= height]
        small = sum(_natural_widths(*_table_shape(page, data["table"]), usual)) <= 0.5 * width  # it would look lost at full width
        stacked = least <= room and not data.get("hero_metric") and not (small and page.points[1]) or not fits_beside
        beside = 0.587 if small and 0.587 in fits_beside else fits_beside[0] if fits_beside else beside
        least = _table_height(page, width, usual)
    elif kind == "image" and _picture_ratio(image.get("path")):
        ratio = _picture_ratio(image["path"])

        def shown(w, h):
            return min(w, h * ratio) if h > 0 else 0
        best = max(fitting, default=None, key=lambda s: shown(_columns(area, s)[0][2], height))
        stacked = best is None or shown(width, room) > 1.1 * shown(_columns(area, best)[0][2], height)
        beside, least = best or beside, min(0.5 * height, _image_height(image, width, height))
        if not stacked and page.boxed:
            page.boxed = False
            open_room = [shown(_columns(area, s)[0][2], height) for s in (0.675, 0.587, 0.5) if page.side_height(_columns(area, s)[1][2]) <= height]
            page.boxed = True
            if shown(_columns(area, best)[0][2], height) < 0.82 * max(open_room, default=0):
                beside = None
    elif kind == "formula":
        try:
            wide, tall = formula_size(data.get("math_latex") or "", FORMULA_MIN_PT)
            readable = tall * min(1.0, (width - 0.5) / wide) + 0.4  # room for the equation at its smallest size
        except MathRenderError:
            readable = 2.0
        least = min(0.8 * _formula_band(page, height, width), max(readable, 0.48 * height))
    elif kind == "columns":
        least = _sides_height(_sides(data), (width - GAP * (len(_sides(data)) - 1)) / max(1, len(_sides(data))), deck.body_pt) if _sides(data) else 0
    elif kind == "milestones":
        points = _milestones(data)
        least = _milestones_height(points, (width - 0.2 * (len(points) - 1)) / len(points), deck.sizes["diagram"][0]) if points else 0
    elif _own_pipeline(data):
        least = _pipeline_need(page, width)
    elif kind == "quote":
        least = 0.0
    return stacked, beside, room >= least if stacked else beside is not None


def _shape_ends(page: _Page, first: int = 0) -> list[float]:
    """Where each shape added after the first ones ends. For a text box: where its text ends."""
    return [page.ends.get(s.shape_id, (s.top + s.height) / EMU) for s in list(page.slide.shapes)[first:]]


def _raise_callout(page: _Page, bottom: float) -> None:
    """The dark band of the conclusion grows towards the content above it, instead of leaving a white gap."""
    if page.callout:
        up = min(max(0, page.callout[0].top - Inches(bottom + 0.35)), Inches(1.0))
        for shape in page.callout:
            shape.top, shape.height = shape.top - up, shape.height + up


def _text_only(page: _Page, area, holder) -> tuple[str, float]:
    """Slide without evidence. Returns the composition and where it ends."""
    left, top, width, height = area
    layout, items = page.data["layout"], page.bullets
    if not items:
        return "empty", top
    if layout == "toc":
        return "contents", _contents(page, area, items)
    if layout == "references":
        return "references", _references(page, area, items + _picture_credits(page.deck, items), holder)
    split = [_pair(item) for item in items]
    if layout in ("cards", "qa") and not all(split):
        page.warn(f"layout '{layout}' needs every bullet as '**Label:** text': drawn as a list")
    elif layout == "cards" and not 2 <= len(items) <= 6:
        page.warn("layout 'cards' takes 2 to 6 bullets: drawn as a list")
    elif all(split) and 2 <= len(items) <= 6:
        return _cards(page, area, split)
    # Plain sentences: one quiet block, the text larger and airier when there are few words.
    if not any(split) and layout not in ("cards", "qa") and not page.appendix:
        page.hint("bullets without a label: write '**Label:** text', so the reader finds each point at once")
    pad, sizes = 0.4, page.deck.text_sizes(4)
    room = (left + pad, top + 0.35, min(width - 2 * pad, 11.0), height - 0.7)
    airy = _stack(items, room[2] - 0.28, sizes[0], 18) <= room[3] * 0.8
    gap = 18 if airy else 10
    panel = page.block((left, top, width, height), "accent_tint")
    used = page.draw_bullets(room, sizes if airy else page.deck.text_sizes(), gap, holder)
    tall = min(height, max(used + 0.8, 0.62 * height))
    panel.height = Inches(tall)
    page.ends[panel.shape_id] = top + 0.35 + used  # an empty lower half of the block is still empty
    if holder is not None:
        holder.fill.background()  # the panel is behind it
    return "text", top + tall


def _references(page: _Page, area, items: list[str], holder) -> float:
    """'[1]' in its own column, so the eye finds a number at once. A few works: one coloured row for each."""
    left, top, width, height = area
    found = [re.match(r"(\[\d+\]|" + re.escape(page.deck.words["pictures"]) + r"):?\s*(.+)", item, re.S) for item in items]
    if 1 <= len(items) <= 5 and all(found):
        pairs, (x0, x1, low), sizes = [(m[1], m[2]) for m in found], _edges(page), page.deck.steps("references")
        if sum(_ledger_plan(page, pairs, sizes[-1], x0, x1)[1]) <= low - top:
            return _draw_ledger(page, pairs, x0, x1, top, low, sizes)
    hang = 0.65
    pt, fits = _fit(lambda size: sum(_measure(item, width - hang, size)[0] for item in items) + 10 / 72 * (len(items) - 1), height, page.deck.steps("references"))
    if not fits:
        page.warn(f"references overflows at {page.deck.sizes['references'][1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    box = holder if holder is not None else page.slide.shapes.add_textbox(0, 0, 0, 0)
    box.left, box.top, box.width, box.height = (Inches(v) for v in area)
    page.fill(box.text_frame, [re.sub(r"^(\[\d+\])\s*", "**\\1**\t", item) for item in items], pt, gap=10)
    for paragraph, item in zip(box.text_frame.paragraphs, items):
        if re.match(r"\[\d+\]", item):
            paragraph._p.pPr.set("marL", str(Inches(hang)))
            paragraph._p.pPr.set("indent", str(-Inches(hang)))
            paragraph.runs[0].font.color.rgb = page.color("accent")
    page.drawn.add("bullets")
    page.ends[box.shape_id] = end = top + sum(_measure(item, width - hang, pt)[0] for item in items) + 10 / 72 * (len(items) - 1)
    return end


def _cards(page: _Page, area, pairs: list[tuple[str, str]]) -> tuple[str, float]:
    """A grid of equal blocks: two or four in two columns, three, five or six in three."""
    left, top, width, height = area
    base, tiles = page.deck.body_pt, [(a, [b], False) for a, b in pairs]
    columns = {2: 2, 4: 2}.get(len(pairs), 3)
    rows = math.ceil(len(pairs) / columns)
    wide = (width - BENTO_GAP * (columns - 1)) / columns
    room = (height - BENTO_GAP * (rows - 1)) / rows

    def needed(pt):
        return max(_tile_height(tile, wide - 2 * TILE_PAD, pt) for tile in tiles) + 0.5
    sizes = page.deck.text_sizes(4)
    pt, fits = _roomy(needed, room, sizes, base)
    if not fits:
        page.warn(f"cards overflow at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten them")
    tall, grounds = min(room, max(needed(pt) * 1.5, 0.45 * room, 1.9)), page.grounds(tiles)
    for i, (tile, ground) in enumerate(zip(tiles, grounds)):
        row, k = divmod(i, columns)
        last = wide if i + 1 < len(tiles) or k + 1 == columns else width - k * (wide + BENTO_GAP)  # no hole after the last one
        page.tile((left + k * (wide + BENTO_GAP), top + row * (tall + BENTO_GAP), last, tall), tile, pt, ground, (TILE_PAD, 0.26, TILE_PAD, 0.2))
    page.drawn.add("bullets")
    return "cards", top + rows * tall + BENTO_GAP * (rows - 1)


def _contents(page: _Page, area, items: list[str]) -> float:
    """The parts of the talk: their numbers on a dark spine at the left edge, one coloured row for each."""
    left, top, width, height = area
    deck, (x0, x1, low) = page.deck, _edges(page)
    split = [_pair(item) or (item, "") for item in items]
    split = [(re.sub(rf"^\s*{k}\s*[.):]\s*", "", label), body) for k, (label, body) in enumerate(split, start=1)]  # the number is drawn beside it
    detailed, spine = any(body for _, body in split), max(1.15, deck.x - x0 + 0.85)
    inner = x1 - x0 - spine - 0.45 - (deck.x if x1 >= deck.width - 0.01 else 0.3)
    name = min(max(_width(label, 26, True) for label, _ in split) + 0.3, inner * 0.5) if detailed else inner
    rest = inner - name - GAP

    def heights(pt):
        return [max(_stack([label], name, pt + 2, bold=True), _stack([body], rest, pt - 2) if body else 0) + 0.26 for label, body in split]
    pt, fits = _roomy(lambda size: sum(heights(size)), low - top, deck.text_sizes(), 24)
    if not fits:
        page.warn(f"contents overflow at {page.deck.sizes['body'][1]}pt, shrunk to {pt:g}pt: name the main parts only")
    spare = max(0.0, low - top - sum(heights(pt))) / len(split)
    page.block((x0, top, spine, low - top), "accent")
    for i, ((label, body), tall) in enumerate(zip(split, heights(pt))):
        tall += spare
        if i % 2:
            page.block((x0, top, spine, tall), "accent_deep")
        page.block((x0 + spine, top, x1 - x0 - spine, tall), "surface" if i % 2 else "accent_tint")
        page.text((max(x0 + 0.15, left - 0.1), top, spine - (left - x0) + 0.0, tall), [str(i + 1)], [36], bold=True, color="key", anchor="middle", align="center")
        page.text((x0 + spine + 0.45, top, name, tall), [label], [pt + 2], bold=True, anchor="middle")
        if body:
            page.text((x0 + spine + 0.45 + name + GAP, top, rest, tall), [body], [pt - 2], color="muted", anchor="middle")
        top += tall
    page.drawn.add("bullets")
    return top


# ---------------------------------------------------------------------------
# 5. Compositions: how the blocks of one slide are arranged (design, section 4)
# ---------------------------------------------------------------------------
# What each composition can carry. The agent asks for one with `composition` in slide_spec.json. Without it, or when the content
# does not fit, the builder takes one that fits, in the order of the deck_type (`deck_types` of the style YAML), and not the one just used.
# Blocks touch each other and reach the edges of the slide: colour separates them, never a thin line.
#
#   cards       evidence beside or above cards; without evidence, a grid of equal cards
#   bento       one large block and smaller ones around it: the sizes say what matters most
#   margin      evidence on white, the notes as coloured blocks down the whole right edge
#   full        evidence across the slide, the notes as a coloured shelf along the bottom edge
#   spotlight   evidence (or the points) on white, a dark column on the right: the one finding, or the one number, in large type
#   anatomy     a formula, its signs explained one by one on the right edge, how to read it on the shelf below
#   blackboard  the one formula of the talk: large on a dark ground, its signs on a strip under it, then the notes
#   ledger      a dark spine on the left edge with large labels, one coloured row for each
#   pillars     two to four tall columns that touch; the number of '**Contribution 1:** ...' becomes a large numeral
#   stairs      three to five columns, each one higher and darker: every point builds on the one before
#   statement   the `callout` in very large type on a dark slide, the points on a strip under it
#   versus      two halves that touch and reach the edges of the slide
COMPOSITIONS = {"cards": ("evidence", "formula", "text", "compare", "number"), "bento": ("evidence", "text", "number"), "margin": ("evidence", "formula"),
                "full": ("evidence", "formula"), "spotlight": ("evidence", "formula", "number"), "anatomy": ("formula",), "blackboard": ("formula",),
                "ledger": ("text",), "pillars": ("text",), "stairs": ("text",), "statement": ("text",), "versus": ("compare",)}
USUAL_ORDER = {"cover": "split", "rail": True, "evidence": ["margin", "bento", "full", "spotlight", "cards"], "formula": ["anatomy", "blackboard", "margin", "full", "cards"],
               "text": ["cards", "ledger", "bento", "pillars"], "compare": ["versus", "cards"], "number": ["spotlight", "bento", "cards"]}
DARK = ("statement", "spotlight", "blackboard")  # these stop the audience: a few in a talk, never side by side
LIGHT = ("cards", "margin", "full", "anatomy")   # mostly white: at most four in a row (design, section 4.5)
WITH_TILES = ("full", "margin", "bento", "anatomy", "blackboard")  # here the `callout` becomes the dark block among the notes
PANEL = {"margin": 4.35, "spotlight": 4.8, "anatomy": 4.7}  # width of the column on the right edge
PANEL_PAD = 0.4     # from the edge of the column to its text, and from the evidence to the column
NOTES_BESIDE = 4.1  # width of the notes beside the formula on the dark ground
STAIR = 0.55        # each step is this much higher than the one before
BENTO_GAP = 0.14    # between the blocks of a bento grid
STATEMENT_PT = (44, 40, 36, 32)
HEADLINE_PT = (32, 30, 28, 26, 24)


def _kind_of_content(page: _Page) -> str:
    """'evidence', 'formula', 'text', 'compare', or 'number' for one figure and its points. Empty when the slide has only one way to be drawn:
    contents, references, plain sentences…"""
    data, evidence = page.data, _evidence(page)
    if data["layout"] in NOT_CONTENT:
        return ""
    if [k for k, _ in evidence] == ["columns"]:
        return "compare"
    if len(evidence) == 1:
        explained = page.bullets or data.get("hero_metric") or data.get("symbols")
        return "" if not explained else "formula" if evidence[0][0] == "formula" and data.get("math_latex") else "evidence"
    if evidence:
        return ""
    if data.get("hero_metric"):
        return "number" if page.bullets and not data.get("callout") else ""
    return "text" if page.bullets and all(map(_pair, page.bullets)) or data.get("callout") and page.bullets else ""


def _compose(page: _Page) -> str:
    """Choose the composition of a slide, before anything is drawn on it."""
    deck, kind, asked = page.deck, _kind_of_content(page), str(page.data.get("composition") or "").strip()
    allowed = [name for name, kinds in COMPOSITIONS.items() if kind in kinds]
    if asked and asked not in allowed:
        page.warn(f"composition '{asked}' does not exist for this content: use {' | '.join(allowed) or 'none, this slide has a layout of its own'}")
        asked = ""
    if not kind:
        return "cards"
    if asked and not _suits(page, asked, kind):
        page.warn(f"composition '{asked}' does not fit this content: shorten the text or choose another one. Drawn in another way")
        asked = ""
    if asked:
        return asked
    order = [name for name in deck.art.get(kind) or USUAL_ORDER[kind] if name in allowed]
    if page.appendix:
        order = ["full", "cards"] if kind == "evidence" else ["anatomy", "full", "cards"] if kind == "formula" else ["cards"]
    if page.data["layout"] == "qa":
        order = ["ledger", *[name for name in order if name not in ("pillars", "stairs")]]  # a whole question is too long for the head of a column
    if kind == "evidence":
        what, image = _evidence(page)[0]
        ratio = _picture_ratio(image.get("path")) if image else None
        wide = ratio > 1.9 if ratio else what == "illustration" and _sketch(page.data)[0] or what in ("milestones", "diagram")
        if ratio or what in ("illustration", "milestones", "diagram"):  # what is wide is largest across the slide, any other beside its notes
            order.sort(key=lambda name: (name == "full") != bool(wide) and name in ("full", "margin", "bento"))
    if kind == "text" and "pillars" in order and page.data["layout"] != "qa" and all((pair := _pair(b)) and _numeral(pair[0])[0] for b in page.bullets):
        order = ["pillars", *order]  # 'Question 1', 'Question 2': large numerals
    good = [name for name in dict.fromkeys(order) if _wanted(page, name) and _suits(page, name, kind, strict=True)]
    white = next((k for k, name in enumerate(reversed(deck.used)) if name not in LIGHT), len(deck.used))  # white slides just before this one

    def cost(name: str) -> float:
        """The order of the deck_type, corrected by what the audience has just seen."""
        return (order.index(name) + 6 * (deck.used[-1:] == [name]) + 2 * (name in deck.used[-3:-1]) + 0.8 * deck.used.count(name)
                + 4 * (white >= 3 and name in LIGHT))
    return min(good, key=cost) if good else next((name for name in order if _wanted(page, name) and _suits(page, name, kind)), "cards")


def _wanted(page: _Page, name: str) -> bool:
    """A dark slide is an accent: the builder uses it by itself only for a single number, a conclusion or the first formula, never twice in a row."""
    if name == "spotlight":
        return bool(page.data.get("hero_metric")) and not page.deck.loud
    if name == "blackboard":
        return not page.deck.loud and "blackboard" not in page.deck.used
    return name != "statement" or not page.deck.loud


def _title_room(page: _Page, name: str) -> tuple[float, bool]:
    """(width of the title, does the column on the right start at the top of the slide?)"""
    deck = page.deck
    if name in PANEL and not deck.with_template and not deck.logo_room():
        narrow = deck.width - PANEL[name] - PANEL_PAD - deck.x
        if _measure(page.data["title"], narrow, deck.title_pt, True)[0] <= 2 * deck.title_pt * LINE + 0.02:
            return narrow, True
    return deck.inner - deck.logo_room(), False


def _start(page: _Page, name: str) -> float:
    """Where the content begins, under the title."""
    deck = page.deck
    tall = _measure(page.data["title"], _title_room(page, name)[0], deck.title_pt, True)[0]
    return deck.top + deck.head + min(tall, 2 * deck.title_pt * LINE + 0.02) + 0.3


def _zones(page: _Page, name: str) -> tuple[tuple, tuple, tuple]:
    """(evidence, coloured column, text in the column). The column touches the edges of the slide, but stays inside a school template."""
    deck, start, high = page.deck, _start(page, name), _title_room(page, name)[1]
    bleed = not deck.with_template
    right, low = (deck.width, deck.height) if bleed else (deck.x + deck.inner, deck.bottom)
    x, top = right - PANEL[name], 0.0 if high else start
    inside = deck.top + deck.head if high and name == "spotlight" else deck.top if high else start + TILE_TOP
    last = deck.bottom if bleed else deck.bottom - 0.25
    return ((deck.x, start, x - PANEL_PAD - deck.x, deck.bottom - start), (x, top, PANEL[name], low - top),
            (x + PANEL_PAD, inside, PANEL[name] - PANEL_PAD - (deck.x - 0.1 if bleed else 0.3), last - inside))


def _suits(page: _Page, name: str, kind: str, strict: bool = False) -> bool:
    """Does the content fit this composition, with the evidence still large? `strict`: at the standard text size, and without a nearly empty column."""
    before, page.composition = page.composition, name  # some compositions show more of the data, so the notes differ
    try:
        return _suits_now(page, name, kind, strict)
    finally:
        page.composition = before


def _suits_now(page: _Page, name: str, kind: str, strict: bool) -> bool:
    data, deck = page.data, page.deck
    start, least = _start(page, name), deck.sizes["body"][1]
    area, usual = (deck.x, start, deck.inner, deck.bottom - start), deck.body_pt if strict else least
    if name == "cards":
        return kind != "text" or not data.get("callout") or len(page.bullets) <= 4
    pairs, low = [p for p in map(_pair, page.bullets) if p], _edges(page)[2]
    if data.get("callout") and name in ("ledger", "pillars", "stairs"):
        low -= _callout_height(page, area[2])
    if name == "ledger":
        return 2 <= len(pairs) == len(page.bullets) <= 5 and sum(_ledger_plan(page, pairs, least, *_edges(page)[:2])[1]) <= low - start
    if name == "pillars":
        return (2 <= len(pairs) == len(page.bullets) <= (3 if strict else 4) and _pillar_need(page, pairs, usual) <= low - start
                and all(len(a.split()) <= 5 for a, _ in pairs))
    if name == "stairs":
        return 3 <= len(pairs) == len(page.bullets) <= 5 and _pillar_need(page, pairs, usual) <= low - start - STAIR * (len(pairs) - 1)
    if name == "statement":
        return bool(data.get("callout")) and 1 <= len(page.bullets) <= 4 and _statement_plan(page, area)[3]
    if name == "versus":
        sides = _sides(data)
        if len(sides) != 2 or not all(s["title"] and s["bullets"] for s in sides) or len(page.bullets) > 3:
            return False
        shelf = _shelf_need(page, page.tiles, least, *_edges(page)[:2]) if page.bullets else 0
        return max(_half_height(s, _half_width(deck), least) for s in sides) <= low - start - shelf
    if name == "bento":
        return _bento_plan(page, area, kind, strict) is not None
    what, image = next(iter(_evidence(page)), ("number", None))
    if name == "anatomy":
        return _anatomy_plan(page, usual) is not None
    if name == "blackboard":
        return _blackboard_plan(page, usual) is not None
    if name in PANEL:
        evidence, column, inside = _zones(page, name)
        if kind == "number":
            fits = 2 <= len(pairs) == len(page.bullets) <= 5 and sum(_ledger_plan(page, pairs, usual, _edges(page)[0], column[0])[1]) <= low - start
            return fits and page.hero_height(inside[2], 96) <= inside[3]
        if what not in ("image", "chart", "table", "formula", "code_block", "illustration") or not _large_enough(page, what, image, evidence[2], evidence[3]):
            return False
        if name == "margin" and len(page.tiles) > 4:
            return False
        size = deck.sizes["table"][0]
        if strict and what == "table" and _table_height(page, evidence[2], size) > 1.1 * _table_height(page, area[2], size):
            return False  # its cells would break into more lines
        used = _headline_height(page, inside[2], usual) if name == "spotlight" else _tower_need(page, page.tiles, usual)
        return (0.4 if strict else 0) * inside[3] <= used <= (inside[3] if name == "spotlight" else column[3])
    # full: the evidence, then the shelf
    if not 1 <= len(page.tiles) <= 4 or what in ("quote", "code_block") or what == "diagram" and not _own_pipeline(data):
        return False
    room = low - start - _shelf_need(page, page.tiles, usual, *_edges(page)[:2]) - 0.35
    if what == "milestones":
        points = _milestones(data)
        return bool(points) and _milestones_height(points, (area[2] - 0.2 * (len(points) - 1)) / len(points), deck.sizes["diagram"][0]) <= room
    return room >= _pipeline_need(page, area[2]) if _own_pipeline(data) else room > 0 and _large_enough(page, what, image, area[2], room)


def _large_enough(page: _Page, what: str, image: dict | None, width: float, height: float) -> bool:
    """Is this evidence still easy to read in this room?"""
    deck, data = page.deck, page.data
    if what == "image":
        ratio = _picture_ratio(image.get("path"))
        return bool(ratio) and min(width / ratio, height) >= 0.42 * (deck.bottom - deck.start) and min(width, height * ratio) >= 0.42 * deck.inner
    if what == "table":
        shape, usual = _table_shape(page, data["table"]), deck.sizes["appendix_table" if page.appendix else "table"][0]
        return bool(shape[0] and shape[1]) and _table_height(page, width, usual) <= height and len(shape[0]) * 1.5 <= width
    if what == "formula":
        try:
            wide, tall = formula_size(data.get("math_latex") or "", FORMULA_MIN_PT + 4)
        except MathRenderError:
            return False
        return wide <= width and tall + 0.3 <= height
    if what == "illustration":
        wide, least = _sketch(data)
        return height >= least and width >= (8.0 if wide else 5.4)
    return height >= (2.9 if what == "chart" else 2.0)


def _role_ink(label: str) -> str:
    """Colour of a label that stands on white or on the quiet background."""
    return {"explain": "explain", "limit": "limit"}.get(_role(label), "accent")


def _edges(page: _Page) -> tuple[float, float, float]:
    """(left, right, bottom) of the blocks that reach the edges. A school template keeps them inside its own frame."""
    deck = page.deck
    return (deck.x, deck.x + deck.inner, deck.bottom) if deck.with_template else (RAIL if deck.parts else 0.0, deck.width, deck.height)


def _shelf_slots(page: _Page, tiles: list, x0: float, x1: float, equal: bool = False) -> list[tuple[float, float, float, float]]:
    """(left, width, margin on the left, margin on the right) of each block. The first text stands under the title; a longer text gets a wider block."""
    deck = page.deck
    first, last = max(TILE_PAD, deck.x - x0), max(TILE_PAD, x1 - deck.x - deck.inner) if x1 > deck.x + deck.inner - 0.01 else TILE_PAD
    long = [len(_plain(" ".join([label, *items]))) for label, items, _ in tiles]
    usual = sum(long) / len(long) or 1
    shares = [1.0 if equal else min(1.25, max(0.8, 0.55 + 0.45 * n / usual)) for n in long]
    free = x1 - x0 - (first - TILE_PAD) - (last - TILE_PAD)
    slots, x = [], x0
    for k, share in enumerate(shares):
        a, b = first if k == 0 else TILE_PAD, last if k + 1 == len(tiles) else TILE_PAD
        wide = free * share / sum(shares) + a + b - 2 * TILE_PAD
        slots.append((x, wide, a, b))
        x += wide
    return slots


def _shelf_low(page: _Page) -> float:
    """Margin under the text of a block that ends at the bottom of the slide."""
    return TILE_LOW if page.deck.with_template else 0.36


def _shelf_need(page: _Page, tiles: list, pt: float, x0: float, x1: float, head: float = HEAD, equal: bool = False, low: float | None = None) -> float:
    if not tiles:
        return 0.0
    slots = _shelf_slots(page, tiles, x0, x1, equal)
    return max(_tile_height(tile, wide - a - b, pt, page.head(tile, pt, wide - a - b) if head == HEAD else head) for tile, (_, wide, a, b) in zip(tiles, slots)) + TILE_TOP + (_shelf_low(page) if low is None else low)


def _draw_shelf(page: _Page, top: float, low: float, tiles: list, pt: float, x0: float, x1: float, grounds: list | None = None, head: float = HEAD,
                equal: bool = False, foot: float | None = None, colors: dict | None = None) -> None:
    grounds = grounds or page.grounds(tiles)
    for tile, ground, (x, wide, a, b) in zip(tiles, grounds, _shelf_slots(page, tiles, x0, x1, equal)):
        page.tile((x, top, wide, low - top), tile, pt, ground, (a, TILE_TOP, b, _shelf_low(page) if foot is None else foot), head, colors=colors)


def _tower_need(page: _Page, tiles: list, pt: float) -> float:
    _, column, inside = _zones(page, page.composition)
    return sum(_tile_height(tile, inside[2], pt, page.head(tile, pt, inside[2])) + TILE_TOP + TILE_LOW for tile in tiles) + max(0.0, inside[1] - column[1] - TILE_TOP)


def _draw_tower(page: _Page, tiles: list) -> None:
    """One block for each note, from the top edge to the bottom edge of the slide."""
    _, (x, top, wide, tall), inside = _zones(page, page.composition)
    sizes = page.deck.text_sizes(2)
    pt, fits = _roomy(lambda size: _tower_need(page, tiles, size), tall, sizes, page.deck.body_pt)
    if not fits:
        page.warn(f"bullets overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    spare, first = max(0.0, tall - _tower_need(page, tiles, pt)) / len(tiles), inside[1] - top
    y = top
    for k, (tile, ground) in enumerate(zip(tiles, page.grounds(tiles))):
        above = first if k == 0 else TILE_TOP
        high = _tile_height(tile, inside[2], pt, page.head(tile, pt, inside[2])) + above + TILE_LOW + spare
        page.tile((x, y, wide, high), tile, pt, ground, (inside[0] - x, above + min(0.15, spare / 3) * (k > 0), wide - inside[2] - inside[0] + x, TILE_LOW / 2))
        y += high


# -- a column on the right edge: margin, spotlight ---------------------------

def _draw_panel(page: _Page, name: str) -> str:
    evidence, column, inside = _zones(page, name)
    kind, image = next(iter(_evidence(page)), ("number", None))
    if name == "spotlight":
        page.block(column, "accent")
        page.focus = True
    page.bare = True
    left, top, width, height = evidence
    if kind == "number":
        _draw_ledger(page, [_pair(item) for item in page.bullets], _edges(page)[0], column[0], top, _edges(page)[2])
        x, y, wide, tall = inside
        down = 0.3 * max(0.0, tall - page.hero_height(wide, 96))
        page.draw_hero((x, y + down, wide, tall - down), 96, "key", "on_accent")
        return f"{name}: number"
    page.drawn.update({"images"} if kind == "image" else ())
    if kind == "image":  # the picture hangs from the top line of the notes, a little lower when there is much room
        tall = _image_height(image, width, height)
        evidence = (left, top + min(0.6, (height - tall) / 2.5), width, tall)
    elif kind == "table":
        evidence = (left, top, width, min(height, _table_height(page, width, page.deck.body_pt) * 1.6))
    elif kind == "formula":
        evidence = (left, top, width, height * 0.85)
    if name == "margin":
        _draw_tower(page, page.tiles)
        page.drawn.update(_note_keys(page))
    else:
        _draw_headline(page, inside)
    _draw(page, kind, image, evidence)
    return f"{name}: {kind}"


def _note_keys(page: _Page) -> set[str]:
    """What the notes show: the bullets, and the callout or the single number when it stands among them."""
    return {"bullets", "symbols"} | {key for key in ("callout", "hero_metric") if page.data.get(key) and page.composition in WITH_TILES}


def _headline(page: _Page) -> tuple[tuple[str, str] | None, list[str]]:
    """(the finding that is said in large type, the points that are left). A single number takes the place of the finding."""
    if page.data.get("hero_metric"):
        return None, page.bullets
    if page.data.get("callout"):
        return ("", str(page.data["callout"])), page.bullets
    items = page.bullets
    first = next((b for b in items if (pair := _pair(b)) and _role(pair[0]) == "result"), items[0])
    return _pair(first) or ("", first), [b for b in items if b is not first]


def _headline_sizes(page: _Page, text: str, width: float) -> float:
    return next((pt for pt in HEADLINE_PT if _measure(text, width, pt, True)[0] <= 2.3), HEADLINE_PT[-1])


def _headline_height(page: _Page, width: float, pt: float) -> float:
    main, rest = _headline(page)
    if main is None:
        used = page.hero_height(width, 80)
    else:
        size = _headline_sizes(page, main[1], width)
        used = (pt * LINE + 0.08 if main[0] else 0) + _measure(main[1], width, size, True)[0]
    for item in rest:
        pair = _pair(item)
        used += 0.44 + _tile_height((pair[0], [pair[1]], False) if pair else ("", [item], False), width, pt)
    return used + (0.3 if rest else 0)


def _formula_room(page: _Page, width: float, height: float, pt: float = FORMULA_MIN_PT + 4) -> bool:
    try:
        wide, tall = formula_size(page.data.get("math_latex") or "", pt)
    except MathRenderError:
        return False
    return wide <= width - 0.3 and tall + 0.3 <= height


def _sign_plan(page: _Page, width: float, pt: float) -> tuple[list[float], float] | None:
    """(height of the row of each sign, width of the signs: 0 when each stands above its meaning)"""
    try:
        sizes = [formula_size(latex, pt + 6) for latex, _ in _symbols(page.data)]
    except MathRenderError as exc:
        page.warn(f"symbols: {exc}")
        return None
    signs = max((w for w, _ in sizes), default=0)
    if signs <= 0.4 * width:
        signs = max(signs, 0.6)
        return [max(tall, _stack([meaning], width - signs - 0.2, pt)) + 0.3 for (_, tall), (_, meaning) in zip(sizes, _symbols(page.data))], signs
    return [tall + 0.05 + _stack([meaning], width, pt) + 0.3 for (_, tall), (_, meaning) in zip(sizes, _symbols(page.data))], 0.0


def _anatomy_plan(page: _Page, least: float) -> tuple | None:
    """(text size, rows of the signs, width of the signs, top of the shelf). None when the formula would not stay large."""
    symbols, tiles, (x0, _, low) = _symbols(page.data), page.tiles, _edges(page)
    if not 1 <= len(symbols) <= 7 or len(tiles) > 3:
        return None
    evidence, column, inside = _zones(page, "anatomy")
    head = inside[1] - column[1] + page.deck.sizes["section"][0] * LINE + 0.2
    for size in (FORMULA_MIN_PT + 8, FORMULA_MIN_PT + 4, FORMULA_MIN_PT):  # a large formula is worth a smaller text
        for pt in [pt for pt in page.deck.steps("body") if pt >= least] or [least]:
            plan = _sign_plan(page, inside[2], pt)
            if plan is None:
                return None
            shelf = low - _shelf_need(page, tiles, pt, x0, column[0])
            if sum(plan[0]) + head <= column[3] and _formula_room(page, evidence[2], shelf - 0.15 - evidence[1], size):
                return pt, *plan, shelf
    return None


def _bento_rows(count: int, width: float) -> list[int]:
    """How many small blocks stand in each row. Three: a wide one over two, or three rows when the place is narrow."""
    return {1: [1], 2: [1, 1], 3: [1, 2] if width >= 5.4 else [1, 1, 1], 4: [2, 2]}[count]


def _draw_anatomy(page: _Page) -> str:
    """Every coloured sign of the formula has the same colour in its explanation."""
    deck, symbols, tiles = page.deck, _symbols(page.data), page.tiles
    pt, rows, signs, shelf = _anatomy_plan(page, deck.sizes["body"][1])
    evidence, (x, top, wide, tall), inside = _zones(page, "anatomy")
    x0 = _edges(page)[0]
    name = deck.sizes["section"][0]
    head = inside[1] - top + name * LINE + 0.2
    page.block((x, top, wide, head), "surface")
    page.text((inside[0], inside[1], inside[2], name * LINE), [deck.words["symbols"]], [name], bold=True, color="muted")
    spare, y = (tall - head - sum(rows)) / len(rows), top + head
    for k, ((latex, meaning), need) in enumerate(zip(symbols, rows)):
        high, ink = need + spare, _symbol_inks(False)[k] if k < 3 else "text"
        page.block((x, y, wide, high), "accent_tint" if k % 2 == 0 else "surface")
        if signs:
            page.fill(page.slide.shapes.add_textbox(*(Inches(v) for v in (inside[0], y, signs + 0.1, high))).text_frame, [f"${latex}$"], pt + 6, ink, anchor="middle")
            page.text((inside[0] + signs + 0.2, y, inside[2] - signs - 0.2, high), [meaning], [pt], "symbols", anchor="middle")
        else:
            box = page.slide.shapes.add_textbox(*(Inches(v) for v in (inside[0], y, inside[2], high)))
            page.fill(box.text_frame, [f"${latex}$", meaning], pt, anchor="middle", head=ink, head_pt=pt + 6)
        page.air.append((wide * high, min(1.0, need / high)))
        y += high
    page.bare = True
    if tiles:
        _draw_shelf(page, shelf, _edges(page)[2], tiles, pt, x0, x)
    _draw_formula(page, (evidence[0], evidence[1], evidence[2], shelf - 0.15 - evidence[1] if tiles else evidence[3]), largest=44)
    page.drawn.update(_note_keys(page))
    return "anatomy"


def _blackboard_plan(page: _Page, least: float) -> tuple | None:
    """(text size, top of the strip with the signs, top of the shelf, are the notes beside the formula?)"""
    deck, symbols, tiles, (x0, x1, low) = page.deck, _symbols(page.data), page.tiles, _edges(page)
    if len(symbols) > 6 or len(tiles) > 3 or not (symbols or tiles):
        return None
    signs, start = [(f"${latex}$", [meaning], False) for latex, meaning in symbols], _start(page, "blackboard")
    for pt in [size for size in deck.steps("body") if size >= least] or [least]:
        for beside in (True, False):
            notes = 0.0 if beside else _shelf_need(page, tiles, pt, x0, x1)
            strip = _shelf_need(page, signs, pt, x0, x1, 8, True, TILE_LOW if notes else None)
            shelf = low - notes
            room = shelf - strip - start - 0.2
            if beside and tiles:
                inner = NOTES_BESIDE
                need = sum(_tile_height(tile, inner, pt) for tile in tiles) + 0.35 * (len(tiles) - 1)
                if need > room - 0.1 or not _formula_room(page, deck.inner - inner - 0.5, room, 32):
                    continue
            elif not _formula_room(page, deck.inner, room):
                continue
            return pt, shelf - strip, shelf, beside
    return None


def _draw_blackboard(page: _Page) -> str:
    deck, symbols, tiles, (x0, x1, low) = page.deck, _symbols(page.data), page.tiles, _edges(page)
    pt, strip, shelf, beside = _blackboard_plan(page, deck.sizes["body"][1])
    start = _start(page, "blackboard")
    top = start if deck.with_template else 0.0
    ground = page.block((x0, top, x1 - x0, strip - top), "accent")
    page.slide.shapes._spTree.insert(2, ground._element)  # behind the title
    page.focus = page.bare = True
    room = strip - start - 0.1
    if beside and tiles:
        x = deck.x + deck.inner - NOTES_BESIDE
        needs = [_tile_height(tile, NOTES_BESIDE, pt) for tile in tiles]
        gap = min(0.7, (room - sum(needs)) / len(tiles))
        y = start + (room - sum(needs) - gap * (len(tiles) - 1)) / 2
        for (label, items, listed), need in zip(tiles, needs):
            box = page.slide.shapes.add_textbox(*(Inches(v) for v in (x, y, NOTES_BESIDE, need)))
            page.fill(box.text_frame, [label, *items] if label else items, pt, "on_accent", bullets=listed, gap=8, head="on_accent" if label else None, head_pt=pt + HEAD, room=NOTES_BESIDE)
            y += need + gap
        _draw_formula(page, (deck.x, start, deck.inner - NOTES_BESIDE - 0.5, room), dark=True, largest=48)
    else:
        _draw_formula(page, (deck.x, start, deck.inner, room), dark=True, largest=48)
    if symbols:
        signs = [(f"${latex}$", [meaning], False) for latex, meaning in symbols]
        inks = [_symbol_inks(True)[k] if k < 3 else "on_accent" for k in range(len(signs))]
        _draw_shelf(page, strip, shelf, signs, pt, x0, x1, [("accent_deep", ink, "on_accent") for ink in inks], 8, True, None if shelf >= low - 0.01 else TILE_LOW)
    if not beside and tiles:
        _draw_shelf(page, shelf, low, tiles, pt, x0, x1, page.grounds(tiles, dark=False))
    page.drawn.update(_note_keys(page))
    return "blackboard"


def _ledger_plan(page: _Page, pairs, pt: float, x0: float, x1: float) -> tuple[float, list[float]]:
    """(width of the spine, height of each row)"""
    indent, inner = max(TILE_PAD, page.deck.x - x0), x1 - x0
    longest = max(_width(_plain(a), pt + 6, True) for a, _ in pairs) + 0.1
    ask = min(max(longest, inner * 0.17), inner * 0.3)
    text = inner - ask - indent - TILE_PAD - 0.4 - (page.deck.x if x1 >= page.deck.width - 0.01 else 0.3)
    return ask, [max(_stack([a], ask, pt + 6, bold=True), _stack([b], text, pt)) + 0.4 for a, b in pairs]


def _draw_headline(page: _Page, rect) -> None:
    """The finding in large type on the dark column. What explains or limits it stands on a deeper ground below."""
    left, top, width, height = rect
    deck, (main, rest) = page.deck, _headline(page)
    pt, fits = _fit(lambda size: _headline_height(page, width, size), height, deck.steps("body"))
    if not fits:
        page.warn(f"bullets overflows at {deck.sizes['body'][1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    spare = max(0.0, height - _headline_height(page, width, pt))
    tiles = [(pair[0], [pair[1]], False) if (pair := _pair(item)) else ("", [item], False) for item in rest]
    y = top + min(0.5, spare * 0.25)
    if main is None:
        page.draw_hero((left, y, width, height), 80, "key", "on_accent")
    else:
        if main[0]:
            y += page.text((left, y, width, pt * LINE), [main[0]], [pt], bold=True, color="key") + 0.08
        size = _headline_sizes(page, main[1], width)
        page.text((left, y, width, _measure(main[1], width, size, True)[0]), [main[1]], [size], "headline", bold=True, color="on_accent")
    if tiles:
        _, (x, y0, wide, tall), _ = _zones(page, "spotlight")
        needs = [_tile_height(tile, width, pt) + 0.44 for tile in tiles]
        extra = min(0.25, spare * 0.3 / len(tiles))
        low, y = y0 + tall, y0 + tall - sum(needs) - extra * len(tiles) - (0 if deck.with_template else 0.12)
        page.block((x, y, wide, low - y), "accent_deep")
        for tile, need in zip(tiles, needs):
            above = 0.0
            if tile[0]:
                above = _stack([tile[0]], width, pt + HEAD, bold=True) + 4 / 72
                page.text((left, y + 0.22, width, above), [tile[0]], [pt + HEAD], bold=True, color="on_accent")
            page.text((left, y + 0.22 + above, width, need - 0.44 - above), tile[1], [pt], color="on_accent_soft")
            y += need + extra
    page.drawn.update(("bullets", "symbols", *(("callout",) if page.data.get("callout") else ())))


# -- text without evidence: ledger, pillars, statement -----------------------


def _draw_ledger(page: _Page, pairs, x0: float, x1: float, top: float, low: float, sizes: list[float] | None = None) -> float:
    """The labels stand on one dark spine at the left edge. Beside a dark column the spine is light."""
    sizes = sizes or page.deck.text_sizes(4)
    pt, fits = _roomy(lambda size: sum(_ledger_plan(page, pairs, size, x0, x1)[1]), low - top, sizes, page.deck.body_pt)
    if not fits:
        page.warn(f"bullets overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    ask, rows = _ledger_plan(page, pairs, pt, x0, x1)
    indent, spare = max(TILE_PAD, page.deck.x - x0), max(0.0, low - top - sum(rows)) / len(rows)
    spine, dark = indent + ask + TILE_PAD, not page.focus
    page.focus = True
    page.block((x0, top, spine, low - top), "accent" if dark else "accent_tint")
    asked, y, before = page.data.get("emphasis"), top, ""
    for k, ((label, body), need) in enumerate(zip(pairs, rows)):
        tall, role = need + spare, _role(label)
        if k % 2:
            page.block((x0, y, spine, tall), "accent_deep" if dark else "accent_mid")
        ink = ("key" if asked == k + 1 or role == "result" else {"explain": "key_explain", "limit": "key_limit"}.get(role, "on_accent")) if dark else "text"
        page.text((x0 + indent, y, ask, tall), [label], [pt + 6], bold=True, color=ink, anchor="middle")
        ground = "highlight_tint" if asked == k + 1 else f"{role}_tint" if role in ("limit", "explain") else "surface" if before == "accent_tint" else "accent_tint"
        ground = before = f"{role}_mid" if ground == before and role in ("limit", "explain") else ground
        shape = page.block((x0 + spine, y, x1 - x0 - spine, tall), ground)
        page.fill(shape.text_frame, [body], pt, anchor="middle", margins=(0.4, 0.05, page.deck.x if x1 >= page.deck.width - 0.01 else 0.3, 0.05), mark="accent",
                  room=x1 - x0 - spine - 1.0)
        page.air.append(((x1 - x0 - spine) * tall, min(1.0, need / tall)))
        y += tall
    page.drawn.add("bullets")
    return low


def _pillar_tiles(pairs) -> tuple[list, float]:
    """(blocks, how much larger the first line is). 'Contribution 2' becomes a large numeral with its name under it."""
    if all(_numeral(a)[0] for a, _ in pairs):
        return [(number, [f"**{name}**", body], False) for (a, body) in pairs for number, name in [_numeral(a)]], 60
    return [(a, [b], False) for a, b in pairs], 8


def _pillar_need(page: _Page, pairs, pt: float) -> float:
    tiles, head = _pillar_tiles(pairs)
    return _shelf_need(page, tiles, pt, *_edges(page)[:2], head, True) + 0.15


def _numeral(label: str) -> tuple[str, str]:
    """'Contribution 2' gives ('2', 'Contribution'). A label without a number at its end stays whole."""
    match = re.fullmatch(r"(.+?)\s+(\d{1,2})", _plain(label).strip())
    return (match[2], match[1]) if match else ("", label)


def _draw_pillars(page: _Page, pairs, top: float, low: float, step: float = 0.0) -> float:
    """Columns that touch. With `step`, each one starts higher than the one before and is darker."""
    deck, (tiles, head), (x0, x1, _) = page.deck, _pillar_tiles(pairs), _edges(page)
    slots, base = _shelf_slots(page, tiles, x0, x1, True), deck.body_pt
    narrow = min(wide - a - b for _, wide, a, b in slots)
    words = [(word, HEAD * 2) for a, _ in pairs for word in _plain(a).split()] + [(word, 0) for _, b in pairs for word in _plain(b).split()]
    sizes = [pt for pt in deck.text_sizes(4) if pt <= base or all(_width(word, pt + more, True) <= narrow for word, more in words)]
    room = low - top - step * (len(pairs) - 1)
    pt, _ = _roomy(lambda size: _pillar_need(page, pairs, size), room, sizes, base)
    if step:
        ramp = ["surface", "accent_tint", "accent_mid"][-(len(tiles) - 1):] if len(tiles) < 5 else ["surface", "accent_tint", "accent_mid", "accent_mid"]
        grounds = [(name, "accent" if name != "accent_mid" else "text", "text") for name in ramp] + [("accent", "key", "on_accent")]
        page.focus = True
    else:
        quiet = head > 8 or _role(pairs[-1][0]) in ("limit", "explain")  # numbered points weigh the same
        grounds = page.grounds(tiles, usual=None if quiet else len(tiles) - 1)
    for k, (tile, ground, (x, wide, a, b)) in enumerate(zip(tiles, grounds, slots)):
        y = top + step * (len(tiles) - 1 - k)
        page.tile((x, y, wide, low - y), tile, pt, ground, (a, 0.3 if head <= 8 else 0.12, b, _shelf_low(page)), head)
    page.drawn.add("bullets")
    return low


def _statement_plan(page: _Page, area) -> tuple[float, float, float, bool]:
    """(size of the sentence, size of the points, top of the strip, does everything fit?)"""
    left, top, width, height = area
    x0, x1, low = _edges(page)
    tiles = [(pair[0], [pair[1]], False) if (pair := _pair(b)) else ("", [b], False) for b in page.bullets]
    for pt in page.deck.steps("body"):
        strip = low - (_shelf_need(page, tiles, pt, x0, x1, equal=True) if tiles else 0)
        size, fits = _fit(lambda s: _measure(page.data["callout"], width * 0.94, s, True)[0], strip - top - 0.5, list(STATEMENT_PT))
        if fits:
            return size, pt, strip, True
    return size, pt, strip, False


def _draw_statement(page: _Page, area) -> str:
    left, top, width, height = area
    size, pt, strip, _ = _statement_plan(page, area)
    x0, x1, low = _edges(page)
    sentence, wide = page.data["callout"], width * 0.94
    tall = _measure(sentence, wide, size, True)[0]
    y = top + max(0.0, strip - top - tall - 0.4) * 0.45
    box = page.slide.shapes.add_textbox(*(Inches(v) for v in (left, y, wide, tall)))
    page.fill(box.text_frame, [sentence], size, "on_accent", bold=True, mark="key")
    page.ends[box.shape_id] = y + tall
    if page.bullets:
        tiles = [(pair[0], [pair[1]], False) if (pair := _pair(b)) else ("", [b], False) for b in page.bullets]
        _draw_shelf(page, strip, low, tiles, pt, x0, x1, [("accent_deep", "key", "on_accent")] * len(tiles), equal=True)
    page.drawn.update(("bullets", "callout"))
    return "statement"


def _bento_slots(page: _Page, area, tiles: list, pt: float) -> list[tuple[float, float, float, float]] | None:
    """Places of one to four small blocks. Each row is as high as its text needs, and they share what is left. None when they do not fit."""
    left, top, width, height = area
    rows, first, needs = _bento_rows(len(tiles), width), 0, []
    for count in rows:
        wide = (width - BENTO_GAP * (count - 1)) / count
        inner = wide - 2 * TILE_PAD
        needs.append(max(_tile_height(tile, inner, pt, page.head(tile, pt, inner)) for tile in tiles[first:first + count]) + 0.36)
        first += count
    spare = height - sum(needs) - BENTO_GAP * (len(rows) - 1)
    if spare < -0.01:
        return None
    slots, y = [], top
    for count, need in zip(rows, needs):
        wide, tall = (width - BENTO_GAP * (count - 1)) / count, need + spare / len(rows)
        slots += [(left + k * (wide + BENTO_GAP), y, wide, tall) for k in range(count)]
        y += tall + BENTO_GAP
    return slots


def _bento_plan(page: _Page, area, kind: str, strict: bool = False) -> tuple | None:
    """(place of the large block, its tile or None for evidence, small tiles, their places, their text size)"""
    left, top, width, height = area
    height += 0.0 if page.deck.with_template else 0.12
    tiles, sizes = list(page.tiles), page.deck.text_sizes(4)
    if strict:
        sizes = [pt for pt in sizes if pt >= page.deck.body_pt - 2]
    if kind == "text":
        if not 2 <= len(tiles) <= 5 or not all(label for label, *_ in tiles):
            return None
        main = tiles.pop(page.strongest(tiles) or 0)
        share = {1: 0.56, 2: 0.5, 3: 0.42, 4: 0.36}[len(tiles)]
    elif kind == "number":
        if not 1 <= len(tiles) <= 4:
            return None
        main, share = None, 0.42
    else:
        return None if strict and len(tiles) < 2 else _bento_evidence(page, (left, top, width, height), tiles, sizes)  # one note alone leaves its block hollow
    first = (width - BENTO_GAP) * share
    big, rest = (left, top, first, height), (left + first + BENTO_GAP, top, width - first - BENTO_GAP, height)
    if kind == "number" and page.hero_height(first - 0.8, 96) + 0.6 > height:
        return None
    if main and _fit(lambda pt: _tile_height(main, first - 0.7, pt, 0), height - 0.7, [28, 26, 24, 22, 20])[1] is False:
        return None
    for pt in sizes:
        if slots := _bento_slots(page, rest, tiles, pt):
            return big, main, tiles, slots, pt
    return None


def _bento_evidence(page: _Page, area, tiles: list, sizes: list[float]) -> tuple | None:
    """The evidence takes the upper left. The first notes stand beside it, the others under it, as high as their text needs."""
    left, top, width, height = area
    what, image = _evidence(page)[0]
    if not 1 <= len(tiles) <= 4 or what not in ("image", "chart", "table", "code_block", "illustration"):
        return None
    lead = page.strongest(tiles) or 0
    tiles.insert(0, tiles.pop(lead))
    beside = {1: 1, 2: 2, 3: 1, 4: 2}[len(tiles)]
    for pt in [size for size in sizes if size <= page.deck.body_pt]:
        for share in (0.68, 0.62):
            first = (width - BENTO_GAP) * share
            under, row, low = tiles[beside:], 0.0, []
            if under:
                each = (width - BENTO_GAP * (len(under) - 1)) / len(under)
                row = max(_tile_height(tile, each - 2 * TILE_PAD, pt) for tile in under) + 0.4
            tall = height - (row + BENTO_GAP if under else 0)
            side = _bento_slots(page, (left + first + BENTO_GAP, top, width - first - BENTO_GAP, tall), tiles[:beside], pt)
            low = [(left + k * (each + BENTO_GAP), top + tall + BENTO_GAP, each, row) for k in range(len(under))]
            if side and _large_enough(page, what, image, first, tall):
                return (left, top, first, tall), None, tiles, side + low, pt
    return None


def _draw_bento(page: _Page, area, kind: str) -> str:
    big, main, tiles, slots, pt = _bento_plan(page, area, kind)
    left, top, width, height = big
    if kind == "text":  # the main point is a statement: large, on the dark ground
        page.focus = True
        size, _ = _fit(lambda s: _tile_height(main, width - 0.7, s, 0), height - 0.7, [32, 30, 28, 26, 24, 22, 20])
        page.tile(big, main, size, ("accent", "key", "on_accent"), (0.35, 0.35, 0.35, 0.3), 0, bold=True)
        grounds = page.grounds(tiles, dark=False)
    elif kind == "number":
        page.focus = True
        page.block(big, "accent")
        used = page.hero_height(width - 0.8, 96)
        page.draw_hero((left + 0.4, top + (height - used) * 0.42, width - 0.8, height * 0.6), 96, "key", "on_accent")
        grounds = page.grounds(tiles, dark=False)
    else:
        grounds = page.grounds(tiles)
    for tile, slot, ground in zip(tiles, slots, grounds):
        page.tile(slot, tile, pt, ground, (TILE_PAD, 0.2, TILE_PAD, 0.12))
    if kind not in ("text", "number"):
        what, image = _evidence(page)[0]
        page.bare = True
        page.drawn.update({"images"} if what == "image" else ())
        if what in ("image", "table"):
            tall = _image_height(image, width, height) if what == "image" else min(height, _table_height(page, width, page.deck.body_pt) * 1.6)
            big = (left, top + (height - tall) / 2 * (what == "image"), width, tall)
        _draw(page, what, image, big)
    page.drawn.update(_note_keys(page))
    return f"bento: {_evidence(page)[0][0]}" if _evidence(page) else "bento"


# -- two halves: versus ------------------------------------------------------

def _half_width(deck: _Deck) -> float:
    """Room for the text in one half."""
    return deck.x + deck.inner - deck.width / 2 - 0.5 if not deck.with_template else deck.inner / 2 - 0.8


def _half_height(side: dict, width: float, pt: float) -> float:
    return _stack([side["title"]], width, pt + 6, bold=True) + 0.25 + _stack(side["bullets"], width - 0.28, pt, 14) + 0.75


def _draw_versus(page: _Page, area) -> str:
    """Left and right touch. In `as_is_to_be` the right half is dark, and a small square with an arrow says: from here to there."""
    left, top, width, height = area
    deck, sides, change = page.deck, _sides(page.data), page.data["layout"] == "as_is_to_be"
    bleed, (start, end, low) = not deck.with_template, _edges(page)
    if page.callout:
        low = page.callout[0].top / EMU
    middle = deck.width / 2 if bleed else left + width / 2
    inside, tiles = _half_width(deck), page.tiles
    small = next((pt for pt in deck.steps("body") if max(_half_height(s, inside, pt) for s in sides) + _shelf_need(page, tiles, pt, start, end) <= low - top), deck.sizes["body"][1])
    if tiles:
        low -= _shelf_need(page, tiles, small, start, end)
    pt, fits = _roomy(lambda size: max(_half_height(s, inside, size) for s in sides), low - top, deck.text_sizes(4), deck.body_pt)
    if not fits:
        page.warn(f"columns overflow at {deck.sizes['body'][1]:g}pt, shrunk to {pt:g}pt: shorten them")
    dark, bottom = change and not page.focus, top
    page.focus = page.focus or dark
    fills = [("surface", "muted", "text"), ("accent", "key", "on_accent") if dark else ("accent_mid", "text", "text")] if change else [
        {"explain": ("explain_tint", "explain", "text"), "limit": ("limit_tint", "limit", "text")}.get(_role(s["title"]), usual)
        for s, usual in zip(sides, (("surface", "accent", "text"), ("accent_tint", "accent", "text")))]
    above = 0.35 + min(0.45, max(0.0, low - top - max(_half_height(s, inside, pt) for s in sides)) / 3)  # both titles on one line
    for k, (side, ground) in enumerate(zip(sides, fills)):
        x0, x1 = (start, middle) if k == 0 else (middle, end)
        x = (left if bleed else left + 0.3) if k == 0 else middle + 0.6
        need = _half_height(side, inside, pt) - 0.75
        page.block((x0, top, x1 - x0, low - top), ground[0])
        y = top + above
        y += page.text((x, y, inside, _stack([side["title"]], inside, pt + 6, bold=True)), [side["title"]], [pt + 6], bold=True, color=ground[1]) + 0.25
        used = page.text((x, y, inside, _stack(side["bullets"], inside - 0.28, pt, 14)), side["bullets"], [pt], "columns", gap=14, bullets=True, color=ground[2])
        page.air.append(((x1 - x0) * (low - top), min(1.0, (need + 0.75) / (low - top))))
        bottom = max(bottom, y + used)
    if change:
        _arrow_tile(page, middle, top + 0.6, 0.72)
    if tiles:
        _draw_shelf(page, low, page.callout[0].top / EMU if page.callout else _edges(page)[2], tiles, small, start, end)
        page.drawn.update(_note_keys(page))
    page.drawn.add("columns")
    return "versus"


# -- evidence across the slide: full -----------------------------------------

def _draw_full(page: _Page, area) -> str:
    left, top, width, height = area
    deck, (kind, image), tiles = page.deck, _evidence(page)[0], page.tiles
    x0, x1, low = _edges(page)
    page.bare = True
    page.drawn.update({"images"} if kind == "image" else ())
    wanted = {"table": lambda: _table_height(page, width, deck.body_pt) * 1.5, "formula": lambda: _formula_band(page, height, width) * 1.5,
              "image": lambda: _image_height(image, width, height), "milestones": lambda: height}.get(kind)
    natural = wanted() if wanted else _pipeline_need(page, width) * 1.35 if _own_pipeline(page.data) else height
    sizes = deck.text_sizes(4)
    least = next((need for pt in deck.steps("body") if (need := _shelf_need(page, tiles, pt, x0, x1)) and low - top - need - 0.35 >= min(natural / 1.5, 0.5 * height)),
                 _shelf_need(page, tiles, deck.sizes["body"][1], x0, x1))
    shelf = max(least, min(low - top - natural - 0.35, least * 1.35, 0.46 * deck.height))  # what the evidence leaves, but never half of the slide
    pt, _ = _roomy(lambda size: _shelf_need(page, tiles, size, x0, x1), shelf, sizes, deck.body_pt)
    room = low - shelf - top - 0.3
    grounds = page.grounds(tiles)
    down = 0.0
    if kind in ("image", "table", "formula") or _own_pipeline(page.data):
        tall = min(room, natural)
        down, room = (room - tall) / 2, tall
    if _own_pipeline(page.data) and any(s.get("highlight") for s in _stages(page.data)) and any(g[0] == "accent" for g in grounds):
        grounds = [("accent_mid", "text", "text") if g[0] == "accent" else g for g in grounds]
        page.focus = False  # the dark step is the focus of this slide
    _draw(page, kind, image, (left, top + down, width, room))
    _draw_shelf(page, low - shelf, low, tiles, pt, x0, x1, grounds)
    page.drawn.update(_note_keys(page))
    return f"full: {kind}"


# ---------------------------------------------------------------------------
# 6. Frame of the slide: covers, title, name of the part, logo
# ---------------------------------------------------------------------------

def _date(text: str, lang: str) -> str:
    match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text or "")
    if not match:
        return text or ""
    year, month, day = match.groups()
    names = "January February March April May June July August September October November December".split()
    return f"{day}/{month}/{year}" if lang == "vi" else f"{int(day)} {names[int(month) - 1]} {year}"


def _dark(page: _Page) -> None:
    """The whole slide in the accent colour."""
    ground = page.slide.background.fill
    ground.solid()
    ground.fore_color.rgb = page.color("accent")


def _title_on_dark(page: _Page) -> bool:
    return page.composition == "statement" or page.composition == "blackboard" and not page.deck.with_template


def _cover(page: _Page, title) -> None:
    """Who speaks, about what, for whom and when. Each deck_type has its own cover (`cover` in `deck_types` of the style YAML):

    split  a dark field with the title, and beside it one coloured block for each person and the date: formal, for a committee
    stage  a dark slide with a very large title; on the right edge the parts of the talk, or the speaker's own picture when `images` has one
    paper  like the first page of an article: what kind of talk on a marked label, the title of the paper on white, the people on a dark band
    """
    deck, data, meta = page.deck, page.data, page.deck.meta
    closing = data["layout"] == "closing"
    school = [part for part in re.split(r"\s+·\s+|\n", str(meta.get("organization") or "")) if part]
    if deck.with_template:
        return _cover_of_template(page, title, school)
    look = deck.art["cover"]
    head = str(meta.get("title") or "") if closing else " · ".join(school)
    subtitle = data.get("subtitle") or ("" if closing else meta.get("subtitle"))
    lines = [] if closing else [line.strip() for line in str(meta.get("presenter") or "").split("\n") if line.strip()]
    details = _cover_details([*lines, *page.bullets], deck.words["presenter"] if lines else "")
    if not closing:
        details.append((deck.words["date"], _date(meta.get("date_stamp"), deck.lang)))
    details = [(name, value) for name, value in details if value]
    page.drawn.add("bullets")

    sizes = [*deck.steps("cover_title"), deck.sizes["title"][1]]
    ink, soft, first, last = "on_accent", "on_accent_soft", 1.3, deck.height - 0.85  # the title stands on `last`
    if look == "split":
        field = deck.width * (COVER_SPLIT if details else 1.0)
        page.slide.shapes._spTree.insert(2, page.block((0, 0, field, deck.height), "accent")._element)  # behind the title
        wide = field - deck.x - 0.7
        if details:
            _cover_tower(page, details, field)
    elif look == "stage":
        _dark(page)
        picture = data["images"][0] if data["images"] and _picture_ratio(data["images"][0].get("path")) else None
        parts = [] if picture or closing else deck.sections()
        side = 5.2 if picture else 4.5 if parts else 0.0
        if picture:
            _bleed_picture(page, picture, side)
        elif parts:
            _cover_parts(page, parts, deck.width - side, side)
        wide = deck.width - side - deck.x - 0.6
        sizes, last = [pt + 6 for pt in sizes[:-1]] + sizes, 5.35 if details else last
        if details:
            strip = 5.75
            page.slide.shapes._spTree.insert(2, page.block((0, strip, deck.width - side, deck.height - strip), "accent_deep")._element)
            _draw_cover_details(page, details, (deck.x, strip + 0.32, wide, deck.height - strip - 0.5), "key", "on_accent")
    else:
        band = 5.3
        page.block((0, band, deck.width, deck.height - band), "accent")
        if not closing:
            tag = deck.words["paper_review"]
            size = deck.sizes["cover_detail"][0]
            page.fill(page.block((0, 0.55, deck.x + _width(tag, size, True) + 0.4, 0.62), "highlight").text_frame, [tag], size, "on_highlight", bold=True, anchor="middle",
                      margins=(deck.x, 0, 0.2, 0))
        ink, soft, first, last, wide = "text", "muted", 1.65, band - 0.35, deck.inner * 0.94
        _draw_cover_details(page, details, (deck.x, band + 0.5, deck.inner, 1.4), "key", "on_accent")

    if head:
        x = deck.x + _width(deck.words["paper_review"], deck.sizes["cover_detail"][0], True) + 0.8 if look == "paper" and not closing else deck.x
        room = (deck.x + deck.inner - x if look == "paper" else wide) - (deck.logo_room() if look == "paper" else 0)
        page.text((x, 0.55 if look != "paper" else 0.63, room, 0.8), [head], deck.steps("cover_detail"), "organization", bold=look == "paper",
                  color="accent" if look == "paper" else soft)
    below = min(_stack([subtitle], wide, deck.sizes["cover_detail"][0]), 1.35) + 0.3 if subtitle else 0.0
    room = last - first - below
    pt, _ = _fit(lambda size: _stack([data["title"]], wide, size, bold=True), room, sizes)
    tall = _stack([data["title"]], wide, pt, bold=True)
    top = first if look == "paper" else last - below - tall  # an article begins at the top, a cover ends above its line
    page.text((deck.x, top, _balanced(data["title"], wide, pt), tall), [data["title"]], [pt], "title", bold=True, color=ink, holder=title)
    if subtitle:
        page.text((deck.x, top + tall + 0.3, wide, below - 0.3), [subtitle], deck.steps("cover_detail"), "subtitle", color=soft)


def _cover_tower(page: _Page, details: list[tuple[str, str]], x: float) -> None:
    """One block for each person, touching, from the top edge to the bottom edge."""
    deck = page.deck
    small, sizes, wide = deck.sizes["cover_detail"][1], deck.steps("cover_detail"), deck.width - x
    inner, top = wide - 0.45 - 0.4, 1.35 if deck.logo_room() else 0.0
    if top:
        page.block((x, 0, wide, top), "background")

    def heights(pt):
        return [small * LINE + 0.08 + _stack([value], inner, pt, bold=True) + 0.4 for _, value in details]
    pt, fits = _fit(lambda size: sum(heights(size)), deck.height - top, sizes)
    if not fits:
        page.warn(f"cover details overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    spare = (deck.height - top - sum(heights(pt))) / len(details)
    for k, ((name, value), need) in enumerate(zip(details, heights(pt))):
        ground, ink, words = ("highlight", "on_highlight", "on_highlight") if k == 0 and len(details) > 1 else ("accent_tint" if k % 2 else "surface", "accent", "text")
        shape = page.block((x, top, wide, need + spare), ground)
        page.fill(shape.text_frame, [name, value], pt, words, bold=True, anchor="middle", margins=(0.45, 0.1, 0.4, 0.1), head=ink, head_pt=small)
        for run in shape.text_frame.paragraphs[0].runs:
            run.font.bold = False
        top += need + spare


def _cover_parts(page: _Page, parts: list[str], x: float, wide: float) -> None:
    """What the talk goes through, one block for each part, from the top edge to the bottom edge."""
    deck, tall = page.deck, page.deck.height / len(parts)
    for k, name in enumerate(parts):
        number = PART_NUMBER.match(name)
        words = name[number.end():].lstrip(" .:)") if number else name
        page.block((x, k * tall, wide, tall), "accent_soft" if k % 2 == 0 else "accent_deep")
        page.text((x + 0.4, k * tall, 0.75, tall), [number[1] if number else str(k + 1)], [36], bold=True, color="key", anchor="middle")
        page.text((x + 1.15, k * tall, wide - 1.45, tall), [words], deck.steps("cover_detail"), "part of the talk", bold=True, color="on_accent", anchor="middle")


def _bleed_picture(page: _Page, image: dict, width: float) -> None:
    """A picture down the whole right edge, cut to fit but never stretched."""
    deck, ratio = page.deck, _picture_ratio(image["path"])
    picture = page.slide.shapes.add_picture(image["path"], Inches(deck.width - width), 0, Inches(width), Inches(deck.height))
    wanted = width / deck.height
    if ratio > wanted:
        picture.crop_left = picture.crop_right = (1 - wanted / ratio) / 2
    else:
        picture.crop_top = picture.crop_bottom = (1 - ratio / wanted) / 2
    page.describe(picture, image.get("caption") or page.data["title"])
    page.drawn.add("images")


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


def _draw_cover_details(page: _Page, details: list[tuple[str, str]], rect, soft: str = "muted", ink: str = "text") -> None:
    left, top, width, height = rect
    details = [(name, value) for name, value in details if value]
    if not details:
        return
    deck, gap = page.deck, 0.55
    small, sizes = deck.sizes["cover_detail"][1], deck.steps("cover_detail")

    def columns(pt):
        natural = [max(_measure(value, 99, pt, True)[1], _width(name, small)) + 0.12 for name, value in details]
        free, limit = width - gap * (len(details) - 1), max(natural)
        while limit > 1 and sum(min(n, limit) for n in natural) > free:
            limit -= 0.05
        return [min(n, limit) for n in natural]

    def tallest(pt):
        return max(_stack([value], wide, pt, bold=True) for (_, value), wide in zip(details, columns(pt)))
    pt, fits = _fit(tallest, height - small * LINE - 0.1, sizes)
    if not fits:
        page.warn(f"cover details overflows at {sizes[-1]:g}pt, shrunk to {pt:g}pt: shorten it or split the slide")
    for (name, value), wide in zip(details, columns(pt)):
        page.text((left, top, wide, small * LINE), [name], [small], color=soft)
        page.text((left, top + small * LINE + 0.1, wide, tallest(pt)), [value], [pt], "cover details", bold=True, color=ink)
        left += wide + gap


def _divider(page: _Page, title) -> None:
    """A full slide in the accent colour: the talk stops for a second, and a new part begins. Its number is as large as the slide allows."""
    deck, data = page.deck, page.data
    part = str(data.get("section") or "").strip()
    if deck.with_template:
        return _cover_of_template(page, title, [])
    _dark(page)
    number = re.match(r"(?:\D{0,12}\s)?(\d{1,2}|[A-H]|[IVX]{1,4})\b", part)
    mark = number[1] if number else next((mark for mark, name, _ in deck.parts if name == part), "")
    left = deck.x
    if mark:
        x0 = _edges(page)[0]
        page.block((x0, 0, 4.2, deck.height), "accent_deep")
        page.text((x0, 1.7, 4.2, 240 * LINE), [mark], [240 if len(mark) < 2 else 160], bold=True, color="key", align="center")
        left = x0 + 4.2 + 0.6
    wide = deck.width - left - deck.x
    pt, _ = _fit(lambda size: _stack([data["title"]], wide, size, bold=True), 2.1, [*deck.steps("cover_title"), deck.sizes["title"][1]])
    items = page.bullets
    tall = _stack([data["title"]], wide, pt, bold=True)
    rest = (_stack([data["subtitle"]], wide, deck.sizes["cover_detail"][0]) + 0.3 if data.get("subtitle") else 0) + (_stack(items, wide - 0.28, deck.body_pt, 10) + 0.4 if items else 0)
    top = max(1.0, (deck.height - tall - rest) / 2)
    page.text((left, top, wide, tall), [data["title"]], [pt], "title", bold=True, color="on_accent", holder=title)
    top += tall + 0.3
    if data.get("subtitle"):
        top += page.text((left, top, wide, 1.3), [data["subtitle"]], deck.steps("cover_detail"), "subtitle", color="on_accent_soft") + 0.4
    if items:
        page.text((left, top, wide, deck.height - top - 0.5), items, deck.text_sizes(), "bullets", gap=10, bullets=True, color="on_accent")
    page.drawn.add("bullets")


def _cover_of_template(page: _Page, title, school: list[str]) -> None:
    """The template of a school brings its own cover: only the words are ours."""
    deck, data, meta = page.deck, page.data, page.deck.meta
    closing, divider = data["layout"] == "closing", data["layout"] == "section_divider"
    part, ink, soft = str(data.get("section") or "").strip(), "text", "muted"
    left, _, inner, _ = deck.template.get("safe_zones", {}).get("closing" if closing else "cover") or (deck.x, 0, deck.inner, 0)
    used = page.slide.slide_layout.name
    is_dark_cover = bool(deck.template.get("closing_is_dark" if closing else ("divider_is_dark" if divider else "cover_is_dark")))
    if is_dark_cover or any(one.get("name") == used and one.get("is_dark") for one in deck.template.get("pptx_layouts_summary", [])):
        ink = soft = "background"
    has_bg = bool((deck.brand.get("backgrounds") or deck.template.get("backgrounds") or {}).get("closing" if closing else "cover"))
    head = [] if closing or divider else [" · ".join(school)] if school else [part] if divider and part else []
    if head:
        head_y = deck.top + 0.95 if has_bg else deck.top + 0.35
        page.text((left, head_y, inner - deck.logo_room(), 0.6), head, deck.steps("cover_detail"), "organization", color=soft)
    top, room = deck.height * 0.27, 2.05
    subtitle = data.get("subtitle") or ("" if closing or divider else meta.get("subtitle"))
    pt, _ = _fit(lambda s: _stack([data["title"]], inner, s, bold=True), room, [*deck.steps("cover_title"), deck.sizes["title"][1]])
    box_w = inner if has_bg else _balanced(data["title"], inner, pt)
    used_h = page.text((left, top, box_w, room), [data["title"]], [pt], "title", bold=True, color=ink, holder=title)
    if title is not None:
        title.height = Inches(used_h)
    top += used_h + 0.35
    if subtitle:
        top += page.text((left, top, inner, 1.3), [subtitle], deck.steps("cover_detail"), "subtitle", color=soft) + 0.25
    if divider and page.bullets:
        page.draw_bullets((left, top + 0.15, inner, deck.height - top - 0.9))
    elif not divider:
        info = [] if closing else [*str(meta.get("presenter") or "").split("\n"), *page.bullets, _date(meta.get("date_stamp"), deck.lang)]
        lines = [line for line in (page.bullets if closing else info) if line.strip()]
        if lines:
            height = _stack(lines, inner, deck.sizes["cover_detail"][0], 6)
            start = max(top + 0.2, min(deck.height * 0.68, deck.height - 0.6 - height))
            page.text((left, start, inner, deck.height - 0.4 - start), lines, deck.steps("cover_detail"), "cover details", color=ink, gap=6)
    page.drawn.add("bullets")


def _rail(page: _Page) -> None:
    """The strip on the left edge, one cell for each part. The part of this slide stands out. `_link_rail` makes the cells clickable."""
    deck, data = page.deck, page.data
    if not deck.parts or data["layout"] in ("cover", "closing", "toc"):
        return
    here, on_dark = deck.part_key(data), data["layout"] == "section_divider" or _title_on_dark(page)
    group = page.slide.shapes.add_group_shape()
    group.name, tall = "Parts", deck.height / len(deck.parts)
    for k, (mark, name, first) in enumerate(deck.parts):
        current = here == deck.part_key(deck.spec["slides"][first]) and data["layout"] != "references"
        cell = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, *(Inches(v) for v in (0, k * tall, RAIL, tall)))
        cell.name = f"Part {mark}"
        cell.shadow.inherit = False
        cell.fill.solid()
        cell.fill.fore_color.rgb = page.color("highlight" if current else "accent_soft" if on_dark else "accent_tint")
        cell.line.color.rgb, cell.line.width = page.color("accent" if on_dark else "background"), Pt(1.5)
        page.fill(cell.text_frame, [mark], deck.sizes["rail"][0], "on_highlight" if current else "on_accent" if on_dark else "muted", bold=True, align="center", anchor="middle")
        page.describe(cell, name)


def _link_rail(prs, deck: _Deck) -> None:
    """A click on a cell jumps to the first slide of that part: useful while answering questions."""
    slides = list(prs.slides)
    for slide in slides:
        for group in slide.shapes:
            if group.name == "Parts" and hasattr(group, "shapes"):
                for cell, (_, _, first) in zip(group.shapes, deck.parts):
                    if slides[first] is not slide:
                        cell.click_action.target_slide = slides[first]


def _frame(page: _Page, title) -> tuple[float, float, float, float]:
    """Name of the part and title. Returns the area that is left for the content."""
    deck, data = page.deck, page.data
    room, on_dark = _title_room(page, page.composition)[0], _title_on_dark(page)
    x = deck.x + (deck.logo_room() if deck.brand["logo_position"] == "top_left" else 0)
    crumb = str(data.get("section") or (deck.words["appendix"] if page.appendix else "")).strip()
    if deck.show_section and crumb and _plain(crumb).strip().lower() != _plain(data["title"]).strip().lower():
        page.text((x, deck.top, room, deck.head), [crumb], deck.steps("section"), "section", bold=True, color="key" if on_dark else "muted" if page.appendix else "accent")
    top = deck.top + deck.head
    tall = _measure(data["title"], room, deck.title_pt, True)[0]
    two_lines, most = tall > 1.5 * deck.title_pt * LINE, 2 * deck.title_pt * LINE + 0.02
    page.text((x, top, _balanced(data["title"], room, deck.title_pt) if two_lines else room, most), [data["title"]], [deck.title_pt],
              "title", bold=True, color="on_accent" if on_dark else "text", holder=title)
    start = top + min(tall, most) + 0.3
    return deck.x, start, deck.inner, deck.bottom - start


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
    brand, deck = page.deck.brand, page.deck
    path, place = brand.get("logo_path"), brand["logo_position"]
    if not path or place == "hidden":
        return
    picture = page.slide.shapes.add_picture(path, 0, 0, height=Inches(brand["logo_height_in"]))
    if picture.width > Inches(1.4):
        picture.height = round(picture.height * Inches(1.4) / picture.width)
        picture.width = Inches(1.4)
    right, bottom = place.endswith("right"), place.startswith("bottom")
    picture.left = Inches(deck.x + deck.inner) - picture.width if right else Inches(deck.x)
    picture.top = Inches(deck.height - 0.18) - picture.height if bottom else Inches(max(0.18, deck.top - 0.08))
    if deck.with_template:
        pass
    elif page.data["layout"] == "cover" and deck.art["cover"] == "split":  # at the top of the light column
        picture.left, picture.top = Inches(deck.x + deck.inner) - picture.width, Inches(0.45)
    elif page.data["layout"] == "section_divider" or _title_on_dark(page) or page.data["layout"] in ("cover", "closing") and deck.art["cover"] != "paper":
        plate = page.block(tuple(v / EMU for v in (picture.left - 73152, picture.top - 73152, picture.width + 146304, picture.height + 146304)), "background")
        picture._element.addprevious(plate._element)  # on a dark slide it gets a light ground
    page.describe(picture, "Logo")


# ---------------------------------------------------------------------------
# 7. Checks that need the words, or the whole deck
# ---------------------------------------------------------------------------

def _texts(data: dict) -> list[str]:
    hero, quote = data.get("hero_metric") or {}, data.get("quote") or {}
    return [str(t) for t in (data["title"], data.get("subtitle"), data.get("section"), *(data.get("bullets") or []), data.get("callout"),
                             hero.get("value"), hero.get("label"), quote.get("text"), *(i.get("caption") for i in data["images"] if len(data["images"]) > 1),
                             *(s.get(k) for s in _stages(data) for k in ("name", "detail")),
                             *(text for s in _sides(data) for text in (s["title"], *s["bullets"])),
                             *(meaning for _, meaning in _symbols(data)),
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
    if len(title) > TITLE_CHARS.get(kind, 90):
        advice = "shorten it, or set title_kind 'action_title' when it states a conclusion" if kind == "topic_title" else "shorten it"
        page.warn(f"title of {len(title)} characters, the limit is {TITLE_CHARS.get(kind, 90)}: {advice}")
    if data.get("subtitle"):
        page.warn("subtitle is NOT on the slide: a content slide has no lead line. Put a condition in a bullet, or drop it")
    if title.rstrip().endswith("?"):
        page.warn("the title is a question: name the topic, or state the finding")
    if not data.get("quote") and data["layout"] != "qa":  # a research question may ask why
        for text in _texts(data):
            if INFORMAL.search(text):
                page.warn(f"'{INFORMAL.search(text)[0]}' is not academic wording: use a neutral label or state the measured fact (design, 2.3)")
                break
    count = sum(len(_plain(t).split()) for t in _texts(data) if t != data.get("section"))
    if deck.max_words and count > deck.max_words:
        page.warn(f"{count} words, the limit is {deck.max_words}: cut or split")
    said = count - len(title.split()) + sum(len(_plain(cell).split()) for cell in _cells(data))
    if said < deck.min_words and not data.get("quote"):
        page.hint(f"only {said} words under the title, a slide that explains itself has {deck.min_words} or more: add the reason, the condition or an example from the report")
    if data.get("math_latex") and not data.get("symbols"):
        page.hint("formula without `symbols`: give the meaning of each sign, [{\"symbol\": \"\\\\gamma\", \"meaning\": ...}], so the page explains it (composition anatomy, blackboard)")
    if len(page.bullets) > 5 and data["layout"] not in ("cards", "qa"):
        page.warn(f"{len(page.bullets)} bullets, the limit is 5: group or split them")
    evidence = any(data.get(k) for k in ("table", "chart", "hero_metric", "math_latex", "math_png_path", "illustration"))
    already = data["layout"] in ("table", "chart", "metric_chart") or data["layout"].startswith("diagram_")  # the adapter reports these
    if deck.needs_citation and evidence and not data.get("source_citation") and not already:
        page.warn("numbers, formula or table without source_citation")


def _check_content(page: _Page, name: str, end: float, area) -> None:
    """Report what would make the slide look unfinished: nothing drawn, half empty, or evidence that nobody explains."""
    data = page.data
    diagram = str(data["layout"]).startswith("diagram_") and not _own_pipeline(data)
    missing = find_unrendered_keys(data, page.drawn)
    missing += [k for k in STRUCTURES if data.get(k) and k not in page.drawn and not diagram]
    if missing:
        page.warn(f"unrendered content: {missing}")
    if not diagram:
        for key in [k for k in BORROWED if data.get(k)]:
            page.warn(f"field '{key}' does not exist in this style, NOT on the slide: use `{BORROWED[key]}`")
    if name == "empty" or end <= area[1]:
        page.warn("the slide is empty: only its title is there")
        return
    if data["layout"] in NOT_CONTENT or page.appendix:
        return
    filled = (end - area[1]) / area[3]
    if filled < LEAST_FILLED:
        page.hint(f"content fills only {filled:.0%} of the height: a larger picture, or a merge with another slide, may help")
    elif page.air and (used := sum(a * share for a, share in page.air) / sum(a for a, _ in page.air)) < LEAST_USED and page.composition != "statement":
        page.hint(f"the coloured blocks are {1 - used:.0%} empty: add the reason, the condition or an example from the report, or choose a smaller composition")
    shown = [k for k in ("table", "chart", "math_latex", "math_png_path") if data.get(k)]
    if shown and not (page.bullets or data.get("callout")):
        page.warn(f"{shown[0]} without explanation: state the finding, and the explanation given by the report (bullets or callout)")


def _check_rhythm(deck: _Deck, main: list[tuple[dict, str, str]]) -> None:
    """Hints about the order of the slides: the eye needs a change, and a few places where it stops (design, section 4.5)."""
    hint, name = (lambda text: deck.warnings.append(f"deck: hint: {text}")), [composition for *_, composition in main]
    index = [data["index"] for data, *_ in main]
    for k in range(1, len(main)):
        if name[k] and name[k] == name[k - 1] and (k < 2 or name[k - 2] != name[k]):
            hint(f"slides {index[k - 1]} and {index[k]} have the same composition ({name[k]}): change one")
        if name[k] in DARK and name[k - 1] in DARK:
            hint(f"slides {index[k - 1]} and {index[k]} are both dark: keep the dark ground for the few points to remember")
    run = 0
    for k, composition in enumerate([*name, "statement"]):
        if composition in LIGHT or not composition and k < len(main):
            run += 1
            continue
        if run > WHITE_RUN:
            hint(f"slides {index[k - run]}-{index[k - 1]} are {run} mostly white slides in a row: put bento, ledger, pillars, versus or a dark one between them")
        run = 0
    if len(main) >= 8:
        many = [i for i, n in zip(index, name) if n in ("full", "margin")]
        if len(many) > len(main) / 2:
            hint(f"{len(many)} of {len(main)} main slides use full or margin {many}: use other compositions")
        formulas = [data["index"] for data, *_ in main if data.get("math_latex")]
        if deck.kind == "research_talk" and len(formulas) > len(main) / 4:
            hint(f"{len(formulas)} of {len(main)} main slides show a formula {formulas}: a talk keeps the few that matter, the others go to the appendix")
        if not set(name) & {*DARK, "versus"}:
            hint("no slide stands out: say the main result or the conclusion with spotlight, statement or blackboard")


def _check_deck(deck: _Deck, shapes: list[tuple[dict, str, str]]) -> None:
    slides, warn = deck.spec["slides"], deck.warnings.append
    if deck.needs_appendix and len(slides) > 2 and deck.main_total == len(slides):
        warn(f"deck: hint: {deck.kind} usually needs at least one appendix slide (is_appendix: true) for the questions of the committee")
    if any(d["images"] and re.search(r"\[\d+\]", str(d.get("source_citation") or "")) for d in slides) and all(d["layout"] != "references" for d in slides):
        warn("deck: pictures of another work without a references slide: nothing on the slides credits them")
    for data in slides:  # the source line is not on the slide, so a borrowed number must carry its [n] itself
        shown = " ".join([*_texts(data), *_cells(data)])
        hidden = {n for n in re.findall(r"\[(\d+)\]", str(data.get("source_citation") or "")) if f"[{n}]" not in shown}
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
    main = [one for one in shapes if one[1] not in ("cover", "references", "") and not one[0].get("is_appendix") and one[0]["layout"] != "appendix"]
    _check_rhythm(deck, main)
    plain = [d["index"] for d, name, composition in main if name == "text" or composition in ("ledger", "pillars", "stairs") or name == "cards"]
    if len(main) >= 8 and len(plain) > len(main) / 3:
        warn(f"deck: hint: {len(plain)} of {len(main)} main slides are text only {plain}: show evidence, or use cards, qa, diagram_pipeline")


# ---------------------------------------------------------------------------
# 8. Entry point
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
            run.set("sz", str(round(deck.title_pt * 100)))
            run.set("b", "1")
    theme = master.part.part_related_by(RELATIONSHIP_TYPE.THEME)
    xml = theme.blob.decode("utf-8")
    xml = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + deck.font, xml)
    slots = {"dk2": "text", "lt2": "surface", "accent1": "accent", "accent2": "chart_2", "accent3": "chart_3", "accent4": "chart_context",
             "accent5": "explain", "accent6": "limit"}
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


def _new_slide(prs, with_body: bool, chosen: int | None = None):
    """Add a slide with a real title placeholder, and a body placeholder when it holds a list."""
    skip = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}
    titles, bodies = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}, {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
    ranked = []
    for order, layout in enumerate(prs.slide_layouts):
        types = [p.placeholder_format.type for p in layout.placeholders if p.placeholder_format.type not in skip]
        others = [t for t in types if t not in titles]
        fits = with_body and len(others) == 1 and others[0] in bodies or not with_body and not others
        ranked.append((not any(t in titles for t in types), not fits, len(others), order, layout))
    layout = min(ranked, key=lambda r: r[:4])[-1] if ranked else prs.slide_layouts[0]
    if chosen is not None and chosen < len(prs.slide_layouts) and any(p.placeholder_format.type in titles for p in prs.slide_layouts[chosen].placeholders):
        layout = prs.slide_layouts[chosen]
    slide, title, body = prs.slides.add_slide(layout), None, None
    for shape in list(slide.placeholders):
        if shape.placeholder_format.type in titles and title is None:
            title = shape
        elif with_body and shape.placeholder_format.type in bodies and body is None:
            body = shape
        else:
            shape._element.getparent().remove(shape._element)
    return slide, title, body


def _apply_extracted_bg(slide, prs, layout: str, deck: _Deck) -> bool:
    """Layer extracted template background PNG (cover/content/divider/closing) behind slide shapes."""
    bgs = (deck.brand.get("backgrounds") or deck.template.get("backgrounds") or {})
    if not isinstance(bgs, dict) or not bgs:
        return False
    if layout == "cover":
        key = "cover"
    elif layout == "closing":
        key = "closing"
    elif layout == "section_divider":
        key = "divider"
    else:
        key = "content"
    raw_path = bgs.get(key) or (bgs.get("content") if key not in ("cover", "closing") else None)
    if not raw_path:
        return False
    p = Path(str(raw_path))
    if not p.is_file():
        return False
    pic = slide.shapes.add_picture(str(p), 0, 0, width=prs.slide_width, height=prs.slide_height)
    sp_tree = slide.shapes._spTree
    sp_tree.remove(pic._element)
    sp_tree.insert(2, pic._element)  # right after nvGrpSpPr + grpSpPr -> behind all text/shapes
    return True


def render(prs, spec: dict, style: dict) -> list[str]:
    deck = _Deck(prs, spec, style)
    with_template = bool(spec["brand"].get("template_pptx"))
    if with_template:
        _drop_old_slides(prs)
    else:
        _prepare_master(deck)
    shapes = []
    for data in spec["slides"]:
        layout = data["layout"]
        listing = bool(data.get("bullets")) and layout not in (*NOT_CONTENT, "cards", "qa") and not (
            layout.startswith("diagram_") or data["images"] or any(data.get(k) for k in (*EVIDENCE, *STRUCTURES, "hero_metric")))
        layout_map = deck.template.get("pptx_layout_map", {})
        chosen = layout_map.get(layout, layout_map.get("cover") if layout == "section_divider" else None) if with_template else None
        slide, title, body = _new_slide(prs, listing or layout == "references", chosen)
        page = _Page(slide, data, deck)
        page.composition = _compose(page)
        has_bg_img = _apply_extracted_bg(slide, prs, layout, deck)
        if page.composition == "statement" and not has_bg_img:
            _dark(page)
        if not has_bg_img:
            _rail(page)
        if layout in ("cover", "closing", "section_divider"):
            (_divider if layout == "section_divider" else _cover)(page, title)
            name = "cover"
        else:
            area = _frame(page, title)
            before = len(slide.shapes)
            name = _body(page, area, body)
            ends = _shape_ends(page, before) + ([page.ends[body.shape_id]] if body is not None and body.shape_id in page.ends else [])
            if deck.kind and _kind_of_content(page) and not page.appendix:
                deck.used.append(page.composition)
        deck.loud = layout == "section_divider" or name.startswith(DARK)
        if body is not None and not body.text_frame.text.strip() and not body._element.xpath(".//*[local-name()='oMath']"):
            body._element.getparent().remove(body._element)
        _logo(page)
        shapes.append((data, name, page.composition if _kind_of_content(page) else ""))
        if name == "cover":
            missing = find_unrendered_keys(data, page.drawn)
            if missing:
                page.warn(f"unrendered content: {missing}")
        else:
            _check_content(page, name, max(ends, default=0.0), area)
        _check_words(page)
        set_notes(slide, _notes(deck, data))
    _link_rail(prs, deck)
    _check_deck(deck, shapes)
    return deck.warnings
