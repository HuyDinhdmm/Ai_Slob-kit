"""Convert one LaTeX formula to OMML, the native equation format of PowerPoint (Owner: M2 · S1-08).

A formula placed with `add_formula()` is a real PowerPoint equation: click it and edit it by hand.
The PNG from render_math_png.py is only stored as the fallback for apps that cannot read OMML.

The parser is strict: a command it does not know raises MathRenderError. It never drops or guesses
a symbol, because a wrong formula on a slide is worse than a missing one.

Command line: use render_math_png.py, which writes both the OMML and the PNG.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

DEFAULT_FONT_SIZE_PT = 28.0
MIN_READABLE_PT = 14.0  # below this PowerPoint wraps the formula instead of shrinking it further
DEFAULT_COLOR = "#14181F"  # palette.text of academic-defense
EMU_PER_INCH = 914400

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_DELIMITERS = (("$$", "$$"), ("$", "$"), (r"\[", r"\]"), (r"\(", r"\)"))

_SYMBOLS = dict(zip(*[iter("""
alpha α beta β gamma γ delta δ epsilon ϵ varepsilon ε zeta ζ eta η theta θ vartheta ϑ iota ι kappa κ varkappa ϰ
lambda λ mu μ nu ν xi ξ pi π varpi ϖ rho ρ varrho ϱ sigma σ varsigma ς tau τ upsilon υ phi ϕ varphi φ chi χ psi ψ
omega ω Gamma Γ Delta Δ Theta Θ Lambda Λ Xi Ξ Pi Π Sigma Σ Upsilon Υ Phi Φ Psi Ψ Omega Ω
imath ı jmath ȷ ell ℓ hbar ℏ Re ℜ Im ℑ wp ℘ aleph ℵ partial ∂ nabla ∇ infty ∞ emptyset ∅ varnothing ∅
forall ∀ exists ∃ nexists ∄ neg ¬ lnot ¬ top ⊤ bot ⊥ angle ∠ triangle △ square □ prime ′ degree °
pm ± mp ∓ times × div ÷ cdot ⋅ ast ∗ star ⋆ circ ∘ bullet ∙ oplus ⊕ ominus ⊖ otimes ⊗ odot ⊙ oslash ⊘
cap ∩ cup ∪ sqcap ⊓ sqcup ⊔ uplus ⊎ wedge ∧ land ∧ vee ∨ lor ∨ setminus ∖ dagger † ddagger ‡ amalg ⨿
leq ≤ le ≤ geq ≥ ge ≥ neq ≠ ne ≠ ll ≪ gg ≫ leqslant ⩽ geqslant ⩾ lesssim ≲ gtrsim ≳ approx ≈ approxeq ≊
equiv ≡ cong ≅ sim ∼ simeq ≃ asymp ≍ doteq ≐ triangleq ≜ coloneqq ≔ propto ∝ prec ≺ succ ≻ preceq ⪯ succeq ⪰
in ∈ notin ∉ ni ∋ subset ⊂ supset ⊃ subseteq ⊆ supseteq ⊇ subsetneq ⊊ supsetneq ⊋ nsubseteq ⊈ sqsubseteq ⊑
mid ∣ nmid ∤ parallel ∥ nparallel ∦ perp ⊥ models ⊨ vdash ⊢ dashv ⊣ vDash ⊨ therefore ∴ because ∵
to → rightarrow → leftarrow ← gets ← leftrightarrow ↔ uparrow ↑ downarrow ↓ updownarrow ↕ Rightarrow ⇒ Leftarrow ⇐
Leftrightarrow ⇔ Uparrow ⇑ Downarrow ⇓ longrightarrow ⟶ longleftarrow ⟵ longleftrightarrow ⟷ Longrightarrow ⟹
Longleftarrow ⟸ Longleftrightarrow ⟺ implies ⟹ impliedby ⟸ iff ⟺ mapsto ↦ longmapsto ⟼ hookrightarrow ↪
hookleftarrow ↩ rightharpoonup ⇀ rightleftharpoons ⇌ nearrow ↗ searrow ↘ leadsto ⇝
ldots … dots … cdots ⋯ vdots ⋮ ddots ⋱ colon : lbrace { rbrace } langle ⟨ rangle ⟩ lfloor ⌊ rfloor ⌋ lceil ⌈ rceil ⌉
vert | lvert | rvert | Vert ‖ lVert ‖ rVert ‖ | ‖ backslash \\ lbrack [ rbrack ]
""".split())] * 2))
_SYMBOLS.update({ch: ch for ch in "%#_${}&"})

_SPACES = {",": "\u2009", "thinspace": "\u2009", ":": "\u2005", ">": "\u2005", ";": "\u2004", " ": "\u2004",
           "enspace": "\u2002", "quad": "\u2003", "qquad": "\u2003\u2003", "!": ""}
_ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303", "bar": "\u0304",
            "vec": "\u20d7", "overrightarrow": "\u20d7", "dot": "\u0307", "ddot": "\u0308", "dddot": "\u20db",
            "acute": "\u0301", "grave": "\u0300", "breve": "\u0306", "check": "\u030c", "mathring": "\u030a"}
_LINES = {"overline": "top", "underline": "bot"}
_BRACES = {"overbrace": ("⏞", "top"), "underbrace": ("⏟", "bot")}
_FONTS = {"mathbf": "b", "boldsymbol": "bi", "bm": "bi", "mathrm": "p", "mathit": "i", "mathnormal": "i",
          "mathcal": "script", "mathscr": "script", "mathbb": "double-struck", "mathfrak": "fraktur",
          "mathsf": "sans-serif", "mathtt": "monospace"}
_ALPHABETS = {"script": r"[A-Za-z\s]", "double-struck": r"[A-Za-z0-9\s]", "fraktur": r"[A-Za-z\s]"}
_TEXTS = {"text": "text", "mbox": "text", "textrm": "text", "textnormal": "text", "textbf": "text-b", "textit": "text-i"}
_FRACTIONS = {"frac", "dfrac", "tfrac", "cfrac"}
_BIG = dict(zip(*[iter("sum ∑ prod ∏ coprod ∐ bigcap ⋂ bigcup ⋃ bigsqcup ⨆ bigoplus ⨁ bigotimes ⨂ bigodot ⨀ "
                       "bigvee ⋁ bigwedge ⋀ biguplus ⨄".split())] * 2))
_INTEGRALS = {"int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮"}
_LIMIT_FUNCTIONS = {"lim", "liminf", "limsup", "max", "min", "sup", "inf", "det", "gcd", "Pr", "argmax", "argmin"}
_FUNCTIONS = _LIMIT_FUNCTIONS - {"argmax", "argmin"} | set(
    "arccos arcsin arctan arg cos cosh cot coth csc deg dim exp hom ker lg ln log sec sin sinh tan tanh".split())
_IGNORED = {"displaystyle", "textstyle", "scriptstyle", "nonumber", "notag"}  # size and numbering only
_SIZES = re.compile(r"\\[bB]igg?[lrm]?")
_MATRICES = {"matrix": "", "smallmatrix": "", "array": "", "pmatrix": "()", "bmatrix": "[]", "Bmatrix": "{}",
             "vmatrix": "||", "Vmatrix": "‖‖"}
_ALIGNED = {"aligned", "align", "align*", "split", "gathered", "gather", "gather*", "equation", "equation*"}

_OPENING, _CLOSING = set("([{⟨⌊⌈"), set(")]}⟩⌋⌉")
_RELATIONS = set("=<>≤≥≠≪≫⩽⩾≲≳≈≊≡≅∼≃≍≐≜≔∝≺≻⪯⪰∈∉∋⊂⊃⊆⊇⊊⊋⊈⊑∣∥⊨⊢→←↔⇒⇐⇔⟶⟵⟷⟹⟸⟺↦⟼,;:")
_BINARY = set("+−±∓")
_TERMINATORS = {None, "}", "&", r"\\", r"\right", r"\middle", r"\end"}
_EMPTY = "\u200b"  # an empty OMML slot shows a dotted box on the slide; this invisible character prevents it


class MathRenderError(ValueError):
    """The formula was not rendered. `code` is stable for callers; the message explains the fix."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code


def _invalid(message: str) -> MathRenderError:
    return MathRenderError("INVALID_LATEX", message)


def _unsupported(message: str) -> MathRenderError:
    return MathRenderError("UNSUPPORTED_LATEX", message)


# ---------------------------------------------------------------------------
# 1. Input cleaning, shared with render_math_png.py
# ---------------------------------------------------------------------------

def _trim(text: str) -> str:
    """Strip outer spaces but keep a trailing "\\ ", which is a LaTeX space command."""
    return re.sub(r"(?<!\\)\s+$", "", text.lstrip())


def clean_latex(latex: str) -> str:
    """Return the formula without outer math delimiters, or raise if it is not exactly one formula."""
    if not isinstance(latex, str) or not latex.strip():
        raise MathRenderError("EMPTY_FORMULA", "The formula is empty.")

    # A line break or tab is only a space in LaTeX, so a formula may span several lines. Directly before a letter it is
    # still rejected: a badly escaped JSON string turns "\nu" into a line break + "u", and the symbol would be lost.
    latex = re.sub(r"[\r\n\t](?![A-Za-z])", " ", latex)
    control = next((ch for ch in latex if unicodedata.category(ch) == "Cc"), None)
    if control is not None:
        raise _invalid(f"The formula contains control character {control!r} before a letter. Write it on one line; in JSON, double every "
                       r'backslash ("\\theta"), otherwise "\t", "\f", "\n"... swallow the start of the command.')

    text = _trim(unicodedata.normalize("NFC", latex))  # NFC joins decomposed Vietnamese accents
    for opening, closing in _DELIMITERS:
        if len(text) >= len(opening + closing) and text.startswith(opening) and text.endswith(closing):
            text = _trim(text[len(opening):-len(closing)])
            break
    if not text:
        raise MathRenderError("EMPTY_FORMULA", "The formula is empty.")

    if any(unicodedata.combining(ch) for ch in text):
        raise _unsupported(r"Combining accents are not supported: use \hat{x}, \bar{x}, \vec{x}...")
    if len(re.search(r"\\*$", text).group()) % 2:
        raise _invalid("The formula ends with an incomplete command: '\\'.")
    if "$" in re.sub(r"\\[\\$]", "", text):
        raise _invalid(r"Unexpected '$': pass exactly one formula; write a dollar sign as \$.")
    return text


# ---------------------------------------------------------------------------
# 2. LaTeX -> syntax tree
# ---------------------------------------------------------------------------

@dataclass
class _Node:
    """`kind` selects the OMML element; `parts` are child lists in OMML order."""

    kind: str
    parts: list[list] = field(default_factory=list)
    text: str = ""  # characters, accent or delimiters, depending on the kind
    style: str = ""


@dataclass
class _Operator:
    """A big operator (sum, integral) or a named function, with its limits and the term it applies to."""

    text: str
    big: bool
    stacked: bool  # limits above/below instead of at the side
    sub: list | None = None
    sup: list | None = None
    body: list = field(default_factory=list)


def _tokenize(text: str, grow: bool) -> list[str]:
    """Split into commands and characters. OMML has no fixed bracket sizes: with `grow`, \\big( ... \\big)
    becomes \\left( ... \\right), which PowerPoint sizes by itself; without it the size is dropped."""
    tokens: list[str] = []
    size = ""
    for token in re.findall(r"\\[A-Za-z]+|\\.|.", text):
        if _SIZES.fullmatch(token):
            size = token
            continue
        if size and not token.isspace():
            char = _SYMBOLS.get(token[1:], token)
            side = size[-1] if size[-1] in "lr" else "l" if char in _OPENING else "r" if char in _CLOSING else ""
            if grow and side:
                tokens.append({"l": r"\left", "r": r"\right"}[side])
            size = ""
        tokens.append(token)
    if size:
        raise _invalid(f"{size} needs a bracket after it.")
    return tokens


def _default_style(char: str) -> str:
    """LaTeX defaults: Latin and lowercase Greek letters are italic; digits, signs, capital Greek are upright."""
    upright = "Α" <= char <= "Ω" or "\u2100" <= char <= "\u214f"
    return "i" if char.isalpha() and not upright else "p"


def _is_char(item, chars: set[str]) -> bool:
    return isinstance(item, _Node) and item.kind == "char" and item.text in chars


class _Parser:
    def __init__(self, latex: str, grow: bool = True) -> None:
        self.tokens = _tokenize(latex, grow)
        self.pos = 0
        self.in_alignment = 0

    def peek(self) -> str | None:
        """Next token; spaces mean nothing in math mode."""
        while self.pos < len(self.tokens) and self.tokens[self.pos].isspace():
            self.pos += 1
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def next(self) -> str:
        token = self.peek()
        if token is None:
            raise _invalid("The formula ends too early: an argument or a closing brace is missing.")
        self.pos += 1
        return token

    def expression(self, ends: set, style: str | None = None) -> tuple[list, str | None]:
        """Parse until a token in `ends`; consume it and return it with the parsed items."""
        items: list = []
        while True:
            token = self.peek()
            if token in ends:
                self.pos += token is not None
                return _attach_operands(items), token
            if token in _TERMINATORS:
                expected = " or ".join(sorted(str(end) for end in ends if end)) or "the end of the formula"
                raise _invalid(f"Found {token or 'the end of the formula'} but expected {expected}.")
            items.extend(self.scripted(style))

    def argument(self, style: str | None = None) -> list:
        token = self.peek()
        if token == "{":
            self.pos += 1
            return self.expression({"}"}, style)[0]
        if token in _TERMINATORS or token in ("^", "_"):
            raise _invalid(f"A command is missing its argument before {token or 'the end of the formula'}.")
        return self.atom(style)

    def raw_argument(self) -> str:
        """Text between braces, spaces included, for \\text{...} and \\begin{...}."""
        if self.next() != "{":
            raise _invalid(r"Write the braces, e.g. \text{...}.")
        out, depth = "", 1
        while self.pos < len(self.tokens):
            token = self.tokens[self.pos]
            self.pos += 1
            if token in "{}":
                depth += 1 if token == "{" else -1
                if depth == 0:
                    return out
            elif token.startswith("\\"):
                if token[1:] not in _SPACES and token[1:] not in set("%#_${}&"):
                    raise _unsupported(f"{token} is not supported inside a text argument.")
                out += _SPACES.get(token[1:], token[1:])
            else:
                out += token
        raise _invalid("A closing brace '}' is missing.")

    def scripted(self, style: str | None) -> list:
        base = [] if self.peek() in ("^", "_") else self.atom(style)
        operator = base[0] if len(base) == 1 and isinstance(base[0], _Operator) else None
        sub: list | None = None
        sup: list | None = None
        primes: list = []
        while (token := self.peek()) in ("^", "_", "'", r"\limits", r"\nolimits"):
            self.pos += 1
            if token == "'":
                if sup is not None:
                    raise _invalid("Write the prime before the superscript: x'^2.")
                primes.append(_Node("char", text="′", style="p"))
            elif token == "^":
                if sup is not None:
                    raise _invalid("Double superscript: use braces, e.g. {x^a}^b or x^{ab}.")
                sup = self.argument()
            elif token == "_":
                if sub is not None:
                    raise _invalid("Double subscript: use braces, e.g. x_{ij}.")
                sub = self.argument()
            elif operator is None:
                raise _invalid(f"{token} is only allowed right after an operator such as \\sum or \\lim.")
            else:
                operator.stacked = token == r"\limits"
        if primes:
            sup = primes + (sup or [])
        if sub is None and sup is None:
            return base
        if operator:
            operator.sub, operator.sup = sub, sup
            return base
        if len(base) == 1 and isinstance(base[0], _Node) and base[0].kind == "groupChr":
            for tag, mark in (("limLow", sub), ("limUpp", sup)):  # the label of \underbrace / \overbrace
                base = base if mark is None else [_Node(tag, [base, mark])]
            return base
        kind = "sSubSup" if sub is not None and sup is not None else "sSub" if sub is not None else "sSup"
        return [_Node(kind, [part for part in (base, sub, sup) if part is not None])]

    def atom(self, style: str | None) -> list:
        token = self.next()
        if token == "{":
            return [_Node("group", [self.expression({"}"}, style)[0]])]
        if token.startswith("\\"):
            return self.command(token[1:], style)
        if token in '%#"':
            raise _invalid(f"Unexpected {token!r}: write \\{token} for the sign itself." if token != '"'
                           else "Unexpected double quote: use '' for a double prime.")
        if token == "~":
            return [_Node("char", text="\u00a0", style="p")]
        return self.char({"-": "−", "*": "∗"}.get(token, token), style)

    def char(self, char: str, style: str | None) -> list:
        allowed = _ALPHABETS.get(style or "")
        if allowed and not re.fullmatch(allowed, char):
            raise _unsupported(f"{char!r} has no {style} form: keep it outside \\mathcal, \\mathbb, \\mathfrak.")
        if char == "&" and self.in_alignment:
            raise _unsupported(r"\& cannot be used inside an aligned environment.")
        return [_Node("char", text=char, style=style or _default_style(char))]

    def command(self, name: str, style: str | None) -> list:
        if name in _SPACES:
            return [_Node("char", text=_SPACES[name], style="p")] if _SPACES[name] else []
        if name in _SYMBOLS:
            return self.char(_SYMBOLS[name], style)
        if name in _IGNORED:
            return []
        if name in _TEXTS:
            return [_Node("char", text=self.raw_argument(), style=_TEXTS[name])]
        if name in _FONTS:
            return [_Node("group", [self.argument(_FONTS[name])])]
        if name == "textcolor":
            color = self.raw_argument().lstrip("#").upper()
            if not re.fullmatch(r"[0-9A-F]{6}", color):
                raise _unsupported(r"\textcolor takes a colour as six hexadecimal digits: \textcolor{1B4965}{x}.")
            return [_Node("color", [self.argument(style)], text=color)]
        if name in _FRACTIONS:
            return [_Node("f", [self.argument(style), self.argument(style)])]
        if name == "binom":
            return [_Node("d", [[_Node("f", [self.argument(style), self.argument(style)], text="noBar")]], text="()")]
        if name == "sqrt":
            index: list = []
            if self.peek() == "[":
                self.pos += 1
                index = self.expression({"]"})[0]
            return [_Node("rad", [index, self.argument(style)])]
        if name in _ACCENTS:
            return [_Node("acc", [self.argument(style)], text=_ACCENTS[name])]
        if name in _LINES:
            return [_Node("bar", [self.argument(style)], text=_LINES[name])]
        if name in _BRACES:
            return [_Node("groupChr", [self.argument(style)], *_BRACES[name])]
        if name in ("overset", "stackrel", "underset"):
            mark, base = self.argument(), self.argument(style)
            return [_Node("limLow" if name == "underset" else "limUpp", [base, mark])]
        if name in _BIG or name in _INTEGRALS:
            return [_Operator(_BIG.get(name) or _INTEGRALS[name], big=True, stacked=name in _BIG)]
        if name in _FUNCTIONS:
            text = {"liminf": "lim\u2009inf", "limsup": "lim\u2009sup"}.get(name, name)
            return [_Operator(text, big=False, stacked=name in _LIMIT_FUNCTIONS)]
        if name == "operatorname":
            starred = self.peek() == "*"
            self.pos += starred
            text = self.raw_argument()
            return [_Operator(text, big=False, stacked=starred or re.sub(r"\s", "", text) in _LIMIT_FUNCTIONS)]
        if name == "bmod":
            return [_Node("char", text="\u2004mod\u2004", style="p")]
        if name == "pmod":
            return [_Node("char", text="\u2003", style="p"), _Node("d", [[_Node("char", text="mod\u2004", style="p"), *self.argument(style)]], text="()")]
        if name == "not":
            token = self.next()
            sign = _SYMBOLS.get(token[1:], token) if token.startswith("\\") else token
            negated = unicodedata.normalize("NFC", sign + "\u0338")
            if len(negated) != 1:
                raise _unsupported(r"\not is not available for this symbol: use \neq, \notin...")
            return self.char(negated, style)
        if name == "left":
            return [self.fence(style)]
        if name == "begin":
            return [self.environment(style)]
        if name == "substack":
            if self.next() != "{":
                raise _invalid(r"Write the braces: \substack{... \\ ...}.")
            return [_Node("eqArr", [row[0] for row in self.rows({"}"}, style, columns=False)])]
        raise _unsupported(f"Unknown or unsupported command \\{name}.")

    def delimiter(self) -> str:
        """One fence character, or "" for the invisible '.'."""
        token = self.next()
        char = "" if token == "." else {"<": "⟨", ">": "⟩"}.get(token, _SYMBOLS.get(token[1:], token))
        if char and char not in _OPENING | _CLOSING | set("|‖/\\↑↓↕⇑⇓"):
            raise _invalid(f"{token} is not a delimiter: use ( ) [ ] \\{{ \\}} | \\Vert \\langle \\rangle or '.'.")
        return char

    def fence(self, style: str | None) -> _Node:
        opening, parts, separators = self.delimiter(), [], set()
        while True:
            items, end = self.expression({r"\right", r"\middle"}, style)
            parts.append(items)
            if end == r"\right":
                break
            separators.add(self.delimiter())
        if len(separators) > 1:
            raise _unsupported(r"Use the same \middle delimiter everywhere inside one \left ... \right.")
        return _Node("d", parts, text="\n".join([opening, self.delimiter(), *separators]))

    def environment(self, style: str | None) -> _Node:
        name = self.raw_argument()
        if name not in _MATRICES and name not in _ALIGNED and name != "cases":
            raise _unsupported(f"Unsupported environment '{name}': use matrix, pmatrix, bmatrix, cases or aligned.")
        columns = ""
        if name == "array":
            columns = self.raw_argument().replace(" ", "")
            if not re.fullmatch(r"[lcr]+", columns):
                raise _unsupported("Only l, c and r columns are supported in array, without lines.")
        aligned = name in _ALIGNED or name == "cases"
        self.in_alignment += aligned
        rows = self.rows({r"\end"}, style, columns=True)
        self.in_alignment -= aligned
        if self.raw_argument() != name:
            raise _invalid(f"\\begin{{{name}}} is closed by another \\end.")
        if name in _ALIGNED:  # OMML aligns the rows of an equation array at '&', exactly like LaTeX
            joined = [[item for k, cell in enumerate(row) for item in
                       ([_Node("char", text="&", style="p")] if k else []) + cell] for row in rows]
            return _Node("eqArr", joined)
        width = max(map(len, rows))
        if columns and width > len(columns):
            raise _invalid("A row of the array has more cells than the column list.")
        cells = [cell for row in rows for cell in row + [[]] * (width - len(row))]
        if name == "cases":  # PowerPoint centres matrix columns; '&' in an equation array aligns them left
            mark, gap = _Node("char", text="&", style="p"), _Node("char", text="&\u2003&", style="p")
            joined = [[item for k, cell in enumerate(row) for item in [gap if k else mark, *cell]] for row in rows]
            return _Node("d", [[_Node("eqArr", joined)]], text="{")
        columns = columns[:width] or "c" * width
        matrix = _Node("m", cells, text=columns)
        return _Node("d", [[matrix]], text=_MATRICES[name]) if _MATRICES[name] else matrix

    def rows(self, ends: set, style: str | None, columns: bool) -> list[list[list]]:
        rows: list[list[list]] = [[]]
        while True:
            items, end = self.expression({r"\\", *ends, *({"&"} if columns else ())}, style)
            rows[-1].append(items)
            if end == r"\\":
                rows.append([])
            elif end in ends:
                break
        if len(rows) > 1 and not any(rows[-1]):
            rows.pop()  # a trailing \\ does not start a new row
        return rows


def _attach_operands(items: list) -> list:
    """Give each operator the term after it; OMML needs it for spacing and shows an empty box without it."""
    out, i = [], 0
    while i < len(items):
        node, i = _take(items, i)
        out.append(node)
    return out


def _take(items: list, i: int) -> tuple[object, int]:
    node = items[i]
    i += 1
    if not isinstance(node, _Operator) or node.body:
        return node, i
    depth = 0
    while i < len(items):
        item = items[i]
        if _is_char(item, _OPENING):
            depth += 1
        elif _is_char(item, _CLOSING):
            if depth == 0:
                break
            depth -= 1
        elif depth == 0 and (_is_char(item, _RELATIONS) or _is_char(item, _BINARY) and (node.body or not node.big)):
            break
        part, i = _take(items, i)
        node.body.append(part)
        if not node.big and depth == 0 and not (i < len(items) and _is_char(items[i], _OPENING)):
            break  # a function takes one term, f or f(x); a sum or integral takes the whole product
    return node, i


# ---------------------------------------------------------------------------
# 3. Syntax tree -> OMML
# ---------------------------------------------------------------------------

def _m(tag: str, *children, val: str | None = None) -> etree._Element:
    element = etree.Element(f"{{{NS_M}}}{tag}", nsmap={"m": NS_M, "a": NS_A})
    if val is not None:
        element.set(f"{{{NS_M}}}val", val)
    element.extend(children)
    return element


class _Writer:
    def __init__(self, font_pt: float, color: str) -> None:
        self.size, self.color = str(round(font_pt * 100)), color.lstrip("#").upper()
        self.small = 0  # depth of indices and limits

    def run_format(self, bold: bool = False, italic: bool = True) -> etree._Element:
        props = etree.Element(f"{{{NS_A}}}rPr", lang="en-US", sz=self.size, b=str(int(bold)), i=str(int(italic)))
        fill = etree.SubElement(props, f"{{{NS_A}}}solidFill")
        etree.SubElement(fill, f"{{{NS_A}}}srgbClr", val=self.color)
        etree.SubElement(props, f"{{{NS_A}}}latin", typeface="Cambria Math")
        return props

    def props(self, tag: str, *children) -> etree._Element:
        return _m(tag, *children, _m("ctrlPr", self.run_format()))

    def run(self, text: str, style: str) -> etree._Element:
        if style.startswith("text"):
            text = text.replace("-", "\u2010")  # PowerPoint draws a plain hyphen as a minus sign
            if self.small:  # normal text ("nor") does not shrink in an index, upright math letters do
                text, style = text.replace(" ", "\u00a0"), {"text": "p", "text-b": "b", "text-i": "i"}[style]
        if style.startswith("text"):
            kind, bold, italic = [_m("nor")], style == "text-b", style == "text-i"
        else:
            script = [_m("scr", val=style)] if style not in ("p", "b", "i", "bi") else []
            kind = [*script, _m("sty", val="p" if script else style)]
            bold, italic = style in ("b", "bi"), style in ("i", "bi")
        content = _m("t")
        try:
            content.text = text
        except ValueError as exc:
            raise MathRenderError("UNSUPPORTED_CHARACTER", f"PowerPoint cannot store {text!r}.") from exc
        content.set(XML_SPACE, "preserve")
        return _m("r", _m("rPr", *kind), self.run_format(bold, italic), content)

    def slot(self, tag: str, items: list) -> etree._Element:
        small = tag in ("sub", "sup", "lim", "deg")
        self.small += small
        children = self.build(items) or [self.run(_EMPTY, "p")]
        self.small -= small
        return _m(tag, *children)

    def build(self, items: list) -> list[etree._Element]:
        """Neighbouring characters of one style share a run, so the user edits words, not single letters."""
        out: list[etree._Element] = []
        text, style = "", ""
        for item in [*items, None]:
            is_char = isinstance(item, _Node) and item.kind == "char"
            if text and not (is_char and item.style == style):
                out.append(self.run(text, style))
                text = ""
            if is_char:
                text, style = text + item.text, item.style
            elif isinstance(item, _Operator):
                out += self.operator(item)
            elif item is not None and item.kind == "group":
                out += self.build(item.parts[0])
            elif item is not None and item.kind == "color":
                usual, self.color = self.color, item.text
                out += self.build(item.parts[0])
                self.color = usual
            elif item is not None:
                out.append(self.node(item))
        return out

    def limits(self, base: list, sub: list | None, sup: list | None) -> list:
        for tag, mark in (("limLow", sub), ("limUpp", sup)):
            if mark is not None:
                base = [_m(tag, self.props(f"{tag}Pr"), _m("e", *base), self.slot("lim", mark))]
        return base

    def operator(self, op: _Operator) -> list[etree._Element]:
        if op.big:
            props = [_m("chr", val=op.text), _m("limLoc", val="undOvr" if op.stacked else "subSup")]
            props += [_m("subHide", val="1")] if op.sub is None else []
            props += [_m("supHide", val="1")] if op.sup is None else []
            return [_m("nary", self.props("naryPr", *props), self.slot("sub", op.sub or []),
                       self.slot("sup", op.sup or []), self.slot("e", op.body))]
        label = [self.run(op.text, "p")]
        if op.stacked:
            label = self.limits(label, op.sub, op.sup)
        elif op.sub is not None or op.sup is not None:
            tag = "sSubSup" if op.sub is not None and op.sup is not None else "sSub" if op.sub is not None else "sSup"
            marks = [self.slot(name, part) for name, part in (("sub", op.sub), ("sup", op.sup)) if part is not None]
            label = [_m(tag, self.props(f"{tag}Pr"), _m("e", *label), *marks)]
        if not op.body:
            return label
        return [_m("func", self.props("funcPr"), _m("fName", *label), self.slot("e", op.body))]

    def node(self, node: _Node) -> etree._Element:
        kind, parts = node.kind, node.parts
        if kind == "f":
            props = [_m("type", val=node.text)] if node.text else []
            return _m("f", self.props("fPr", *props), self.slot("num", parts[0]), self.slot("den", parts[1]))
        if kind == "rad":
            hide = [] if parts[0] else [_m("degHide", val="1")]
            return _m("rad", self.props("radPr", *hide), self.slot("deg", parts[0]), self.slot("e", parts[1]))
        if kind == "acc":
            return _m("acc", self.props("accPr", _m("chr", val=node.text)), self.slot("e", parts[0]))
        if kind == "bar":
            return _m("bar", self.props("barPr", _m("pos", val=node.text)), self.slot("e", parts[0]))
        if kind == "groupChr":
            opposite = "bot" if node.style == "top" else "top"
            props = [_m("chr", val=node.text), _m("pos", val=node.style), _m("vertJc", val=opposite)]
            return _m("groupChr", self.props("groupChrPr", *props), self.slot("e", parts[0]))
        if kind == "d":
            # "()" for fixed pairs; "\n"-joined opening, closing, separator from \left ... \right
            marks = node.text.split("\n") if "\n" in node.text else [*node.text, ""][:2]
            props = [_m("begChr", val=marks[0]), _m("sepChr", val=marks[2] if len(marks) > 2 else "|"),
                     _m("endChr", val=marks[1])]
            return _m("d", self.props("dPr", *props), *(self.slot("e", part) for part in parts))
        if kind in ("limLow", "limUpp"):
            base = parts[0]
            limit = self.limits(self.build(base) or [self.run(_EMPTY, "p")],
                                *((parts[1], None) if kind == "limLow" else (None, parts[1])))[0]
            if len(base) == 1 and _is_char(base[0], _RELATIONS | _BINARY):  # keep the spacing of an operator
                return _m("box", self.props("boxPr", _m("opEmu", val="1")), _m("e", limit))
            return limit
        if kind == "eqArr":
            return _m("eqArr", self.props("eqArrPr"), *(self.slot("e", part) for part in parts))
        if kind == "m":
            width = len(node.text)
            columns = [_m("mc", _m("mcPr", _m("count", val="1"), _m("mcJc", val=_JUSTIFY[c]))) for c in node.text]
            rows = [_m("mr", *(self.slot("e", cell) for cell in parts[k:k + width])) for k in range(0, len(parts), width)]
            return _m("m", self.props("mPr", _m("mcs", *columns)), *rows)
        marks = [self.slot(tag, part) for tag, part in zip({"sSub": ["sub"], "sSup": ["sup"]}.get(kind, ["sub", "sup"]), parts[1:])]
        return _m(kind, self.props(f"{kind}Pr"), self.slot("e", parts[0]), *marks)


_JUSTIFY = {"l": "left", "c": "center", "r": "right"}


def color_symbols(latex: str, colors: dict[str, str]) -> str:
    """Wrap every occurrence of a symbol ('\\gamma', 'm_t^i') in \\textcolor, so the reader finds it again in the explanation.

    A symbol followed by an index is another symbol (`x` is not `x_t`), and letters inside a word (`KL`) or a text stay as they are.
    """
    tokens = [(m.group(), m.start(), m.end()) for m in re.finditer(r"\\[A-Za-z]+|\\.|\S", latex)]
    names, taken, found = [t for t, _, _ in tokens], set(), []
    words = []  # \text{...}, \begin{...}: a symbol holds such a word whole, or not at all
    for i, name in enumerate(names):
        if name.lstrip("\\") in _TEXTS or name in (r"\begin", r"\end", r"\operatorname", r"\textcolor"):
            words.append(set(range(i, next((k for k in range(i, len(names)) if names[k] == "}"), i) + 1)))
    for symbol in sorted(colors, key=len, reverse=True):
        wanted = [t for t in re.findall(r"\\[A-Za-z]+|\\.|\S", symbol)]
        size, letter = len(wanted), len(wanted) == 1 and wanted[0].isalpha()
        for i in range(len(names) - size + 1):
            span = range(i, i + size)
            if not size or names[i:i + size] != wanted or taken & set(span) or any(w & set(span) and not w <= set(span) for w in words):
                continue
            before, after = names[i - 1] if i else "", names[i + size] if i + size < len(names) else ""
            word = letter and (after.isalpha() or before.isalpha() and (i < 2 or names[i - 2] not in ("_", "^")))
            if after in ("_", "^", "'") or before in ("_", "^") or word:
                continue
            taken |= set(span)
            found.append((tokens[i][1], tokens[i + size - 1][2], colors[symbol].lstrip("#")))
    for start, end, color in sorted(found, reverse=True):
        latex = f"{latex[:start]}\\textcolor{{{color}}}{{{latex[start:end]}}}{latex[end:]}"
    return latex


def latex_to_omml(latex: str, font_pt: float = DEFAULT_FONT_SIZE_PT, color: str = DEFAULT_COLOR, colors: dict[str, str] | None = None) -> etree._Element:
    """Return the <m:oMath> element of one formula, or raise MathRenderError. `colors` gives some symbols a colour of their own."""
    try:
        text = clean_latex(latex)
        if colors:
            text = color_symbols(text, colors)
        try:
            items, _ = _Parser(text).expression({None})
        except MathRenderError:
            if not _SIZES.search(text):
                raise
            items, _ = _Parser(text, grow=False).expression({None})  # e.g. \big( without a partner
        omath = _m("oMath", *_Writer(font_pt, color).build(items))
    except RecursionError as exc:
        raise _unsupported("The formula is nested too deeply: split it.") from exc
    if not "".join(omath.itertext()).replace(_EMPTY, "").strip() and omath.find(f".//{{{NS_M}}}nary") is None:
        raise MathRenderError("EMPTY_FORMULA", "The formula has no visible symbol.")
    return omath


# ---------------------------------------------------------------------------
# 4. OMML -> slide
# ---------------------------------------------------------------------------

def _run_width(text: str) -> float:
    width = 0.0
    for ch in text:
        if ch in _EMPTY + "&":
            continue
        if ch in "⟶⟵⟷⟹⟸⟺⟼":
            width += 2.0
        elif ch in _RELATIONS | _BINARY and ch not in ",;:":
            width += 1.25
        elif ord(ch) >= 0x2e80:
            width += 1.05  # Japanese, Chinese, Korean
        elif ch in " \u00a0\u2009\u2004\u2005.,;:'′|()[]{}ijlt":
            width += 0.36
        else:
            width += 0.95 if ch in "mwMW\u2003…⋯" else 0.68 if ch.isupper() else 0.56
    return width


def _extent(element, inline: bool = False) -> tuple[float, float]:
    """Rough (width, height) in em, calibrated against the sizes PowerPoint measures.

    `inline`: inside a fraction, where PowerPoint draws a small sum sign with its limits beside it.
    """
    tag = etree.QName(element).localname
    if tag == "r":
        return _run_width(element.findtext(f"{{{NS_M}}}t") or ""), 1.2
    parts = {}
    for child in element:
        name = etree.QName(child).localname
        if not name.endswith("Pr"):
            parts.setdefault(name, []).append(_extent(child, inline or tag == "f"))
    one = {name: sizes[0] for name, sizes in parts.items()}
    if tag == "f":
        return max(one["num"][0], one["den"][0]) + 0.15, one["num"][1] + one["den"][1] + 0.1
    if tag in ("sSub", "sSup", "sSubSup"):
        marks = [one[name] for name in ("sub", "sup") if name in one]
        return one["e"][0] + 0.75 * max(w for w, _ in marks), one["e"][1] + sum(0.4 * h for _, h in marks)
    if tag in ("limLow", "limUpp"):
        return max(one["e"][0], 0.75 * one["lim"][0]), one["e"][1] + 0.8 * one["lim"][1]
    if tag == "nary":
        sub, sup, body = one["sub"], one["sup"], one["e"]
        stacked = element.find(f"{{{NS_M}}}naryPr/{{{NS_M}}}limLoc").get(f"{{{NS_M}}}val") == "undOvr" and not inline
        marks = 0.75 * max(sub[0], sup[0])
        sign = max(1.4, marks + 0.2) if stacked else 0.9 + marks
        return sign + body[0], max(body[1], 1.6 if inline else 1.9 + (0.8 * (sub[1] + sup[1]) if stacked else 0.7))
    if tag == "rad":
        return 0.9 + 0.5 * one["deg"][0] + one["e"][0], one["e"][1] + (0.8 if one["deg"][0] else 0.3)
    if tag == "d":
        return sum(w + 0.45 for w, _ in parts["e"]) + 0.45, max(h for _, h in parts["e"]) + 0.1
    if tag == "eqArr":  # the sides of '&' line up, so the row is as wide as the widest left plus the widest right side
        sides: list[list[float]] = []
        for row in element.findall(f"{{{NS_M}}}e"):
            widths = [0.0]
            for child in row:
                text = child.findtext(f"{{{NS_M}}}t") or "" if etree.QName(child).localname == "r" else ""
                if "&" not in text:
                    widths[-1] += _extent(child, inline)[0]
                    continue
                first, *rest = text.split("&")
                widths[-1] += _run_width(first)
                widths += [_run_width(piece) for piece in rest]
            sides.append(widths)
        lined = sum(max(row[k] if k < len(row) else 0.0 for row in sides) for k in range(max(map(len, sides))))
        return 1.08 * lined, sum(h + 0.15 for _, h in parts["e"])
    if tag == "m":
        rows = [[_extent(cell) for cell in row] for row in element.findall(f"{{{NS_M}}}mr")]
        return (sum(max(row[k][0] for row in rows) + 1.0 for k in range(len(rows[0]))),
                sum(max(h for _, h in row) + 0.25 for row in rows))
    extra = {"acc": (0.0, 0.2), "bar": (0.0, 0.2), "groupChr": (0.0, 0.8), "func": (0.2, 0.0)}.get(tag, (0.0, 0.0))
    children = [size for sizes in parts.values() for size in sizes]
    return sum(w for w, _ in children) + extra[0], max((h for _, h in children), default=1.2) + extra[1]


def formula_size(latex: str, font_pt: float = DEFAULT_FONT_SIZE_PT) -> tuple[float, float]:
    """Estimated (width, height) in inches of the equation at `font_pt`, with a small margin."""
    width, height = _extent(latex_to_omml(latex))
    return (1.05 * width + 0.3) * font_pt / 72, 1.05 * height * font_pt / 72


def add_formula(slide, latex: str, rect: tuple[float, float, float, float], png_path: str | Path | None = None,
                font_pt: float = DEFAULT_FONT_SIZE_PT, color: str = DEFAULT_COLOR, center: bool = False,
                colors: dict[str, str] | None = None, fit: bool = True) -> dict:
    """Add an editable equation at the top left of `rect` (left, top, width, height in inches), or centred in it.

    The font shrinks to fit the rectangle, down to MIN_READABLE_PT. With `fit=False` it is exactly `font_pt`: the caller measured it. `png_path` becomes the fallback picture.
    `colors` maps a symbol to its colour, e.g. {"\\gamma": "#C8553D"}.
    Nothing is added to the slide when the formula is not supported (MathRenderError).
    """
    left, top, max_width, max_height = rect
    width, height = formula_size(latex, font_pt) if fit else formula_room(latex, font_pt)
    wanted = font_pt * min(1.0, max_width / width, max_height / height)
    size = float(int(max(min(font_pt, MIN_READABLE_PT), wanted))) if fit else font_pt
    omath = latex_to_omml(latex, size, color, colors)
    box_height = min(max_height, height * size / font_pt)
    if center:
        top += (max_height - box_height) / 2
        max_height = box_height
    picture = None
    if png_path and Path(png_path).is_file():
        picture = slide.shapes.add_picture(str(png_path), round(left * EMU_PER_INCH), round(top * EMU_PER_INCH))
        scale = min(1.0, max_width * EMU_PER_INCH / picture.width, max_height * EMU_PER_INCH / picture.height)
        picture.width, picture.height = round(picture.width * scale), round(picture.height * scale)
        if center:
            picture.left += round((max_width * EMU_PER_INCH - picture.width) / 2)

    box = slide.shapes.add_textbox(*(round(side * EMU_PER_INCH) for side in (left, top, max_width, box_height)))
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    if center:  # the height is an estimate, so let PowerPoint centre the real equation
        frame._txBody.bodyPr.set("anchor", "ctr")
    paragraph = frame.paragraphs[0]._p
    holder = etree.SubElement(paragraph, f"{{{NS_A14}}}m", nsmap={"a14": NS_A14})
    holder.append(_m("oMathPara", _m("oMathParaPr", _m("jc", val="center" if center else "left")), omath))
    fallback = picture
    if fallback is None:
        fallback = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        fallback.text_frame.text = "[Equation: open this file in Microsoft PowerPoint]"

    # PowerPoint's own markup for equations: apps without OMML support read the Fallback branch.
    wrapper = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC})
    box._element.addprevious(wrapper)
    choice = etree.SubElement(wrapper, f"{{{NS_MC}}}Choice", nsmap={"a14": NS_A14}, Requires="a14")
    for branch, shape in ((choice, box), (etree.SubElement(wrapper, f"{{{NS_MC}}}Fallback"), fallback)):
        properties = shape._element.xpath(".//p:cNvPr")[0]
        properties.set("id", str(box.shape_id))
        properties.set("name", f"Formula {box.shape_id}")
        properties.set("descr", latex)
        branch.append(shape._element)
    return {"font_pt": size, "fits": wanted >= size}


# ---------------------------------------------------------------------------
# 5. Where the coloured signs of an equation land
# ---------------------------------------------------------------------------
# PowerPoint lays out the equation only when the file is opened. To draw a line from a sign to its meaning, its place is computed
# here from the metrics of Cambria Math, in em. Checked against PowerPoint: a sign is found within about a tenth of an inch at 48pt.

def _glyphs(groups: str) -> dict[str, float]:
    return {ch: int(size) / 100 for size, chars in (part.split(":", 1) for part in groups.split()) for ch in chars}


_ITALIC = _glyphs("26:ι 32:il 36:j 38:IJ 39:t 43:ς 46:csετ 47:ζϵ 48:rzξ 50:e 51:νυ 52:ηλ 53:LoSxγο 54:bqvδκϱ 55:fhkμ 56:apyθρ∂ 57:nu 58:dσχϰ "
                  "59:Zπϑ 60:CTYα 61:Fgβ 62:EP 63:AGV 64:R 65:X 66:B 68:OQφϕ 69:DU 70:Kψ 73:HNω 74:w 80:ϖ 84:m 85:M 95:W")
_UPRIGHT = _glyphs("21:,. 26:;:′ 27:jl 28:i⋅ 29:∣! 30:f 31:J 32:I| 34:t 35:[]⌊⌋⌈⌉ 36:⟨⟩ 39:{} 41:r 42:()? 43:s″ 44:c∘ 45:z 46:∥ 48:x∗ 49:aeg/ 50:Svy "
                   "52:kℓ 53:o‖ 54:FLZΓ 55:bdhqu0123456789Σ 56:Cnp 57:PXYΞ 58:E 59:Tℏ∃∧∨ 60:VΔ∇ 61:BGΛΥ 62:AR∈ 63:K∀∅ 64:∉ 65:OQUΘ 66:D⊤ 67:Π 68:NΩ∪∩ "
                   "69:H 70:∝ 71:×∼ 74:≈ 75:=+−÷±∓<>≤≥≠≡…⊂⊆ 77:w 78:Ψ 79:Φ 82:M 83:m 84:→← 85:∞ 86:⋯ 87:⇒↦ 92:W↔ 100:⊕⊗⊙ 104:⇔ 118:⟶")
_SCRIPT = _glyphs("45:I 57:EGS 59:L 60:C 62:J 65:Q 66:O 67:T 68:BV 69:Z 70:F 73:DP 74:RY 77:U 82:X 87:K 89:A 93:H 97:N 105:W 110:M")
_THIN = {"\u2009": 0.167, "\u2005": 0.222, "\u2004": 0.278, "\u2002": 0.5, "\u2003": 1.0, " ": 0.22, "\u00a0": 0.22, _EMPTY: 0.0, "&": 0.0}
_BELOW = set("gjpqyμβγζηξρφϕχψςQ,;()[]{}|∣/")  # signs that reach under the line
_AXIS = 0.286  # height of the bar of a fraction above the line


@dataclass
class _Room:
    """Size of a part of an equation in em, and the coloured signs in it: (colour, left, right, bottom, way), measured from its left end on the line.
    `way`: None when nothing stands under the sign, else what `_way_round` gives."""

    width: float = 0.0
    up: float = 0.0
    down: float = 0.0
    signs: list = field(default_factory=list)

    def put(self, other: "_Room", x: float, y: float = 0.0) -> None:
        """Add a part at `x`, `y` under the line."""
        self.signs += [(color, a + x, b + x, low + y, way and (way[0] + x, way[1] + y, way[2])) for color, a, b, low, way in other.signs]
        self.up, self.down = max(self.up, other.up - y), max(self.down, other.down + y)


def _way_round(part: _Room, before: float, after: float, em: float) -> _Room:
    """The signs of a numerator or of an upper limit have ink under them. A line to their meaning first goes sideways, to the free place `before` or
    `after` the whole (measured from the part), at the height of the sign when it is the outer one, else over the part: (x, y, straight)."""
    for k, (color, a, b, low, _) in enumerate(part.signs):
        left = a + b < 0.8 * part.width
        outer = a < 0.1 * em if left else b > part.width - 0.1 * em
        part.signs[k] = (color, a, b, low, (before - 0.15 * em if left else after + 0.2 * em, low - 0.36 * em if outer else -part.up - 0.12 * em, outer))
    return part


def _run_room(element, em: float, tight: bool, first: bool, last: bool) -> _Room:
    text = element.findtext(f"{{{NS_M}}}t") or ""
    script = element.find(f"{{{NS_M}}}rPr/{{{NS_M}}}scr")
    style = element.find(f"{{{NS_M}}}rPr/{{{NS_M}}}sty")
    style = style.get(f"{{{NS_M}}}val") if style is not None else "p"
    table = _SCRIPT if script is not None else _ITALIC if style in ("i", "bi") else _UPRIGHT
    plain = element.find(f"{{{NS_M}}}rPr/{{{NS_M}}}nor") is not None
    room = _Room(up=0.68 * em, down=0.22 * em if set(text) & _BELOW else 0.02 * em)
    for k, ch in enumerate(text):
        size = _THIN.get(ch) if ch in _THIN else table.get(ch) or _UPRIGHT.get(ch) or _ITALIC.get(ch) or (1.0 if ord(ch) >= 0x2E80 else 0.58)
        room.width += size * em
        if tight or plain:
            continue
        starts, ends = first and k == 0, last and k + 1 == len(text)
        if ch in _RELATIONS and ch not in ",;:":
            room.width += (0.278 * (not starts) + 0.278 * (not ends)) * em
        elif ch in _BINARY | set("×⋅∗∘÷⊕⊗⊙∪∩∧∨"):
            before = text[k - 1] if k else ""
            alone = starts or before in _OPENING | _RELATIONS and before
            room.width += 0.0 if alone else 0.444 * em
        elif ch in ",;" and not ends:
            room.width += 0.167 * em
    color = element.find(f"{{{NS_A}}}rPr/{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
    if text.strip(_EMPTY) and color is not None:
        room.signs.append((color.get("val"), 0.0, room.width, room.down, None))
    return room


def _row_room(elements, em: float, depth: int = 0, inline: bool = False) -> _Room:
    parts = [e for e in elements if not etree.QName(e).localname.endswith("Pr")]
    row = _Room()
    for k, part in enumerate(parts):
        one = _room(part, em, depth, inline, k == 0, k + 1 == len(parts))
        row.put(one, row.width)
        row.width += one.width
    return row


def _room(element, em: float, depth: int = 0, inline: bool = False, first: bool = True, last: bool = True) -> _Room:
    """`depth`: 0 on the line, 1 in an index, 2 in an index of an index. `inline`: inside a fraction, where a sum is small."""
    tag = etree.QName(element).localname
    if tag == "r":
        return _run_room(element, em, depth > 0, first, last)
    small, deeper = em * (0.73 if depth == 0 else 0.82 if depth == 1 else 1.0), min(2, depth + 1)

    def child(name: str, size: float = em, level: int = depth, close: bool = inline) -> _Room:
        found = element.find(f"{{{NS_M}}}{name}")
        return _row_room(found, size, level, close) if found is not None else _Room()
    out = _Room()
    if tag == "f":
        num, den = child("num", close=True), child("den", close=True)
        out.width = max(num.width, den.width) + 0.03 * em
        large = not inline and depth == 0
        side = (out.width - num.width) / 2
        out.put(_way_round(num, -side, out.width - side, em), side, -max((0.76 if large else 0.59) * em, _AXIS * em + 0.13 * em + num.down))
        out.put(den, (out.width - den.width) / 2, max((0.7 if large else 0.5) * em, den.up - _AXIS * em + 0.13 * em))
        if depth == 0:
            out.width += 0.08 * em
        return out
    if tag in ("sSub", "sSup", "sSubSup"):
        base, sub, sup = child("e"), child("sub", small, deeper), child("sup", small, deeper)
        out.put(base, 0)
        x, tall = base.width, base.up > 0.95 * em
        if tag != "sSup":
            out.put(sub, x, max(0.2 * em, base.down + 0.1 * em if tall else 0))
        if tag != "sSub":
            out.put(sup, x, -(base.up - 0.3 * em if tall else 0.36 * em))
        out.width = x + max(sub.width, sup.width) + 0.04 * em
        return out
    if tag in ("limLow", "limUpp"):
        base, mark = child("e"), child("lim", small, deeper)
        out.width = max(base.width, mark.width)
        out.put(base, (out.width - base.width) / 2)
        out.put(mark, (out.width - mark.width) / 2, base.down + mark.up + 0.07 * em if tag == "limLow" else -(base.up + mark.down + 0.07 * em))
        return out
    if tag == "nary":
        props = element.find(f"{{{NS_M}}}naryPr")
        stacked = props.find(f"{{{NS_M}}}limLoc").get(f"{{{NS_M}}}val") == "undOvr" and not inline and depth == 0
        integral = props.find(f"{{{NS_M}}}chr").get(f"{{{NS_M}}}val") in "∫∬∭∮"
        body, sub, sup = child("e"), child("sub", small, deeper), child("sup", small, deeper)
        hidden = {name: props.find(f"{{{NS_M}}}{name}Hide") is not None for name in ("sub", "sup")}
        sub, sup = (_Room() if hidden["sub"] else sub), (_Room() if hidden["sup"] else sup)
        large = not inline and depth == 0
        sign, high = ((0.62 if integral else 1.33) * em, 1.91 * em) if large else ((0.45 if integral else 0.71) * em, 0.9 * em)
        out.up, out.down = high / 2 + _AXIS * em, high / 2 - _AXIS * em
        if stacked:
            wide = max(sign, sub.width, sup.width)
            out.put(sub, (wide - sub.width) / 2, out.down + sub.up + 0.12 * em) if sub.width else None
            if sup.width:
                side = (wide - sup.width) / 2
                out.put(_way_round(sup, -side, wide - side, em), side, -(out.up + sup.down + 0.22 * em))
            else:
                out.up += 0.34 * em  # PowerPoint keeps the place of the upper limit
        else:
            wide = sign + max(sub.width, sup.width) + (0.04 * em if sub.width or sup.width else 0)
            out.put(sub, sign, 0.75 * em if large else 0.3 * em)
            out.put(sup, sign, -0.95 * em if large else -0.4 * em)
        wide += 0.167 * em
        out.put(body, wide)
        out.width = wide + body.width
        return out
    if tag == "rad":
        body, degree = child("e"), child("deg", small * 0.82, 2)
        shift = max(0.0, degree.width - 0.3 * em) + (0.66 if body.up + body.down < 1.1 * em else 0.76) * em
        out.put(body, shift)
        out.put(degree, 0, -0.5 * em)
        tall = out.up + out.down + 0.17 * em
        spare = max(0.0, next((high for high in (0.96, 1.24, 2.23, 3.33, 4.46, 5.58) if high * em >= tall - 0.2 * em), tall / em) * em - tall)  # the sign has fixed sizes
        out.width, out.up, out.down = shift + body.width, out.up + 0.17 * em + spare / 2, out.down + spare / 2
        return out
    if tag == "d":
        inner = [_row_room(e, em, depth, inline) for e in element.findall(f"{{{NS_M}}}e")]
        tall = max(r.up + r.down for r in inner)
        marks = [element.find(f"{{{NS_M}}}dPr/{{{NS_M}}}{name}") for name in ("begChr", "endChr")]
        thick = next((w for high, w in ((1.2, 0.42), (1.7, 0.46), (2.0, 0.5), (2.6, 0.58), (3.0, 0.62)) if tall < high * em), 0.7) * em
        side = [thick if mark is None or mark.get(f"{{{NS_M}}}val") else 0.0 for mark in marks]
        x = side[0]
        for k, one in enumerate(inner):
            out.put(one, x)
            x += one.width + (0.38 * em if k + 1 < len(inner) else 0)
        out.width = x + side[1]
        out.up, out.down = max(out.up, _AXIS * em + tall / 2), max(out.down, tall / 2 - _AXIS * em)
        return out
    if tag == "func":
        name, body = child("fName"), child("e")
        out.put(name, 0)
        out.put(body, name.width + 0.167 * em)
        out.width = name.width + 0.167 * em + body.width
        return out
    if tag in ("eqArr", "m"):
        rows = [[_row_room(cell, em, depth, inline) for cell in (row if tag == "m" else [row])]
                for row in element.findall(f"{{{NS_M}}}{'mr' if tag == 'm' else 'e'}")]
        spans = [max(row[k].width for row in rows if k < len(row)) for k in range(max(map(len, rows)))]
        out.width = sum(spans) + 1.0 * em * (len(spans) - 1)
        needs = [(max(c.up for c in row), max(c.down for c in row)) for row in rows]
        y = -(sum(a + b for a, b in needs) + 0.25 * em * (len(rows) - 1)) / 2 - _AXIS * em
        for row, (up, down) in zip(rows, needs):
            x = 0.0
            for cell, span in zip(row, spans):
                out.put(cell, x + (0 if tag == "eqArr" else (span - cell.width) / 2), y + up)
                x += span + 1.0 * em
            y += up + down + 0.25 * em
        return out
    inner = _row_room([e for child_ in element for e in (child_ if etree.QName(child_).localname == "e" else [])], em, depth, inline)
    extra = {"acc": 0.12, "bar": 0.12, "groupChr": 0.45}.get(tag, 0.0) * em
    inner.up += extra
    return inner


def formula_room(latex: str, font_pt: float = DEFAULT_FONT_SIZE_PT, inline: bool = False) -> tuple[float, float]:
    """(width, height) in inches of what PowerPoint draws, a few percent larger than the ink. `formula_size` is safer but up to twice as high.
    `inline`: the equation stands in a line of text, where sums and fractions are smaller."""
    whole, em = _row_room(latex_to_omml(latex, font_pt), 1.0, inline=inline), font_pt / 72
    return (whole.width * 1.04 + 0.05) * em, ((whole.up + whole.down) * 1.06 + 0.06) * em


def symbol_places(latex: str, font_pt: float, colors: dict[str, str]) -> dict[str, tuple[float, float, float, tuple | None]]:
    """Where each coloured symbol of a centred equation lands: {symbol: (its middle, its bottom, its width, way)} in inches, measured from the
    middle of the equation: right and down. A symbol that appears several times gives its lowest place, then the one furthest right.
    `way` is None when the place under the symbol is free. In a numerator it is (x, y, straight): go to `x` at the height `y`, then down."""
    omath = latex_to_omml(latex, font_pt, "#000000", colors)
    whole, em = _row_room(omath, 1.0), font_pt / 72
    middle = (max(whole.down, 0.31) - max(whole.up, 0.93)) / 2  # a line is never lower than its font
    found = {}
    for symbol, color in colors.items():
        runs = [s for s in whole.signs if s[0] == color.lstrip("#").upper()]
        groups: list[list] = []
        for sign in sorted(runs, key=lambda s: s[1]):  # neighbouring runs of one symbol are one sign
            near = next((g for g in groups if sign[1] - max(s[2] for s in g) < 0.3), None)
            groups.append([sign]) if near is None else near.append(sign)
        spots = [(max(s[3] for s in g), min(s[1] for s in g), max(s[2] for s in g), max(g, key=lambda s: s[3])[4]) for g in groups]
        if spots:
            low, a, b, way = max(spots, key=lambda s: (round(s[0], 1), s[1]))
            way = way and ((way[0] - whole.width / 2) * em, (way[1] - middle) * em, way[2])
            found[symbol] = (((a + b) / 2 - whole.width / 2) * em, (low - middle) * em, (b - a) * em, way)
    return found
