"""Formula detection + mapping to rendered math PNGs (wires slide paths to M2 render_math_png.py).

This module is the single bridge between any slide spec / adapter and Minh's
formula setup:

* Explicit ``math_latex`` -> rendered transparent 300 DPI PNG in ``math_png_path``.
* Inline Unicode formula spans embedded in ``bullets``/``callout`` (e.g.
  ``ρt = Ct/A``, ``MAE = (1/N)Σ|Ci − Ĉi|``, ``1×10⁻⁵``) -> converted to LaTeX,
  rendered through ``render_math_png.py``, and removed from the slide text so
  PPTX / HTML / Canva never types formula glyphs in slide fonts.
* Existing valid ``math_png_path`` files are reused unless ``force=True``.
* Rendering failures are reported as warnings and the original text is left
  untouched (never silently drop content).

CLI:
    python skills/slide-slop/scripts/formula_mapper.py map-spec \
        --spec .anti-slop/slide_spec.json --out .anti-slop/slide_spec_math.json --json
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import os
import re
import sys
import tempfile
from pathlib import Path
from typing import Any

THIS_DIR = Path(__file__).resolve().parent
ROOT = Path(__file__).resolve().parents[3]
if str(THIS_DIR) not in sys.path:
    sys.path.insert(0, str(THIS_DIR))

from render_math_png import (  # noqa: E402
    DEFAULT_COLOR,
    DPI as DEFAULT_DPI,
    MATH_FONT as DEFAULT_FONTSET,
    render_math_png as _upstream_render_math_png,
)

# Minh's render_math_png.py pins MATH_FONT="dejavuserif" because cm/stix lack Vietnamese
# glyphs (and cm drops bold Greek) and renders at a fixed 300 DPI. Keep this bridge on that
# single setup so formulas never fall back to a fontset that breaks Vietnamese/Greek text.
SAFE_MATH_FONTSETS = (DEFAULT_FONTSET,)
LINE_GAP_FACTOR = 0.12


def render_formula_png(
    latex: str,
    out_path: str | Path,
    *,
    dpi: int = DEFAULT_DPI,
    fontsize: float = 20.0,
    color: str = DEFAULT_COLOR,
    fontset: str = DEFAULT_FONTSET,
    transparent: bool = True,
) -> dict[str, Any]:
    """Render single- or multi-line LaTeX via Minh's ``render_math_png`` (300 DPI RGBA, dejavuserif)."""
    try:
        dpi_i = int(dpi)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"dpi must be an integer, got {dpi!r}") from exc
    if dpi_i != DEFAULT_DPI:
        raise ValueError(
            f"dpi is fixed at {DEFAULT_DPI} by Minh's render_math_png.py (got {dpi_i}); "
            "do not request another DPI."
        )
    if fontset not in SAFE_MATH_FONTSETS:
        raise ValueError(
            f"Unsupported fontset {fontset!r}; Minh's render_math_png.py pins MATH_FONT={DEFAULT_FONTSET!r} "
            "so Vietnamese and Greek glyphs never drop."
        )
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", str(color)):
        raise ValueError(f"color must look like #14181F, got {color!r}")
    if not transparent:
        raise ValueError("Only transparent RGBA formula PNGs are supported.")

    lines = [ln.strip() for ln in str(latex or "").splitlines() if ln.strip()]
    if not lines:
        raise ValueError("Empty formula: provide a non-empty LaTeX string.")

    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    if len(lines) == 1:
        res = _upstream_render_math_png(lines[0], target, font_size_pt=float(fontsize), color=color)
        return {
            "output_path": str(target),
            "width": int(res["width_px"]),
            "height": int(res["height_px"]),
            "bytes": target.stat().st_size,
            "dpi": int(res["dpi"]),
            "fontset": DEFAULT_FONTSET,
            "lines": lines,
            "transparent": True,
        }

    from PIL import Image

    rendered_imgs: list[Image.Image] = []
    with tempfile.TemporaryDirectory(prefix="formula-stack-") as td:
        for i, line in enumerate(lines):
            part = Path(td) / f"line_{i}.png"
            _upstream_render_math_png(line, part, font_size_pt=float(fontsize), color=color)
            with Image.open(part) as im:
                rendered_imgs.append(im.convert("RGBA"))
    max_w = max(im.width for im in rendered_imgs)
    gap = max(8, int(round(max(im.height for im in rendered_imgs) * LINE_GAP_FACTOR)))
    total_h = sum(im.height for im in rendered_imgs) + gap * (len(rendered_imgs) - 1)
    canvas = Image.new("RGBA", (max_w, total_h), (0, 0, 0, 0))
    y = 0
    for im in rendered_imgs:
        x = (max_w - im.width) // 2
        canvas.paste(im, (x, y), im)
        y += im.height + gap
    buf = io.BytesIO()
    canvas.save(buf, format="PNG", dpi=(DEFAULT_DPI, DEFAULT_DPI))
    data = buf.getvalue()
    tmp = target.with_name(f"{target.name}.{os.getpid()}.tmp")
    try:
        tmp.write_bytes(data)
        os.replace(tmp, target)
    except Exception:
        if tmp.is_file():
            tmp.unlink()
        raise
    return {
        "output_path": str(target),
        "width": max_w,
        "height": total_h,
        "bytes": len(data),
        "dpi": DEFAULT_DPI,
        "fontset": DEFAULT_FONTSET,
        "lines": lines,
        "transparent": True,
    }

DEFAULT_MATH_OUT_DIR = ROOT / ".anti-slop" / "math"

GREEK_CHARS = "αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"
GREEK_TO_CMD: dict[str, str] = {
    "α": "alpha", "β": "beta", "γ": "gamma", "δ": "delta", "ε": "epsilon",
    "ζ": "zeta", "η": "eta", "θ": "theta", "ι": "iota", "κ": "kappa",
    "λ": "lambda", "μ": "mu", "ν": "nu", "ξ": "xi", "ο": "omicron",
    "π": "pi", "ρ": "rho", "σ": "sigma", "τ": "tau", "υ": "upsilon",
    "φ": "phi", "χ": "chi", "ψ": "psi", "ω": "omega",
    "Γ": "Gamma", "Δ": "Delta", "Θ": "Theta", "Λ": "Lambda", "Ξ": "Xi",
    "Π": "Pi", "Σ": "Sigma", "Φ": "Phi", "Ψ": "Psi", "Ω": "Omega",
}

SUPERSCRIPT_CHARS = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻"
SUBSCRIPT_CHARS = "₀₁₂₃₄₅₆₇₈₉₊₋"
_SUPERSCRIPT_MAP = str.maketrans({
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "⁺": "+", "⁻": "-",
})
_SUBSCRIPT_MAP = str.maketrans({
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4",
    "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9",
    "₊": "+", "₋": "-",
})

_COMBINING_ACCENTS = {
    "\u0302": "hat",
    "\u0303": "tilde",
    "\u0304": "bar",
    "\u0305": "bar",
    "\u0307": "dot",
}

_SYMBOL_TO_LATEX = {
    "−": "-",
    "×": r"\times ",
    "÷": r"\div ",
    "·": r"\cdot ",
    "≤": r"\leq ",
    "≥": r"\geq ",
    "≠": r"\neq ",
    "≈": r"\approx ",
    "±": r"\pm ",
    "∞": r"\infty ",
    "Σ": r"\sum ",
    "∑": r"\sum ",
    "∫": r"\int ",
    "∂": r"\partial ",
    "∈": r"\in ",
    "∉": r"\notin ",
    "∀": r"\forall ",
    "∃": r"\exists ",
    "∇": r"\nabla ",
    "%": r"\%",
}

RAW_LATEX_RE = re.compile(
    r"(\\[a-zA-Z]+\{[^}]*\}|\\\[[^\]]+\]|\\\(.+?\\\)|\$\$.+?\$\$|\$[^$\n]+\$)",
    re.DOTALL,
)

_METRIC_NAMES = ("MAE", "RMSE", "MSE", "MAPE", "IoU", "F1", "AUC", "EMA")
_UNIT_AFTER_RE = re.compile(
    r"[ \t]+(?:người/ảnh|px|pt|em|rem|cm|mm|km|kg|ms|hz|m²|m2|m|%)(?=$|[\s,.;:!?/)\]}])",
    re.IGNORECASE,
)
_MATH_ALLOWED_ASCII_PUNCT = set("=+-*/^_()[]{}|<>,.;:!?%'\"·")
_OP_START = set("=+-−*/×÷·^_<>,≤≥≠≈±")
_OP_END = set("=+-−*/×÷·^_<>[](){,≤≥≠≈±")
_TRIM_PUNCT = ".,;:!?\"'"


# ---------------------------------------------------------------------------
# Raw LaTeX helpers
# ---------------------------------------------------------------------------

def _strip_outer_delimiters(s: str) -> str:
    s = str(s or "").strip()
    for _ in range(3):
        before = s
        if len(s) >= 4 and s.startswith("$$") and s.endswith("$$"):
            s = s[2:-2].strip()
        elif len(s) >= 2 and s.startswith("$") and s.endswith("$"):
            s = s[1:-1].strip()
        elif len(s) >= 4 and s.startswith(r"\(") and s.endswith(r"\)"):
            s = s[2:-2].strip()
        elif len(s) >= 4 and s.startswith(r"\[") and s.endswith(r"\]"):
            s = s[2:-2].strip()
        if s == before:
            break
    return s


def normalize_raw_latex(latex: str) -> str:
    """Normalize a raw LaTeX formula string for matplotlib mathtext."""
    s = _strip_outer_delimiters(latex)
    s = s.replace("−", "-").replace("×", r"\times ").replace("·", r"\cdot ")
    s = s.replace("≤", r"\leq ").replace("≥", r"\geq ").replace("≠", r"\neq ")
    s = s.replace("≈", r"\approx ").replace("±", r"\pm ").replace("∞", r"\infty ")
    s = s.replace("Σ", r"\sum ").replace("∑", r"\sum ")
    # Escape stray percent signs not already escaped.
    s = re.sub(r"(?<!\\)%", r"\\%", s)
    return re.sub(r"\s+", " ", s).strip()


def looks_like_raw_latex(text: str) -> bool:
    s = str(text or "")
    if not s.strip():
        return False
    if re.search(r"\\(?:frac|sqrt|sum|int|alpha|beta|gamma|delta|theta|rho|sigma|lambda|mu|hat|tilde|bar|mathrm|text|left|right|times|cdot|geq|leq|neq|approx|pm|infty|partial|nabla)\b", s):
        return True
    if RAW_LATEX_RE.search(s):
        return True
    if "$" in s and len(s) >= 2 and s.count("$") >= 2:
        return True
    return False


def _balanced_group(text: str, pos: int, open_ch: str, close_ch: str) -> int:
    if pos >= len(text) or text[pos] != open_ch:
        return -1
    depth = 0
    i = pos
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            i += 2
            continue
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return -1


def _find_raw_latex_spans(text: str) -> list[dict[str, Any]]:
    """Find delimited and bare TeX command spans in a bullet/callout string."""
    spans: list[dict[str, Any]] = []

    # 1) Delimiter forms: $$...$$, $...$, \(...\), \[...\]
    delim_re = re.compile(r"\$\$(.+?)\$\$|\$([^$\n]+?)\$|\\\((.+?)\\\)|\\\[(.+?)\\\]", re.DOTALL)
    for m in delim_re.finditer(text):
        raw = m.group(0)
        inner = next(g for g in m.groups() if g is not None)
        spans.append({
            "start": m.start(),
            "end": m.end(),
            "original": raw,
            "latex": normalize_raw_latex(inner),
            "kind": "raw_latex",
        })

    # 2) Bare TeX commands with balanced arguments: \frac{a}{b}, \sqrt{\frac{a}{b}}, \sum_{i=1}^{N}
    i = 0
    while i < len(text):
        if text[i] != "\\" or i + 1 >= len(text) or not text[i + 1].isalpha():
            i += 1
            continue
        start = i
        j = i + 1
        while j < len(text) and text[j].isalpha():
            j += 1
        while j < len(text):
            ch = text[j]
            if ch in "{[":
                close = "}" if ch == "{" else "]"
                end = _balanced_group(text, j, ch, close)
                if end < 0:
                    break
                j = end
                continue
            if ch in "^_":
                k = j + 1
                if k < len(text) and text[k] == "{":
                    end = _balanced_group(text, k, "{", "}")
                    if end < 0:
                        break
                    j = end
                    continue
                if k < len(text) and (text[k].isalnum() or text[k] in "+-−"):
                    j = k + 1
                    continue
            break
        raw = text[start:j]
        if not any(s["start"] < j and start < s["end"] for s in spans):
            spans.append({
                "start": start,
                "end": j,
                "original": raw,
                "latex": normalize_raw_latex(raw),
                "kind": "raw_latex",
            })
        i = j
    spans.sort(key=lambda s: s["start"])
    return spans


# ---------------------------------------------------------------------------
# Unicode formula -> LaTeX conversion
# ---------------------------------------------------------------------------

def unicode_math_to_latex(text: str) -> str:
    """Convert a detected Unicode formula span into parseable matplotlib mathtext LaTeX."""
    s = str(text or "").strip()
    if not s:
        return ""
    if _strip_outer_delimiters(s) != s or looks_like_raw_latex(s):
        return normalize_raw_latex(s)

    s = re.sub(r"\s+", " ", s)
    placeholders: dict[str, str] = {}

    def _ph(value: str) -> str:
        key = f"\x01{len(placeholders)}\x02"
        placeholders[key] = value
        return key

    # 1) Recursively convert sqrt constructs first (brackets/parentheses/atom).
    out: list[str] = []
    i = 0
    while i < len(s):
        if s[i] == "√":
            j = i + 1
            while j < len(s) and s[j].isspace():
                j += 1
            if j < len(s) and s[j] in "[(":
                close = "]" if s[j] == "[" else ")"
                end = _balanced_group(s, j, s[j], close)
                if end != -1:
                    inner = s[j + 1:end - 1]
                    out.append(_ph(r"\sqrt{" + unicode_math_to_latex(inner) + "}"))
                    i = end
                    continue
            m = re.match(r"[A-Za-z0-9]+(?:\.[0-9]+)?", s[j:])
            if m:
                atom = m.group(0)
            elif j < len(s):
                atom = s[j]
            else:
                atom = ""
            if atom:
                out.append(_ph(r"\sqrt{" + unicode_math_to_latex(atom) + "}"))
                i = j + len(atom)
                continue
        out.append(s[i])
        i += 1
    s = "".join(out)

    # 2) Unicode superscripts/subscripts runs: ² -> ^{2}, 10⁻⁵ -> 10^{-5}.
    s = re.sub(
        rf"[{SUPERSCRIPT_CHARS}]+",
        lambda m: "^{" + m.group(0).translate(_SUPERSCRIPT_MAP) + "}",
        s,
    )
    s = re.sub(
        rf"[{SUBSCRIPT_CHARS}]+",
        lambda m: "_{" + m.group(0).translate(_SUBSCRIPT_MAP) + "}",
        s,
    )

    # 3) Precomposed Ĉ/ĉ + subscript, and letter + combining tilde/hat + subscript.
    def _repl_hat(m: re.Match[str]) -> str:
        base = "C" if m.group(1) == "Ĉ" else "c"
        sub = m.group(2)
        out_s = r"\hat{" + base + "}"
        if sub:
            out_s += "_{" + sub.replace("−", "-") + "}"
        return out_s

    s = re.sub(r"([Ĉĉ])([A-Za-z0-9]+(?:[−\-][A-Za-z0-9]+)?)?", _repl_hat, s)

    def _repl_comb(m: re.Match[str]) -> str:
        base, mark, sub = m.group(1), m.group(2), m.group(3)
        cmd = _COMBINING_ACCENTS.get(mark)
        if not cmd:
            return m.group(0)
        out_s = "\\" + cmd + "{" + base + "}"
        if sub:
            out_s += "_{" + sub.replace("−", "-") + "}"
        return out_s

    s = re.sub(
        r"([A-Za-z])([\u0300-\u036f])([A-Za-z0-9]+(?:[−\-][A-Za-z0-9]+)?)?",
        _repl_comb,
        s,
    )

    # 4) Protect known metric names / C_min before generic subscript conversion.
    for name in _METRIC_NAMES:
        s = re.sub(
            rf"(?<![A-Za-z\\]){re.escape(name)}(?![A-Za-z])",
            lambda _m, _name=name: _ph(r"\mathrm{" + _name + "}"),
            s,
        )
    s = re.sub(r"(?<![A-Za-z\\])Cmin(?![A-Za-z])", lambda _m: _ph(r"C_{\mathrm{min}}"), s)
    s = re.sub(r"(?<![A-Za-z\\])Cmax(?![A-Za-z])", lambda _m: _ph(r"C_{\mathrm{max}}"), s)
    s = re.sub(
        r"(?<=\d)\s*(px|pt|em|rem|cm|mm|km|kg|ms|hz|s|m)(?![A-Za-z])",
        lambda m: r" \mathrm{" + m.group(1) + "}",
        s,
    )

    # 5) Greek variable + single-letter subscript (ρt -> \rho_{t}).
    def _repl_greek_sub(m: re.Match[str]) -> str:
        g = m.group(1)
        cmd = GREEK_TO_CMD.get(g, "sigma")
        return _ph("\\" + cmd + "_{" + m.group(2) + "}")

    s = re.sub(f"([{GREEK_CHARS}])([tijsn])(?![A-Za-z0-9])", _repl_greek_sub, s)

    # 6) Generic uppercase variable subscripts: Ct, Ci, Rt, Ct/A, C̃t already handled.
    def _repl_ascii_sub(m: re.Match[str]) -> str:
        base, sub = m.group(1), m.group(2).replace("−", "-")
        return _ph(base + "_{" + sub + "}")

    s = re.sub(
        r"(?<![A-Za-z\\{])([A-Z])(t|i|j|s|n|[tijs][−\-][A-Za-z0-9]+)(?![A-Za-z0-9])",
        _repl_ascii_sub,
        s,
    )

    # 7) Remaining math symbols and Greek letters (symbols first so Σ -> \sum, not capital Sigma).
    out_chars: list[str] = []
    for pos, ch in enumerate(s):
        if ch in _SYMBOL_TO_LATEX:
            out_chars.append(_SYMBOL_TO_LATEX[ch])
        elif ch in GREEK_TO_CMD:
            out_chars.append("\\" + GREEK_TO_CMD[ch] + " ")
        else:
            out_chars.append(ch)
    s = "".join(out_chars)

    # 8) Normalize bare ^ / _ runs (e.g. 10^-5 or C_i -> 10^{-5}, C_{i}).
    s = re.sub(r"\^(-?[A-Za-z0-9]+)", r"^{\1}", s)
    s = re.sub(r"(?<![A-Za-z\\])_([A-Za-z0-9]+)", r"_{\1}", s)

    # 9) Restore protected LaTeX chunks (may have been nested via sqrt recursion).
    for key, value in placeholders.items():
        s = s.replace(key, value)

    s = re.sub(r"\s+", " ", s).strip()
    # Keep one separator space after commands before letters, but not before closing punctuation.
    s = re.sub(r"(\\[A-Za-z]+) +([)\].,;:])", r"\1\2", s)
    return s


# ---------------------------------------------------------------------------
# Inline detection + extraction
# ---------------------------------------------------------------------------

def _is_formula_token(tok: str) -> bool:
    core = tok.strip(_TRIM_PUNCT)
    if not core:
        return False
    for ch in core:
        if ch.isascii():
            if ch.isalnum() or ch in _MATH_ALLOWED_ASCII_PUNCT:
                continue
            return False
            # Non-ASCII allowed chars below
        if ch in GREEK_CHARS or ch in "Ĉĉ" or ch in SUPERSCRIPT_CHARS or ch in SUBSCRIPT_CHARS:
            continue
        if ch in "−×÷·≤≥≠≈±∞Σ∑√∫∂∈∉∀∃∇":
            continue
        if "\u0300" <= ch <= "\u036f":
            continue
        return False
    return True


def _tokens_connected(prev_tok: str, next_tok: str) -> bool:
    p = prev_tok.rstrip(_TRIM_PUNCT)
    n = next_tok.lstrip("([{")
    if not p or not n:
        return False
    if all(ch in _OP_START or ch in _OP_END for ch in p):
        return True
    if all(ch in _OP_START or ch in _OP_END for ch in n):
        return True
    if p[-1] in _OP_END or n[0] in _OP_START:
        return True
    return False


def _span_is_formula(span: str) -> bool:
    s = span.strip()
    if not s:
        return False
    has_letter = bool(re.search(r"[A-Za-zĈĉ]", s)) or bool(re.search(r"[A-Za-z][\u0300-\u036f]", s))
    has_greek = any(ch in GREEK_CHARS for ch in s)
    has_combining = any("\u0300" <= ch <= "\u036f" for ch in s) or any(ch in "Ĉĉ" for ch in s)
    has_big_op = any(ch in "Σ∑√∫∂" for ch in s)
    has_super_minus = any(ch in "⁻₋" for ch in s)
    has_metric_eq = bool(re.search(r"\b(?:MAE|RMSE|MSE|MAPE|IoU|F1|AUC)\s*=", s))
    has_eq = "=" in s
    has_rel = any(ch in "=<>≤≥≠≈±" for ch in s)
    has_arith = any(ch in "*/×÷^" for ch in s)
    has_add_sub = any(ch in "+−-" for ch in s)

    if has_super_minus and (has_letter or bool(re.search(r"\d", s))):
        return True
    if has_metric_eq:
        return True
    if has_greek or has_combining or has_big_op:
        return bool(has_eq or has_rel or has_arith or has_add_sub or has_big_op)
    if has_eq and has_letter:
        letters = re.findall(r"[A-Za-z]", s)
        # Avoid extracting simple prose assignments like "A = 100"; require a genuine
        # two-variable equation or arithmetic operator.
        if len(letters) >= 2 or has_arith or has_add_sub:
            return True
    return False


def _find_unicode_formula_spans(text: str) -> list[dict[str, Any]]:
    token_re = re.compile(r"\S+")
    spans: list[dict[str, Any]] = []
    cur_start: int | None = None
    cur_end: int | None = None
    prev_tok: str | None = None

    def _flush() -> None:
        nonlocal cur_start, cur_end, prev_tok
        if cur_start is not None and cur_end is not None:
            raw = text[cur_start:cur_end]
            stripped = raw.strip()
            lead = len(raw) - len(raw.lstrip())
            trail = len(stripped) - len(stripped.rstrip(_TRIM_PUNCT))
            start = cur_start + lead
            end = cur_end - trail
            span_text = text[start:end].strip()
            if span_text and _span_is_formula(span_text):
                # Attach an immediately following unit (e.g. "σ = 15 px").
                unit_m = _UNIT_AFTER_RE.match(text, end)
                if unit_m:
                    end = unit_m.end()
                    span_text = text[start:end].strip()
                spans.append({
                    "start": start,
                    "end": end,
                    "original": span_text,
                    "kind": "unicode",
                })
        cur_start = cur_end = prev_tok = None

    for m in token_re.finditer(text):
        tok = m.group(0)
        if not _is_formula_token(tok):
            _flush()
            continue
        tok_core = tok.strip(_TRIM_PUNCT)
        if not tok_core:
            _flush()
            continue
        if cur_start is None:
            cur_start, cur_end = m.start(), m.end()
        elif prev_tok is not None and _tokens_connected(prev_tok, tok):
            cur_end = m.end()
        else:
            _flush()
            cur_start, cur_end = m.start(), m.end()
        prev_tok = tok_core
    _flush()
    return spans


def _is_pure_scientific_constant(span: str) -> bool:
    """True for bare numeric scientific-notation values like '3 × 10⁻⁴' (not equations)."""
    s = span.strip()
    if any(ch in "=<>≤≥≠≈±Σ∑√∫∂" for ch in s) or any(ch in GREEK_CHARS for ch in s):
        return False
    if re.search(r"[A-Za-zĈĉ]", s):
        return False
    return bool(re.search(r"\d", s) and any(ch in "⁻₋" for ch in s))


def _is_prose_assignment(span: str) -> bool:
    """True for markdown-corrupted spans or simple ASCII parameter tags (e.g. 'N = 1', 'alpha = 1', 'MLE = 1.0')."""
    s = span.strip()
    if "**" in s or ")**" in s or ":**" in s:
        return True
    # Real Unicode math glyphs / TeX operators are always formulas, never plain prose tags
    if any(ch in "∑Σ∫∂√≈≤≥≠±×÷−→∞Ĉĉ" for ch in s) or any(ch in GREEK_CHARS for ch in s) or "\\" in s:
        return False
    # Plain "label = number" (e.g. "N = 1", "MLE = 1.0", "alpha = 1", "lambda = 50", "|V| = 84", "theta* = 0.7")
    if re.fullmatch(r"\|?[A-Za-z][A-Za-z0-9_*]*\|?\s*=\s*[-+]?\d+(?:[.,]\d+)?%?", s):
        return True
    return False


def extract_inline_formulas(
    text: str,
    *,
    native_inline_math: bool = False,
) -> tuple[str, list[dict[str, Any]]]:
    """Extract formula spans from prose, returning ``(cleaned_text, formulas)``.

    Each formula dict has ``original``, ``latex``, ``start``/``end`` and ``kind``.
    Multiple adjacent formulas separated only by ``;``/``,``/``và``/``and`` are
    removed together (connector dropped) while still reported individually.
    When ``native_inline_math=True`` (styles with native editable OMML such as
    ``academic-defense``), ``$...$`` / raw LaTeX spans and pure numeric
    scientific-notation constants stay in prose untouched.
    """
    original_text = str(text or "")
    if not original_text.strip():
        return original_text, []

    raw_spans = _find_raw_latex_spans(original_text)
    masked_chars = list(original_text)
    for sp in raw_spans:
        for k in range(sp["start"], sp["end"]):
            masked_chars[k] = " "
    masked = "".join(masked_chars)

    unicode_spans = _find_unicode_formula_spans(masked)
    spans: list[dict[str, Any]] = []
    if not native_inline_math:
        for sp in raw_spans:
            item = dict(sp)
            item["latex"] = normalize_raw_latex(item["latex"])
            if item["latex"]:
                spans.append(item)
    for sp in unicode_spans:
        if _is_prose_assignment(sp["original"]):
            continue
        if native_inline_math and _is_pure_scientific_constant(sp["original"]):
            continue
        try:
            latex = unicode_math_to_latex(sp["original"])
        except Exception:
            latex = ""
        if latex:
            item = dict(sp)
            item["latex"] = latex
            spans.append(item)

    spans.sort(key=lambda s: s["start"])
    # Guard against accidental overlaps.
    filtered: list[dict[str, Any]] = []
    last_end = -1
    for sp in spans:
        if sp["start"] < last_end:
            continue
        filtered.append(sp)
        last_end = sp["end"]
    spans = filtered
    if not spans:
        return original_text, []

    # Merge removal groups when only a list separator connects adjacent formulas.
    groups: list[list[int]] = [[spans[0]["start"], spans[0]["end"]]]
    for prev, cur in zip(spans, spans[1:]):
        between = original_text[prev["end"]:cur["start"]]
        if re.fullmatch(r"\s*(?:;|,|và|and)\s*", between, flags=re.IGNORECASE):
            groups[-1][1] = cur["end"]
        else:
            groups.append([cur["start"], cur["end"]])

    parts: list[str] = []
    cursor = 0
    for g_start, g_end in groups:
        parts.append(original_text[cursor:g_start])
        # Keep a language-neutral placeholder marker so the surrounding
        # sentence remains readable while the formula renders as a PNG block.
        parts.append(" … ")
        cursor = g_end
    parts.append(original_text[cursor:])
    cleaned = "".join(parts)
    cleaned = re.sub(r"[ \t]{2,}", " ", cleaned)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r"\[\s*\]", "", cleaned)
    cleaned = re.sub(r"\s+([,.;:!?])", r"\1", cleaned)
    cleaned = re.sub(r"([;,])(?=[;:,.!?])", "", cleaned)
    cleaned = re.sub(r":[ \t]*([.;])", r"\1", cleaned)
    cleaned = re.sub(r":\s*(?:→|->)\s*", ": ", cleaned)
    cleaned = re.sub(r"…[ \t]*\.", "…", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip()
    cleaned = re.sub(r"^[,;:]\s*", "", cleaned)
    if not re.sub(r"[\s…,.;:!?]+", "", cleaned):
        cleaned = ""
    return cleaned, spans


def find_inline_formulas(text: str) -> list[dict[str, Any]]:
    """Return only formula spans for a prose string without cleaning it."""
    _, spans = extract_inline_formulas(text)
    return spans


# ---------------------------------------------------------------------------
# Slide spec mapping
# ---------------------------------------------------------------------------

def _display_path(path: Path) -> str:
    try:
        return path.resolve().relative_to(ROOT.resolve()).as_posix()
    except ValueError:
        return str(path.resolve())


def _math_png_filename(formula: str, *, dpi: int, fontset: str, color: str) -> str:
    h = hashlib.sha256(f"{fontset}|{dpi}|{color}|{formula}".encode("utf-8")).hexdigest()[:16]
    return f"math_{h}.png"


def _resolve_existing(path_str: str | None) -> Path | None:
    if not path_str:
        return None
    p = Path(path_str)
    if p.exists() and p.is_file() and p.stat().st_size > 0:
        return p
    if not p.is_absolute():
        alt = ROOT / p
        if alt.exists() and alt.is_file() and alt.stat().st_size > 0:
            return alt
    return None


def _collect_raw_latex_visible_slide(sl: dict[str, Any]) -> list[str]:
    """List visible raw LaTeX strings that are NOT backed by a rendered math_png_path."""
    found: list[str] = []
    math_path = sl.get("math_png_path")
    has_rendered_path = bool(math_path)
    if has_rendered_path:
        return found  # math_latex is provenance once a PNG path is attached

    def _scan(val: Any) -> None:
        if isinstance(val, str) and RAW_LATEX_RE.search(val):
            found.extend(m.group(0) for m in RAW_LATEX_RE.finditer(val))
        elif isinstance(val, list):
            for item in val:
                _scan(item)
        elif isinstance(val, dict):
            for item in val.values():
                _scan(item)

    for key in ("title", "subtitle", "bullets", "callout", "code_block", "quote", "table", "chart", "math_latex"):
        if sl.get(key):
            _scan(sl[key])
    return found


def collect_unrendered_raw_latex(slide_spec: dict[str, Any]) -> list[dict[str, Any]]:
    """Find raw LaTeX strings still visible (no math_png_path) across a slide spec."""
    out: list[dict[str, Any]] = []
    for idx, sl in enumerate(slide_spec.get("slides") or [], start=1):
        if not isinstance(sl, dict):
            continue
        matches = _collect_raw_latex_visible_slide(sl)
        for m in matches:
            out.append({"slide": idx, "raw": m})
    return out


def _visible_prose_fields(sl: dict[str, Any]) -> list[tuple[str, Any]]:
    fields: list[tuple[str, Any]] = []
    for key in ("title", "subtitle", "bullets", "callout", "code_block", "quote", "table", "chart"):
        if sl.get(key):
            fields.append((key, sl[key]))
    # math_latex is provenance once a rendered image backs the slide.
    if sl.get("math_latex") and not sl.get("math_png_path"):
        fields.append(("math_latex", sl["math_latex"]))
    return fields


def collect_visible_formula_spans(slide_spec: dict[str, Any]) -> list[dict[str, Any]]:
    """Find unrendered formula text still visible in slide fields (raw LaTeX or Unicode spans)."""
    out: list[dict[str, Any]] = []
    for idx, sl in enumerate(slide_spec.get("slides") or [], start=1):
        if not isinstance(sl, dict):
            continue
        slide_no = int(sl.get("index") or idx)
        for field, value in _visible_prose_fields(sl):
            strings: list[tuple[str, str]] = []
            if isinstance(value, str):
                strings.append((field, value))
            elif isinstance(value, list):
                strings.extend((f"{field}[{i}]", str(v)) for i, v in enumerate(value) if isinstance(v, str))
            elif isinstance(value, dict):
                for k, v in value.items():
                    if isinstance(v, str):
                        strings.append((f"{field}.{k}", v))
                    elif isinstance(v, list):
                        for j, item in enumerate(v):
                            if isinstance(item, str):
                                strings.append((f"{field}.{k}[{j}]", item))
                            elif isinstance(item, list):
                                strings.extend(
                                    (f"{field}.{k}[{j}][{m}]", str(c)) for m, c in enumerate(item) if isinstance(c, str)
                                )
            for fname, txt in strings:
                cleaned, spans = extract_inline_formulas(txt)
                del cleaned
                for sp in spans:
                    out.append({
                        "slide": slide_no,
                        "field": fname,
                        "original": sp["original"],
                        "latex": sp["latex"],
                        "kind": sp.get("kind", "inline"),
                    })
    return out


def map_slide_spec_math(
    raw_spec: dict[str, Any],
    *,
    out_dir: str | Path | None = None,
    render: bool = True,
    force: bool = False,
    detect_inline: bool = True,
    native_inline_math: bool = False,
    color: str | None = None,
    slide_colors: dict[int, str] | None = None,
    fontset: str = DEFAULT_FONTSET,
    dpi: int = DEFAULT_DPI,
    fontsize: float = 20.0,
) -> dict[str, Any]:
    """Map all formulas in ``raw_spec`` through render_math_png (M2 · S1-10).

    Returns a new spec (input is not mutated), per-slide math asset metadata,
    warnings, and counters.  Existing valid ``math_png_path`` files are reused
    unless ``force=True``; ``render=False`` plans deterministic paths without
    writing files (for dry-run/planning/analysis).
    """
    spec = copy.deepcopy(raw_spec) if isinstance(raw_spec, dict) else {}
    warnings: list[str] = []
    assets: list[dict[str, Any]] = []
    rendered_count = 0
    detected_count = 0
    out_base = Path(out_dir) if out_dir is not None else DEFAULT_MATH_OUT_DIR

    if fontset not in SAFE_MATH_FONTSETS:
        raise ValueError(
            f"Unsupported fontset {fontset!r}; Minh's render_math_png.py pins MATH_FONT={DEFAULT_FONTSET!r} "
            "so Vietnamese and Greek glyphs never drop."
        )
    try:
        dpi_i = int(dpi)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"dpi must be an integer, got {dpi!r}") from exc
    if dpi_i != DEFAULT_DPI:
        raise ValueError(
            f"dpi is fixed at {DEFAULT_DPI} by Minh's render_math_png.py (got {dpi_i}); "
            "do not request another DPI."
        )

    if not isinstance(spec.get("slides"), list):
        return {
            "spec": spec,
            "math_assets": assets,
            "warnings": ["slide_spec.slides is missing or not a list; math mapping skipped."],
            "rendered": 0,
            "detected": 0,
        }

    for idx, sl in enumerate(spec["slides"], start=1):
        if not isinstance(sl, dict):
            continue
        slide_no = int(sl.get("index") or idx)
        slide_color = (
            (slide_colors or {}).get(slide_no)
            or (slide_colors or {}).get(idx)
            or sl.get("math_color")
            or color
            or DEFAULT_COLOR
        )
        formulas: list[dict[str, Any]] = []

        explicit_latex = str(sl.get("math_latex") or "").strip()
        if explicit_latex:
            for line in [ln.strip() for ln in explicit_latex.splitlines() if ln.strip()]:
                normalized = normalize_raw_latex(line) if looks_like_raw_latex(line) else unicode_math_to_latex(line)
                if normalized:
                    formulas.append({
                        "latex": normalized,
                        "original": line,
                        "field": "math_latex",
                        "kind": "explicit",
                    })

        # Inline formulas in bullets / callout.  A native style keeps the explicit ``math_latex`` as its only
        # equation, so a formula taken out of the prose there would be lost: leave the sentence as written.
        detect_here = detect_inline and not (native_inline_math and explicit_latex and "\n" not in explicit_latex)
        inline_fields: list[tuple[str, int | None]] = []
        if detect_here and isinstance(sl.get("bullets"), list):
            new_bullets: list[str] = []
            for b_idx, raw_b in enumerate(sl.get("bullets") or []):
                if not isinstance(raw_b, str) or not raw_b.strip():
                    if isinstance(raw_b, str) and raw_b.strip():
                        new_bullets.append(raw_b)
                    continue
                cleaned, spans = extract_inline_formulas(raw_b, native_inline_math=native_inline_math)
                if spans:
                    detected_count += len(spans)
                    for sp in spans:
                        formulas.append({
                            "latex": sp["latex"],
                            "original": sp["original"],
                            "field": f"bullets[{b_idx}]",
                            "kind": sp.get("kind", "inline"),
                        })
                    inline_fields.append(("bullets", b_idx))
                    if cleaned and cleaned != raw_b:
                        new_bullets.append(cleaned)
                    elif not cleaned:
                        # Formula-only bullet: drop it from prose, formula is rendered on the slide.
                        pass
                else:
                    new_bullets.append(raw_b)
            if inline_fields:
                sl["bullets"] = new_bullets
        elif detect_here and isinstance(sl.get("bullets"), str) and sl.get("bullets").strip():
            cleaned, spans = extract_inline_formulas(sl["bullets"], native_inline_math=native_inline_math)
            if spans:
                detected_count += len(spans)
                for sp in spans:
                    formulas.append({
                        "latex": sp["latex"],
                        "original": sp["original"],
                        "field": "bullets",
                        "kind": sp.get("kind", "inline"),
                    })
                sl["bullets"] = cleaned

        if detect_here and isinstance(sl.get("callout"), str) and sl["callout"].strip():
            cleaned, spans = extract_inline_formulas(sl["callout"], native_inline_math=native_inline_math)
            if spans:
                detected_count += len(spans)
                for sp in spans:
                    formulas.append({
                        "latex": sp["latex"],
                        "original": sp["original"],
                        "field": "callout",
                        "kind": sp.get("kind", "inline"),
                    })
                sl["callout"] = cleaned

        existing_path_str = sl.get("math_png_path")
        existing_path = _resolve_existing(existing_path_str)
        has_inline_only = bool(formulas) and not explicit_latex
        # If an existing valid image exists, reuse it unless forced or it only came from inline detection
        # on a re-run with no explicit math_latex (the inline formulas should already have been removed).
        reuse_existing = bool(existing_path and not force and explicit_latex)
        if has_inline_only and existing_path and not force:
            # Spec already has a rendered PNG; do not overwrite it.  Still record asset.
            reuse_existing = True

        need_path = bool(formulas or existing_path)
        if not need_path:
            continue

        if reuse_existing and existing_path:
            assets.append({
                "slide": slide_no,
                "path": existing_path_str,
                "latex": "\n".join(f["latex"] for f in formulas).strip(),
                "formulas": formulas,
                "rendered": False,
                "reused": True,
                "dpi": dpi_i,
                "fontset": fontset,
                "transparent": True,
            })
            if formulas and not (native_inline_math and explicit_latex and "\n" not in explicit_latex):
                sl["math_latex"] = "\n".join(f["latex"] for f in formulas)
            continue

        if formulas:
            combined_latex = "\n".join(f["latex"] for f in formulas if f["latex"]).strip()
        else:
            combined_latex = str(sl.get("math_latex") or "").strip()

        if not formulas and existing_path and not force:
            assets.append({
                "slide": slide_no,
                "path": existing_path_str,
                "latex": str(sl.get("math_latex") or "").strip(),
                "formulas": [],
                "rendered": False,
                "reused": True,
                "dpi": dpi_i,
                "fontset": fontset,
                "transparent": True,
            })
            continue

        if not combined_latex:
            if existing_path_str and not existing_path:
                warnings.append(
                    f"slide {slide_no}: math_png_path '{existing_path_str}' not found and no math_latex to render"
                )
            continue

        # Deterministic output path unless an explicit custom path already points at a different valid formula.
        filename = _math_png_filename(
            f"{combined_latex}|{slide_color}",
            dpi=dpi_i,
            fontset=fontset,
            color=slide_color,
        )
        out_path = out_base / filename
        display_path = _display_path(out_path)

        if existing_path and not force:
            # A valid existing custom path with no explicit math_latex: keep it.
            display_path = existing_path_str  # type: ignore[assignment]
            out_path = existing_path

        meta: dict[str, Any] = {
            "slide": slide_no,
            "path": display_path,
            "latex": combined_latex,
            "formulas": formulas,
            "dpi": dpi_i,
            "fontset": fontset,
            "transparent": True,
            "rendered": False,
        }

        keep_explicit_latex = bool(native_inline_math and explicit_latex and "\n" not in explicit_latex)

        if not render:
            sl["math_png_path"] = display_path
            if formulas and not keep_explicit_latex:
                sl["math_latex"] = combined_latex
            meta["planned"] = True
            assets.append(meta)
            continue

        # Reuse a deterministic cached file if content/color/fontset match.
        if existing_path and not force and existing_path_str == display_path:
            out_path = existing_path
        if out_path.exists() and out_path.stat().st_size > 0 and not force:
            sl["math_png_path"] = display_path
            if formulas and not keep_explicit_latex:
                sl["math_latex"] = combined_latex
            meta.update({
                "rendered": False,
                "reused": True,
                "bytes": out_path.stat().st_size,
            })
            assets.append(meta)
            continue

        try:
            rendered = render_formula_png(
                combined_latex,
                out_path,
                dpi=dpi_i,
                fontsize=fontsize,
                color=slide_color,
                fontset=fontset,
                transparent=True,
            )
            rendered_count += 1
            sl["math_png_path"] = display_path
            if formulas and not keep_explicit_latex:
                sl["math_latex"] = combined_latex
            meta.update({
                "path": display_path,
                "rendered": True,
                "reused": False,
                "width": rendered["width"],
                "height": rendered["height"],
                "bytes": rendered["bytes"],
            })
            assets.append(meta)
        except Exception as exc:
            warnings.append(
                f"slide {slide_no}: failed to render formula PNG via render_math_png ({exc}); "
                "formula text left unchanged"
            )
            # If no existing valid path and inline detection cleaned text above, we must not drop formulas!
            # Restore original bullets/callout when rendering failed.
            if inline_fields:
                # Re-read raw_spec slide to restore its original bullets (only when we modified them).
                orig_slide = raw_spec["slides"][idx - 1] if idx - 1 < len(raw_spec.get("slides") or []) else {}
                if isinstance(orig_slide, dict) and "bullets" in orig_slide:
                    sl["bullets"] = copy.deepcopy(orig_slide["bullets"])
            if detect_inline and isinstance(sl.get("callout"), str) and str(sl.get("callout")) != str(
                (raw_spec["slides"][idx - 1] if idx - 1 < len(raw_spec.get("slides") or []) else {}).get("callout", "")
            ):
                orig_slide = raw_spec["slides"][idx - 1] if idx - 1 < len(raw_spec.get("slides") or []) else {}
                if isinstance(orig_slide, dict) and "callout" in orig_slide:
                    sl["callout"] = orig_slide["callout"]

    return {
        "spec": spec,
        "math_assets": assets,
        "warnings": warnings,
        "rendered": rendered_count,
        "detected": detected_count,
    }


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="Detect formulas and map them to rendered 300 DPI math PNGs.")
    sub = parser.add_subparsers(dest="command", required=True)
    p_map = sub.add_parser("map-spec", help="Map slide_spec formulas through render_math_png.")
    p_map.add_argument("--spec", required=True)
    p_map.add_argument("--out", default=".anti-slop/slide_spec_math.json")
    p_map.add_argument("--out-dir", default="")
    p_map.add_argument("--color", default="")
    p_map.add_argument("--fontset", default=DEFAULT_FONTSET, help=f"Pinned to Minh's MATH_FONT ({DEFAULT_FONTSET}).")
    p_map.add_argument("--dpi", type=int, default=DEFAULT_DPI, help=f"Pinned to Minh's renderer DPI ({DEFAULT_DPI}).")
    p_map.add_argument("--no-detect-inline", action="store_true")
    p_map.add_argument("--no-render", action="store_true")
    p_map.add_argument("--force", action="store_true")
    p_map.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)

    raw = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    res = map_slide_spec_math(
        raw,
        out_dir=Path(args.out_dir) if args.out_dir else None,
        render=not args.no_render,
        force=args.force,
        detect_inline=not args.no_detect_inline,
        color=args.color or None,
        fontset=args.fontset,
        dpi=args.dpi,
    )
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(res["spec"], ensure_ascii=False, indent=2), encoding="utf-8")
    summary = {
        "out": str(out_path),
        "math_assets": res["math_assets"],
        "warnings": res["warnings"],
        "rendered": res["rendered"],
        "detected": res["detected"],
    }
    if args.json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    else:
        print(
            f"Wrote {out_path} | slides_with_math={len(res['math_assets'])} "
            f"rendered={res['rendered']} detected={res['detected']} warnings={len(res['warnings'])}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
