"""Check slide decks (.pptx deep + .html basic) and emit slop_findings.json (Owner: M1 · S1-14).

Detects the 8 canonical slide-slop rules defined in `skills/slide-slop/references/base_rules.yaml`:
- Hard Gates (CRITICAL, layer="hard_gate"):
  - SLIDE-FACT-01: Metric value disagrees with evidence CSV/JSON/YAML/MD
  - SLIDE-MATH-02: Unrendered raw LaTeX formula visible as plain text
- Script Rules (WARNING, layer="script"):
  - SLIDE-VIS-03: Forbidden gradient (<a:gradFill> / CSS gradient) or glow effect
  - SLIDE-FONT-04: Explicit text run font size below style `min_font_pt`
  - SLIDE-WORD-05: Slide body word/character density exceeds style budget
  - SLIDE-COPY-06: Banned AI cliché phrases or emoji spam
  - SLIDE-CITE-07: Slide with quantitative metrics/tables/charts missing source citation
  - SLIDE-OVER-08: Shape overflows slide canvas boundaries (or severe text box overflow)

Outputs:
- `.anti-slop/slop_findings.json` (validates against `schemas/slop_findings.schema.json`)
- Objective 3-tier Slop Score via `core/score_engine.py` bound to target file SHA-256

Usage:
    python skills/slide-slop/scripts/check_slide_slop.py \\
        --target Agen/slide-slop-fixture/fixture_slop_slide.pptx \\
        --style academic-defense \\
        --evidence Agen/slide-slop-fixture/fixture_evidence.csv
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import unicodedata
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
STYLES_DIR = SKILL_DIR / "styles"
CONTRACT_PATH = ROOT / "contracts" / "global_anti_slop.yaml"
BASE_RULES_PATH = SKILL_DIR / "references" / "base_rules.yaml"
SCHEMA_PATH = ROOT / "schemas" / "slop_findings.schema.json"
ROUTING_PLAN_PATH = ROOT / ".anti-slop" / "routing_plan.json"

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.score_engine import compute_score  # noqa: E402

EMU_PER_INCH = 914400.0
OVERFLOW_TOL_IN = 0.05

# ---------------------------------------------------------------------------
# Regex patterns (shared by PPTX and HTML readers)
# ---------------------------------------------------------------------------

RAW_LATEX_CMD_RE = re.compile(
    r"(?<![A-Za-z0-9_:\\/])\\(?:"
    r"d?frac|t?frac|cfrac|sqrt|sum|prod|i?int|oint|lim|log|ln|exp|sin|cos|tan|"
    r"argmax|argmin|inf|sup|"
    r"mathbb|mathbf|mathcal|mathrm|mathit|mathfrak|mathscr|boldsymbol|operatorname|text|"
    r"left|right|big|Big|bigg|Bigg|"
    r"alpha|beta|gamma|delta|epsilon|varepsilon|zeta|eta|theta|vartheta|iota|kappa|"
    r"lambda|mu|nu|xi|pi|varpi|rho|varrho|sigma|varsigma|tau|upsilon|phi|varphi|chi|psi|omega|"
    r"Gamma|Delta|Theta|Lambda|Xi|Pi|Sigma|Upsilon|Phi|Psi|Omega|"
    r"cdot|cdots|ldots|vdots|ddots|times|div|pm|mp|leq|le|geq|ge|neq|ne|approx|equiv|sim|simeq|propto|"
    r"in|notin|subset|subseteq|supset|supseteq|cup|cap|setminus|emptyset|"
    r"forall|exists|infty|partial|nabla|to|rightarrow|leftarrow|leftrightarrow|"
    r"Rightarrow|Leftarrow|Leftrightarrow|iff|implies|mapsto|"
    r"hat|widehat|tilde|widetilde|bar|overline|underline|vec|dot|ddot|overset|underset|binom|"
    r"begin|end"
    r")(?![A-Za-z])"
)
RAW_LATEX_DELIM_RE = re.compile(
    r"\$\$[^$]+\$\$"
    r"|\\\([^)]+\\\)"
    r"|\\\[[^\]]+\\\]"
    r"|(?<!\\)\$(?!\s)(?=[^$]*?(?:\\[A-Za-z]+|[_^]\{?[^$\s]+\}?|[=<>]))[^$\n]+(?<!\s)\$"
)
RAW_LATEX_SUBSUP_RE = re.compile(
    r"(?:\\[A-Za-z]+|[A-Za-z][A-Za-z0-9]*|[0-9)\]}])[_^]\{[^{}]{1,40}\}(?:[_^](?:\{[^{}]{1,40}\}|[A-Za-z0-9]))*"
)

CITATION_RE = re.compile(
    r"(?i)(?:nguồn|source|sources|citation|ref(?:erence)?s?|data\s*source|"
    r"出典|出所|参照|引用|データ元|資料出所)\s*[:：]"
)
JP_FOOTNOTE_SOURCE_RE = re.compile(
    r"※.*(?:出典|出所|データ|調査|報告|資料|集計|CSV|JSON|csv|json|社内|公式|検証|測定|ベンチマーク|実績|前提|凡例|営業日|基準)"
)

# Pictorial emoji & dingbat emoji (excludes CUD geometric marks ◎○△×◆※•·—–©®™)
EMOJI_RE = re.compile(
    "["
    "\U0001F300-\U0001F5FF"  # symbols & pictographs
    "\U0001F600-\U0001F64F"  # emoticons
    "\U0001F680-\U0001F6FF"  # transport & map
    "\U0001F700-\U0001F77F"  # alchemical
    "\U0001F900-\U0001F9FF"  # supplemental symbols & pictographs
    "\U0001FA00-\U0001FAFF"  # extended-A
    "\u2728\u26A1\u2705\u274C\u2B50\u2764\u26A0\u2757\u2753\u2714\u2716"
    "]"
)

# Leaked local file paths or raw input filenames on visible slides (file-path slop)
FILE_PATH_SLOP_RE = re.compile(
    r"(?:[A-Za-z]:\\[^\s,;)）\]\"']+"
    r"|(?<![A-Za-z0-9])(?:\.anti-slop|skills|evals|Users|home|tmp|var)/[^\s,;)）\]\"']+"
    r"|(?<![A-Za-z0-9])\.\.?/[^\s,;)）\]\"']+"
    r"|(?<![A-Za-z0-9_@/-])[A-Za-z0-9][A-Za-z0-9_.-]{0,60}\.(?:csv|tsv|md|json|ya?ml|xlsx?|pptx?|potx|docx?|pdf|txt|py|mmd|html?)(?![A-Za-z0-9_]))",
    re.IGNORECASE,
)
SYNTHETIC_FIXTURE_SOURCE_RE = re.compile(r"fixture_evidence\.csv\s*\(dữ liệu mô phỏng\)", re.IGNORECASE)

# Meaningless self-referential filler citations (e.g. "※ 会社紹介資料に基づく" on a company intro deck)
SELF_REF_CITATION_RE = re.compile(
    r"(?:※\s*(?:会社紹介資料|入力資料|提供資料|本資料|添付資料|元資料)(?:に基づく|より作成|記載値|の[^\n]{0,16}(?:より作成|を記載)))"
    r"|(?:(?:出典|出所)\s*[:：]\s*[^\n]{0,24}(?:会社紹介資料|入力資料|提供資料|本資料|添付資料)\s*$)"
    r"|(?i:(?:nguồn|source)\s*[:：]\s*(?:tài liệu đầu vào|file đầu vào|file word|bản gốc đầu vào|input document|provided document)\s*$)",
    re.MULTILINE,
)

NON_METRIC_TOKEN_RE = re.compile(
    r"\bISO(?:/IEC)?\s*\d{3,5}(?:/\d{3,5})?\b"
    r"|\b(?:19|20)\d{2}\s*年\b"
    r"|\b\d{1,3}-\d{1,3}-\d{1,3}(?:\s*\d{1,2}F)?\b"
    r"|#\d{1,3}-\d{1,3}\b"
    r"|\b\d{1,2}F\b"
    r"|\b(?:Building|Tower|Floor|Room|Suite)\s*[A-Za-z]?\d{1,3}\b"
    r"|\bWeb\s*3\b",
    re.IGNORECASE,
)
CLOSING_OR_TOC_TITLE_RE = re.compile(
    r"(?i)(?:ご清聴ありがとうございました|ありがとうございました|お問い合わせ|目次|agenda|table\s+of\s+contents|mục\s+lục|thank\s+you|cảm\s+ơn)"
)
VI_DIACRITIC_NAME_RE = re.compile(
    r"(?:CEO|代表者?|代表取締役|CTO|COO|CFO|PM|講師|登壇者)\s*[:：]?\s*([A-ZÀ-Ỹ][a-zà-ỹđ]+(?:\s+[A-ZÀ-Ỹ][a-zà-ỹđ]+){1,3})"
)
VI_DIACRITIC_WORD_RE = re.compile(
    r"[A-Za-zÀ-ỹđĐ]*[ĂăĐđƠơƯưẠ-ỹàáâãèéêìíòóôõùúýÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝ][A-Za-zÀ-ỹđĐ]*"
)
KATAKANA_RE = re.compile(r"[\u30A0-\u30FF]{2,}")

DATE_TOKEN_RE = re.compile(
    r"\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b"
    r"|\b\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}\b"
    r"|\d{4}年\d{1,2}月(?:\d{1,2}日)?"
)
PAGE_NUMBER_RE = re.compile(r"^\s*(?:page\s*)?\d+\s*(?:/\s*\d+)?\s*$", re.IGNORECASE)
NUMBER_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)\s*(%|％|[A-Za-z]+(?:/[A-Za-z]+)?|円|万円|億円|名|人|件|社|台|年|ヶ月|か月|週|日|時間|分|秒)?"
)
CSS_GRADIENT_RE = re.compile(r"(?:linear|radial|conic|repeating-linear|repeating-radial)-gradient\s*\(", re.IGNORECASE)
CSS_FONT_SIZE_RE = re.compile(r"font-size\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|px)", re.IGNORECASE)

CHROME_SHAPE_NAMES = {
    "section", "title", "subtitle", "header", "footer", "source", "citation",
    "page_number", "page-number", "pagenum", "date", "kicker", "breadcrumb",
    "divider", "accent_bar", "logo",
}

CJK_RE = re.compile(r"[\u3040-\u30FF\u4E00-\u9FFF\u3400-\u4DBF]")

# ---------------------------------------------------------------------------
# Config & Evidence loading
# ---------------------------------------------------------------------------


def _normalize_text(text: str) -> str:
    text = unicodedata.normalize("NFKC", str(text or ""))
    text = re.sub(r"\s+", " ", text).strip().lower()
    return text


def _strip_accents(text: str) -> str:
    norm = unicodedata.normalize("NFD", _normalize_text(text))
    return "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")


def _parse_float(raw: Any) -> float | None:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip().replace(",", "").replace("％", "%")
    s = s.rstrip("%").strip()
    try:
        return float(s)
    except ValueError:
        return None


def load_contract() -> dict[str, Any]:
    if CONTRACT_PATH.exists():
        return yaml.safe_load(CONTRACT_PATH.read_text(encoding="utf-8")) or {}
    return {
        "banned_phrases": {"vi": [], "en": [], "ja": []},
        "max_emoji_per_slide": 0,
        "ban_purple_gradients": True,
        "ban_raw_latex": True,
        "require_source_for_metrics": True,
    }


def load_style(style_id: str | None) -> tuple[str, dict[str, Any]]:
    resolved = (style_id or "").strip()
    if not resolved and ROUTING_PLAN_PATH.exists():
        try:
            plan = json.loads(ROUTING_PLAN_PATH.read_text(encoding="utf-8"))
            resolved = str(plan.get("resolved_style_id") or "").strip()
        except Exception:
            resolved = ""
    if not resolved:
        resolved = "standard-clean"
    path = STYLES_DIR / f"{resolved}.yaml"
    if not path.exists():
        resolved = "standard-clean"
        path = STYLES_DIR / "standard-clean.yaml"
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    return resolved, data


def _extract_csv_facts(csv_path: Path) -> list[dict[str, Any]]:
    facts: list[dict[str, Any]] = []
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if not rows:
        return facts

    headers = [h for h in rows[0].keys() if h is not None]
    lower_map = {h.strip().lower(): h for h in headers}

    # Pattern 1: key/metric + value (+ optional unit) table
    metric_col = next((lower_map[k] for k in ("metric", "name", "label", "item", "key", "indicator", "chỉ số", "指標") if k in lower_map), None)
    value_col = next((lower_map[k] for k in ("value", "val", "score", "count", "amount", "giá trị", "値") if k in lower_map), None)
    unit_col = next((lower_map[k] for k in ("unit", "units", "đơn vị", "単位") if k in lower_map), None)

    if metric_col and value_col:
        for row in rows:
            label = str(row.get(metric_col) or "").strip()
            raw_val = str(row.get(value_col) or "").strip()
            unit = str(row.get(unit_col) or "").strip() if unit_col else ""
            if not unit and ("%" in raw_val or "％" in raw_val):
                unit = "%"
            num = _parse_float(raw_val)
            if label and num is not None:
                facts.append({
                    "label": label,
                    "norm_label": _normalize_text(label),
                    "value": num,
                    "raw_value": raw_val.rstrip("%％").strip(),
                    "unit": unit,
                    "source": csv_path.name,
                })
        return facts

    # Pattern 2: entity rows x numeric metric columns (e.g. model,accuracy,f1,latency_ms)
    entity_col = headers[0]
    for row in rows:
        entity = str(row.get(entity_col) or "").strip()
        for col in headers[1:]:
            raw_val = str(row.get(col) or "").strip()
            num = _parse_float(raw_val)
            if num is None:
                continue
            unit = "%" if ("%" in raw_val or "％" in raw_val or "pct" in col.lower() or "rate" in col.lower()) else ""
            clean_raw = raw_val.rstrip("%％").strip()
            if entity:
                facts.append({
                    "label": f"{entity} {col}".strip(),
                    "norm_label": _normalize_text(f"{entity} {col}"),
                    "entity": _normalize_text(entity),
                    "metric": _normalize_text(col),
                    "value": num,
                    "raw_value": clean_raw,
                    "unit": unit,
                    "source": csv_path.name,
                })
                facts.append({
                    "label": entity,
                    "norm_label": _normalize_text(entity),
                    "entity": _normalize_text(entity),
                    "metric": _normalize_text(col),
                    "value": num,
                    "raw_value": clean_raw,
                    "unit": unit,
                    "source": csv_path.name,
                })
    return facts


def _extract_dict_facts(obj: Any, source_name: str, prefix: str = "") -> list[dict[str, Any]]:
    facts: list[dict[str, Any]] = []
    if isinstance(obj, list):
        for item in obj:
            if isinstance(item, dict):
                lbl = item.get("metric") or item.get("name") or item.get("label")
                val = item.get("value")
                num = _parse_float(val)
                if lbl and num is not None:
                    unit = str(item.get("unit") or "")
                    if not unit and isinstance(val, str) and "%" in val:
                        unit = "%"
                    facts.append({
                        "label": str(lbl).strip(),
                        "norm_label": _normalize_text(str(lbl)),
                        "value": num,
                        "raw_value": str(val).rstrip("%％").strip(),
                        "unit": unit,
                        "source": source_name,
                    })
                else:
                    facts.extend(_extract_dict_facts(item, source_name, prefix))
    elif isinstance(obj, dict):
        for k, v in obj.items():
            full_k = f"{prefix} {k}".strip() if prefix else str(k)
            if isinstance(v, (dict, list)):
                facts.extend(_extract_dict_facts(v, source_name, full_k))
            else:
                num = _parse_float(v)
                if num is not None:
                    unit = "%" if isinstance(v, str) and "%" in v else ""
                    facts.append({
                        "label": full_k,
                        "norm_label": _normalize_text(full_k),
                        "value": num,
                        "raw_value": str(v).rstrip("%％").strip(),
                        "unit": unit,
                        "source": source_name,
                    })
    return facts


def load_evidence(evidence_path: str | Path | None) -> list[dict[str, Any]]:
    """Load structured numeric facts from a CSV/JSON/YAML file or directory."""
    if not evidence_path:
        return []
    p = Path(evidence_path)
    if not p.exists():
        return []
    files = [p] if p.is_file() else sorted(f for f in p.rglob("*") if f.is_file())
    facts: list[dict[str, Any]] = []
    for f in files:
        ext = f.suffix.lower()
        try:
            if ext == ".csv":
                facts.extend(_extract_csv_facts(f))
            elif ext == ".json":
                facts.extend(_extract_dict_facts(json.loads(f.read_text(encoding="utf-8")), f.name))
            elif ext in {".yaml", ".yml"}:
                facts.extend(_extract_dict_facts(yaml.safe_load(f.read_text(encoding="utf-8")), f.name))
        except Exception:
            continue
    return facts


# ---------------------------------------------------------------------------
# Shared Rule Evaluation Helpers
# ---------------------------------------------------------------------------


def _make_finding(
    rule_id: str,
    category: str,
    severity: str,
    layer: str,
    location: str,
    message: str,
    evidence: str = "",
    suggested_fix: str = "",
    penalty: float | None = None,
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    item: dict[str, Any] = {
        "rule_id": rule_id,
        "category": category,
        "severity": severity,
        "layer": layer,
        "location": location,
        "message": message,
    }
    if evidence:
        item["evidence"] = evidence
    if suggested_fix:
        item["suggested_fix"] = suggested_fix
    if penalty is not None:
        item["penalty"] = penalty
    if extra:
        item.update(extra)
    return item


def _find_raw_latex(text: str) -> str | None:
    if not text:
        return None
    m = RAW_LATEX_DELIM_RE.search(text)
    if m:
        return m.group(0).strip()
    m = RAW_LATEX_CMD_RE.search(text)
    if m:
        # Return concise formula snippet (whole line if short, else match context)
        for line in text.splitlines():
            if m.group(0) in line:
                return line.strip()[:120]
        return m.group(0)
    m = RAW_LATEX_SUBSUP_RE.search(text)
    if m and ("\\" in text or "=" in text or "+" in text or "/" in text):
        return m.group(0).strip()
    return None


def _is_close(a: float, b: float) -> bool:
    tol = max(1e-6, 1e-4 * max(abs(a), abs(b)))
    return abs(a - b) <= tol


def _check_evidence_mismatch(
    text: str,
    facts: list[dict[str, Any]],
    location: str,
) -> list[dict[str, Any]]:
    """Compare numeric mentions associated with evidence labels against ground-truth facts."""
    if not facts or not text.strip():
        return []

    # Group facts by normalized label so multi-value labels allow any valid value
    by_label: dict[str, list[dict[str, Any]]] = {}
    for fact in facts:
        by_label.setdefault(fact["norm_label"], []).append(fact)

    # Sort longest labels first so specific labels (e.g. "Hybrid RAG accuracy") match before shorter ones
    sorted_labels = sorted(by_label.keys(), key=len, reverse=True)
    findings: list[dict[str, Any]] = []
    seen_pairs: set[tuple[str, float]] = set()

    for line in text.splitlines():
        cleaned_line = DATE_TOKEN_RE.sub("", line)
        norm_line = _normalize_text(cleaned_line)
        if not norm_line:
            continue

        matched_label_spans: list[tuple[int, int]] = []
        for norm_lbl in sorted_labels:
            if len(norm_lbl) < 2:
                continue
            pos = norm_line.find(norm_lbl)
            if pos == -1:
                continue
            span = (pos, pos + len(norm_lbl))
            if any(a <= span[0] and span[1] <= b for a, b in matched_label_spans):
                continue
            matched_label_spans.append(span)

            label_facts = by_label[norm_lbl]
            after_label = cleaned_line[pos + len(norm_lbl):]
            # Look for the first numeric value immediately after the label (or anywhere on the line)
            m = NUMBER_TOKEN_RE.search(after_label) or NUMBER_TOKEN_RE.search(cleaned_line)
            if not m:
                continue
            obs_raw = m.group(1)
            obs_unit = (m.group(2) or "").strip()
            obs_val = _parse_float(obs_raw)
            if obs_val is None:
                continue

            # If facts specify a unit (like % or cases), prefer facts with matching unit when multiple exist
            unit_matched = [
                f for f in label_facts
                if not f.get("unit") or not obs_unit or f["unit"].lower() == obs_unit.lower()
            ]
            candidates = unit_matched or label_facts
            if any(_is_close(obs_val, f["value"]) for f in candidates):
                continue

            expected = candidates[0]
            pair_key = (norm_lbl, round(obs_val, 6))
            if pair_key in seen_pairs:
                continue
            seen_pairs.add(pair_key)

            unit_suffix = f" {expected['unit']}" if expected.get("unit") and expected["unit"] != "%" else (expected.get("unit") or "")
            obs_suffix = f" {obs_unit}" if obs_unit and obs_unit != "%" else obs_unit
            findings.append(_make_finding(
                rule_id="SLIDE-FACT-01",
                category="fact",
                severity="CRITICAL",
                layer="hard_gate",
                location=location,
                message="Giá trị hiển thị trái với số liệu trong evidence.",
                evidence=(
                    f"{expected['label']}: {obs_raw}{obs_suffix}; "
                    f"{expected['source']}: {expected['raw_value']}{unit_suffix}."
                ),
                suggested_fix=(
                    f"Cập nhật '{obs_raw}' thành '{expected['raw_value']}' "
                    f"theo nguồn {expected['source']} (hoặc xác nhận lại với người dùng)."
                ),
                penalty=100,
                extra={
                    "observed": obs_val if not obs_val.is_integer() else int(obs_val),
                    "expected": expected["value"] if not expected["value"].is_integer() else int(expected["value"]),
                    "observed_raw": obs_raw,
                    "expected_raw": expected["raw_value"],
                    "evidence_source": expected["source"],
                    "metric_label": expected["label"],
                },
            ))

    # Fallback: percentage comparison when evidence has unique percentage fact(s) and slide mentions a conflicting %
    if not findings:
        pct_facts = [f for f in facts if f.get("unit") == "%"]
        if pct_facts:
            valid_pcts = [f["value"] for f in pct_facts]
            for m in re.finditer(r"([+-]?\d+(?:\.\d+)?)\s*[%％]", DATE_TOKEN_RE.sub("", text)):
                obs_raw = m.group(1)
                obs_val = _parse_float(obs_raw)
                if obs_val is None:
                    continue
                if any(_is_close(obs_val, vp) for vp in valid_pcts):
                    continue
                # Only trigger fallback if text shares at least one non-trivial metric token with evidence
                norm_t = _strip_accents(text)
                related = [
                    f for f in pct_facts
                    if any(tok in norm_t for tok in _strip_accents(f["label"]).split() if len(tok) >= 3)
                ]
                if related:
                    exp = related[0]
                    findings.append(_make_finding(
                        rule_id="SLIDE-FACT-01",
                        category="fact",
                        severity="CRITICAL",
                        layer="hard_gate",
                        location=location,
                        message="Tỷ lệ phần trăm hiển thị lệch so với số liệu trong evidence.",
                        evidence=f"Hiển thị {obs_raw}%; {exp['source']} ({exp['label']}): {exp['raw_value']}%.",
                        suggested_fix=f"Đối chiếu và cập nhật '{obs_raw}%' theo {exp['source']} ({exp['raw_value']}%).",
                        penalty=100,
                        extra={
                            "observed": obs_val,
                            "expected": exp["value"],
                            "observed_raw": obs_raw,
                            "expected_raw": exp["raw_value"],
                            "evidence_source": exp["source"],
                            "metric_label": exp["label"],
                        },
                    ))
                    break

    return findings


def _check_banned_copy(
    text: str,
    contract: dict[str, Any],
    style: dict[str, Any],
    location: str,
) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    if not text.strip():
        return findings

    banned_cfg = contract.get("banned_phrases") or {}
    patterns: list[str] = []
    for lang_list in banned_cfg.values():
        if isinstance(lang_list, list):
            patterns.extend(str(p) for p in lang_list if p)
    for extra_key in ("ai_smell_ja", "ai_smell", "banned_phrases"):
        extra_vals = style.get(extra_key)
        if isinstance(extra_vals, list):
            patterns.extend(str(p) for p in extra_vals if p)

    matched_phrases: list[str] = []
    for pat in patterns:
        try:
            m = re.search(pat, text, re.IGNORECASE)
        except re.error:
            m = re.search(re.escape(pat), text, re.IGNORECASE)
        if m:
            hit = m.group(0).strip()
            if hit and hit.lower() not in {x.lower() for x in matched_phrases}:
                matched_phrases.append(hit)

    if matched_phrases:
        findings.append(_make_finding(
            rule_id="SLIDE-COPY-06",
            category="copy",
            severity="WARNING",
            layer="script",
            location=location,
            message="Nội dung sử dụng cụm từ sáo rỗng AI bị cấm trong contract/style.",
            evidence=", ".join(matched_phrases),
            suggested_fix=f"Loại bỏ hoặc viết lại trực diện các cụm: {', '.join(matched_phrases)}.",
            extra={"observed": matched_phrases[0], "matched_phrases": matched_phrases},
        ))

    max_emoji = int(contract.get("max_emoji_per_slide", 0))
    forbidden_list = {str(x).lower() for x in (style.get("forbidden") or [])}
    if "emoji" in forbidden_list or max_emoji == 0:
        emojis = EMOJI_RE.findall(text)
        if len(emojis) > max_emoji:
            findings.append(_make_finding(
                rule_id="SLIDE-COPY-06",
                category="copy",
                severity="WARNING",
                layer="script",
                location=location,
                message=f"Phát hiện {len(emojis)} emoji (ngưỡng tối đa {max_emoji}).",
                evidence="".join(emojis[:10]),
                suggested_fix="Xóa toàn bộ emoji trang trí; giữ chữ sạch hoặc ký hiệu chuẩn của style.",
                extra={"observed": "".join(emojis[:10]), "emoji_count": len(emojis)},
            ))

    # Leaked local file paths / raw input filenames (e.g. results.csv, source.md, D:\..., .anti-slop/...)
    if not SYNTHETIC_FIXTURE_SOURCE_RE.search(text):
        path_hits: list[str] = []
        for pm in FILE_PATH_SLOP_RE.finditer(text):
            tok = pm.group(0).strip()
            if tok and tok.lower() not in {x.lower() for x in path_hits}:
                path_hits.append(tok)
        if path_hits:
            findings.append(_make_finding(
                rule_id="SLIDE-COPY-06",
                category="copy",
                severity="WARNING",
                layer="script",
                location=location,
                message="Lộ tên file đầu vào hoặc đường dẫn nội bộ trên slide (file-path slop).",
                evidence=", ".join(path_hits),
                suggested_fix=(
                    "Gỡ bỏ tên file/đường dẫn thô khỏi chữ hiển thị và thay bằng tên nguồn/tài liệu tự nhiên "
                    "(vd. '社内評価データ' / 'Kết quả đánh giá PoC'); chỉ giữ tên file gốc trong speaker_notes nếu cần."
                ),
                extra={"observed": path_hits[0], "matched_file_paths": path_hits, "file_path_slop": True},
            ))

    # Meaningless self-referential filler citations (e.g. "※ 会社紹介資料に基づく")
    m_self_ref = SELF_REF_CITATION_RE.search(text)
    if m_self_ref:
        findings.append(_make_finding(
            rule_id="SLIDE-COPY-06",
            category="copy",
            severity="WARNING",
            layer="script",
            location=location,
            message="Chú thích nguồn tự quy chiếu vô nghĩa (filler citation).",
            evidence=m_self_ref.group(0).strip(),
            suggested_fix=(
                "Xóa chú thích tự quy chiếu vô nghĩa khỏi trang mô tả/địa chỉ/cảm ơn; "
                "chỉ giữ nguồn ngoài thật hoặc mốc chốt số liệu (vd. '※2026年12月末時点・自社集計') trên trang KPI/biểu đồ."
            ),
            extra={"observed": m_self_ref.group(0).strip(), "self_ref_citation": True},
        ))

    # Foreign person name (e.g. Vietnamese name after CEO/代表者) missing Katakana reading on Japanese slides
    if style.get("output_language") == "ja" and CJK_RE.search(text):
        found_name_err = False
        for ln in text.splitlines():
            m_name = VI_DIACRITIC_NAME_RE.search(ln)
            if m_name and not KATAKANA_RE.search(ln):
                findings.append(_make_finding(
                    rule_id="SLIDE-COPY-06",
                    category="copy",
                    severity="WARNING",
                    layer="script",
                    location=location,
                    message="Tên người nước ngoài trên slide tiếng Nhật thiếu phiên âm Katakana.",
                    evidence=m_name.group(0).strip(),
                    suggested_fix="Bổ sung phiên âm Katakana cạnh tên người đại diện/nhân sự (vd. 'レ・ヴァン・ホアン（CEO）').",
                    extra={"observed": m_name.group(0).strip(), "missing_katakana_name": True},
                ))
                found_name_err = True
                break
        if not found_name_err:
            vi_words = [m.group(0) for m in VI_DIACRITIC_WORD_RE.finditer(text)]
            if len(vi_words) >= 2:
                findings.append(_make_finding(
                    rule_id="SLIDE-COPY-06",
                    category="copy",
                    severity="WARNING",
                    layer="script",
                    location=location,
                    message="Lẫn tiếng Việt có dấu trên slide tiếng Nhật.",
                    evidence=", ".join(vi_words[:6]),
                    suggested_fix="Chuyển địa chỉ ngoài Nhật Bản sang tiếng Anh không dấu (vd. 'Bac Ha C14 Building, To Huu, Dai Mo, Hanoi') hoặc tiếng Nhật; tên người ghi Katakana.",
                    extra={"observed": ", ".join(vi_words[:6]), "mixed_vi_on_ja_slide": True},
                ))

    return findings


def _has_quantitative_metric(text: str) -> bool:
    """Return True if body text contains quantitative data/metrics requiring citation."""
    if not text or PAGE_NUMBER_RE.match(text):
        return False
    cleaned = NON_METRIC_TOKEN_RE.sub("", DATE_TOKEN_RE.sub("", text))
    # Ignore pure step index badges like "01" / "1." / "Step 1"
    if re.fullmatch(r"\s*(?:step|bước|phase|stage|part|slide|section|appendix|付録)?\s*#?\d{1,2}[.)]?\s*", cleaned, re.IGNORECASE):
        return False
    # Quantitative patterns: number with % / unit, currency, decimals, or label: number
    if re.search(r"\d+(?:\.\d+)?\s*[%％]", cleaned):
        return True
    if re.search(r"(?:[$€£¥₫]\s*\d|\d[\d,.]*\+?\s*(?:cases?|users?|ms|sec|gb|mb|tb|kb|pts?|pp|usd|vnd|jpy|円|万円|億円|万|億|名|人|件|社|台|%|％)(?:\b|(?=\s|$|[、。・)）])))", cleaned, re.IGNORECASE):
        return True
    if re.search(r"(?:score|rate|ratio|latency|recall|precision|f1|roi|cost|revenue|profit|tỷ\s*lệ|điểm|chi\s*phí|doanh\s*thu|割合|率|売上|費用|人数|件数)\s*[:：=]\s*[+-]?\d[\d,.]*", cleaned, re.IGNORECASE):
        return True
    if re.search(r"\b\d+\.\d+\b", cleaned):
        return True
    return False


PLACEHOLDER_CITATION_RE = re.compile(
    r"(?i)(?:\[\s*cần\s+bổ\s+sung|\[要確認|\bunverified\b\]|\bTBD\b\]|\bTODO\b\])"
)


def _slide_has_citation(all_texts: list[str], shape_names: list[str]) -> bool:
    for name, txt in zip(shape_names, all_texts):
        if PLACEHOLDER_CITATION_RE.search(txt):
            continue
        if name.lower() in {"source", "citation"} and txt.strip():
            return True
        if CITATION_RE.search(txt) or JP_FOOTNOTE_SOURCE_RE.search(txt):
            return True
    return False


def _count_density(text: str, style: dict[str, Any]) -> tuple[int, int, str]:
    """Return (observed_count, limit, unit_label) for English/Vietnamese words or Japanese chars."""
    stripped = re.sub(r"\s+", "", text)
    if not stripped:
        return 0, int(style.get("max_words_per_slide", 65)), "words"
    cjk_count = len(CJK_RE.findall(stripped))
    cjk_ratio = cjk_count / max(1, len(stripped))
    if style.get("output_language") == "ja" or cjk_ratio >= 0.35:
        jp_limit = int(style.get("max_chars_jp_body", int(style.get("max_words_per_slide", 120)) * 2.5))
        return len(stripped), jp_limit, "chars"
    return len(text.split()), int(style.get("max_words_per_slide", 65)), "words"


# ---------------------------------------------------------------------------
# PPTX Deep Reader
# ---------------------------------------------------------------------------


def _iter_shapes_recursive(shapes):
    for shape in shapes:
        yield shape
        if getattr(shape, "shape_type", None) == 6:  # MSO_SHAPE_TYPE.GROUP
            try:
                yield from _iter_shapes_recursive(shape.shapes)
            except Exception:
                pass


def _is_chrome_shape(shape, slide_h_in: float, text: str) -> bool:
    sname = (getattr(shape, "name", "") or "").strip().lower()
    if sname in CHROME_SHAPE_NAMES or any(
        sname.startswith(prefix) for prefix in ("header", "footer", "source", "citation", "page", "logo", "breadcrumb", "section", "title", "divider")
    ):
        return True
    top_in = (getattr(shape, "top", 0) or 0) / EMU_PER_INCH
    height_in = (getattr(shape, "height", 0) or 0) / EMU_PER_INCH
    # Top header/title band (short single/double-line header box)
    if top_in <= 1.05 and height_in <= 0.72 and not getattr(shape, "has_table", False):
        return True
    # Footer band near bottom
    if top_in >= slide_h_in - 0.95 and height_in <= 0.85:
        if CITATION_RE.search(text) or PAGE_NUMBER_RE.match(text) or "©" in text or "※" in text:
            return True
    return False


def _extract_grad_colors(grad_el) -> list[str]:
    colors: list[str] = []
    for elem in grad_el.iter():
        tag = elem.tag.split("}")[-1]
        if tag == "srgbClr" and elem.get("val"):
            colors.append(f"#{elem.get('val').upper()}")
        elif tag == "schemeClr" and elem.get("val"):
            colors.append(f"scheme:{elem.get('val')}")
    return colors


def _get_run_font_pt(run, paragraph) -> float | None:
    if run.font.size is not None:
        return round(float(run.font.size.pt), 2)
    rPr = run._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
    if rPr is not None and rPr.get("sz"):
        try:
            return round(int(rPr.get("sz")) / 100.0, 2)
        except ValueError:
            pass
    if paragraph.font.size is not None:
        return round(float(paragraph.font.size.pt), 2)
    pPr = paragraph._p.find("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
    if pPr is not None:
        defRPr = pPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}defRPr")
        if defRPr is not None and defRPr.get("sz"):
            try:
                return round(int(defRPr.get("sz")) / 100.0, 2)
            except ValueError:
                pass
    return None


def check_pptx(
    pptx_path: Path,
    style: dict[str, Any],
    contract: dict[str, Any],
    evidence_facts: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    slide_w_in = prs.slide_width / EMU_PER_INCH
    slide_h_in = prs.slide_height / EMU_PER_INCH

    min_font_pt = float(style.get("min_font_pt", 14))
    forbidden = {str(x).lower() for x in (style.get("forbidden") or [])}
    ban_gradient = "gradient" in forbidden or bool(contract.get("ban_purple_gradients", True))
    ban_glow = "glow" in forbidden
    ban_raw_latex = "raw_latex" in forbidden or bool(contract.get("ban_raw_latex", True))
    require_citation = bool(style.get("require_citation", True))
    hide_cite_cover = bool((style.get("layout_defaults") or {}).get("hide_citation_on_cover", False))

    findings: list[dict[str, Any]] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        # 0. Check slide background for forbidden <a:gradFill>
        bg_el = slide._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
        if ban_gradient and bg_el is not None:
            bg_grad = bg_el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
            if bg_grad is not None:
                cols = _extract_grad_colors(bg_grad)
                col_desc = f" ({' -> '.join(cols)})" if cols else ""
                findings.append(_make_finding(
                    rule_id="SLIDE-VIS-03",
                    category="visual",
                    severity="WARNING",
                    layer="script",
                    location=f"slide {s_idx} / background",
                    message="Nền slide dùng gradient bị cấm.",
                    evidence=f"Slide background chứa a:gradFill{col_desc}.",
                    suggested_fix="Thay nền gradient bằng màu nền phẳng từ palette của style.",
                ))

        slide_all_texts: list[str] = []
        slide_shape_names: list[str] = []
        body_shape_entries: list[tuple[str, str]] = []
        body_text_boxes: list[tuple[str, float, float, float, float, str]] = []
        container_boxes: list[tuple[str, float, float, float, float, str]] = []
        slide_has_data = False
        slide_has_table_or_chart = False
        first_data_shape_name: str | None = None

        for shape in _iter_shapes_recursive(slide.shapes):
            sname = (getattr(shape, "name", "") or "shape").strip()
            loc = f"slide {s_idx} / {sname}"

            # --- SLIDE-VIS-03: gradient & glow on shape ---
            if ban_gradient:
                grad_el = shape._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
                if grad_el is not None:
                    cols = _extract_grad_colors(grad_el)
                    col_desc = f", chuyển từ {' sang '.join(cols)}" if cols else ""
                    findings.append(_make_finding(
                        rule_id="SLIDE-VIS-03",
                        category="visual",
                        severity="WARNING",
                        layer="script",
                        location=loc,
                        message="Shape dùng gradient bị cấm.",
                        evidence=f"Shape chứa a:gradFill{col_desc}.",
                        suggested_fix="Chuyển fill của shape sang màu phẳng (solidFill) thuộc palette của style.",
                        extra={"gradient_colors": cols},
                    ))
            if ban_glow:
                glow_el = shape._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}glow")
                if glow_el is not None:
                    findings.append(_make_finding(
                        rule_id="SLIDE-VIS-03",
                        category="visual",
                        severity="WARNING",
                        layer="script",
                        location=loc,
                        message="Shape dùng hiệu ứng glow bị cấm.",
                        evidence="Shape chứa a:glow trong effectLst.",
                        suggested_fix="Xóa hiệu ứng a:glow khỏi shape.",
                    ))

            # --- SLIDE-OVER-08: canvas boundary overflow ---
            if shape.left is not None and shape.width is not None and shape.top is not None and shape.height is not None:
                left_in = shape.left / EMU_PER_INCH
                top_in = shape.top / EMU_PER_INCH
                right_in = (shape.left + shape.width) / EMU_PER_INCH
                bottom_in = (shape.top + shape.height) / EMU_PER_INCH
                overflow_reasons: list[str] = []
                if left_in < -OVERFLOW_TOL_IN:
                    overflow_reasons.append(f"cạnh trái {left_in:.2f} in < 0")
                if top_in < -OVERFLOW_TOL_IN:
                    overflow_reasons.append(f"cạnh trên {top_in:.2f} in < 0")
                if right_in > slide_w_in + OVERFLOW_TOL_IN:
                    overflow_reasons.append(f"cạnh phải {right_in:.2f} in > {slide_w_in:.3f} in")
                if bottom_in > slide_h_in + OVERFLOW_TOL_IN:
                    overflow_reasons.append(f"cạnh dưới {bottom_in:.2f} in > {slide_h_in:.3f} in")
                if overflow_reasons:
                    findings.append(_make_finding(
                        rule_id="SLIDE-OVER-08",
                        category="layout",
                        severity="WARNING",
                        layer="script",
                        location=loc,
                        message="Shape vượt ra ngoài mép slide.",
                        evidence=(
                            f"Shape tại x={left_in:.2f} in, y={top_in:.2f} in, "
                            f"rộng {shape.width / EMU_PER_INCH:.2f} in, cao {shape.height / EMU_PER_INCH:.2f} in "
                            f"({'; '.join(overflow_reasons)})."
                        ),
                        suggested_fix="Dịch chuyển hoặc thu gọn kích thước shape vào trong vùng lề an toàn của slide.",
                        extra={
                            "observed_right_in": round(right_in, 2),
                            "observed_bottom_in": round(bottom_in, 2),
                            "slide_width_in": round(slide_w_in, 3),
                            "slide_height_in": round(slide_h_in, 3),
                        },
                    ))

            # --- Collect text frames (textbox & table cells) ---
            text_frames = []
            shape_text_parts: list[str] = []
            if shape.has_text_frame:
                text_frames.append(shape.text_frame)
                if shape.text_frame.text.strip():
                    shape_text_parts.append(shape.text_frame.text.strip())
            if shape.has_table:
                for row in shape.table.rows:
                    row_cells: list[str] = []
                    for cell in row.cells:
                        text_frames.append(cell.text_frame)
                        ct = cell.text_frame.text.strip()
                        if ct:
                            row_cells.append(ct)
                    if row_cells:
                        shape_text_parts.append(" ".join(row_cells))
            if shape.has_chart:
                slide_has_data = True
                slide_has_table_or_chart = True
                first_data_shape_name = first_data_shape_name or sname

            shape_text = "\n".join(shape_text_parts).strip()
            if shape_text:
                slide_all_texts.append(shape_text)
                slide_shape_names.append(sname)

            is_chrome = _is_chrome_shape(shape, slide_h_in, shape_text)
            if shape.left is not None and shape.width is not None and shape.top is not None and shape.height is not None:
                l_in = shape.left / EMU_PER_INCH
                t_in = shape.top / EMU_PER_INCH
                w_in_sh = shape.width / EMU_PER_INCH
                h_in_sh = shape.height / EMU_PER_INCH
                if (
                    getattr(shape, "shape_type", None) == 1
                    and w_in_sh >= 2.2
                    and h_in_sh >= 1.2
                    and not (w_in_sh >= slide_w_in * 0.92 and h_in_sh >= slide_h_in * 0.92)
                ):
                    container_boxes.append((sname, l_in, t_in, l_in + w_in_sh, t_in + h_in_sh, shape_text))
                if shape_text and not is_chrome and not shape.has_table and getattr(shape, "shape_type", None) == 17:
                    body_text_boxes.append((sname, l_in, t_in, l_in + w_in_sh, t_in + h_in_sh, shape_text))

            if shape_text and not is_chrome:
                body_shape_entries.append((sname, shape_text))
                if shape.has_table and _has_quantitative_metric(shape_text):
                    slide_has_data = True
                    slide_has_table_or_chart = True
                    first_data_shape_name = first_data_shape_name or sname
                elif _has_quantitative_metric(shape_text):
                    slide_has_data = True
                    first_data_shape_name = first_data_shape_name or sname

            # --- SLIDE-FONT-04: minimum font size ---
            min_seen_pt: float | None = None
            sample_tiny_text = ""
            for tf in text_frames:
                for para in tf.paragraphs:
                    for run in para.runs:
                        if not run.text or not run.text.strip():
                            continue
                        pt = _get_run_font_pt(run, para)
                        if pt is not None and pt < min_font_pt - 1e-6:
                            if min_seen_pt is None or pt < min_seen_pt:
                                min_seen_pt = pt
                                sample_tiny_text = run.text.strip()[:60]
            if min_seen_pt is not None:
                findings.append(_make_finding(
                    rule_id="SLIDE-FONT-04",
                    category="typography",
                    severity="WARNING",
                    layer="script",
                    location=loc,
                    message=f"Cỡ chữ nhỏ hơn ngưỡng tối thiểu của style ({min_font_pt:g} pt).",
                    evidence=f"Cỡ chữ {min_seen_pt:g} pt < {min_font_pt:g} pt tại '{sample_tiny_text}'.",
                    suggested_fix=f"Nâng cỡ chữ tối thiểu lên {min_font_pt:g} pt.",
                    extra={
                        "observed": int(min_seen_pt) if min_seen_pt.is_integer() else min_seen_pt,
                        "expected_min": int(min_font_pt) if min_font_pt.is_integer() else min_font_pt,
                    },
                ))

            # --- SLIDE-MATH-02: raw LaTeX ---
            if ban_raw_latex and shape_text:
                raw_math = _find_raw_latex(shape_text)
                if raw_math:
                    findings.append(_make_finding(
                        rule_id="SLIDE-MATH-02",
                        category="fact",
                        severity="CRITICAL",
                        layer="hard_gate",
                        location=loc,
                        message="Công thức LaTeX thô hiển thị dưới dạng chữ.",
                        evidence=f"Chuỗi {raw_math} xuất hiện nguyên văn.",
                        suggested_fix="Render công thức sang PNG 300 DPI trong suốt (hoặc OMML) và thay thế chữ LaTeX thô.",
                        penalty=100,
                        extra={"observed": raw_math},
                    ))

            # --- SLIDE-COPY-06: banned phrases & emoji ---
            if shape_text:
                findings.extend(_check_banned_copy(shape_text, contract, style, loc))

            # --- SLIDE-FACT-01: evidence mismatch ---
            if evidence_facts and shape_text and not is_chrome:
                findings.extend(_check_evidence_mismatch(shape_text, evidence_facts, loc))

        # --- SLIDE-WORD-05: slide body density ---
        if body_shape_entries:
            combined_body = " ".join(txt for _, txt in body_shape_entries)
            observed_density, limit_density, unit_lbl = _count_density(combined_body, style)
            if observed_density > limit_density:
                # Point to the heaviest body shape
                heaviest_name, heaviest_text = max(
                    body_shape_entries,
                    key=lambda item: _count_density(item[1], style)[0],
                )
                heaviest_count, _, _ = _count_density(heaviest_text, style)
                findings.append(_make_finding(
                    rule_id="SLIDE-WORD-05",
                    category="density",
                    severity="WARNING",
                    layer="script",
                    location=f"slide {s_idx} / {heaviest_name}",
                    message=f"Mật độ chữ vùng nội dung vượt giới hạn của style ({limit_density} {unit_lbl}).",
                    evidence=(
                        f"Tổng vùng nội dung: {observed_density} {unit_lbl} "
                        f"(shape '{heaviest_name}': {heaviest_count} {unit_lbl}; giới hạn: {limit_density} {unit_lbl})."
                    ),
                    suggested_fix=f"Rút gọn nội dung xuống <= {limit_density} {unit_lbl} và chuyển chi tiết sang speaker_notes.",
                    extra={
                        "observed_body_words": heaviest_count if unit_lbl == "words" else observed_density,
                        "total_body_density": observed_density,
                        "expected_max": limit_density,
                        "density_unit": unit_lbl,
                    },
                ))

        # --- SLIDE-VIS-03: giant empty boxes & empty 2x2 matrix quadrants ---
        check_empty_boxes = bool(forbidden & {"full_height_empty_box", "gray_box_bullet_soup"})
        if check_empty_boxes and container_boxes:
            for cname, cl, ct, cr, cb, ctxt in container_boxes:
                cw, ch = cr - cl, cb - ct
                if cw >= 3.6 and ch >= 3.6:
                    inner_texts = [ctxt] if ctxt else []
                    for _, bl, bt, br, bb, btxt in body_text_boxes:
                        cx_mid = (bl + br) / 2.0
                        cy_mid = (bt + bb) / 2.0
                        if cl - 0.05 <= cx_mid <= cr + 0.05 and ct - 0.05 <= cy_mid <= cb + 0.05:
                            inner_texts.append(btxt)
                    joined_inner = "\n".join(t for t in inner_texts if t.strip())
                    non_empty_lines = [ln for ln in joined_inner.splitlines() if ln.strip()]
                    if 1 <= len(non_empty_lines) <= 3 and len(joined_inner) <= 130:
                        findings.append(_make_finding(
                            rule_id="SLIDE-VIS-03",
                            category="visual",
                            severity="WARNING",
                            layer="script",
                            location=f"slide {s_idx} / {cname}",
                            message="Hộp khung quá lớn so với lượng chữ bên trong (full-height empty box).",
                            evidence=f"Khung {cw:.2f}×{ch:.2f} in nhưng chỉ chứa {len(non_empty_lines)} dòng ({len(joined_inner)} ký tự).",
                            suggested_fix="Bỏ hộp bọc (dùng bố cục mở phân tách bằng khoảng thở/đường kẻ mảnh) hoặc co chiều cao khung vừa khít nội dung.",
                        ))

        if len(container_boxes) >= 4:
            quad_candidates = [b for b in container_boxes if 2.8 <= (b[3] - b[1]) <= 6.2 and 1.3 <= (b[4] - b[2]) <= 3.2]
            if len(quad_candidates) == 4:
                ws = [b[3] - b[1] for b in quad_candidates]
                hs = [b[4] - b[2] for b in quad_candidates]
                if (max(ws) - min(ws)) <= 0.35 and (max(hs) - min(hs)) <= 0.35:
                    empty_quads = []
                    for cname, cl, ct, cr, cb, ctxt in quad_candidates:
                        has_any_txt = bool(ctxt.strip())
                        if not has_any_txt:
                            for _, bl, bt, br, bb, btxt in body_text_boxes:
                                if btxt.strip() and cl - 0.05 <= (bl + br) / 2.0 <= cr + 0.05 and ct - 0.05 <= (bt + bb) / 2.0 <= cb + 0.05:
                                    has_any_txt = True
                                    break
                        if not has_any_txt:
                            empty_quads.append(cname)
                    if empty_quads:
                        findings.append(_make_finding(
                            rule_id="SLIDE-VIS-03",
                            category="visual",
                            severity="WARNING",
                            layer="script",
                            location=f"slide {s_idx} / {empty_quads[0]}",
                            message=f"Ma trận 2×2 có {len(empty_quads)} ô bị bỏ trống hoàn toàn.",
                            evidence=f"Phát hiện 4 ô ma trận bằng nhau nhưng {len(empty_quads)} ô không có nội dung ({', '.join(empty_quads)}).",
                            suggested_fix="Chuyển sang bảng so sánh native (◎/○/△/×) nếu chỉ có 2–3 phương án, hoặc bổ sung dữ liệu thật cho đủ 4 góc.",
                        ))

        # --- SLIDE-OVER-08: blank body detector (non-cover, non-closing, non-divider content slide with 0 body content) ---
        is_closing_or_toc = any(CLOSING_OR_TOC_TITLE_RE.search(t) for t in slide_all_texts[:2]) and not slide_has_table_or_chart
        is_divider_like = (
            len(slide_all_texts) <= 4
            and any(re.fullmatch(r"\s*(?:0?\d|APPENDIX|参考資料|付録)\s*", t.strip(), re.IGNORECASE) for t in slide_all_texts)
        )
        has_any_picture = any(getattr(sh, "shape_type", None) == 13 for sh in _iter_shapes_recursive(slide.shapes))
        if s_idx > 1 and not is_closing_or_toc and not is_divider_like and not slide_has_table_or_chart and not has_any_picture:
            # Check if body has effectively no real content (empty or only 2 default column headers with 0 text underneath)
            meaningful_body = [txt for _, txt in body_shape_entries if len(txt.strip()) >= 8]
            if not body_shape_entries or (len(body_shape_entries) <= 2 and not meaningful_body):
                findings.append(_make_finding(
                    rule_id="SLIDE-OVER-08",
                    category="layout",
                    severity="WARNING",
                    layer="script",
                    location=f"slide {s_idx}",
                    message="Slide nội dung bị trống phần thân (blank body — dữ liệu không được render).",
                    evidence=f"Chỉ tìm thấy {len(body_shape_entries)} khối chữ ngắn trong vùng body, không có bảng/biểu đồ/ảnh.",
                    suggested_fix="Kiểm tra lại schema slide_spec.json (table/chart/columns/bullets) và render lại slide để đảm bảo nội dung hiển thị đầy đủ.",
                ))

        # --- SLIDE-CITE-07: missing source citation ---
        is_cover_skip = s_idx == 1 and hide_cite_cover and not slide_has_table_or_chart
        if require_citation and slide_has_data and not is_cover_skip and not is_closing_or_toc:
            if not _slide_has_citation(slide_all_texts, slide_shape_names):
                cite_loc = f"slide {s_idx} / {first_data_shape_name}" if first_data_shape_name else f"slide {s_idx}"
                findings.append(_make_finding(
                    rule_id="SLIDE-CITE-07",
                    category="citation",
                    severity="WARNING",
                    layer="script",
                    location=cite_loc,
                    message="Slide có số liệu/bảng/biểu đồ nhưng thiếu dòng trích dẫn nguồn.",
                    evidence="Không tìm thấy dòng 'Nguồn:', 'Source:' hoặc '出典：' trên slide.",
                    suggested_fix="Thêm dòng nguồn trích dẫn rõ ràng ở chân slide (không tự bịa nguồn).",
                ))

    return findings


# ---------------------------------------------------------------------------
# HTML Basic Reader
# ---------------------------------------------------------------------------


class _SlideHTMLParser(HTMLParser):
    """Lightweight HTML parser that extracts per-slide text, inline styles, and <style> CSS."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.styles_css: list[str] = []
        self.slides: list[dict[str, Any]] = []
        self._in_style = False
        self._in_script = False
        self._slide_depth = 0
        self._skip_depth = 0
        self._current_slide: dict[str, Any] | None = None
        self._tag_stack: list[tuple[str, str, str]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        cls = attr_map.get("class", "")
        cls_tokens = set(cls.split())
        style_attr = attr_map.get("style", "")

        if tag == "style":
            self._in_style = True
            return
        if tag == "script":
            self._in_script = True
            return

        if self._slide_depth == 0 and ("slide-wrap" in cls_tokens or "slide" in cls_tokens):
            self._current_slide = {
                "texts": [],
                "body_texts": [],
                "inline_styles": [],
                "has_table_or_chart": False,
            }
            self.slides.append(self._current_slide)
            self._slide_depth = 1
        elif self._slide_depth > 0:
            self._slide_depth += 1

        if self._slide_depth > 0 and self._current_slide is not None:
            if "notes-box" in cls_tokens or "toolbar" in cls_tokens:
                self._skip_depth += 1
            elif self._skip_depth > 0:
                self._skip_depth += 1
            else:
                if style_attr:
                    self._current_slide["inline_styles"].append((tag, cls, style_attr))
                if tag in {"table", "svg"} or "native-chart" in cls_tokens:
                    self._current_slide["has_table_or_chart"] = True
                self._tag_stack.append((tag, cls, attr_map.get("id", "")))

    def handle_endtag(self, tag: str) -> None:
        if tag == "style":
            self._in_style = False
            return
        if tag == "script":
            self._in_script = False
            return
        if self._slide_depth > 0:
            if self._skip_depth > 0:
                self._skip_depth -= 1
            elif self._tag_stack:
                self._tag_stack.pop()
            self._slide_depth -= 1
            if self._slide_depth == 0:
                self._current_slide = None

    def handle_data(self, data: str) -> None:
        if self._in_style:
            self.styles_css.append(data)
            return
        if self._in_script or self._skip_depth > 0:
            return
        text = data.strip()
        if not text:
            return
        if self._current_slide is None:
            return
        self._current_slide["texts"].append(text)
        # Treat headings/footers/kickers as chrome for body word count
        is_chrome = any(
            t in {"h1", "h2"} or any(c in cls.split() for c in ("slide-footer", "kicker", "slide-title"))
            for t, cls, _ in self._tag_stack
        )
        if not is_chrome:
            self._current_slide["body_texts"].append(text)


def check_html(
    html_path: Path,
    style: dict[str, Any],
    contract: dict[str, Any],
    evidence_facts: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    raw_html = html_path.read_text(encoding="utf-8", errors="ignore")
    parser = _SlideHTMLParser()
    parser.feed(raw_html)

    min_font_pt = float(style.get("min_font_pt", 14))
    forbidden = {str(x).lower() for x in (style.get("forbidden") or [])}
    ban_gradient = "gradient" in forbidden or bool(contract.get("ban_purple_gradients", True))
    ban_raw_latex = "raw_latex" in forbidden or bool(contract.get("ban_raw_latex", True))
    require_citation = bool(style.get("require_citation", True))

    findings: list[dict[str, Any]] = []

    # Check global <style> blocks for forbidden CSS gradients
    if ban_gradient:
        css_blob = "\n".join(parser.styles_css)
        m_grad = CSS_GRADIENT_RE.search(css_blob)
        if m_grad:
            findings.append(_make_finding(
                rule_id="SLIDE-VIS-03",
                category="visual",
                severity="WARNING",
                layer="script",
                location="html / stylesheet",
                message="Stylesheet HTML sử dụng CSS gradient bị cấm.",
                evidence=m_grad.group(0),
                suggested_fix="Thay CSS gradient bằng màu nền phẳng từ palette của style.",
            ))

    slides = parser.slides or [{
        "texts": [re.sub(r"<[^>]+>", " ", raw_html)],
        "body_texts": [re.sub(r"<[^>]+>", " ", raw_html)],
        "inline_styles": [],
        "has_table_or_chart": "<table" in raw_html.lower() or "<svg" in raw_html.lower(),
    }]

    for s_idx, sl in enumerate(slides, start=1):
        loc = f"slide {s_idx}"
        joined = "\n".join(sl["texts"]).strip()
        body_joined = "\n".join(sl["body_texts"]).strip()

        # SLIDE-VIS-03 & SLIDE-FONT-04 & SLIDE-OVER-08 from inline styles
        for tag, cls, st in sl["inline_styles"]:
            if ban_gradient and CSS_GRADIENT_RE.search(st):
                findings.append(_make_finding(
                    rule_id="SLIDE-VIS-03",
                    category="visual",
                    severity="WARNING",
                    layer="script",
                    location=f"{loc} / {tag}",
                    message="Phần tử HTML dùng inline CSS gradient bị cấm.",
                    evidence=st[:100],
                    suggested_fix="Thay inline gradient bằng màu phẳng từ palette.",
                ))
            for fm in CSS_FONT_SIZE_RE.finditer(st):
                val = float(fm.group(1))
                unit = fm.group(2).lower()
                pt = val if unit == "pt" else round(val * 0.75, 2)
                if pt < min_font_pt - 1e-6:
                    findings.append(_make_finding(
                        rule_id="SLIDE-FONT-04",
                        category="typography",
                        severity="WARNING",
                        layer="script",
                        location=f"{loc} / {tag}",
                        message=f"Cỡ chữ HTML ({pt:g} pt) nhỏ hơn ngưỡng tối thiểu ({min_font_pt:g} pt).",
                        evidence=fm.group(0),
                        suggested_fix=f"Nâng font-size tối thiểu lên {min_font_pt:g} pt.",
                    ))
                    break
            m_w = re.search(r"width\s*:\s*([0-9]+(?:\.[0-9]+)?)%", st, re.IGNORECASE)
            if m_w and float(m_w.group(1)) > 102.0:
                findings.append(_make_finding(
                    rule_id="SLIDE-OVER-08",
                    category="layout",
                    severity="WARNING",
                    layer="script",
                    location=f"{loc} / {tag}",
                    message="Phần tử HTML có độ rộng vượt quá khung slide (> 100%).",
                    evidence=m_w.group(0),
                    suggested_fix="Giới hạn width <= 100% trong khung 16:9.",
                ))

        # SLIDE-MATH-02
        if ban_raw_latex and joined:
            raw_math = _find_raw_latex(joined)
            if raw_math:
                findings.append(_make_finding(
                    rule_id="SLIDE-MATH-02",
                    category="fact",
                    severity="CRITICAL",
                    layer="hard_gate",
                    location=loc,
                    message="Công thức LaTeX thô xuất hiện trong HTML preview.",
                    evidence=raw_math,
                    suggested_fix="Render công thức sang ảnh PNG/SVG trước khi nhúng HTML.",
                    penalty=100,
                ))

        # SLIDE-FACT-01
        if evidence_facts and body_joined:
            findings.extend(_check_evidence_mismatch(body_joined, evidence_facts, loc))

        # SLIDE-COPY-06
        if joined:
            findings.extend(_check_banned_copy(joined, contract, style, loc))

        # SLIDE-WORD-05
        if body_joined:
            obs, lim, unit_lbl = _count_density(body_joined, style)
            if obs > lim:
                findings.append(_make_finding(
                    rule_id="SLIDE-WORD-05",
                    category="density",
                    severity="WARNING",
                    layer="script",
                    location=loc,
                    message=f"Mật độ chữ trên slide HTML vượt giới hạn ({obs} > {lim} {unit_lbl}).",
                    evidence=f"{obs} {unit_lbl} > {lim} {unit_lbl}",
                    suggested_fix=f"Rút gọn nội dung xuống <= {lim} {unit_lbl}.",
                ))

        # SLIDE-CITE-07
        has_data = bool(sl["has_table_or_chart"]) or _has_quantitative_metric(body_joined)
        if require_citation and has_data and not (CITATION_RE.search(joined) or JP_FOOTNOTE_SOURCE_RE.search(joined)):
            findings.append(_make_finding(
                rule_id="SLIDE-CITE-07",
                category="citation",
                severity="WARNING",
                layer="script",
                location=loc,
                message="Slide HTML có số liệu/bảng/biểu đồ nhưng thiếu nguồn trích dẫn.",
                evidence="Không thấy 'Nguồn:', 'Source:' hoặc '出典：'.",
                suggested_fix="Thêm nguồn trích dẫn rõ ràng ở footer slide.",
            ))

    return findings


# ---------------------------------------------------------------------------
# Public API & CLI
# ---------------------------------------------------------------------------


def check_slide_deck(
    target_path: str | Path,
    style_id: str | None = None,
    evidence_path: str | Path | None = None,
    mode: str = "FIX",
) -> dict[str, Any]:
    """Run slide slop checks on a .pptx or .html file and return findings + Slop Score."""
    target = Path(target_path)
    if not target.exists():
        raise FileNotFoundError(f"Target slide file not found: {target}")

    resolved_style, style = load_style(style_id)
    contract = load_contract()
    evidence_facts = load_evidence(evidence_path)

    ext = target.suffix.lower()
    if ext == ".pptx":
        findings = check_pptx(target, style, contract, evidence_facts)
    elif ext in {".html", ".htm"}:
        findings = check_html(target, style, contract, evidence_facts)
    else:
        raise ValueError(f"Unsupported file extension '{ext}'. Expected .pptx or .html.")

    try:
        rel_target = target.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        rel_target = str(target)

    score = compute_score(findings, target_file=target)
    report: dict[str, Any] = {
        "skill": "slide-slop",
        "style_id": resolved_style,
        "mode": mode if mode in {"GUARD", "FIX"} else "FIX",
        "target": rel_target,
        "findings": findings,
        "score": score,
    }
    return report


def validate_against_schema(report: dict[str, Any]) -> None:
    if not SCHEMA_PATH.exists():
        return
    try:
        import jsonschema
    except ImportError:
        return
    schema = json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))
    jsonschema.validate(instance=report, schema=schema)


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(
        description="Check slide decks (.pptx deep + .html basic) and emit slop_findings.json."
    )
    parser.add_argument("positional_target", nargs="?", default="", help="Path to target .pptx or .html file.")
    parser.add_argument("--target", default="", help="Path to target .pptx or .html file.")
    parser.add_argument("--style", "--style-id", dest="style_id", default="", help="Style ID (default: routing_plan or standard-clean).")
    parser.add_argument("--evidence", default="", help="Path to evidence CSV/JSON/YAML file or directory.")
    parser.add_argument("--mode", choices=["GUARD", "FIX"], default="FIX", help="Audit mode (default: FIX).")
    parser.add_argument("--out", "--findings-out", dest="out", default=".anti-slop/slop_findings.json", help="Output path for slop_findings.json.")
    parser.add_argument("--no-write", action="store_true", help="Do not write output JSON file.")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if hard gate fails or verdict is BLOCKED.")
    args = parser.parse_args()

    target_str = args.target or args.positional_target
    if not target_str:
        parser.error("Provide a target .pptx or .html file via --target or positional argument.")

    report = check_slide_deck(
        target_path=target_str,
        style_id=args.style_id or None,
        evidence_path=args.evidence or None,
        mode=args.mode,
    )
    validate_against_schema(report)

    if not args.no_write:
        out_path = Path(args.out)
        if not out_path.is_absolute():
            out_path = ROOT / out_path
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    summary = {
        "skill": report["skill"],
        "style_id": report["style_id"],
        "mode": report["mode"],
        "target": report["target"],
        "findings_count": len(report["findings"]),
        "rules_triggered": sorted({f["rule_id"] for f in report["findings"]}),
        "score": report["score"],
        "findings_out": None if args.no_write else str(args.out),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))

    if args.strict and (report["score"]["hard_gate_failed"] or report["score"]["verdict"] == "BLOCKED"):
        sys.exit(1)


if __name__ == "__main__":
    main()
