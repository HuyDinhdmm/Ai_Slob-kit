"""Diagram Planner & Complexity Gate for slide-slop.

Implements the rules in:
- skills/slide-slop/references/diagram_chart_rules.yaml
- skills/slide-slop/references/anti_fabrication_rules.yaml
- skills/slide-slop/references/clarification_protocol.md

Responsibilities:
1. Score input complexity across 7 signals (numbers, steps, categories, milestones,
   cycle, matrix, dense_text) against min_score=45.
2. Decide whether a high-complexity input is suitable for a diagram/chart on a slide,
   infer the best visual type, and produce a grounded `diagram_draft`.
3. Cross-check every numeric fact against `evidence_dir` (CSV/JSON/MD/YAML) and flag
   conflicts instead of silently picking one value.
4. Emit `.anti-slop/diagram_plan.json` and `.anti-slop/clarifications.json`.
5. Optionally inject the approved diagram slide into a `slide_spec.json`.

Usage:
    python skills/slide-slop/scripts/diagram_planner.py \
        --input path/to/input.md \
        --evidence path/to/evidence_dir \
        --out-plan .anti-slop/diagram_plan.json \
        --out-clarifications .anti-slop/clarifications.json

    # Explicit chart request when input is qualitative
    python skills/slide-slop/scripts/diagram_planner.py \
        --input brief.md --requested-visual bar --want-chart
"""

from __future__ import annotations

import argparse
import copy
import csv
import json
import math
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))
import mermaid_adapter as ma  # noqa: E402

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
RULES_PATH = SKILL_DIR / "references" / "diagram_chart_rules.yaml"
AF_RULES_PATH = SKILL_DIR / "references" / "anti_fabrication_rules.yaml"
DEFAULT_PLAN_PATH = ROOT / ".anti-slop" / "diagram_plan.json"
DEFAULT_CLARIFICATIONS_PATH = ROOT / ".anti-slop" / "clarifications.json"

UNIT_REGEX_PART = (
    r"%|％|phần\s+trăm|percent|"
    r"triệu\s*(?:VND|VNĐ|USD|EUR|đ|đồng|JPY|Yên|người|khách)?|"
    r"tỷ\s*(?:VND|VNĐ|USD|EUR|đ|đồng|JPY|Yên)|"
    r"tỷ|"
    r"nghìn\s*(?:VND|VNĐ|USD|EUR|đ|đồng)?|"
    r"VND|VNĐ|USD|EUR|JPY|đồng|đ|円|"
    r"trillion|billion|million|"
    r"người|khách\s+hàng|khách|users?|customers?|dự\s+án|projects?|lượt|"
    r"GW|MW|kW|TB|GB|ms|giờ|ngày|tháng|năm"
)

NUM_UNIT_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?P<num>[+-]?\d{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|[+-]?\d+(?:[.,]\d+)?)"
    r"(?:\s*(?P<unit>" + UNIT_REGEX_PART + r"))?",
    re.IGNORECASE,
)

YEAR_RE = re.compile(r"\b((?:19|20)\d{2})\b")
ARROW_SPLIT_RE = re.compile(r"\s*(?:->|→|=>|➔|➜|⟶)\s*")
STEP_PREFIX_RE = re.compile(
    r"^\s*(?:[-*•]\s*)?(?:(?:Bước|Step|Giai\s*đoạn|Phase|Tầng|Layer|Stage|GĐ)\s*\d+[A-Za-z]?\s*[:.)\-–—]?\s*|\d+[.)]\s+)(.+)$",
    re.IGNORECASE,
)
BULLET_RE = re.compile(r"^\s*[-*•]\s+(.+)$")
HEADING_RE = re.compile(r"^\s*(#{1,6})\s+(.+?)\s*$")
TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$")

ORDER_CUE_RE = re.compile(
    r"(?:\b(?:bước|step|giai\s*đoạn|phase|tầng|layer|stage|quy\s*trình|pipeline|flow|"
    r"sau\s*đó|tiếp\s*theo|đầu\s*tiên|trước\s*tiên|trước|sau|cuối\s*cùng|first|then|next|finally)\b|"
    r"^\s*\d+[.)]\s+|->|→|=>)",
    re.IGNORECASE | re.MULTILINE,
)
CYCLE_CUE_RE = re.compile(
    r"(?:flywheel|vòng\s*lặp|vòng\s*tuần\s*hoàn|vòng\s*tăng\s*trưởng|feedback\s*loop|"
    r"\bcycle\b|chu\s*trình|tăng\s*tốc\s*vòng|tái\s*đầu\s*tư|quay\s*lại|reinforc|\bloop\b)",
    re.IGNORECASE,
)
FUNNEL_CUE_RE = re.compile(
    r"(?:funnel|phễu|\bTAM\b|\bSAM\b|\bSOM\b|thu\s*hẹp|conversion|chuyển\s*đổi|"
    r"tỷ\s*lệ\s*chuyển|impression|lead\b|opportunit|win\s*rate)",
    re.IGNORECASE,
)
MATRIX_CUE_RE = re.compile(
    r"(?:ma\s*trận|matrix|2\s*[x×]\s*2|trục\s*x|trục\s*y|x[\s\-_]*axis|y[\s\-_]*axis|quadrant|góc\s*phần\s*tư)",
    re.IGNORECASE,
)
PILLAR_CUE_RE = re.compile(
    r"(?:trụ\s*cột|pillars?|năng\s*lực\s*cốt\s*lõi|năng\s*lực|capabilit|nền\s*tảng\s*(?:chính|gồm)|platforms?)",
    re.IGNORECASE,
)
RELATION_CUE_RE = re.compile(
    r"(?:tăng|giảm|so\s*với|dẫn\s*đến|chiếm|từ\s+.*?\s+(?:lên|xuống)|->|→|\bvs\b|hơn|kém|còn|=>|nhân\s*với|chia)",
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Basic text / number helpers
# ---------------------------------------------------------------------------

def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _load_yaml(path: Path) -> dict[str, Any]:
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def _norm_text(s: str) -> str:
    s = unicodedata.normalize("NFKC", str(s or ""))
    s = s.replace("**", "").replace("__", "").replace("`", "")
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def _strip_accents(s: str) -> str:
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return re.sub(r"\s+", " ", s).strip().lower()


def _clean_label(s: str) -> str:
    s = str(s or "").replace("**", "").replace("__", "").replace("`", "")
    s = re.sub(r"^\s*(?:[-*•]+|\d+[.)])\s*", "", s)
    s = re.sub(r"\s+", " ", s).strip(" :;,-–—：:•|")
    return s.strip()


def _parse_num(raw: str) -> float | None:
    s = str(raw or "").strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3):
            s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def _norm_unit(unit: str | None) -> str:
    if not unit:
        return ""
    u = re.sub(r"\s+", " ", str(unit)).strip()
    if u in {"%", "％", "phần trăm", "percent"}:
        return "%"
    return u


def _extract_unit_from_header(header: str) -> str:
    m = re.search(r"\(([^)]+)\)", header or "")
    if m:
        return _norm_unit(m.group(1))
    m2 = re.search(r"(?:đơn\s*vị|unit)\s*[:：]\s*([^\n|]+)", header or "", re.IGNORECASE)
    if m2:
        return _norm_unit(m2.group(1))
    return ""


def _extract_first_number_unit(text: str) -> tuple[str, float | None, str]:
    m = NUM_UNIT_RE.search(text or "")
    if not m:
        return "", None, ""
    raw = m.group("num")
    unit = _norm_unit(m.group("unit") or "")
    return raw, _parse_num(raw), unit


def _extract_all_numbers(text: str) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for m in NUM_UNIT_RE.finditer(text or ""):
        raw = m.group("num")
        val = _parse_num(raw)
        if val is None:
            continue
        out.append({
            "raw": raw,
            "value": val,
            "unit": _norm_unit(m.group("unit") or ""),
            "start": m.start(),
            "end": m.end(),
            "token": m.group(0).strip(),
        })
    return out


def _tokenize_words(s: str) -> list[str]:
    s = _norm_text(s)
    return [w for w in re.findall(r"[a-z0-9à-ỹà-ヿ一-龯]+", s, flags=re.IGNORECASE) if len(w) >= 2 or w.isdigit()]


def _label_similarity(a: str, b: str) -> float:
    na = _strip_accents(_clean_label(a))
    nb = _strip_accents(_clean_label(b))
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    if na in nb or nb in na:
        return 0.88
    ta = set(_tokenize_words(na))
    tb = set(_tokenize_words(nb))
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)


def _grounded_in_source(source_norm: str, source_ascii: str, label: str) -> bool:
    lbl = _clean_label(label)
    if not lbl:
        return True
    ln = _strip_accents(lbl)
    if not ln:
        return True
    # Direct normalized substring check (accent-preserving and accent-stripped)
    if _norm_text(lbl) in source_norm:
        return True
    if ln in source_ascii:
        return True
    # Token coverage fallback (allow word-order/stop-word differences)
    tokens = [t for t in re.findall(r"[a-z0-9]+", ln) if len(t) >= 2 or t.isdigit()]
    if not tokens:
        return True
    hits = sum(1 for t in tokens if re.search(rf"(?<![a-z0-9]){re.escape(t)}(?![a-z0-9])", source_ascii))
    return (hits / len(tokens)) >= 0.8


def _split_name_detail(text: str) -> tuple[str, str]:
    t = _clean_label(text)
    for sep in (" — ", " – ", " - ", ": ", ":：", "：", " | ", " —"):
        if sep in t:
            parts = t.split(sep, 1)
            return _clean_label(parts[0]), _clean_label(parts[1])
    return t, ""


# ---------------------------------------------------------------------------
# Feature extraction
# ---------------------------------------------------------------------------

@dataclass
class Features:
    raw_text: str
    title_hint: str = ""
    pairs: list[dict[str, Any]] = field(default_factory=list)
    tables: list[dict[str, Any]] = field(default_factory=list)
    steps: list[dict[str, Any]] = field(default_factory=list)
    step_order_explicit: bool = False
    milestones: list[dict[str, Any]] = field(default_factory=list)
    funnel: list[dict[str, Any]] = field(default_factory=list)
    funnel_detected: bool = False
    funnel_monotonic: bool | None = None
    matrix: dict[str, Any] | None = None
    matrix_detected: bool = False
    flywheel_nodes: list[dict[str, Any]] = field(default_factory=list)
    flywheel_center: str = ""
    flywheel_detected: bool = False
    flywheel_closed: bool = False
    pillars: list[dict[str, Any]] = field(default_factory=list)
    pillars_detected: bool = False
    bullets: list[str] = field(default_factory=list)
    units_seen: list[str] = field(default_factory=list)
    time_series: bool = False
    dense_text: bool = False
    cycle_cues: bool = False
    funnel_cues: bool = False
    matrix_cues: bool = False
    pillar_cues: bool = False
    order_cues: bool = False
    requested_visual: str | None = None
    user_requested_chart: bool = False
    evidence_dir_meta: str | None = None
    surface_mode: str | None = None
    brand_mode: bool = False
    style_id: str | None = None
    callout_hint: str = ""
    source_file_name: str = "input"
    internal_conflicts: list[dict[str, Any]] = field(default_factory=list)
    json_table: dict[str, Any] | None = None
    # Primary kit (Mermaid) IR fields
    flowchart_detected: bool = False
    flowchart: dict[str, Any] | None = None
    explicit_diagram_request: bool = False
    mermaid_source: str = ""
    mermaid_diagram_type: str | None = None
    mermaid_diagnostics: list[dict[str, Any]] = field(default_factory=list)
    mermaid_directives: dict[str, str] = field(default_factory=dict)
    mermaid_errors: list[str] = field(default_factory=list)
    mermaid_visual_hint: str | None = None
    xychart_horizontal: bool = False
    xychart_multi_series: bool = False
    xychart_line_only: bool = False
    unsupported_mermaid_type: str | None = None


def _parse_markdown_tables(lines: list[str]) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    i = 0
    n = len(lines)
    while i < n - 1:
        if "|" in lines[i] and TABLE_SEP_RE.match(lines[i + 1]):
            def _split_row(row: str) -> list[str]:
                r = row.strip()
                if r.startswith("|"):
                    r = r[1:]
                if r.endswith("|"):
                    r = r[:-1]
                return [c.strip() for c in r.split("|")]

            headers = _split_row(lines[i])
            j = i + 2
            rows: list[list[str]] = []
            while j < n and "|" in lines[j] and lines[j].strip():
                row = _split_row(lines[j])
                if len(row) < len(headers):
                    row += [""] * (len(headers) - len(row))
                rows.append(row[: len(headers)])
                j += 1
            if headers and rows:
                tables.append({"headers": headers, "rows": rows})
            i = j
        else:
            i += 1
    return tables


def _table_to_pairs(table: dict[str, Any]) -> tuple[list[dict[str, Any]], bool, str]:
    headers = table.get("headers") or []
    rows = table.get("rows") or []
    if not headers or not rows:
        return [], False, ""
    ncols = len(headers)
    year_cols: set[int] = set()
    for c in range(ncols):
        yrs = sum(1 for r in rows if c < len(r) and YEAR_RE.fullmatch(str(r[c]).strip()))
        if rows and yrs / len(rows) >= 0.8:
            year_cols.add(c)
    num_cols: list[int] = []
    for c in range(ncols):
        if c in year_cols:
            continue
        nums = 0
        for r in rows:
            if c < len(r) and _extract_first_number_unit(r[c])[1] is not None:
                nums += 1
        if rows and nums / len(rows) >= 0.6:
            num_cols.append(c)
    if not num_cols:
        return [], False, ""
    non_num_cols = [c for c in range(ncols) if c not in num_cols]
    label_col = next((c for c in non_num_cols if c in year_cols), non_num_cols[0] if non_num_cols else 0)
    if label_col == num_cols[0] and len(num_cols) > 1:
        label_col = next((c for c in range(ncols) if c not in {num_cols[0]}), 0)
    value_col = num_cols[0]
    header_unit = _extract_unit_from_header(headers[value_col])
    pairs: list[dict[str, Any]] = []
    for r in rows:
        label = _clean_label(r[label_col] if label_col < len(r) else "")
        cell = r[value_col] if value_col < len(r) else ""
        raw, val, cell_unit = _extract_first_number_unit(cell)
        if val is None:
            continue
        unit = cell_unit or header_unit
        pairs.append({
            "label": label,
            "raw_value": raw,
            "value": val,
            "unit": unit,
            "provenance": "input:table",
            "line": " | ".join(r),
        })
    years_in_labels = sum(1 for p in pairs if YEAR_RE.fullmatch(p["label"].strip()))
    is_ts = label_col in year_cols or years_in_labels >= 3
    return pairs, is_ts, header_unit


def _parse_structured_json(data: dict[str, Any], f: Features) -> None:
    if data.get("title"):
        f.title_hint = str(data["title"])
    if data.get("requested_visual"):
        f.requested_visual = str(data["requested_visual"])
    if data.get("want_chart") or data.get("user_requested_chart"):
        f.user_requested_chart = True
    if data.get("evidence_dir"):
        f.evidence_dir_meta = str(data["evidence_dir"])
    if data.get("surface_mode"):
        f.surface_mode = str(data["surface_mode"])
    if data.get("brand") or data.get("brand_kit_path") or data.get("corporate_theme"):
        f.brand_mode = True
    if data.get("style_id"):
        f.style_id = str(data["style_id"])
    if data.get("callout"):
        f.callout_hint = str(data["callout"])

    # Categories / items -> pairs
    items = data.get("items") or data.get("categories") or data.get("metrics") or []
    if isinstance(items, list):
        for it in items:
            if isinstance(it, dict):
                lbl = it.get("label") or it.get("name") or it.get("category") or ""
                val = it.get("value")
                raw = str(it.get("raw_value") if it.get("raw_value") is not None else val if val is not None else "")
                if val is None and raw:
                    _, val, _ = _extract_first_number_unit(raw)
                unit = _norm_unit(it.get("unit") or "")
                if lbl and val is not None:
                    vnum = float(val) if isinstance(val, (int, float)) else _parse_num(str(val))
                    if vnum is not None:
                        f.pairs.append({
                            "label": _clean_label(str(lbl)),
                            "raw_value": raw or str(val),
                            "value": vnum,
                            "unit": unit,
                            "provenance": "input:structured",
                            "line": str(lbl),
                        })
            elif isinstance(it, str) and ":" in it:
                lbl, rest = it.split(":", 1)
                raw, val, unit = _extract_first_number_unit(rest)
                if val is not None:
                    f.pairs.append({
                        "label": _clean_label(lbl),
                        "raw_value": raw,
                        "value": val,
                        "unit": unit,
                        "provenance": "input:structured",
                        "line": it,
                    })

    if isinstance(data.get("steps") or data.get("stages"), list):
        raw_steps = data.get("steps") or data.get("stages")
        for idx, st in enumerate(raw_steps, start=1):
            if isinstance(st, dict):
                f.steps.append({
                    "step": str(st.get("step") or f"{idx:02d}"),
                    "name": _clean_label(str(st.get("name") or st.get("label") or "")),
                    "detail": str(st.get("detail") or ""),
                })
            else:
                nm, dt = _split_name_detail(str(st))
                f.steps.append({"step": f"{idx:02d}", "name": nm, "detail": dt})
        if f.steps:
            f.step_order_explicit = True

    if isinstance(data.get("milestones"), list):
        for ms in data["milestones"]:
            if isinstance(ms, dict):
                f.milestones.append({
                    "year": str(ms.get("year") or ""),
                    "name": _clean_label(str(ms.get("name") or ms.get("label") or "")),
                    "detail": str(ms.get("detail") or ""),
                })
            else:
                ms_str = str(ms)
                ym = YEAR_RE.search(ms_str)
                year = ym.group(1) if ym else ""
                rest = ms_str[ym.end():] if ym else ms_str
                nm, dt = _split_name_detail(rest)
                f.milestones.append({"year": year, "name": nm, "detail": dt})

    if isinstance(data.get("funnel") or data.get("tiers"), list):
        tiers = data.get("funnel") or data.get("tiers")
        for idx, t in enumerate(tiers, start=1):
            if isinstance(t, dict):
                raw_val = str(t.get("value") if t.get("value") is not None else "")
                rnum, vnum, u = _extract_first_number_unit(raw_val)
                f.funnel.append({
                    "name": _clean_label(str(t.get("name") or f"Tier {idx}")),
                    "detail": str(t.get("detail") or t.get("note") or ""),
                    "value": raw_val or rnum,
                    "value_num": vnum,
                    "unit": _norm_unit(t.get("unit") or u),
                })
            else:
                f.funnel.append(_parse_tier_text(str(t)))
        if f.funnel:
            f.funnel_detected = True

    if isinstance(data.get("matrix"), dict):
        mx = data["matrix"]
        f.matrix = {
            "quadrants": copy.deepcopy(mx.get("quadrants") or []),
            "x_low": str(mx.get("x_low") or ""),
            "x_high": str(mx.get("x_high") or ""),
            "y_low": str(mx.get("y_low") or ""),
            "y_high": str(mx.get("y_high") or ""),
            "x_axis": str(mx.get("x_axis") or ""),
            "y_axis": str(mx.get("y_axis") or ""),
        }
        f.matrix_detected = True

    if isinstance(data.get("flywheel"), dict):
        fw = data["flywheel"]
        raw_nodes = fw.get("nodes") or fw.get("flywheel_nodes") or []
        f.flywheel_nodes = [
            {"label": _clean_label(n.get("label") or n.get("name") or "") if isinstance(n, dict) else _clean_label(str(n))}
            for n in raw_nodes
        ]
        f.flywheel_center = str(fw.get("center") or fw.get("flywheel_center") or "")
        f.flywheel_detected = bool(f.flywheel_nodes)
        f.flywheel_closed = bool(fw.get("closed", True))

    if isinstance(data.get("pillars"), list):
        for p in data["pillars"]:
            if isinstance(p, dict):
                f.pillars.append({
                    "name": _clean_label(str(p.get("name") or "")),
                    "detail": str(p.get("detail") or ""),
                    "tags": str(p.get("tags") or ""),
                })
            else:
                nm, dt = _split_name_detail(str(p))
                f.pillars.append({"name": nm, "detail": dt, "tags": ""})
        f.pillars_detected = bool(f.pillars)

    if isinstance(data.get("table"), dict):
        f.json_table = data["table"]


def _parse_tier_text(text: str) -> dict[str, Any]:
    s = _clean_label(text)
    nums = _extract_all_numbers(s)
    value_num: float | None = None
    raw_value = ""
    unit = ""
    if nums:
        last = nums[-1]
        value_num = last["value"]
        raw_value = last["raw"]
        unit = last["unit"]
        value_pos = last["start"]
        # Rest is label + detail before value
        left = s[:value_pos].rstrip(" -–—:：,|")
    else:
        left = s
    name, detail = _split_name_detail(left)
    if not detail and name:
        # Handle "TAM Toàn bộ thị trường" -> name = first token/segment
        m = re.match(r"^([A-Za-zÀ-ỹ0-9]{2,14})\s+[—–:-]?\s*(.+)$", left)
        if m and m.group(1).lower() != m.group(2).lower():
            name, detail = _clean_label(m.group(1)), _clean_label(m.group(2))
    return {
        "name": name,
        "detail": detail,
        "value": raw_value,
        "value_num": value_num,
        "unit": unit,
    }


def _fmt_raw_num(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else str(val)


def _apply_mermaid_doc(doc: ma.MermaidDocument, f: Features, requested_visual_raw: str | None = None) -> None:
    """Map a parsed Mermaid AST (primary kit IR) into planner Features."""
    f.mermaid_diagram_type = doc.diagram_type
    f.mermaid_directives = dict(doc.directives)
    f.mermaid_diagnostics.extend([d.to_dict() for d in doc.diagnostics])
    errs = [d for d in doc.diagnostics if d.severity == "ERROR"]
    if doc.diagram_type in ma.UNSUPPORTED_KNOWN_TYPES:
        f.unsupported_mermaid_type = doc.diagram_type
        f.mermaid_errors.extend([f"{d.code}: {d.message}" for d in errs])
        return
    if errs:
        f.mermaid_errors.extend([f"{d.code}: {d.message}" for d in errs])
        return

    f.explicit_diagram_request = True
    f.mermaid_source = doc.raw_source.strip()
    if doc.title and not f.title_hint:
        f.title_hint = doc.title
    elif doc.acc_title and not f.title_hint:
        f.title_hint = doc.acc_title
    if doc.directives.get("center"):
        f.flywheel_center = doc.directives["center"]
    if doc.directives.get("visual"):
        f.mermaid_visual_hint = doc.directives["visual"].strip().lower()
    if doc.directives.get("callout") and not f.callout_hint:
        f.callout_hint = doc.directives["callout"]
    directive_unit = str(doc.directives.get("unit") or "").strip()
    req_norm = _norm_text(requested_visual_raw or "")
    prefer_flowchart = any(k in req_norm for k in ("flowchart", "sơ đồ luồng", "lưu đồ", "luồng xử lý"))

    if doc.diagram_type == "flowchart":
        info = ma.classify_flowchart(doc)
        nodes = list(doc.nodes.values())
        visual_hint = f.mermaid_visual_hint or ""
        if info["pure_cycle"] or (visual_hint == "flywheel" and len(nodes) >= 3):
            order = info["cycle_order"] or [n.id for n in nodes]
            labels = [doc.nodes[nid].label for nid in order if nid in doc.nodes and doc.nodes[nid].label]
            if len(labels) >= 3:
                f.flywheel_nodes = [{"label": lb} for lb in labels]
                f.cycle_cues = True
                f.flywheel_detected = True
                f.flywheel_closed = True
        elif visual_hint == "funnel" and len(nodes) >= 3:
            order = info["linear_order"] or [n.id for n in nodes]
            tiers = []
            for nid in order:
                tier = _parse_tier_text(doc.nodes[nid].label)
                if not tier.get("unit") and directive_unit:
                    tier["unit"] = directive_unit
                tiers.append(tier)
            f.funnel = tiers
            f.funnel_detected = len(tiers) >= 3
            vals = [t["value_num"] for t in f.funnel if t.get("value_num") is not None]
            if len(vals) == len(f.funnel) and len(vals) >= 3:
                f.funnel_monotonic = all(vals[i] >= vals[i + 1] for i in range(len(vals) - 1))
        elif visual_hint == "pillars" or (info["isolated"] and 3 <= len(nodes) <= 5):
            pls = []
            for n in nodes:
                nm, dt = _split_name_detail(n.label)
                pls.append({"name": nm, "detail": dt, "tags": ""})
            f.pillars = pls[:5]
            f.pillars_detected = len(pls) >= 3
        elif info["linear"] and len(nodes) >= 3 and not prefer_flowchart and visual_hint != "flowchart":
            order = info["linear_order"]
            steps = []
            for i, nid in enumerate(order, start=1):
                nm, dt = _split_name_detail(doc.nodes[nid].label)
                steps.append({"step": f"{i:02d}", "name": nm, "detail": dt})
            f.steps = steps
            f.step_order_explicit = True
            f.order_cues = True
        else:
            f.flowchart_detected = True
            f.flowchart = ma.document_to_flowchart_dict(doc)
            if info["edge_count"] > 0:
                f.step_order_explicit = True
                f.order_cues = True

    elif doc.diagram_type == "timeline":
        ms = ma.document_to_milestones(doc)
        if ms:
            f.milestones = ms
        f.order_cues = True

    elif doc.diagram_type == "quadrantChart":
        mx = ma.document_to_matrix(doc)
        axes_ok = bool(mx.get("x_low") and mx.get("x_high") and mx.get("y_low") and mx.get("y_high"))
        total_players = sum(len(q.get("players") or []) for q in (mx.get("quadrants") or []))
        f.matrix = mx
        f.matrix_detected = bool(axes_ok and total_players >= 3)
        f.matrix_cues = True

    elif doc.diagram_type == "xychart-beta":
        xc = doc.xychart or {}
        labels = [str(x) for x in (xc.get("x_labels") or [])]
        bars = xc.get("bar_series") or []
        lines = xc.get("line_series") or []
        f.xychart_horizontal = str(xc.get("orientation") or "vertical").lower() == "horizontal"
        if len(bars) > 1:
            f.xychart_multi_series = True
        if bars:
            vals = bars[0].get("values") or []
            unit = str(xc.get("y_unit") or directive_unit or "").strip()
            if not labels:
                f.mermaid_errors.append("xychart thiếu nhãn x-axis cho các cột.")
            elif len(labels) != len(vals):
                f.mermaid_errors.append(f"xychart số nhãn x-axis ({len(labels)}) khác số giá trị bar ({len(vals)}).")
            else:
                for lb, v in zip(labels, vals):
                    f.pairs.append({
                        "label": _clean_label(lb),
                        "raw_value": _fmt_raw_num(float(v)),
                        "value": float(v),
                        "unit": unit,
                        "provenance": "mermaid:xychart",
                        "line": f"{lb}: {v}",
                    })
                if len(labels) >= 3 and sum(1 for lb in labels if YEAR_RE.fullmatch(lb.strip())) >= 3:
                    f.time_series = True
                f.units_seen = sorted({p.get("unit", "") for p in f.pairs if p.get("unit")})
        elif lines:
            f.xychart_line_only = True
        else:
            f.mermaid_errors.append("xychart thiếu series bar/line.")


def _extract_text_features(raw_text: str, structured: dict[str, Any] | None, f: Features) -> None:
    text = raw_text or ""
    f.raw_text = text
    lines = [ln.rstrip() for ln in text.splitlines()]
    non_empty = [ln.strip() for ln in lines if ln.strip()]

    # Title hint from first markdown heading or first short line
    if not f.title_hint:
        for ln in non_empty:
            hm = HEADING_RE.match(ln)
            if hm:
                f.title_hint = _clean_label(hm.group(2))
                break
        if not f.title_hint and non_empty:
            first = _clean_label(non_empty[0])
            if 0 < len(first) <= 90 and not first.startswith("|"):
                f.title_hint = first

    norm_all = _norm_text(text)
    ascii_all = _strip_accents(text)

    # Cue flags
    f.cycle_cues = bool(CYCLE_CUE_RE.search(text))
    f.funnel_cues = bool(FUNNEL_CUE_RE.search(text))
    f.matrix_cues = bool(MATRIX_CUE_RE.search(text))
    f.pillar_cues = bool(PILLAR_CUE_RE.search(text))
    f.order_cues = bool(ORDER_CUE_RE.search(text))

    # Markdown tables
    tables = _parse_markdown_tables(lines)
    for tbl in tables:
        tbl_pairs, is_ts, _hu = _table_to_pairs(tbl)
        tbl["derived_pairs"] = tbl_pairs
        tbl["is_time_series"] = is_ts
        f.tables.append(tbl)
        f.pairs.extend(tbl_pairs)
        if is_ts:
            f.time_series = True
        if len(tbl.get("rows") or []) >= 3 and len(tbl.get("headers") or []) >= 2:
            f.dense_text = True

    table_line_indices: set[int] = set()
    for idx, ln in enumerate(lines):
        if "|" in ln and (TABLE_SEP_RE.match(ln) or idx + 1 < len(lines) and TABLE_SEP_RE.match(lines[idx + 1])):
            table_line_indices.add(idx)
        elif "|" in ln and table_line_indices and (idx - 1) in table_line_indices:
            table_line_indices.add(idx)

    # Filter out table/heading lines for other parsers
    body_lines: list[str] = []
    for idx, raw_ln in enumerate(lines):
        ln = raw_ln.strip()
        if not ln or idx in table_line_indices or HEADING_RE.match(ln):
            continue
        body_lines.append(ln)

    # Bullets & key-value numeric lines
    kv_pairs: list[dict[str, Any]] = []
    raw_step_candidates: list[str] = []
    arrow_chain_lines: list[list[str]] = []
    for ln in body_lines:
        bm = BULLET_RE.match(ln)
        if bm:
            f.bullets.append(_clean_label(bm.group(1)))
        # Arrow chain
        if ARROW_SPLIT_RE.search(ln):
            parts = [p.strip(" -*•:：") for p in ARROW_SPLIT_RE.split(ln) if p.strip(" -*•:：")]
            if len(parts) >= 3:
                arrow_chain_lines.append([_clean_label(p) for p in parts])
        # Step line
        sm = STEP_PREFIX_RE.match(ln)
        if sm:
            raw_step_candidates.append(sm.group(1))
            continue
        # Key-value numeric line (not bulleted arrow chain and not a year milestone)
        cleaned = _clean_label(bm.group(1) if bm else ln)
        if any(sep in cleaned for sep in (": ", ":：", "：", " — ", " – ", " - ")):
            label, rest = _split_name_detail(cleaned)
            if label and not YEAR_RE.fullmatch(label):
                raw, val, unit = _extract_first_number_unit(rest)
                if val is not None and not YEAR_RE.search(label):
                    kv_pairs.append({
                        "label": label,
                        "raw_value": raw,
                        "value": val,
                        "unit": unit,
                        "provenance": "input:line",
                        "line": ln,
                    })
    f.pairs.extend(kv_pairs)
    if len(kv_pairs) >= 3:
        f.dense_text = True

    # Dense paragraph check
    for para in re.split(r"\n\s*\n", text):
        nums = _extract_all_numbers(para)
        if len(nums) >= 3 and RELATION_CUE_RE.search(para):
            f.dense_text = True
            break

    # Years -> milestones vs time-series pairs
    year_lines: list[tuple[str, str, str]] = []
    for ln in body_lines:
        if ARROW_SPLIT_RE.search(ln):
            continue
        years = YEAR_RE.findall(ln)
        if len(years) != 1:
            continue
        ym = YEAR_RE.search(ln)
        year = ym.group(1)
        rest = _clean_label(ln[:ym.start()] + " " + ln[ym.end():])
        rest = re.sub(r"^[-*•\s]+", "", rest)
        if not rest:
            continue
        nums = _extract_all_numbers(rest)
        # Remove year from numeric content and see if rest is purely a metric (e.g. "120 tỷ VND")
        residual = NUM_UNIT_RE.sub("", rest)
        residual = _clean_label(residual)
        residual_words = [w for w in re.findall(r"[A-Za-zÀ-ỹ0-9]+", residual) if len(w) >= 2]
        if len(nums) >= 1 and len(residual_words) <= 1:
            first_num = nums[0]
            f.pairs.append({
                "label": year,
                "raw_value": first_num["raw"],
                "value": first_num["value"],
                "unit": first_num["unit"],
                "provenance": "input:year_series",
                "line": ln,
            })
            f.time_series = True
        else:
            # Check if line matches funnel tier keywords (e.g. TAM/SAM/SOM with year) -> skip milestone
            if FUNNEL_CUE_RE.search(rest) and (
                re.match(r"^(?:TAM|SAM|SOM|Tier\s*\d+)\b", rest, re.IGNORECASE)
                or any(k in rest.lower() for k in ("phễu", "funnel", "chuyển đổi"))
            ):
                continue
            clean_rest = rest
            if clean_rest.startswith(str(year)):
                clean_rest = _clean_label(clean_rest[len(str(year)):])
            nm, dt = _split_name_detail(clean_rest)
            if nm:
                year_lines.append((year, nm, dt))
    if len(year_lines) >= 3:
        f.milestones = [{"year": y, "name": nm, "detail": dt} for y, nm, dt in year_lines]
    elif f.milestones and len(f.milestones) < 3:
        pass

    # Arrow chains
    for chain in arrow_chain_lines:
        if f.cycle_cues and len(chain) >= 3:
            labels = [c for c in chain if c]
            if labels and labels[0].lower() == labels[-1].lower():
                labels = labels[:-1]
                f.flywheel_closed = True
            f.flywheel_nodes = [{"label": x} for x in labels]
            f.flywheel_detected = len(f.flywheel_nodes) >= 3
            f.step_order_explicit = True
        elif len(chain) >= 3:
            f.steps = []
            for i, part in enumerate(chain, start=1):
                nm, dt = _split_name_detail(part)
                f.steps.append({"step": f"{i:02d}", "name": nm, "detail": dt})
            f.step_order_explicit = True

    # Numbered/stage prefix steps
    if len(raw_step_candidates) >= 3:
        parsed_steps = []
        for i, raw in enumerate(raw_step_candidates, start=1):
            nm, dt = _split_name_detail(raw)
            if nm:
                parsed_steps.append({"step": f"{i:02d}", "name": nm, "detail": dt})
        if len(parsed_steps) >= 3:
            f.steps = parsed_steps
            f.step_order_explicit = True
            f.order_cues = True

    # Funnel extraction
    if f.funnel_cues and not f.funnel_detected:
        tier_sources: list[str] = []
        # Prefer tier lines with TAM/SAM/SOM/Tier or explicit numbering/bullets carrying values
        for ln in body_lines:
            low = ln.lower()
            has_tier_word = bool(re.match(r"^(?:[-*•\s]*)(?:TAM|SAM|SOM|Tier\s*\d+|Tầng\s*\d+)\b", ln, re.IGNORECASE))
            if has_tier_word and _extract_first_number_unit(ln)[1] is not None:
                tier_sources.append(ln)
        if len(tier_sources) < 3 and len(raw_step_candidates) >= 3:
            tier_sources = raw_step_candidates
        if len(tier_sources) < 3 and len(f.tables) == 1:
            tier_sources = [
                " ".join(r) for r in (f.tables[0].get("rows") or [])
                if _extract_first_number_unit(" ".join(r))[1] is not None
            ]
        tiers = [_parse_tier_text(ts) for ts in tier_sources]
        tiers = [t for t in tiers if t.get("name") or t.get("detail")]
        if len(tiers) >= 3:
            f.funnel = tiers
            f.funnel_detected = True
            vals = [t["value_num"] for t in tiers if t.get("value_num") is not None]
            if len(vals) == len(tiers) and len(vals) >= 3:
                f.funnel_monotonic = all(vals[i] >= vals[i + 1] for i in range(len(vals) - 1))

    # Matrix extraction
    if f.matrix_cues and f.matrix is None:
        x_low = x_high = y_low = y_high = ""
        x_axis = y_axis = ""
        for ln in body_lines:
            low = ln.lower()
            if re.search(r"(?:trục\s*x|x[\s\-_]*axis)", low):
                m_pair = re.search(r"x[\s\-_]*low\s*[:=]\s*([^\n,;]+)", ln, re.IGNORECASE)
                if m_pair:
                    x_low = _clean_label(m_pair.group(1))
                m_pair2 = re.search(r"x[\s\-_]*high\s*[:=]\s*([^\n,;]+)", ln, re.IGNORECASE)
                if m_pair2:
                    x_high = _clean_label(m_pair2.group(1))
                m_axis = re.search(r"(?:trục\s*x|x[\s\-_]*axis)\s*[:：]\s*(.+)$", ln, re.IGNORECASE)
                if m_axis:
                    val = _clean_label(m_axis.group(1))
                    m_ar = re.search(r"(.+?)\s*\((.+?)\s*(?:->|→|=>|đến|to)\s*(.+?)\)\s*$", val, re.IGNORECASE)
                    if m_ar:
                        x_axis = _clean_label(m_ar.group(1))
                        x_low, x_high = _clean_label(m_ar.group(2)), _clean_label(m_ar.group(3))
                    else:
                        m_ar2 = re.search(r"(.+?)\s*(?:->|→|=>|đến|to)\s*(.+)$", val, re.IGNORECASE)
                        if m_ar2:
                            x_low, x_high = _clean_label(m_ar2.group(1)), _clean_label(m_ar2.group(2))
                        else:
                            x_axis = val
            if re.search(r"(?:trục\s*y|y[\s\-_]*axis)", low):
                m_pair = re.search(r"y[\s\-_]*low\s*[:=]\s*([^\n,;]+)", ln, re.IGNORECASE)
                if m_pair:
                    y_low = _clean_label(m_pair.group(1))
                m_pair2 = re.search(r"y[\s\-_]*high\s*[:=]\s*([^\n,;]+)", ln, re.IGNORECASE)
                if m_pair2:
                    y_high = _clean_label(m_pair2.group(1))
                m_axis = re.search(r"(?:trục\s*y|y[\s\-_]*axis)\s*[:：]\s*(.+)$", ln, re.IGNORECASE)
                if m_axis:
                    val = _clean_label(m_axis.group(1))
                    m_ar = re.search(r"(.+?)\s*\((.+?)\s*(?:->|→|=>|đến|to)\s*(.+?)\)\s*$", val, re.IGNORECASE)
                    if m_ar:
                        y_axis = _clean_label(m_ar.group(1))
                        y_low, y_high = _clean_label(m_ar.group(2)), _clean_label(m_ar.group(3))
                    else:
                        m_ar2 = re.search(r"(.+?)\s*(?:->|→|=>|đến|to)\s*(.+)$", val, re.IGNORECASE)
                        if m_ar2:
                            y_low, y_high = _clean_label(m_ar2.group(1)), _clean_label(m_ar2.group(2))
                        else:
                            y_axis = val

        quads_by_pos: dict[int, dict[str, Any]] = {}
        for ln in body_lines:
            if ":" not in ln and "：" not in ln:
                continue
            left, right = re.split(r"[:：]", ln, maxsplit=1)
            left_clean = _clean_label(left)
            if not re.search(r"(?:góc|quadrant|ô|top|bottom|trên|dưới|q[1-4])", left_clean, re.IGNORECASE):
                continue
            if re.search(r"(?:trục|x[\s\-_]*axis|y[\s\-_]*axis)", left_clean, re.IGNORECASE):
                continue
            right_clean = _clean_label(right)
            players = [p.strip() for p in re.split(r"[,;·|/]", right_clean) if p.strip()]
            low_l = left_clean.lower()
            if any(k in low_l for k in ("trên trái", "top left", "top-left", "q2", "quadrant 2", "góc 2")):
                pos = 0
            elif any(k in low_l for k in ("trên phải", "top right", "top-right", "q1", "quadrant 1", "góc 1")):
                pos = 1
            elif any(k in low_l for k in ("dưới trái", "bottom left", "bottom-left", "q3", "quadrant 3", "góc 3")):
                pos = 2
            elif any(k in low_l for k in ("dưới phải", "bottom right", "bottom-right", "q4", "quadrant 4", "góc 4")):
                pos = 3
            else:
                pos = len(quads_by_pos)
            quads_by_pos[pos] = {
                "name": left_clean,
                "players": players,
                "highlight": False,
            }
        quadrants = [quads_by_pos.get(i, {"name": "", "players": "", "highlight": False}) for i in range(4)]
        total_entities = sum(len(q["players"]) if isinstance(q["players"], list) else 1 for q in quadrants if q.get("name"))
        if (x_low or x_high or x_axis) and (y_low or y_high or y_axis) and total_entities >= 3:
            f.matrix = {
                "quadrants": quadrants,
                "x_low": x_low,
                "x_high": x_high,
                "y_low": y_low,
                "y_high": y_high,
                "x_axis": x_axis,
                "y_axis": y_axis,
            }
            f.matrix_detected = True

    # Flywheel extraction (non-JSON or arrow-derived)
    if f.cycle_cues and not f.flywheel_detected:
        center_m = re.search(r"(?:trung\s*tâm|hạt\s*nhân|center|core)\s*[:：\-–—]\s*([^\n,;]+)", text, re.IGNORECASE)
        if center_m:
            f.flywheel_center = _clean_label(center_m.group(1))
        # Look for numbered/bullet nodes in body lines when cycle cues present
        node_lines: list[str] = []
        for ln in body_lines:
            if re.search(r"(?:trung\s*tâm|hạt\s*nhân|center|core)\s*[:：\-–—]", ln, re.IGNORECASE):
                continue
            sm = STEP_PREFIX_RE.match(ln)
            if sm:
                node_lines.append(sm.group(1))
            elif BULLET_RE.match(ln) and not re.search(r"(?:gồm|gồm\s+\d+)\s*:", ln, re.IGNORECASE):
                item = BULLET_RE.match(ln).group(1).strip()
                if item and len(item) <= 120:
                    node_lines.append(item)
        # If numbered steps exist and cycle cues exist, they are likely the flywheel nodes
        if len(raw_step_candidates) >= 3 and f.cycle_cues:
            node_lines = list(raw_step_candidates)
        nodes = [_split_name_detail(nl)[0] or _clean_label(nl) for nl in node_lines[:5]]
        nodes = [n for n in nodes if n]
        if len(nodes) >= 3:
            f.flywheel_nodes = [{"label": n} for n in nodes]
            f.flywheel_detected = True
            f.flywheel_closed = bool(re.search(r"quay\s*lại|closing|loop|vòng", text, re.IGNORECASE))
            # Flywheel owns the numbered items -> suppress linear pipeline candidate
            f.steps = []

    # Suppress linear steps if detected as flywheel
    if f.flywheel_detected and f.cycle_cues:
        f.steps = []

    # Pillars extraction
    if f.pillar_cues and not f.pillars_detected and not f.flywheel_detected:
        pillar_items: list[dict[str, Any]] = []
        for ln in body_lines:
            if re.search(r"(?:trục|quadrant|góc\s*phần\s*tư)", ln, re.IGNORECASE):
                continue
            sm = STEP_PREFIX_RE.match(ln)
            bm = BULLET_RE.match(ln)
            if sm or bm:
                raw = sm.group(1) if sm else bm.group(1)
                nm, dt = _split_name_detail(raw)
                tags = ""
                m_tags = re.search(r"(?:tags?|nhãn)\s*[:：]\s*(.+)$", raw, re.IGNORECASE)
                if m_tags:
                    tags = _clean_label(m_tags.group(1))
                m_par = re.search(r"\(([^)]+)\)", nm)
                if m_par and not tags:
                    tags = _clean_label(m_par.group(1))
                    nm = _clean_label(nm.replace(m_par.group(0), ""))
                if nm:
                    pillar_items.append({"name": nm, "detail": dt, "tags": tags})
        if len(pillar_items) >= 3:
            f.pillars = pillar_items[:5]
            f.pillars_detected = True

    # Update time series / units / dense check
    years_in_pairs = sum(1 for p in f.pairs if YEAR_RE.fullmatch(str(p.get("label", "")).strip()))
    if years_in_pairs >= 3:
        f.time_series = True
    f.units_seen = sorted({p.get("unit", "") for p in f.pairs if p.get("unit")})
    if len(f.units_seen) == 1 and "năm" in f.units_seen:
        f.time_series = True

    # Deduplicate identical pairs while preserving order
    seen: set[tuple[str, float, str]] = set()
    deduped: list[dict[str, Any]] = []
    label_values: dict[str, list[dict[str, Any]]] = {}
    for p in f.pairs:
        key = (_norm_text(p["label"]), round(float(p["value"]), 6), p.get("unit", ""))
        if key in seen:
            continue
        seen.add(key)
        deduped.append(p)
        label_values.setdefault(_norm_text(p["label"]), []).append(p)
    f.pairs = deduped
    # Internal conflict check: same normalized label with different numeric values
    non_metric_labels = {
        "nguồn", "nguon", "source", "sources", "ref", "reference", "tham khảo",
        "mục", "phần", "bước", "slide", "trang", "page", "hình", "bảng", "table",
        "chương", "chapter", "phiên bản", "version", "năm", "year",
    }
    for lbl_key, items in label_values.items():
        if lbl_key in non_metric_labels:
            continue
        vals = {round(float(x["value"]), 6) for x in items}
        if len(vals) <= 1:
            continue
        # Skip mixed 4-digit year vs small unitless index/count (e.g. citation year 2023 vs slide 3)
        units = {str(x.get("unit") or "").strip() for x in items}
        if not any(units) and len(vals) == 2:
            lo, hi = sorted(vals)
            if lo.is_integer() and hi.is_integer() and 1 <= lo <= 50 and 1900 <= hi <= 2100:
                continue
        f.internal_conflicts.append({
            "label": items[0]["label"],
            "values": [{"raw": x["raw_value"], "value": x["value"], "unit": x.get("unit", ""), "provenance": x.get("provenance", "")} for x in items],
        })

    if structured:
        _parse_structured_json(structured, f)


# ---------------------------------------------------------------------------
# Evidence loading & cross-check
# ---------------------------------------------------------------------------

def _walk_json_facts(obj: Any, source: str, out: list[dict[str, Any]]) -> None:
    if isinstance(obj, dict):
        if "labels" in obj and "values" in obj and isinstance(obj["labels"], list) and isinstance(obj["values"], list):
            unit = _norm_unit(obj.get("unit") or "")
            for lbl, val in zip(obj["labels"], obj["values"]):
                vnum = _parse_num(str(val)) if not isinstance(val, (int, float)) else float(val)
                if vnum is not None:
                    out.append({
                        "label": _clean_label(str(lbl)),
                        "value": vnum,
                        "raw_value": str(val),
                        "unit": unit,
                        "source": source,
                    })
            return
        lbl = obj.get("label") or obj.get("name") or obj.get("metric") or obj.get("category")
        val = obj.get("value") if "value" in obj else (obj.get("val") if "val" in obj else obj.get("amount"))
        if lbl and val is not None:
            raw = str(val.get("raw_value") if isinstance(val, dict) else val)
            vnum = val.get("value") if isinstance(val, dict) else (_parse_num(raw) if not isinstance(val, (int, float)) else float(val))
            unit = _norm_unit(obj.get("unit") or (val.get("unit") if isinstance(val, dict) else ""))
            if vnum is not None:
                out.append({
                    "label": _clean_label(str(lbl)),
                    "value": float(vnum),
                    "raw_value": raw,
                    "unit": unit,
                    "source": source,
                })
        for v in obj.values():
            _walk_json_facts(v, source, out)
    elif isinstance(obj, list):
        for item in obj:
            _walk_json_facts(item, source, out)
    elif isinstance(obj, str):
        raw, val, unit = _extract_first_number_unit(obj)
        if val is not None and ":" in obj:
            lbl, _ = obj.split(":", 1)
            out.append({"label": _clean_label(lbl), "value": val, "raw_value": raw, "unit": unit, "source": source})


def load_evidence(evidence_path: str | Path | None) -> dict[str, Any]:
    result: dict[str, Any] = {"provided": False, "path": None, "files": [], "facts": [], "texts": []}
    if not evidence_path:
        return result
    p = Path(evidence_path)
    if not p.exists():
        result["provided"] = True
        result["path"] = str(p)
        result["missing_path"] = True
        return result
    result["provided"] = True
    result["path"] = str(p)
    files = [p] if p.is_file() else sorted(
        f for f in p.rglob("*")
        if f.is_file() and f.suffix.lower() in {".csv", ".tsv", ".json", ".md", ".txt", ".yaml", ".yml"}
    )
    result["files"] = [str(f) for f in files]
    for f in files[:50]:
        try:
            if f.stat().st_size > 2_000_000:
                continue
            text = f.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        result["texts"].append(text)
        rel = f.name
        suffix = f.suffix.lower()
        if suffix in {".csv", ".tsv"}:
            delim = "\t" if suffix == ".tsv" else ","
            reader = csv.reader(text.splitlines(), delimiter=delim)
            rows = [r for r in reader if any(c.strip() for c in r)]
            if len(rows) >= 2:
                headers = [h.strip() for h in rows[0]]
                data_rows = rows[1:]
                tbl = {"headers": headers, "rows": [[c.strip() for c in r] for r in data_rows]}
                pairs, _, _ = _table_to_pairs(tbl)
                for pr in pairs:
                    result["facts"].append({
                        "label": pr["label"],
                        "value": pr["value"],
                        "raw_value": pr["raw_value"],
                        "unit": pr["unit"],
                        "source": rel,
                    })
        elif suffix == ".json":
            try:
                data = json.loads(text)
                _walk_json_facts(data, rel, result["facts"])
            except Exception:
                pass
        else:
            lines = text.splitlines()
            for tbl in _parse_markdown_tables(lines):
                pairs, _, _ = _table_to_pairs(tbl)
                for pr in pairs:
                    result["facts"].append({
                        "label": pr["label"],
                        "value": pr["value"],
                        "raw_value": pr["raw_value"],
                        "unit": pr["unit"],
                        "source": rel,
                    })
            for ln in lines:
                cleaned = _clean_label(ln)
                if any(sep in cleaned for sep in (": ", ":：", "：", " — ", " - ")):
                    lbl, rest = _split_name_detail(cleaned)
                    raw, val, unit = _extract_first_number_unit(rest)
                    if lbl and val is not None and not YEAR_RE.fullmatch(lbl):
                        result["facts"].append({
                            "label": lbl,
                            "value": val,
                            "raw_value": raw,
                            "unit": unit,
                            "source": rel,
                        })
    return result


def cross_check_pairs(features: Features, evidence: dict[str, Any]) -> dict[str, Any]:
    """Enrich features.pairs with evidence_state / provenance; detect conflicts."""
    conflicts: list[dict[str, Any]] = []
    warnings: list[str] = []
    ev_facts = evidence.get("facts") or []
    ev_files = [Path(f).name for f in evidence.get("files") or []]

    # Internal conflicts become conflicts directly
    for ic in features.internal_conflicts:
        conflicts.append({
            "type": "internal_conflict",
            "label": ic["label"],
            "input_value": ic["values"][0],
            "evidence_value": ic["values"][1] if len(ic["values"]) > 1 else None,
            "evidence_source": "input (mâu thuẫn nội bộ)",
        })

    # If input has no numeric pairs and evidence has facts, use evidence facts as grounded draft data
    if not features.pairs and ev_facts:
        for ef in ev_facts[:12]:
            features.pairs.append({
                "label": ef["label"],
                "raw_value": ef["raw_value"],
                "value": ef["value"],
                "unit": ef.get("unit", ""),
                "provenance": f"evidence:{ef['source']}",
                "evidence_state": "VERIFIED",
                "source": ef["source"],
                "line": ef["label"],
            })
        warnings.append("Không có số liệu trong input -> dùng số liệu từ evidence_dir (VERIFIED).")
        # detect time series from evidence labels
        yrs = sum(1 for p in features.pairs if YEAR_RE.fullmatch(p["label"].strip()))
        if yrs >= 3:
            features.time_series = True
        features.units_seen = sorted({p.get("unit", "") for p in features.pairs if p.get("unit")})
        return {"conflicts": conflicts, "warnings": warnings, "status": "VERIFIED", "evidence_sources": ev_files}

    verified_count = 0
    unverified_count = 0
    for pair in features.pairs:
        if pair.get("provenance", "").startswith("evidence:"):
            pair["evidence_state"] = "VERIFIED"
            verified_count += 1
            continue
        best_fact = None
        best_sim = 0.0
        for ef in ev_facts:
            sim = _label_similarity(pair["label"], ef["label"])
            if sim > best_sim:
                best_sim = sim
                best_fact = ef
        if best_fact and best_sim >= 0.62:
            pval = float(pair["value"])
            eval_ = float(best_fact["value"])
            tol = max(1e-6, 0.0001 * max(abs(pval), abs(eval_)))
            if abs(pval - eval_) <= tol:
                pair["evidence_state"] = "VERIFIED"
                pair["source"] = best_fact["source"]
                pair["provenance"] = f"input+evidence:{best_fact['source']}"
                verified_count += 1
            else:
                pair["evidence_state"] = "CONFLICT"
                conflicts.append({
                    "type": "input_evidence_mismatch",
                    "label": pair["label"],
                    "input_value": {"raw": pair["raw_value"], "value": pval, "unit": pair.get("unit", "")},
                    "evidence_value": {"raw": best_fact["raw_value"], "value": eval_, "unit": best_fact.get("unit", "")},
                    "evidence_source": best_fact["source"],
                    "similarity": round(best_sim, 3),
                })
                unverified_count += 1
        else:
            pair["evidence_state"] = "UNVERIFIED"
            pair["source"] = "User-provided input"
            pair["provenance"] = pair.get("provenance") or "input"
            unverified_count += 1
            if evidence.get("provided"):
                warnings.append(f"Số liệu '{pair['label']}' = {pair['raw_value']} chưa thấy trong evidence_dir -> gắn UNVERIFIED.")

    if conflicts and any(c["type"] == "input_evidence_mismatch" for c in conflicts):
        status = "CONFLICT"
    elif not features.pairs:
        status = "NOT_REQUIRED"
    elif evidence.get("provided") and verified_count == len(features.pairs):
        status = "VERIFIED"
    elif evidence.get("provided") and verified_count > 0:
        status = "PARTIAL"
    elif features.pairs:
        status = "UNVERIFIED"
    else:
        status = "NOT_REQUIRED"
    return {"conflicts": conflicts, "warnings": warnings, "status": status, "evidence_sources": ev_files}


# ---------------------------------------------------------------------------
# Complexity, visual inference, decision gate
# ---------------------------------------------------------------------------

def compute_complexity(f: Features, rules: dict[str, Any]) -> dict[str, Any]:
    ct = rules.get("complexity_triggers") or {}
    min_score = float(ct.get("min_score", 45))
    max_score = float(ct.get("max_score", 100))
    signals_cfg = ct.get("signals") or {}

    def _w(name: str, default: int) -> float:
        return float((signals_cfg.get(name) or {}).get("weight", default))

    def _th(name: str, default: int) -> int:
        return int((signals_cfg.get(name) or {}).get("threshold", default))

    # Counts per signal
    n_numbers = len(f.pairs)
    n_steps = len(f.steps)
    if n_steps == 0 and f.flowchart and (f.flowchart.get("edges") or []):
        n_steps = len(f.flowchart.get("nodes") or [])
    n_milestones = len(f.milestones)
    distinct_entities = 0
    for p in f.pairs:
        distinct_entities += 1
    distinct_entities = max(
        distinct_entities,
        len(f.steps),
        n_milestones,
        len(f.funnel),
        len(f.flywheel_nodes),
        len(f.pillars),
        len((f.flowchart or {}).get("nodes") or []) if f.flowchart else 0,
    )
    if f.matrix:
        total_pl = 0
        for q in f.matrix.get("quadrants") or []:
            pl = q.get("players") or []
            if isinstance(pl, list):
                total_pl += len([p for p in pl if str(p).strip()])
            elif str(pl).strip():
                total_pl += 1
        distinct_entities = max(distinct_entities, total_pl)

    counts = {
        "numbers": n_numbers,
        "steps": n_steps,
        "categories": distinct_entities,
        "milestones": n_milestones,
        "cycle": len(f.flywheel_nodes) if (f.flywheel_nodes and f.cycle_cues) else 0,
        "matrix": (sum(len(q.get("players") or []) for q in (f.matrix.get("quadrants") or []) if isinstance(q.get("players"), list)) if f.matrix_detected and f.matrix else 0),
        "dense_text": 1 if f.dense_text else 0,
    }
    matched_signals: list[str] = []
    matched_detail: dict[str, Any] = {}
    raw_score = 0.0
    for sig, count in counts.items():
        thr = _th(sig, 1)
        weight = _w(sig, 0)
        matched = count >= thr
        if matched:
            raw_score += weight
            matched_signals.append(sig)
        matched_detail[sig] = {
            "count": count,
            "threshold": thr,
            "weight": weight,
            "matched": matched,
        }
    score = int(min(max_score, raw_score))
    levels = ct.get("score_levels") or {"low": 0, "medium": 30, "high": 45, "very_high": 70}
    if score >= levels.get("very_high", 70):
        level = "very_high"
    elif score >= levels.get("high", 45):
        level = "high"
    elif score >= levels.get("medium", 30):
        level = "medium"
    else:
        level = "low"
    return {
        "score": score,
        "max_score": int(max_score),
        "min_score": int(min_score),
        "level": level,
        "is_high_complexity": score >= min_score,
        "signals_matched": matched_signals,
        "matched_signals": matched_detail,
    }


def _normalize_requested_visual(raw: str | None, f: Features) -> tuple[str | None, str | None]:
    """Return (canonical_visual, unsupported_reason)."""
    if not raw:
        return None, None
    s = _norm_text(raw)
    if any(k in s for k in ("horizontal_bar", "cột ngang", "thanh ngang", "barh")):
        return "horizontal_bar", None
    if any(k in s for k in ("vertical_bar", "cột dọc", "column", "biểu đồ cột", "cột", "bar")):
        if "trụ cột" in s or "pillar" in s:
            return "pillars", None
        return ("vertical_bar" if f.time_series else "horizontal_bar"), None
    if any(k in s for k in ("chart", "biểu đồ", "graph", "plot")):
        if f.time_series:
            return "vertical_bar", None
        if len(f.pairs) >= 2:
            return "horizontal_bar", None
        return None, "Yêu cầu 'biểu đồ' chung nhưng dữ liệu chưa đủ xác định loại (cột ngang/cột dọc/thời gian/phễu)."
    if any(k in s for k in ("timeline", "lộ trình", "dòng thời gian", "mốc thời gian")):
        return "timeline", None
    if any(k in s for k in ("flowchart", "sơ đồ luồng", "lưu đồ", "luồng xử lý")):
        return "flowchart", None
    if any(k in s for k in ("pipeline", "quy trình", "flow", "kiến trúc")):
        return "pipeline", None
    if any(k in s for k in ("funnel", "phễu")):
        return "funnel", None
    if any(k in s for k in ("matrix", "ma trận", "2x2", "quadrant")):
        return "matrix_2x2", None
    if any(k in s for k in ("flywheel", "vòng lặp", "cycle", "loop")):
        return "flywheel", None
    if any(k in s for k in ("pillar", "trụ cột")):
        return "pillars", None
    if any(k in s for k in ("table", "bảng")):
        return "table", None
    if any(k in s for k in ("pie", "donut", "tròn")):
        return None, "Biểu đồ tròn/donut không nằm trong bộ loại hình an toàn (dễ gây slop/khó so sánh); đề xuất cột ngang hoặc bảng."
    if any(k in s for k in ("line", "đường", "trend", "xu hướng")):
        return None, "Biểu đồ đường/trend không được hỗ trợ mặc định vì dễ bịa ngoại suy; đề xuất cột dọc/cột ngang hoặc bảng."
    return None, f"Loại hình yêu cầu '{raw}' không có trong danh mục hỗ trợ."


def infer_visual_candidates(f: Features, rules: dict[str, Any], requested_visual: str | None) -> list[dict[str, Any]]:
    cands: dict[str, dict[str, Any]] = {}

    def _put(visual: str, score: float, reasons: list[str]) -> None:
        cur = cands.get(visual)
        if cur:
            if score > cur["score"]:
                cur["score"] = min(100.0, score)
                cur["reasons"] = reasons
        else:
            cands[visual] = {"visual": visual, "score": round(min(100.0, score), 1), "reasons": reasons}

    # Funnel
    if f.funnel_detected and len(f.funnel) >= 3:
        sc = 86.0 + (7.0 if f.funnel_monotonic else 0.0)
        _put("funnel", sc, ["Phát hiện >=3 tầng phễu có tín hiệu funnel/TAM/SAM/SOM"])
    # Matrix
    if f.matrix_detected and f.matrix:
        sc = 92.0 + (8.0 if all(f.matrix.get(k) for k in ("x_low", "x_high", "y_low", "y_high")) else 0.0)
        _put("matrix_2x2", sc, ["Phát hiện ma trận 2 trục + >=3 đối tượng phân góc"])
    # Flywheel
    if f.flywheel_detected and len(f.flywheel_nodes) >= 3:
        sc = 90.0 + (8.0 if f.flywheel_closed else 0.0)
        _put("flywheel", sc, ["Phát hiện >=3 nút vòng lặp có tín hiệu chu trình/feedback"])
    # Timeline
    if len(f.milestones) >= 3:
        sc = 86.0 + (8.0 if all(YEAR_RE.fullmatch(str(m.get("year", ""))) for m in f.milestones) else 0.0)
        _put("timeline", sc, [f"Phát hiện {len(f.milestones)} mốc thời gian kèm mô tả sự kiện"])
    # Pipeline
    if len(f.steps) >= 3 and not (f.flywheel_detected and f.cycle_cues):
        sc = 80.0 + (10.0 if f.step_order_explicit else 0.0)
        if f.cycle_cues and not f.step_order_explicit:
            sc -= 25.0
        _put("pipeline", sc, [f"Phát hiện {len(f.steps)} bước có thứ tự tuần tự"])
    # Numeric bars
    if len(f.pairs) >= 2:
        units = [p.get("unit", "") for p in f.pairs if p.get("unit")]
        unique_units = list(dict.fromkeys(units))
        same_unit = len(unique_units) <= 1
        n = len(f.pairs)
        avg_lbl = sum(len(str(p["label"])) for p in f.pairs) / n
        bar_ok = same_unit and 2 <= n <= 6
        # Horizontal bar
        hb = 58.0
        hb_reasons = []
        if bar_ok:
            hb += 12.0
            hb_reasons.append(f"{n} hạng mục cùng đơn vị '{unique_units[0] if unique_units else 'không đơn vị'}'")
        if f.time_series:
            hb -= 25.0
            hb_reasons.append("Là chuỗi thời gian -> ưu tiên cột dọc")
        else:
            hb += 10.0
        if f.xychart_horizontal:
            hb += 12.0
            hb_reasons.append("Mermaid xychart-beta horizontal -> ưu tiên cột ngang")
        if avg_lbl > 8:
            hb += 8.0
            hb_reasons.append("Tên hạng mục dài -> cột ngang dễ đọc")
        if n > 6:
            hb -= 15.0
        if f.funnel_detected or f.matrix_detected or f.flywheel_detected:
            hb -= 25.0
        _put("horizontal_bar", hb, hb_reasons or ["So sánh các hạng mục số liệu"])
        # Vertical bar
        vb = 58.0
        vb_reasons = []
        if bar_ok:
            vb += 10.0
            vb_reasons.append(f"{n} kỳ/cột cùng đơn vị")
        if f.time_series:
            vb += 16.0
            vb_reasons.append("Chuỗi thời gian 3–6 kỳ -> cột dọc")
        if f.xychart_horizontal:
            vb -= 10.0
        if n > 6:
            vb -= 15.0
        if f.funnel_detected or f.matrix_detected or f.flywheel_detected:
            vb -= 25.0
        _put("vertical_bar", vb, vb_reasons or ["So sánh chuỗi số liệu"])
        # Table candidate when mixed units or too many rows
        if not same_unit or n > 6:
            _put("table", 68.0 if not same_unit else 62.0, ["Nhiều đơn vị khác nhau hoặc >6 hạng mục -> bảng an toàn hơn"])
    # Pillars
    if f.pillars_detected and len(f.pillars) >= 3:
        sc = 74.0 + (6.0 if 3 <= len(f.pillars) <= 5 else -10.0)
        if f.step_order_explicit:
            sc -= 18.0
        _put("pillars", sc, [f"Phát hiện {len(f.pillars)} trụ cột/năng lực song song"])
    # Flowchart (Mermaid primary IR — generic branching/decision graphs)
    if f.flowchart_detected and f.flowchart:
        fc_nodes = f.flowchart.get("nodes") or []
        fc_edges = f.flowchart.get("edges") or []
        fc_score = 86.0 + (8.0 if fc_edges else 0.0)
        if any(str(n.get("shape") or "") == "diamond" for n in fc_nodes):
            fc_score += 6.0
        _put("flowchart", fc_score, [f"Mermaid flowchart: {len(fc_nodes)} nút, {len(fc_edges)} cạnh"])
    # Structured JSON table
    if f.json_table and f.json_table.get("headers") and f.json_table.get("rows"):
        _put("table", 70.0, ["Bảng dữ liệu có cấu trúc rõ"])

    # Requested visual boost
    if requested_visual and requested_visual in {
        "horizontal_bar", "vertical_bar", "timeline", "pipeline",
        "funnel", "matrix_2x2", "flywheel", "pillars", "table",
    }:
        cur = cands.get(requested_visual, {"visual": requested_visual, "score": 0.0, "reasons": []})
        cur["score"] = round(min(100.0, max(cur["score"], 55.0) + 30.0), 1)
        cur["reasons"] = list(cur["reasons"]) + ["Người dùng yêu cầu trực tiếp loại hình này"]
        cands[requested_visual] = cur

    ordered = sorted(cands.values(), key=lambda x: (-x["score"], str(x["visual"])))
    return ordered


def _nice_axis_max(max_val: float) -> float:
    if max_val <= 0:
        return 1.0
    exp = math.floor(math.log10(max_val))
    base = 10 ** exp
    frac = max_val / base
    for step in (1.0, 1.2, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0):
        if frac <= step:
            return round(step * base, 6)
    return round(10.0 * base, 6)


def _build_source_citation(f: Features, evidence: dict[str, Any], evidence_status: str) -> str:
    ev_names = [Path(x).name for x in (evidence.get("files") or [])]
    if ev_names:
        cite = f"Nguồn: {', '.join(ev_names[:3])}"
        if evidence_status == "PARTIAL":
            cite += " + User-provided input [UNVERIFIED]"
        elif evidence_status == "CONFLICT":
            cite += " [CẦN ĐỐI CHIẾU — CONFLICT]"
        return cite
    src = f.source_file_name or "User-provided input"
    return f"Nguồn: User-provided input ({src}) [UNVERIFIED]"


def _build_diagram_draft(
    visual: str,
    f: Features,
    rules: dict[str, Any],
    evidence: dict[str, Any],
    evidence_status: str,
    complexity: dict[str, Any],
) -> dict[str, Any]:
    generic = (rules.get("visual_type_selection") or {}).get("generic_layouts") or {}
    layout = generic.get(visual, f"diagram_{visual}")
    vcfg = (rules.get("visual_type_selection") or {}).get(visual) or {}
    native_hint = vcfg.get("native_layout_hint")
    citation = _build_source_citation(f, evidence, evidence_status)
    title = f.title_hint or "Tổng quan"

    item_states: list[dict[str, Any]] = []
    draft: dict[str, Any] = {
        "layout": layout,
        "native_layout_hint": native_hint,
        "title": title,
        "subtitle": "",
        "source_citation": citation,
        "evidence_state": (
            "UNVERIFIED"
            if not evidence.get("provided")
            else (evidence_status if f.pairs else "OBSERVED")
        ),
        "diagram_provenance": {
            "recommended_visual": visual,
            "complexity_score": complexity["score"],
            "signals": complexity["signals_matched"],
            "item_states": item_states,
        },
        "speaker_notes": "",
    }
    if f.callout_hint:
        draft["callout"] = f.callout_hint

    if visual in {"horizontal_bar", "vertical_bar"}:
        pairs = f.pairs[:6] if len(f.pairs) <= 6 else f.pairs[:6]
        labels = [p["label"] for p in pairs]
        values = [p["value"] for p in pairs]
        unit = next((p.get("unit") for p in pairs if p.get("unit")), "")
        disp_vals = []
        for p in pairs:
            raw = str(p.get("raw_value") or p["value"])
            if unit and unit != "%" and unit.lower() not in raw.lower():
                disp_vals.append(f"{raw} {unit}")
            else:
                disp_vals.append(f"{raw}{unit}" if unit == "%" and not raw.endswith("%") else raw)
            item_states.append({
                "label": p["label"], "value": p["value"], "raw": p.get("raw_value"),
                "unit": p.get("unit", ""), "state": p.get("evidence_state", "UNVERIFIED"),
                "provenance": p.get("provenance", "input"),
            })
        axis_max = _nice_axis_max(max(values) if values else 1.0)
        draft["chart"] = {
            "labels": labels,
            "values": values,
            "display_values": disp_vals,
            "unit": unit,
            "axis_max": axis_max,
            "source_citation": citation,
        }
        draft["unit"] = unit
        draft["speaker_notes"] = (
            f"Biểu đồ {visual}: " + "; ".join(f"{lb} = {dv}" for lb, dv in zip(labels, disp_vals))
            + f". {citation}. Trạng thái kiểm chứng: {draft['evidence_state']}."
        )

    elif visual == "timeline":
        ms_list = f.milestones[:6]
        draft["milestones"] = [{"year": m["year"], "name": m["name"], "detail": m.get("detail", "")} for m in ms_list]
        for m in ms_list:
            item_states.append({"year": m["year"], "name": m["name"], "state": "OBSERVED", "provenance": "input"})
        draft["speaker_notes"] = (
            "Mốc thời gian: " + "; ".join(f"{m['year']} — {m['name']}" for m in ms_list) + f". {citation}."
        )

    elif visual == "pipeline":
        st_list = f.steps[:5]
        draft["stages"] = [{"step": s["step"], "name": s["name"], "detail": s.get("detail", "")} for s in st_list]
        for s in st_list:
            item_states.append({"step": s["step"], "name": s["name"], "state": "OBSERVED", "provenance": "input"})
        draft["speaker_notes"] = (
            "Các bước: " + " → ".join(f"{s['step']} {s['name']}" for s in st_list) + f". {citation}."
        )

    elif visual == "funnel":
        fn_list = f.funnel[:5]
        draft["funnel"] = [
            {
                "name": t["name"],
                "detail": t.get("detail", ""),
                "value": (f"{t['value']} {t['unit']}".strip() if t.get("unit") and str(t["value"]).find(str(t["unit"])) < 0 else str(t.get("value") or "")),
                "raw_value": t.get("value", ""),
                "value_num": t.get("value_num"),
                "unit": t.get("unit", ""),
            }
            for t in fn_list
        ]
        for t in fn_list:
            item_states.append({
                "name": t["name"], "value": t.get("value_num"), "unit": t.get("unit", ""),
                "state": "VERIFIED" if evidence_status == "VERIFIED" else "UNVERIFIED",
                "provenance": "input+evidence" if evidence_status == "VERIFIED" else "input",
            })
        draft["unit"] = fn_list[0].get("unit", "") if fn_list else ""
        draft["speaker_notes"] = (
            "Phễu: " + " → ".join(f"{t['name']} ({t.get('value')} {t.get('unit', '')})".strip() for t in fn_list)
            + f". {citation}."
        )

    elif visual == "matrix_2x2":
        mx = copy.deepcopy(f.matrix or {})
        draft["quadrants"] = mx.get("quadrants") or []
        draft["x_low"] = mx.get("x_low", "")
        draft["x_high"] = mx.get("x_high", "")
        draft["y_low"] = mx.get("y_low", "")
        draft["y_high"] = mx.get("y_high", "")
        if mx.get("x_axis"):
            draft["x_axis"] = mx["x_axis"]
        if mx.get("y_axis"):
            draft["y_axis"] = mx["y_axis"]
        for q in draft["quadrants"]:
            if q.get("name"):
                item_states.append({"name": q["name"], "players": q.get("players"), "state": "OBSERVED", "provenance": "input"})
        draft["speaker_notes"] = (
            f"Ma trận 2x2: trục X ({draft['x_low']} → {draft['x_high']}), trục Y ({draft['y_low']} → {draft['y_high']}). "
            + "; ".join(f"{q.get('name')}: {', '.join(q['players']) if isinstance(q.get('players'), list) else q.get('players')}" for q in draft["quadrants"] if q.get("name"))
            + f". {citation}."
        )

    elif visual == "flywheel":
        nodes = f.flywheel_nodes[:5]
        draft["flywheel_nodes"] = [{"label": n["label"]} for n in nodes]
        draft["flywheel_center"] = f.flywheel_center
        for n in nodes:
            item_states.append({"label": n["label"], "state": "OBSERVED", "provenance": "input"})
        draft["speaker_notes"] = (
            f"Vòng lặp {f.flywheel_center or ''}: " + " → ".join(n["label"] for n in nodes) + " → (quay lại). "
            + citation + "."
        )

    elif visual == "pillars":
        pls = f.pillars[:5]
        draft["pillars"] = [{"name": p["name"], "detail": p.get("detail", ""), "tags": p.get("tags", "")} for p in pls]
        for p in pls:
            item_states.append({"name": p["name"], "state": "OBSERVED", "provenance": "input"})
        draft["speaker_notes"] = "Trụ cột: " + "; ".join(p["name"] for p in pls) + f". {citation}."

    elif visual == "flowchart":
        fc = copy.deepcopy(f.flowchart or {})
        draft["flowchart"] = fc
        for n in fc.get("nodes") or []:
            if isinstance(n, dict):
                item_states.append({
                    "id": n.get("id"), "label": n.get("label"), "shape": n.get("shape"),
                    "state": "OBSERVED", "provenance": "mermaid:flowchart",
                })
        node_labels = [str(n.get("label") or "") for n in (fc.get("nodes") or []) if isinstance(n, dict)]
        draft["speaker_notes"] = (
            "Sơ đồ luồng Mermaid: " + "; ".join(node_labels[:6]) + f". {citation}."
        )

    elif visual == "table":
        if f.json_table:
            tbl = copy.deepcopy(f.json_table)
        elif f.tables:
            tbl = {"headers": f.tables[0]["headers"], "rows": f.tables[0]["rows"]}
        else:
            headers = ["Hạng mục", "Giá trị"]
            unit = f.units_seen[0] if f.units_seen else ""
            rows = [[p["label"], f"{p['raw_value']} {p.get('unit') or unit}".strip()] for p in f.pairs[:12]]
            tbl = {"headers": headers, "rows": rows}
        draft["table"] = tbl
        draft["speaker_notes"] = f"Bảng dữ liệu tổng hợp ({len(tbl.get('rows') or [])} dòng). {citation}."

    if visual != "table":
        if not draft.get("mermaid_source"):
            if f.mermaid_source:
                draft["mermaid_source"] = f.mermaid_source
            else:
                emitted = ma.emit_mermaid_from_draft(draft)
                if emitted:
                    draft["mermaid_source"] = emitted

    return draft


def plan_diagram(
    raw_text: str,
    structured: dict[str, Any] | None = None,
    evidence_path: str | Path | None = None,
    requested_visual: str | None = None,
    want_chart: bool = False,
    surface_mode: str | None = None,
    brand_mode: bool = False,
    source_file_name: str = "input",
    rules: dict[str, Any] | None = None,
    af_rules: dict[str, Any] | None = None,
) -> dict[str, Any]:
    rules = rules or _load_yaml(RULES_PATH)
    af_rules = af_rules or _load_yaml(AF_RULES_PATH)

    f = Features(raw_text=raw_text or "", source_file_name=source_file_name)
    blocks, cleaned_text = ma.extract_mermaid_blocks_and_strip(raw_text or "")
    mermaid_docs = [ma.parse_mermaid(blk) for blk in blocks]
    if structured:
        _extract_text_features(cleaned_text, structured, f)
    else:
        _extract_text_features(cleaned_text, None, f)
    f.raw_text = raw_text or ""
    if mermaid_docs:
        req_hint = requested_visual or (structured.get("requested_visual") if structured else None)
        _apply_mermaid_doc(mermaid_docs[0], f, req_hint)
        if len(mermaid_docs) > 1:
            f.mermaid_diagnostics.append({
                "severity": "WARNING",
                "code": "MM-MULTI-01",
                "line": 0,
                "message": f"Phát hiện {len(mermaid_docs)} block Mermaid; dùng block đầu tiên và bỏ qua {len(mermaid_docs) - 1} block còn lại.",
            })
    # Explicit overrides
    if requested_visual:
        f.requested_visual = requested_visual
    if want_chart:
        f.user_requested_chart = True
    if surface_mode:
        f.surface_mode = surface_mode
    if brand_mode:
        f.brand_mode = True
    if structured and structured.get("evidence_dir") and not evidence_path:
        evidence_path = structured["evidence_dir"]

    evidence = load_evidence(evidence_path)
    xc = cross_check_pairs(f, evidence)
    evidence_status = xc["status"]
    conflicts = xc["conflicts"]
    warnings = list(xc["warnings"])

    complexity = compute_complexity(f, rules)
    req_visual, unsupported_reason = _normalize_requested_visual(f.requested_visual, f)
    candidates = infer_visual_candidates(f, rules, req_visual)

    clarifications: list[dict[str, Any]] = []
    reasons: list[str] = []

    def _add_q(stage: str, field_name: str, question: str, options: list[str],
               suggested_default: str, why_blocking: str, blocking: bool = True) -> None:
        qid = f"Q{len(clarifications) + 1}"
        clarifications.append({
            "id": qid,
            "stage": stage,
            "field": field_name,
            "blocking": blocking,
            "question": question,
            "options": options,
            "suggested_default": suggested_default,
            "why_blocking": why_blocking,
        })

    # 1. surface_mode check for new brand/deck
    if f.brand_mode and not f.surface_mode:
        _add_q(
            "preflight",
            "surface_mode",
            "Deck doanh nghiệp/brand mới chưa chỉ định nền: bạn muốn dùng nền sáng (light), nền tối (dark), hay kết hợp (mixed)?",
            ["light", "dark", "mixed", "auto"],
            "light",
            "Quy tắc Pre-flight bắt buộc xác nhận surface_mode trước khi render deck brand mới.",
            blocking=True,
        )

    # 2. Conflicts
    for cf in conflicts:
        iv = cf.get("input_value") or {}
        ev = cf.get("evidence_value") or {}
        _add_q(
            "anti_fabrication",
            "evidence_metric",
            f"Số liệu '{cf['label']}' bị mâu thuẫn: input ghi {iv.get('raw', '?')} {iv.get('unit', '')} "
            f"nhưng {cf.get('evidence_source', 'nguồn đối chiếu')} ghi {ev.get('raw', '?')} {ev.get('unit', '')}. Chọn số nào?",
            [f"Dùng input: {iv.get('raw', '?')}", f"Dùng evidence: {ev.get('raw', '?')}", "Cung cấp số đúng"],
            "Cung cấp số đúng",
            "NO_SILENT_CONFLICT_RESOLUTION: cấm tự chọn 1 số khi 2 nguồn mâu thuẫn.",
            blocking=True,
        )

    # 2b. Primary kit (Mermaid) syntax / unsupported diagram type / series clarifications
    if f.unsupported_mermaid_type:
        _add_q(
            "diagram_gate",
            "chart_type",
            f"Loại Mermaid '{f.unsupported_mermaid_type}' chưa có layout native trên slide. Chọn loại tương đương (flowchart/timeline/quadrantChart/xychart-beta)?",
            ["flowchart (pipeline/pillars/flywheel)", "timeline", "quadrantChart", "xychart-beta"],
            "flowchart (pipeline/pillars/flywheel)",
            "Chưa hỗ trợ render native PPTX cho loại Mermaid này; không raster hóa ảnh.",
            blocking=True,
        )
    elif f.mermaid_errors:
        for err in f.mermaid_errors[:3]:
            _add_q(
                "diagram_gate",
                "mermaid_syntax",
                f"Lỗi Mermaid IR: {err}. Bạn muốn sửa cú pháp Mermaid hay chuyển sang mô tả/slide định tính?",
                ["Sửa cú pháp Mermaid", "Chuyển sang statement/bullets"],
                "Sửa cú pháp Mermaid",
                "SLIDE-DIAG-03: không thể render khi Mermaid IR lỗi cú pháp.",
                blocking=True,
            )
    if f.xychart_line_only:
        _add_q(
            "diagram_gate",
            "chart_type",
            "xychart chỉ có series 'line' (đường xu hướng) — bị chặn mặc định theo NO_EXTRAPOLATION. Đổi sang cột (bar) hay dùng bảng?",
            ["Chuyển sang bar (cột)", "Dùng bảng (table)"],
            "Chuyển sang bar (cột)",
            "Vẽ đường xu hướng không có căn cứ là bịa ngoại suy; cần xác nhận người dùng.",
            blocking=True,
        )
    if f.xychart_multi_series:
        _add_q(
            "diagram_gate",
            "chart_type",
            "xychart có nhiều series bar (>1) chưa hỗ trợ trên 1 trục. Chọn 1 series, tách slide hay dùng bảng?",
            ["Chọn 1 series", "Tách nhiều slide", "Dùng bảng (table)"],
            "Dùng bảng (table)",
            "Nhiều series cần xác nhận cách trình bày để không trộn ý nghĩa/đơn vị.",
            blocking=True,
        )

    # 3. Unsupported explicit visual request
    if unsupported_reason:
        _add_q(
            "diagram_gate",
            "chart_type",
            f"{unsupported_reason} Bạn muốn dùng loại nào?",
            ["horizontal_bar", "vertical_bar", "table"],
            "table",
            "Loại hình yêu cầu không nằm trong bộ quy tắc vẽ an toàn; cần xác nhận phương án thay thế.",
            blocking=True,
        )

    # 4. Explicit numeric chart request but no numeric data
    explicit_numeric = bool(
        f.user_requested_chart
        or (req_visual in {"horizontal_bar", "vertical_bar", "funnel"})
    )
    if explicit_numeric and not f.pairs:
        _add_q(
            "diagram_gate",
            "evidence_metric",
            "Yêu cầu vẽ biểu đồ số nhưng input/evidence không có số liệu theo hạng mục. Bạn muốn cung cấp số liệu (giá trị + đơn vị + nguồn) hay chuyển sang slide định tính?",
            ["Cung cấp số liệu", "Chuyển sang slide định tính (statement/bullets)"],
            "Cung cấp số liệu",
            "Vẽ biểu đồ số khi thiếu dữ liệu sẽ vi phạm NO_INVENTED_NUMBERS.",
            blocking=True,
        )

    # Determine top candidate
    top = candidates[0] if candidates else {"visual": "statement", "score": 0.0, "reasons": []}
    second = candidates[1] if len(candidates) > 1 else None
    top_visual = top["visual"]
    top_score = float(top["score"])
    margin_cfg = float(((rules.get("decision_gate") or {}).get("tie_break") or {}).get("min_margin", 12))

    # Tie check among real diagram types (excluding table fallback unless tied with diagram)
    real_diagram_types = {"horizontal_bar", "vertical_bar", "timeline", "pipeline", "funnel", "matrix_2x2", "flywheel", "pillars", "flowchart"}
    if (
        second
        and top_visual in real_diagram_types
        and second["visual"] in real_diagram_types
        and top_score >= 55
        and float(second["score"]) >= 55
        and (top_score - float(second["score"])) < margin_cfg
        and req_visual is None
    ):
        _add_q(
            "diagram_gate",
            "chart_type",
            f"Hai loại hình đều phù hợp ({top_visual} {top_score} điểm vs {second['visual']} {second['score']} điểm). Bạn muốn vẽ dạng nào?",
            [top_visual, second["visual"]],
            top_visual,
            "Hai loại hình chênh điểm < min_margin (12) -> cần người dùng chốt để tránh chọn sai ý đồ giải thích.",
            blocking=True,
        )

    # Validate data sufficiency for top visual
    numeric_pairs = list(f.pairs)
    if (
        len(numeric_pairs) > 6
        and top_visual in {"horizontal_bar", "vertical_bar", "table"}
        and not any(q["field"] in {"too_many_categories", "chart_type"} and ">6" in q["question"] for q in clarifications)
    ):
        _add_q(
            "diagram_gate",
            "too_many_categories",
            f"Có {len(numeric_pairs)} hạng mục (>6). Bạn muốn tách thành 2 slide, dùng bảng đầy đủ, hay giữ Top 6 + Other?",
            ["Dùng bảng (table)", "Tách thành 2 slide", "Giữ Top 6 + Other"],
            "Dùng bảng (table)",
            "Nhồi >6 mục trên 1 slide biểu đồ vi phạm quy tắc mật độ (tối đa 5–6 nút/slide).",
            blocking=True,
        )
    if (
        f.flowchart
        and len(f.flowchart.get("nodes") or []) > 6
        and not any(q["field"] == "too_many_categories" and "nút" in q["question"] for q in clarifications)
    ):
        _add_q(
            "diagram_gate",
            "too_many_categories",
            f"Sơ đồ luồng có {len(f.flowchart.get('nodes') or [])} nút (>6). Bạn muốn tách thành 2 slide hay giữ 6 nút chính?",
            ["Tách thành 2 slide", "Giữ 6 nút chính"],
            "Tách thành 2 slide",
            "Nhồi >6 nút trên 1 slide làm tràn/mất chữ sơ đồ.",
            blocking=True,
        )
    if top_visual in {"horizontal_bar", "vertical_bar"}:
        units = [p.get("unit", "") for p in numeric_pairs if p.get("unit")]
        unique_units = list(dict.fromkeys(units))
        if len(numeric_pairs) < 2 and not explicit_numeric:
            pass
        elif numeric_pairs:
            if len(unique_units) > 1:
                _add_q(
                    "diagram_gate",
                    "chart_type",
                    f"Dữ liệu trộn {len(unique_units)} đơn vị khác nhau ({', '.join(unique_units)}). Bạn muốn chuyển sang bảng hay tách nhiều biểu đồ nhỏ?",
                    ["Dùng bảng (table)", "Tách nhiều biểu đồ nhỏ"],
                    "Dùng bảng (table)",
                    "Trộn đơn vị không tương thích trên cùng 1 trục gây hiểu sai (not_suitable_when_any).",
                    blocking=True,
                )
            if any(not p.get("unit") for p in numeric_pairs):
                _add_q(
                    "diagram_gate",
                    "unit",
                    "Biểu đồ số bị thiếu đơn vị đo cho một hoặc nhiều hạng mục. Đơn vị đo là gì (vd: %, tỷ VND, người)?",
                    unique_units if unique_units else ["%", "VND", "người", "lượt"],
                    unique_units[0] if unique_units else "%",
                    "SLIDE-FACT-13: biểu đồ số thiếu đơn vị sẽ không thể hiểu đúng nghĩa.",
                    blocking=True,
                )

    elif top_visual == "timeline":
        if len(f.milestones) < 3:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                "Timeline cần ít nhất 3 mốc thời gian kèm mô tả. Hiện chưa đủ dữ liệu — bạn bổ sung mốc hay chuyển sang statement/bullets?",
                ["Bổ sung mốc thời gian", "Chuyển sang statement/bullets"],
                "Bổ sung mốc thời gian",
                "Không được bịa mốc/năm (NO_INVENTED_DIAGRAM_STRUCTURE).",
                blocking=True,
            )
        elif len(f.milestones) > 6:
            _add_q(
                "diagram_gate",
                "too_many_categories",
                f"Timeline có {len(f.milestones)} mốc (>6). Tách thành 2 slide hay rút gọn còn 6 mốc chính?",
                ["Tách thành 2 slide", "Rút gọn còn 6 mốc chính"],
                "Tách thành 2 slide",
                "Quá nhiều mốc trên 1 trục gây chồng nhãn và slop.",
                blocking=True,
            )

    elif top_visual == "pipeline":
        if len(f.steps) < 3:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                "Pipeline cần ít nhất 3 bước rõ ràng. Bạn bổ sung các bước hay chuyển sang bullets?",
                ["Bổ sung các bước", "Chuyển sang bullets"],
                "Bổ sung các bước",
                "Không được tự tạo bước ngoài nguồn (NO_INVENTED_DIAGRAM_STRUCTURE).",
                blocking=True,
            )
        elif not f.step_order_explicit and not f.order_cues:
            _add_q(
                "diagram_gate",
                "relationship_order",
                "Nguồn liệt kê rời rạc nhưng chưa nêu thứ tự thực hiện. Các bước này diễn ra theo thứ tự nào?",
                ["Giữ đúng thứ tự đã liệt kê", "Tôi sẽ cung cấp thứ tự đúng", "Không vẽ mũi tên nối"],
                "Tôi sẽ cung cấp thứ tự đúng",
                "NO_INVENTED_RELATIONSHIPS: cấm tự nối mũi tên quy trình khi nguồn không nêu thứ tự.",
                blocking=True,
            )
        elif len(f.steps) > 5:
            _add_q(
                "diagram_gate",
                "too_many_categories",
                f"Pipeline có {len(f.steps)} bước (>5). Tách 2 slide hay gom nhóm thành 5 bước chính?",
                ["Tách thành 2 slide", "Gom nhóm còn 5 bước chính"],
                "Tách thành 2 slide",
                "Vượt mật độ 5 thẻ/slide gây tràn chữ.",
                blocking=True,
            )

    elif top_visual == "funnel":
        missing_val = [t for t in f.funnel if t.get("value_num") is None]
        if len(f.funnel) < 3:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                "Phễu cần ít nhất 3 tầng. Bổ sung tầng hay đổi sang cột ngang/bullets?",
                ["Bổ sung tầng phễu", "Chuyển sang biểu đồ cột/bullets"],
                "Bổ sung tầng phễu",
                "Không đủ tầng theo quy tắc funnel (3–5 tầng).",
                blocking=True,
            )
        elif missing_val:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                f"Có {len(missing_val)} tầng phễu thiếu giá trị số. Bạn cung cấp giá trị + đơn vị cho từng tầng hay dùng sơ đồ định tính?",
                ["Cung cấp giá trị tầng", "Chuyển sang cột ngang/bullets"],
                "Cung cấp giá trị tầng",
                "YAML required_fields của funnel cần value; thiếu giá trị dễ dẫn tới bịa số.",
                blocking=True,
            )
        elif f.funnel_monotonic is False:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                "Giá trị các tầng phễu không giảm dần theo thứ tự (tầng sau lớn hơn tầng trước). Bạn xác nhận lại thứ tự hoặc giá trị?",
                ["Xác nhận lại thứ tự/giá trị", "Chuyển sang biểu đồ cột"],
                "Xác nhận lại thứ tự/giá trị",
                "Phễu thu hẹp phải giảm dần; tăng dần là bất thường dữ liệu.",
                blocking=True,
            )
        if f.funnel and any(not t.get("unit") for t in f.funnel):
            _add_q(
                "diagram_gate",
                "unit",
                "Các tầng phễu thiếu đơn vị đo. Đơn vị là gì (vd: khách hàng, lượt, tỷ VND)?",
                ["khách hàng", "lượt", "VND"],
                "khách hàng",
                "SLIDE-FACT-13: giá trị phễu cần đơn vị rõ ràng.",
                blocking=True,
            )

    elif top_visual == "matrix_2x2":
        mx = f.matrix or {}
        missing_axes = [k for k in ("x_low", "x_high", "y_low", "y_high") if not mx.get(k)]
        if not f.matrix_detected or missing_axes:
            _add_q(
                "diagram_gate",
                "matrix_axes",
                "Ma trận 2x2 cần đủ 2 nhãn trục (thấp→cao cho X và Y) và phân vị từng đối tượng vào 4 góc. Bạn bổ sung nhãn trục/phân vị còn thiếu?",
                ["Bổ sung nhãn trục & phân vị", "Chuyển sang bảng/bullets"],
                "Bổ sung nhãn trục & phân vị",
                "Cấm tự đặt trục hoặc tự xếp đối tượng vào góc phần tư (NO_INVENTED_DIAGRAM_STRUCTURE).",
                blocking=True,
            )

    elif top_visual == "flywheel":
        if len(f.flywheel_nodes) < 3 or not f.cycle_cues:
            _add_q(
                "diagram_gate",
                "relationship_order",
                "Vòng lặp (flywheel) cần ít nhất 3 nút và nguồn xác nhận quan hệ chu trình/feedback. Bạn bổ sung mô tả vòng lặp?",
                ["Bổ sung mô tả vòng lặp", "Chuyển sang pipeline/bullets"],
                "Bổ sung mô tả vòng lặp",
                "NO_INVENTED_RELATIONSHIPS: cấm tự nối các ý rời rạc thành vòng lặp.",
                blocking=True,
            )
        elif not f.flywheel_center:
            _add_q(
                "diagram_gate",
                "flywheel_center",
                "Flywheel thiếu nhãn trung tâm (tên nền tảng/mục tiêu cốt lõi). Nhãn trung tâm là gì?",
                ["Dùng tên sản phẩm/công ty trong nguồn", "Tôi sẽ cung cấp nhãn trung tâm", "Bỏ nhãn trung tâm"],
                "Tôi sẽ cung cấp nhãn trung tâm",
                "required_fields của flywheel yêu cầu flywheel_center.",
                blocking=True,
            )

    elif top_visual == "pillars":
        if len(f.pillars) < 3:
            _add_q(
                "diagram_gate",
                "evidence_metric",
                "Sơ đồ trụ cột cần 3–5 trụ cột. Bạn bổ sung danh sách trụ cột hay giữ dạng bullets?",
                ["Bổ sung trụ cột", "Giữ dạng bullets"],
                "Giữ dạng bullets",
                "Không đủ cấu trúc trụ cột để vẽ.",
                blocking=True,
            )

    # Missing evidence_dir -> non-blocking notice when numeric data exists
    if f.pairs and not evidence.get("provided"):
        _add_q(
            "anti_fabrication",
            "source_citation",
            "Không có evidence_dir để đối chiếu chéo — số liệu từ input sẽ được gắn nhãn UNVERIFIED kèm nguồn 'User-provided input'. Bạn có muốn bổ sung tệp đối chiếu để nâng lên VERIFIED không?",
            ["Tiếp tục với nhãn UNVERIFIED", "Cung cấp evidence_dir"],
            "Tiếp tục với nhãn UNVERIFIED",
            "",
            blocking=False,
        )

    blocking_any = any(q.get("blocking") for q in clarifications)

    # Reason chain
    if complexity["is_high_complexity"]:
        reasons.append(
            f"Độ phức tạp cao ({complexity['score']}/100 >= {complexity['min_score']}): "
            + ", ".join(complexity["signals_matched"])
        )
    else:
        reasons.append(
            f"Độ phức tạp {complexity['level']} ({complexity['score']}/100 < {complexity['min_score']})"
            + (" — nhưng người dùng yêu cầu trực quan hóa" if (f.user_requested_chart or f.requested_visual) else "")
        )

    # Decide suitability and recommended visual / fallback
    suitable = False
    recommended_visual = top_visual
    fallback_mode: str | None = None
    diagram_draft: dict[str, Any] | None = None

    eligible_to_draw = (
        complexity["is_high_complexity"]
        or f.user_requested_chart
        or bool(req_visual)
        or f.explicit_diagram_request
    )

    if not eligible_to_draw:
        suitable = False
        if len(f.pairs) == 1:
            recommended_visual = "hero_metric"
            fallback_mode = "single_metric"
            reasons.append("Chỉ có 1 con số đơn lẻ -> dùng hero_metric hoặc câu khẳng định lớn, không vẽ trục/bars")
        else:
            recommended_visual = "statement"
            fallback_mode = "unsuited_narrative"
            reasons.append("Không có cấu trúc so sánh/thứ tự đủ phức tạp -> giữ statement/bullets")
    elif blocking_any:
        suitable = False
        fallback_mode = "clarification_required"
        reasons.append("Có câu hỏi blocking=true trong clarifications -> dừng chờ người dùng xác nhận trước khi vẽ")
        missing_numeric = any(q["field"] == "evidence_metric" and "số liệu" in q["question"].lower() for q in clarifications)
        if missing_numeric and not numeric_pairs:
            recommended_visual = "statement"
        elif unsupported_reason or any(q["field"] in {"evidence_metric", "chart_type"} for q in clarifications):
            recommended_visual = top_visual if top_visual in real_diagram_types or top_visual == "table" else "statement"
    elif top_visual not in real_diagram_types and top_visual not in {"table"}:
        suitable = False
        recommended_visual = "statement"
        fallback_mode = "unsuited_narrative"
        reasons.append("Không có loại hình biểu đồ/sơ đồ phù hợp với cấu trúc hiện tại")
    else:
        # Check required fields by visual type
        req_ok = True
        if top_visual in {"horizontal_bar", "vertical_bar"}:
            non_year = list(f.pairs)
            if len(non_year) < 2:
                req_ok = False
                reasons.append("Không đủ >=2 cặp nhãn–giá trị để vẽ biểu đồ cột")
            else:
                reasons.append(
                    f"Phù hợp vẽ {top_visual}: {len(non_year)} hạng mục cùng đơn vị "
                    f"'{next((p.get('unit') for p in non_year if p.get('unit')), '')}'"
                )
        elif top_visual == "timeline":
            req_ok = len(f.milestones) >= 3
            if req_ok:
                reasons.append(f"Phù hợp vẽ timeline: {len(f.milestones)} mốc thời gian có mô tả")
        elif top_visual == "pipeline":
            req_ok = len(f.steps) >= 3 and (f.step_order_explicit or f.order_cues)
            if req_ok:
                reasons.append(f"Phù hợp vẽ pipeline: {len(f.steps)} bước có tín hiệu thứ tự")
        elif top_visual == "funnel":
            req_ok = len(f.funnel) >= 3 and all(t.get("value_num") is not None for t in f.funnel)
            if req_ok:
                reasons.append(f"Phù hợp vẽ funnel: {len(f.funnel)} tầng thu hẹp có giá trị")
        elif top_visual == "matrix_2x2":
            mx = f.matrix or {}
            req_ok = bool(f.matrix_detected and all(mx.get(k) for k in ("x_low", "x_high", "y_low", "y_high")))
            if req_ok:
                reasons.append("Phù hợp vẽ ma trận 2x2: đủ nhãn trục và phân vị đối tượng")
        elif top_visual == "flywheel":
            req_ok = len(f.flywheel_nodes) >= 3 and bool(f.cycle_cues and f.flywheel_center)
            if req_ok:
                reasons.append(f"Phù hợp vẽ flywheel: {len(f.flywheel_nodes)} nút vòng lặp + nhãn trung tâm")
        elif top_visual == "pillars":
            req_ok = len(f.pillars) >= 3
            if req_ok:
                reasons.append(f"Phù hợp vẽ pillars: {len(f.pillars)} trụ cột song song")
        elif top_visual == "flowchart":
            fc_nodes = (f.flowchart or {}).get("nodes") or []
            fc_edges = (f.flowchart or {}).get("edges") or []
            req_ok = len(fc_nodes) >= 2 and len(fc_edges) >= 1
            if req_ok:
                reasons.append(f"Phù hợp vẽ flowchart Mermaid: {len(fc_nodes)} nút, {len(fc_edges)} cạnh")
            else:
                reasons.append("Flowchart cần >=2 nút và >=1 cạnh có hướng")

        elif top_visual == "table":
            req_ok = bool(f.tables or f.json_table or f.pairs)
            if req_ok:
                reasons.append("Phù hợp dùng bảng (nhiều đơn vị hoặc cấu trúc bảng rõ)")

        if req_ok:
            suitable = True
            recommended_visual = top_visual
            if evidence_status == "VERIFIED":
                reasons.append(f"Nguồn số liệu đã đối chiếu VERIFIED với evidence_dir ({', '.join(xc['evidence_sources'][:3])})")
            elif f.pairs:
                reasons.append("Số liệu từ input gắn UNVERIFIED (không có evidence_dir đối chiếu)")
            diagram_draft = _build_diagram_draft(top_visual, f, rules, evidence, evidence_status, complexity)
        else:
            suitable = False
            fallback_mode = "insufficient_structure"
            recommended_visual = "table" if (f.tables or f.pairs) else "statement"
            reasons.append("Thiếu trường bắt buộc của loại hình -> fallback sang bảng/statement")

    # Determine overall evidence_status string
    overall_state = evidence_status if f.pairs else "NOT_REQUIRED"

    # Anti-fabrication summary
    anti_fab = {
        "hard_rule_violations": [],
        "warnings": warnings,
        "conflicts": conflicts,
        "evidence_status": overall_state,
        "facts": [
            {
                "label": p["label"],
                "value": p["value"],
                "raw_value": p.get("raw_value"),
                "unit": p.get("unit", ""),
                "evidence_state": p.get("evidence_state", "UNVERIFIED"),
                "provenance": p.get("provenance", "input"),
                "source": p.get("source", "User-provided input"),
            }
            for p in f.pairs
        ],
        "evidence_sources": xc["evidence_sources"],
    }
    if conflicts:
        anti_fab["hard_rule_violations"].append("NO_SILENT_CONFLICT_RESOLUTION")
    if any(q["field"] == "unit" and q["blocking"] for q in clarifications):
        anti_fab["hard_rule_violations"].append("NO_INVENTED_UNITS_OR_AXES")

    clarif_status = "NEEDS_CLARIFICATION" if clarifications else "CLEAR"

    plan = {
        "version": "1.1",
        "generated_at": _now_iso(),
        "source": source_file_name,
        "input_summary": _clean_label(raw_text or "")[:180],
        "complexity": complexity,
        "suitable_for_diagram": suitable,
        "recommended_visual": recommended_visual,
        "recommended_layout": (
            ((rules.get("visual_type_selection") or {}).get("generic_layouts") or {}).get(recommended_visual)
            if recommended_visual in real_diagram_types or recommended_visual == "table"
            else recommended_visual
        ),
        "fallback_mode": fallback_mode,
        "reason": reasons,
        "visual_candidates": candidates,
        "evidence_status": overall_state,
        "evidence_dir": str(evidence_path) if evidence_path else None,
        "anti_fabrication": anti_fab,
        "mermaid_ir": {
            "primary_kit": "mermaid",
            "diagram_type": f.mermaid_diagram_type,
            "source": (
                f.mermaid_source
                or (diagram_draft.get("mermaid_source") if isinstance(diagram_draft, dict) else "")
                or ""
            ),
            "directives": dict(f.mermaid_directives),
            "diagnostics": f.mermaid_diagnostics,
        },
        "diagram_draft": diagram_draft,
        "clarifications": clarifications,
        "clarification_status": clarif_status,
        "blocking": blocking_any,
    }
    return plan


# ---------------------------------------------------------------------------
# Spec injection
# ---------------------------------------------------------------------------

def inject_slide_into_spec(
    spec: dict[str, Any],
    plan: dict[str, Any],
    slide_index: int | None = None,
    section: str = "",
) -> dict[str, Any]:
    """Return a new slide_spec dict with the grounded diagram slide injected/updated."""
    if plan.get("blocking"):
        raise ValueError("Cannot inject slide while plan has blocking clarifications.")
    draft = plan.get("diagram_draft")
    if not plan.get("suitable_for_diagram") or not draft:
        raise ValueError("Plan is not suitable_for_diagram; refusing to inject diagram slide.")

    out = copy.deepcopy(spec)
    slides = list(out.get("slides") or [])
    new_slide: dict[str, Any] = copy.deepcopy(draft)
    new_slide["section"] = section or new_slide.get("section") or ""
    new_slide["title_kind"] = new_slide.get("title_kind") or "action_title"

    if slide_index is not None and 1 <= slide_index <= len(slides):
        idx = slide_index
        existing = slides[idx - 1]
        if existing.get("section") and not new_slide.get("section"):
            new_slide["section"] = existing["section"]
        slides[idx - 1] = new_slide
    else:
        slides.append(new_slide)
        idx = len(slides)

    for i, sl in enumerate(slides, start=1):
        sl["index"] = i
    out["slides"] = slides
    return out


# ---------------------------------------------------------------------------
# Input loading + CLI
# ---------------------------------------------------------------------------

def _load_input_file(input_path: Path) -> tuple[str, dict[str, Any] | None]:
    """Return (raw_text, structured_dict_or_request_meta)."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    suffix = input_path.suffix.lower()
    if suffix == ".json":
        data = json.loads(input_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and ("slides" in data and isinstance(data["slides"], list)):
            # slide_spec as input: dump textual content
            chunks: list[str] = []
            for sl in data["slides"]:
                chunks.append(f"# {sl.get('title', '')}")
                if sl.get("subtitle"):
                    chunks.append(str(sl["subtitle"]))
                for b in sl.get("bullets") or []:
                    chunks.append(f"- {b}")
            return "\n".join(chunks), {"title": (data.get("slides") or [{}])[0].get("title", "")}
        if isinstance(data, dict) and ("brief" in data or "source_content" in data or data.get("mode") in {"GUARD", "FIX"}):
            text = str(data.get("source_content") or data.get("brief") or data.get("text") or "")
            meta = {
                k: data.get(k)
                for k in (
                    "brief", "evidence_dir", "style_id", "surface_mode", "brand",
                    "brand_kit_path", "corporate_theme", "requested_visual",
                    "want_chart", "user_requested_chart", "callout", "title",
                )
                if k in data
            }
            return text, meta
        if isinstance(data, dict):
            text = str(data.get("text") or data.get("source_content") or data.get("brief") or "")
            return text, data
        return json.dumps(data, ensure_ascii=False), None
    if suffix in {".csv", ".tsv"}:
        text = input_path.read_text(encoding="utf-8", errors="ignore")
        # Convert CSV to markdown table for unified parser
        delim = "\t" if suffix == ".tsv" else ","
        rows = [r for r in csv.reader(text.splitlines(), delimiter=delim) if any(c.strip() for c in r)]
        if rows:
            md = [f"# {input_path.stem}"]
            md.append("| " + " | ".join(rows[0]) + " |")
            md.append("| " + " | ".join("---" for _ in rows[0]) + " |")
            for r in rows[1:]:
                md.append("| " + " | ".join(r) + " |")
            return "\n".join(md), None
        return text, None
    return input_path.read_text(encoding="utf-8", errors="ignore"), None


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="Score complexity, assess diagram suitability, and emit diagram_plan.json + clarifications.json.")
    parser.add_argument("--input", required=True, help="Path to text/md/json/csv input or brief.")
    parser.add_argument("--evidence", default="", help="Path to evidence file or directory (CSV/JSON/MD/YAML).")
    parser.add_argument("--requested-visual", default="", help="Explicit requested visual type (e.g. horizontal_bar, timeline, pipeline, funnel, matrix, flywheel).")
    parser.add_argument("--want-chart", action="store_true", help="User explicitly asked for a numeric chart/diagram.")
    parser.add_argument("--surface-mode", default="", help="light | dark | mixed | auto (required for new brand decks).")
    parser.add_argument("--brand-mode", action="store_true", help="Mark request as new brand/corporate deck (enforces surface_mode check).")
    parser.add_argument("--out-plan", default=str(DEFAULT_PLAN_PATH), help="Output diagram_plan.json path.")
    parser.add_argument("--out-clarifications", default=str(DEFAULT_CLARIFICATIONS_PATH), help="Output clarifications.json path.")
    parser.add_argument("--inject-into", default="", help="Optional slide_spec.json path to inject diagram slide into.")
    parser.add_argument("--out-spec", default="", help="Output path for injected slide_spec.json (default: .anti-slop/slide_spec_with_diagram.json).")
    parser.add_argument("--slide-index", type=int, default=0, help="1-based slide index to replace when injecting (0 = append).")
    parser.add_argument("--section", default="", help="Optional section label for injected slide.")
    parser.add_argument("--no-write", action="store_true", help="Do not write output files.")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    raw_text, structured = _load_input_file(input_path)
    evidence_arg = args.evidence or None
    if not evidence_arg and structured and structured.get("evidence_dir"):
        ev_cand = Path(str(structured["evidence_dir"]))
        if not ev_cand.is_absolute():
            ev_cand = input_path.parent / ev_cand
            if not ev_cand.exists():
                ev_cand = ROOT / str(structured["evidence_dir"])
        evidence_arg = str(ev_cand)

    req_visual = args.requested_visual or (str(structured.get("requested_visual")) if structured and structured.get("requested_visual") else "")
    want_chart = bool(args.want_chart or (structured and (structured.get("want_chart") or structured.get("user_requested_chart"))))
    surface_mode = args.surface_mode or (str(structured.get("surface_mode")) if structured and structured.get("surface_mode") else "")
    brand_mode = bool(args.brand_mode or (structured and any(k in structured for k in ("brand", "brand_kit_path", "corporate_theme"))))

    plan = plan_diagram(
        raw_text=raw_text,
        structured=structured,
        evidence_path=evidence_arg,
        requested_visual=req_visual or None,
        want_chart=want_chart,
        surface_mode=surface_mode or None,
        brand_mode=brand_mode,
        source_file_name=input_path.name,
    )

    clarification_doc = {
        "status": plan["clarification_status"],
        "stage": (
            plan["clarifications"][0]["stage"] if plan["clarifications"] else "diagram_gate"
        ),
        "blocking": plan["blocking"],
        "generated_at": plan["generated_at"],
        "source_plan": str(Path(args.out_plan)),
        "questions": plan["clarifications"],
        "resolved": [],
    }

    injected_path: str | None = None
    if args.inject_into:
        if plan["blocking"]:
            injected_path = None
        else:
            spec_path = Path(args.inject_into).resolve()
            spec = json.loads(spec_path.read_text(encoding="utf-8"))
            if plan.get("suitable_for_diagram") and plan.get("diagram_draft"):
                out_spec = inject_slide_into_spec(
                    spec, plan, slide_index=args.slide_index or None, section=args.section
                )
                dest = Path(args.out_spec).resolve() if args.out_spec else (ROOT / ".anti-slop" / "slide_spec_with_diagram.json")
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_text(json.dumps(out_spec, ensure_ascii=False, indent=2), encoding="utf-8")
                injected_path = str(dest)

    if not args.no_write:
        plan_path = Path(args.out_plan)
        if not plan_path.is_absolute():
            plan_path = ROOT / plan_path
        plan_path.parent.mkdir(parents=True, exist_ok=True)
        plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

        clar_path = Path(args.out_clarifications)
        if not clar_path.is_absolute():
            clar_path = ROOT / clar_path
        clar_path.parent.mkdir(parents=True, exist_ok=True)
        clar_path.write_text(json.dumps(clarification_doc, ensure_ascii=False, indent=2), encoding="utf-8")

    summary = {
        "complexity_score": plan["complexity"]["score"],
        "is_high_complexity": plan["complexity"]["is_high_complexity"],
        "suitable_for_diagram": plan["suitable_for_diagram"],
        "recommended_visual": plan["recommended_visual"],
        "recommended_layout": plan.get("recommended_layout"),
        "evidence_status": plan["evidence_status"],
        "clarification_status": plan["clarification_status"],
        "blocking": plan["blocking"],
        "questions": len(plan["clarifications"]),
        "out_plan": str(Path(args.out_plan)) if not args.no_write else None,
        "out_clarifications": str(Path(args.out_clarifications)) if not args.no_write else None,
        "injected_spec": injected_path,
        "reason": plan["reason"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
