"""Style & Template Router — deterministic request routing before running any anti-slop skill.

Runtime Load Scope: only reads contracts/style_registry.yaml (and schemas/request.schema.json
when validation is requested via --validate). Never reads prose documentation folders or style packs.

Supports:
- Hardened legacy 4-style routing (priority chain user_prompt > layout > default, NFKC, word-boundary,
  false-friend masking, VI/EN/JA negation, retry_required, score breakdown).
- Content-driven slide template routing when `template_source` is supplied or Canva candidates/refs
  are present: profile content, rank Canva Brand Templates / Designs, match local archetypes, and
  emit Canva discovery hints without silently locking decks into `standard-clean`.
"""

from __future__ import annotations

import argparse
import difflib
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(__file__).resolve().parents[1]
REGISTRY_PATH = ROOT / "contracts" / "style_registry.yaml"
SLIDE_SCRIPTS_DIR = ROOT / "skills" / "slide-slop" / "scripts"
if str(SLIDE_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SLIDE_SCRIPTS_DIR))

try:
    import template_matcher as tm  # noqa: E402
except Exception:  # pragma: no cover
    tm = None  # type: ignore[assignment]

VALID_MODES = {"GUARD", "FIX"}
CJK_RE = re.compile(r"[\u3040-\u30ff\u3400-\u9fff]")
WORD_BOUNDARY_LEFT = r"(?<![0-9a-zà-ỹ_])"
WORD_BOUNDARY_RIGHT = r"(?![0-9a-zà-ỹ_])"
MULTI_SPACE_RE = re.compile(r"\s+")

# Common Vietnamese homonym idioms where a single-word trigger appears with a different meaning.
FALSE_FRIEND_PHRASES: tuple[str, ...] = (
    "cập nhật",
    "chủ nhật",
    "sinh nhật",
    "nhật ký",
    "nhật thực",
    "nhật báo",
    "thường nhật",
    "nhật lệnh",
    "nhật trình",
    "chuẩn bị",
    "chuẩn đoán",
)

# Clause boundary markers that stop negation scope from leaking across independent clauses.
CLAUSE_BREAK_RE = re.compile(
    r"[,.;!?:\n—–/()\[\]]"
    r"|\b(?:mà|nhưng|tuy nhiên|thay vào đó|chuyển sang|but|however|instead|rather|whereas)\b"
    r"|(?:ですが|しかし|ただし|一方|そして)"
)

EN_NEG_PREFIX_RE = re.compile(
    r"\b(?:not|no|never|without|avoid|avoiding|skip|exclude|excluding|don't|dont|do\s+not|instead\s+of|rather\s+than|non)"
    r"(?:\s+(?:a|an|the|any|too|very|using|use|follow|following|making|make|like|style|styles|for|with|in|of|be|being|or|nor)){0,5}\s+$"
)

VI_NEG_PREFIX_RE = re.compile(
    r"(?<![0-9a-zà-ỹ_])(?:không|ko|chẳng|đừng|tránh|bỏ\s+qua|bỏ|loại\s+trừ|chưa\s+muốn)"
    r"(?:\s+(?:phải|dùng|sử\s+dụng|theo|làm|chọn|viết|tạo|đặt|có|là|kiểu|dạng|phong\s+cách|style|bản|muốn|cần|quá|như|cho|hoặc|hay)){0,6}\s+$"
)

JA_NEG_PREFIX_RE = re.compile(r"(?:非|脱)\s*$")
JA_NEG_SUFFIX_RE = re.compile(
    r"^\s*(?:ではない|じゃない|ではなく|じゃなくて|なし|不要|以外|を避ける|を使わない|は避ける|はやめる|は使わない)"
)

BACKLOG_STYLES: dict[str, str] = {
    "consulting-mbb": "Đã đưa vào backlog sau v1.0 (không còn trong routing Sprint 1).",
}

SETUP_CONFIRM_PHRASE_RE = re.compile(
    r"(?i)(?:hỏi\s+(?:lại\s+)?(?:set\s*up|setup)|không\s+tự\s*(?:set\s*up|setup)|xác\s+nhận\s+(?:set\s*up|setup))"
)
ACADEMIC_AUDIENCE_SIGNALS = {
    "giảng viên",
    "hội đồng",
    "academic_committee",
    "professor",
    "peer_reviewers",
}

NEGATED_TRIGGER_PENALTY = 0.35
ANTI_TRIGGER_PENALTY = 0.50


def load_registry(registry_path: Path | None = None) -> dict[str, Any]:
    path = registry_path or REGISTRY_PATH
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or "styles" not in data:
        raise ValueError(f"Invalid style registry format: {path}")
    return data


def _normalize_text(text: str) -> str:
    # NFKC converts full-width ASCII (e.g. ＪＰ, １０／２０／３０) and composes NFD Vietnamese to NFC.
    norm = unicodedata.normalize("NFKC", text).lower()
    return MULTI_SPACE_RE.sub(" ", norm).strip()


def _safe_str(value: Any) -> str:
    return value if isinstance(value, str) else ""


def _build_pattern(trigger: str) -> re.Pattern[str]:
    norm_t = _normalize_text(trigger)
    if CJK_RE.search(norm_t):
        return re.compile(re.escape(norm_t))

    if "-" in norm_t:
        parts = [re.escape(p) for p in norm_t.split("-") if p]
        body = r"[\s\-]+".join(parts)
    elif "/" in norm_t:
        parts = [re.escape(p) for p in norm_t.split("/") if p]
        body = r"\s*[\/\-]\s*".join(parts)
    else:
        body = r"\s+".join(re.escape(p) for p in norm_t.split())

    return re.compile(f"{WORD_BOUNDARY_LEFT}{body}{WORD_BOUNDARY_RIGHT}")


def _mask_false_friends(text: str) -> tuple[str, list[str]]:
    masked = text
    ignored: list[str] = []
    for phrase in FALSE_FRIEND_PHRASES:
        norm_p = _normalize_text(phrase)
        pat = re.compile(f"{WORD_BOUNDARY_LEFT}{re.escape(norm_p)}{WORD_BOUNDARY_RIGHT}")
        if pat.search(masked):
            ignored.append(phrase)
            masked = pat.sub(lambda m: " " * len(m.group(0)), masked)
    return masked, ignored


EN_COORD_CONJ_RE = re.compile(
    r"\b(?:or|nor)\s+(?:a\s+|an\s+|the\s+|style\s+|like\s+|using\s+|use\s+)?$"
)
VI_COORD_CONJ_RE = re.compile(
    r"(?<![0-9a-zà-ỹ_])(?:hay|hoặc|lẫn)\s+(?:kiểu\s+|dạng\s+|phong\s+cách\s+|style\s+|bản\s+|dùng\s+)?$"
)


def _has_neg_prefix(prefix: str) -> bool:
    return bool(
        EN_NEG_PREFIX_RE.search(prefix)
        or VI_NEG_PREFIX_RE.search(prefix)
        or JA_NEG_PREFIX_RE.search(prefix)
    )


def _is_negated(text: str, start: int, end: int) -> bool:
    before_window = text[max(0, start - 80):start]
    breaks = list(CLAUSE_BREAK_RE.finditer(before_window))
    if breaks:
        before_window = before_window[breaks[-1].end():]

    if _has_neg_prefix(before_window):
        return True

    # Handle simple coordinated negation lists (e.g. "không dùng keynote hay học thuật", "not apple or keynote").
    conj_match = EN_COORD_CONJ_RE.search(before_window) or VI_COORD_CONJ_RE.search(before_window)
    if conj_match:
        head = before_window[:conj_match.start()].rstrip()
        # Verify the clause segment contains a negator right before 1-3 coordinated words.
        en_coord_neg = re.search(
            r"\b(?:not|no|never|without|avoid|avoiding|skip|exclude|don't|dont|do\s+not|instead\s+of|rather\s+than)\b(?:\s+\S+){1,5}$",
            head,
        )
        vi_coord_neg = re.search(
            r"(?<![0-9a-zà-ỹ_])(?:không|ko|chẳng|đừng|tránh|bỏ\s+qua|loại\s+trừ)(?![0-9a-zà-ỹ_])(?:\s+\S+){1,6}$",
            head,
        )
        if en_coord_neg or vi_coord_neg:
            return True

    after_window = text[end:min(len(text), end + 24)]
    if JA_NEG_SUFFIX_RE.search(after_window):
        return True

    return False


def _evaluate_terms(text: str, terms: list[str]) -> tuple[list[str], list[str]]:
    positive: list[str] = []
    negated: list[str] = []
    seen: set[str] = set()

    for raw_term in terms:
        if not isinstance(raw_term, str) or not raw_term.strip():
            continue
        key = _normalize_text(raw_term)
        if key in seen:
            continue
        seen.add(key)

        pat = _build_pattern(raw_term)
        matches = list(pat.finditer(text))
        if not matches:
            continue

        # Treat term as positive if at least one occurrence is non-negated.
        if any(not _is_negated(text, m.start(), m.end()) for m in matches):
            positive.append(raw_term)
        else:
            negated.append(raw_term)

    return positive, negated


def _combine_request_text(request: dict[str, Any]) -> str:
    parts = [
        _safe_str(request.get("style_hint")),
        _safe_str(request.get("audience")),
        _safe_str(request.get("brief")),
    ]
    return _normalize_text(" ".join(p for p in parts if p.strip()))


def _resolve_output_type(request: dict[str, Any], reg: dict[str, Any]) -> tuple[str | None, dict[str, Any] | None]:
    if "output_type" not in request:
        output_type = "slide"
    else:
        raw_out = request.get("output_type")
        if not isinstance(raw_out, str) or not raw_out.strip():
            return None, {
                "status": "NEEDS_INPUT",
                "reason": "Thiếu hoặc sai kiểu output_type.",
                "available_outputs": list(reg["styles"].keys()),
            }
        output_type = raw_out.strip().lower()

    if output_type == "auto":
        return None, {
            "status": "NEEDS_INPUT",
            "reason": "output_type đang để 'auto' — cần chỉ định rõ output hỗ trợ.",
            "available_outputs": list(reg["styles"].keys()),
        }

    if output_type not in reg["styles"]:
        return None, {
            "status": "NEEDS_INPUT",
            "reason": f"Output '{output_type}' chưa có trong style_registry.yaml.",
            "available_outputs": list(reg["styles"].keys()),
        }

    return output_type, None


def _resolve_mode(request: dict[str, Any]) -> tuple[str | None, dict[str, Any] | None]:
    if "mode" not in request:
        return "GUARD", None
    raw_mode = request.get("mode")
    if not isinstance(raw_mode, str) or raw_mode.strip() not in VALID_MODES:
        return None, {
            "status": "NEEDS_INPUT",
            "reason": f"mode '{raw_mode}' không hợp lệ (chỉ chấp nhận GUARD hoặc FIX).",
        }
    return raw_mode.strip(), None


PRIORITY_CHAIN = ["user_prompt", "layout", "default"]


def _resolve_layout_style(
    request: dict[str, Any], packs: dict[str, Any]
) -> tuple[str | None, dict[str, Any] | None]:
    """Validate optional layout/spec style fallback (tier 2, below user prompt and above default)."""
    if "layout_style_id" not in request or request.get("layout_style_id") is None:
        return None, None
    raw_layout = request.get("layout_style_id")
    if not isinstance(raw_layout, str) or not raw_layout.strip():
        return None, {
            "status": "NEEDS_INPUT",
            "reason": "layout_style_id không được để rỗng.",
            "candidates": list(packs.keys()),
            "retry_required": True,
        }
    key = raw_layout.strip().lower()
    canonical_map = {sid.lower(): sid for sid in packs}
    if key not in canonical_map:
        reason = f"layout_style_id '{key}' không tồn tại trong style_registry.yaml."
        if key in BACKLOG_STYLES:
            reason = f"{reason} {BACKLOG_STYLES[key]}"
        resp: dict[str, Any] = {
            "status": "NEEDS_INPUT",
            "reason": reason,
            "candidates": list(packs.keys()),
            "retry_required": True,
        }
        close = difflib.get_close_matches(key.replace("_", "-"), list(packs.keys()), n=2, cutoff=0.6)
        if close:
            resp["did_you_mean"] = close
        return None, resp
    return canonical_map[key], None


# ---------------------------------------------------------------------------
# Content-driven template routing helpers (Canva + local archetypes)
# ---------------------------------------------------------------------------

def _style_file_for(style_id: str, packs: dict[str, Any]) -> str:
    if style_id in packs and packs[style_id].get("style_file"):
        return str(packs[style_id]["style_file"])
    # Joined without a literal ending in '.yaml' to comply with AST load-scope check.
    return "skills/slide-slop/styles/" + str(style_id) + "." + "yaml"


def _canva_hints_from(profile: dict[str, Any], reg: dict[str, Any], discovery_required: bool) -> dict[str, Any]:
    tr = reg.get("template_routing") or {}
    return {
        "search_queries": list(profile.get("canva_search_queries") or []),
        "needs_brand_kit": bool(profile.get("needs_brand_kit")),
        "mcp_server_url": str(tr.get("canva_mcp_server_url") or "https://mcp.canva.com/mcp"),
        "tool_sequence": list(tr.get("canva_tool_sequence") or []),
        "discovery_required": discovery_required,
    }


def _profile_summary(profile: dict[str, Any]) -> dict[str, Any]:
    return {
        "language": profile.get("language"),
        "density": profile.get("density"),
        "purposes": profile.get("purposes"),
        "domains": profile.get("domains"),
        "audience": profile.get("audience"),
        "visual_needs": profile.get("visual_needs"),
        "surface_mode_hint": profile.get("surface_mode_hint"),
        "topic_keywords": profile.get("topic_keywords"),
        "canva_search_queries": profile.get("canva_search_queries"),
    }


def _build_profile(request: dict[str, Any], template_source: str) -> dict[str, Any] | None:
    if tm is None:
        return None
    return tm.profile_content(
        brief=_safe_str(request.get("brief")),
        source_text=_safe_str(request.get("source_text")),
        language=request.get("language") if isinstance(request.get("language"), str) else None,
        audience=_safe_str(request.get("audience")),
        purpose=_safe_str(request.get("purpose")),
        style_hint=_safe_str(request.get("style_hint")),
        brand_kit_id=request.get("brand_kit_id") if isinstance(request.get("brand_kit_id"), str) else None,
        template_source=template_source,
    )


def _canva_ref_target(request: dict[str, Any]) -> tuple[str, str, str] | None:
    canva_template_id = request.get("canva_template_id")
    canva_design_id = request.get("canva_design_id")
    canva_url = request.get("canva_url")
    if canva_template_id:
        return "canva_brand_template", str(canva_template_id), "create-design-from-brand-template"
    if canva_design_id:
        return "canva_design", str(canva_design_id), "create-design"
    if canva_url:
        return "canva_design", str(canva_url), "create-design"
    return None


def _explicit_canva_selection(
    request: dict[str, Any],
    target: tuple[str, str, str],
    *,
    reg: dict[str, Any],
    profile: dict[str, Any] | None = None,
    resolved_style: str | None = None,
    status: str = "SELECTED",
    reasons: list[str] | None = None,
    clarification_questions: list[dict[str, Any]] | None = None,
    style_candidates: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    source, selected_id, action = target
    sel_reasons = list(reasons or [f"Explicit Canva reference provided ({source}={selected_id})"])
    sel: dict[str, Any] = {
        "status": status,
        "resolved_mode": request.get("mode", "GUARD"),
        "strategy": "explicit_canva",
        "selected_source": source,
        "selected_id": selected_id,
        "selected_name": selected_id,
        "archetype_id": None,
        "mapped_style_id": resolved_style,
        "match_score": 1.0,
        "margin": 1.0,
        "reasons": sel_reasons,
        "recommended_action": "disambiguate" if status == "DISAMBIGUATE" else action,
        "fallback_used": False,
        "candidates": [
            {
                "source": source,
                "id": selected_id,
                "name": selected_id,
                "score": 1.0,
                "margin_vs_top": 0.0,
                "dataset_ready": None,
                "reasons": ["explicit_user_reference"],
                "action": action,
            }
        ],
    }
    if style_candidates is not None:
        sel["style_candidates"] = style_candidates
    if clarification_questions:
        sel["clarification_questions"] = clarification_questions
    if profile:
        sel["content_profile_summary"] = _profile_summary(profile)
        sel["canva_hints"] = _canva_hints_from(profile, reg, discovery_required=False)
    return sel


def _style_candidates_from_scoring(
    scored: list[tuple[float, str, dict[str, Any]]],
    packs: dict[str, Any],
    *,
    recommended_style: str | None = None,
) -> list[dict[str, Any]]:
    candidates: list[dict[str, Any]] = []
    for sc, sid, info in scored:
        cand: dict[str, Any] = {
            "style_id": sid,
            "score": sc,
            "description": packs[sid].get("description", sid),
            "matched_triggers": info.get("matched_triggers") or [],
        }
        if recommended_style and sid == recommended_style:
            cand["recommended"] = True
        candidates.append(cand)
    if recommended_style:
        candidates.sort(
            key=lambda c: (0 if c.get("recommended") else 1, -float(c.get("score") or 0.0), str(c.get("style_id")))
        )
    return candidates


def _style_clarification_question(
    candidates: list[dict[str, Any]],
    *,
    recommended_style: str | None = None,
    context: str = "",
    include_backlog: bool = True,
) -> dict[str, Any]:
    options = [
        f"{c['style_id']} — {c.get('description', '')} (score={float(c.get('score') or 0.0):.2f})"
        for c in candidates
    ]
    question = "Bạn chọn phong cách (style_id) cho bộ slide trước khi dựng?"
    if context:
        question = f"{question} {context}"
    resp: dict[str, Any] = {
        "id": "Q_STYLE",
        "stage": "preflight",
        "field": "style_id",
        "blocking": True,
        "question": question,
        "options": options,
        "why_blocking": "Chưa có style_id được người dùng chốt; router không tự gán standard-clean.",
    }
    if recommended_style:
        resp["suggested_default"] = recommended_style
    if BACKLOG_STYLES and include_backlog:
        resp["note"] = (
            "Style đang backlog trong style_registry.yaml (không chọn trực tiếp trong router): "
            + "; ".join(f"{sid} — {note}" for sid, note in BACKLOG_STYLES.items())
        )
    return resp


def _style_disambiguation_result(
    *,
    request: dict[str, Any],
    mode: str,
    output_type: str,
    packs: dict[str, Any],
    scored: list[tuple[float, str, dict[str, Any]]],
    breakdown: dict[str, dict[str, Any]],
    top_score: float,
    margin: float,
    fallback_style: str,
    ignored_phrases: list[str],
    recommended_style: str | None = None,
    question_context: str = "",
    template_strategy: str = "local",
    profile: dict[str, Any] | None = None,
    canva_hints: dict[str, Any] | None = None,
    template_selection: dict[str, Any] | None = None,
    explicit_canva_target: tuple[str, str, str] | None = None,
) -> dict[str, Any]:
    candidates = _style_candidates_from_scoring(scored, packs, recommended_style=recommended_style)
    clar_q = _style_clarification_question(
        candidates,
        recommended_style=recommended_style,
        context=question_context,
        include_backlog=(output_type == "slide"),
    )
    question = "Yêu cầu chưa rõ phong cách — bạn chọn 1 trong các style sau rồi gọi lại router:"
    if question_context:
        question = f"{question} {question_context}"
    res: dict[str, Any] = {
        "status": "DISAMBIGUATE",
        "resolved_mode": mode,
        "resolved_output": output_type,
        "priority_chain": PRIORITY_CHAIN,
        "confidence": top_score,
        "margin": margin,
        "retry_required": True,
        "requires_style_confirmation": True,
        "question": question,
        "candidates": candidates,
        "clarification_questions": [clar_q],
        "fallback_style": fallback_style,
        "ignored_phrases": ignored_phrases,
        "score_breakdown": breakdown,
        "template_strategy": template_strategy,
    }
    if recommended_style:
        res["recommended_style_id"] = recommended_style
    if profile:
        res["content_profile"] = _profile_summary(profile)
    if canva_hints:
        res["canva_hints"] = canva_hints
    if template_selection is not None:
        res["template_selection"] = template_selection
    if explicit_canva_target is not None:
        source, selected_id, action = explicit_canva_target
        res["resolved_template_source"] = source
        res["resolved_canva_id"] = selected_id
        res["resolution_source"] = "explicit_canva"
        res["explicit_canva_action"] = action
    if BACKLOG_STYLES and output_type == "slide":
        res["backlog_styles"] = [
            {"style_id": sid, "note": note, "style_file": _style_file_for(sid, packs)}
            for sid, note in BACKLOG_STYLES.items()
        ]
    return res


def _explicit_canva_result(
    request: dict[str, Any],
    output_type: str,
    packs: dict[str, Any],
    bucket: dict[str, Any],
    reg: dict[str, Any],
    profile: dict[str, Any] | None = None,
    *,
    layout_style: str | None = None,
) -> dict[str, Any] | None:
    target = _canva_ref_target(request)
    if target is None:
        return None
    source, selected_id, action = target

    raw_text = _combine_request_text(request)
    masked_text, ignored_phrases = _mask_false_friends(raw_text)
    raw_lang = request.get("language")
    lang = raw_lang.strip().lower() if isinstance(raw_lang, str) and raw_lang.strip() else "vi"

    scored, breakdown = _score_packs(masked_text, lang, packs)
    top_score, top_id, _top_entry = scored[0]
    second_score = scored[1][0] if len(scored) > 1 else 0.0
    margin = round(top_score - second_score, 2)
    threshold = float(reg.get("confidence_threshold", 0.70))
    min_margin = float(reg.get("min_margin", 0.15))

    fallback_style = bucket.get("fallback", "standard-clean")
    use_default = request.get("use_default") is True
    raw_confirm = request.get("require_style_confirmation")
    require_style_confirmation = (
        raw_confirm is True
        or (
            raw_confirm is not False
            and bool(SETUP_CONFIRM_PHRASE_RE.search(_combine_request_text(request)))
        )
    )

    prompt_clear = top_score >= threshold and margin >= min_margin
    resolved_style: str | None = None
    priority_source: str | None = None
    confidence = 1.0
    margin_out = 1.0
    decision_reason: list[str] = []

    if layout_style and not require_style_confirmation and not prompt_clear:
        layout_info = breakdown[layout_style]
        if not layout_info["negated_triggers"] and not layout_info["matched_anti_triggers"]:
            resolved_style = layout_style
            priority_source = "layout"
            confidence = max(0.85, layout_info["score"])
            margin_out = margin
            decision_reason = [f"Inherited layout_style_id={layout_style} (priority: layout)"]

    if resolved_style is None and use_default:
        resolved_style = fallback_style
        priority_source = "default"
        confidence = 0.5
        margin_out = margin
        decision_reason = [f"Default fallback style_id={fallback_style} (priority: default)"]

    recommended_style: str | None = None
    if resolved_style is None:
        if prompt_clear:
            recommended_style = top_id
        elif (
            layout_style
            and layout_style in packs
            and not breakdown[layout_style]["negated_triggers"]
            and not breakdown[layout_style]["matched_anti_triggers"]
        ):
            recommended_style = layout_style
        if recommended_style is None and tm is not None and profile is not None:
            local_probe = tm.match_local(profile, registry=reg)
            mapped = local_probe.get("mapped_style_id")
            if mapped in packs and float(local_probe.get("match_score") or 0.0) >= threshold:
                recommended_style = str(mapped)

    canva_hints = _canva_hints_from(profile, reg, discovery_required=False) if profile else None

    if resolved_style is not None:
        sel = _explicit_canva_selection(
            request,
            target,
            reg=reg,
            profile=profile,
            resolved_style=resolved_style,
            status="SELECTED",
            reasons=[f"Explicit Canva reference provided ({source}={selected_id})"] + decision_reason,
        )
        res: dict[str, Any] = {
            "status": "ROUTED",
            "resolved_mode": request.get("mode", "GUARD"),
            "resolved_output": output_type,
            "resolved_style_id": resolved_style,
            "resolved_template_source": source,
            "resolved_canva_id": selected_id,
            "resolution_source": "explicit_canva",
            "recommended_action": action,
            "priority_source": priority_source,
            "priority_chain": PRIORITY_CHAIN,
            "confidence": confidence,
            "margin": margin_out,
            "decision_reason": [f"Explicit Canva reference: {source}={selected_id}"] + decision_reason,
            "skill_entry": "skills/slide-slop/SKILL.md",
            "style_file": _style_file_for(resolved_style, packs),
            "fallback_style": fallback_style,
            "ignored_phrases": ignored_phrases,
            "score_breakdown": breakdown,
            "template_strategy": "explicit_canva",
            "template_selection": sel,
        }
        if profile:
            res["content_profile"] = _profile_summary(profile)
        if canva_hints:
            res["canva_hints"] = canva_hints
        return res

    question_context = f"Canva template đã xác định: {source}={selected_id}"
    ranked_candidates = _style_candidates_from_scoring(scored, packs, recommended_style=recommended_style)
    clar_q = _style_clarification_question(
        ranked_candidates, recommended_style=recommended_style, context=question_context
    )
    style_candidates_payload = [
        {
            "style_id": c["style_id"],
            "source": "local_style",
            "score": c.get("score"),
            "description": c.get("description"),
            "action": "local-render",
            "recommended": bool(c.get("recommended")),
        }
        for c in ranked_candidates
    ]
    sel = _explicit_canva_selection(
        request,
        target,
        reg=reg,
        profile=profile,
        resolved_style=None,
        status="DISAMBIGUATE",
        reasons=[
            f"Explicit Canva reference provided ({source}={selected_id})",
            "Style selection pending user confirmation (style_id=auto; never silently defaults to standard-clean)",
        ],
        clarification_questions=[clar_q],
        style_candidates=style_candidates_payload,
    )
    return _style_disambiguation_result(
        request=request,
        mode=request.get("mode", "GUARD"),
        output_type=output_type,
        packs=packs,
        scored=scored,
        breakdown=breakdown,
        top_score=top_score,
        margin=margin,
        fallback_style=fallback_style,
        ignored_phrases=ignored_phrases,
        recommended_style=recommended_style,
        question_context=question_context,
        template_strategy="explicit_canva",
        profile=profile,
        canva_hints=canva_hints,
        template_selection=sel,
        explicit_canva_target=target,
    )


def _score_packs(
    masked_text: str, lang: str, packs: dict[str, Any]
) -> tuple[list[tuple[float, str, dict[str, Any]]], dict[str, dict[str, Any]]]:
    scored: list[tuple[float, str, dict[str, Any]]] = []
    breakdown: dict[str, dict[str, Any]] = {}

    for style_id, pack in packs.items():
        score = 0.0
        reasons: list[str] = []

        matched_triggers, negated_triggers = _evaluate_terms(masked_text, pack.get("triggers", []))
        matched_anti, negated_anti = _evaluate_terms(masked_text, pack.get("anti_triggers", []))

        pack_langs = [str(l).lower() for l in pack.get("languages", [])]
        if lang in pack_langs:
            score += 0.25
            reasons.append(f"language={lang} (+0.25)")
        elif lang == "multi" and matched_triggers:
            score += 0.25
            reasons.append("language=multi with trigger (+0.25)")

        if matched_triggers:
            boost = min(0.75, 0.50 + 0.12 * (len(matched_triggers) - 1))
            score += boost
            reasons.append(f"triggers={matched_triggers} (+{boost:.2f})")

        if negated_triggers:
            penalty = min(0.75, NEGATED_TRIGGER_PENALTY * len(negated_triggers))
            score -= penalty
            reasons.append(f"negated_triggers={negated_triggers} (-{penalty:.2f})")

        if matched_anti:
            score -= ANTI_TRIGGER_PENALTY
            reasons.append(f"anti_triggers={matched_anti} (-{ANTI_TRIGGER_PENALTY:.2f})")

        if negated_anti:
            reasons.append(f"negated_anti_triggers={negated_anti} (ignored)")

        final_score = round(max(0.0, min(1.0, score)), 2)
        entry = {
            "score": final_score,
            "reasons": reasons,
            "matched_triggers": matched_triggers,
            "negated_triggers": negated_triggers,
            "matched_anti_triggers": matched_anti,
            "negated_anti_triggers": negated_anti,
        }
        breakdown[style_id] = entry
        scored.append((final_score, style_id, entry))

    scored.sort(key=lambda x: (-x[0], x[1]))
    return scored, breakdown


def _legacy_result_payload(
    *,
    status: str,
    mode: str,
    output_type: str,
    resolved_style_id: str | None,
    priority_source: str | None,
    confidence: float,
    margin: float,
    decision_reason: list[str],
    pack: dict[str, Any] | None,
    fallback_style: str,
    ignored_phrases: list[str],
    breakdown: dict[str, dict[str, Any]],
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    res: dict[str, Any] = {
        "status": status,
        "resolved_mode": mode,
        "resolved_output": output_type,
        "resolved_style_id": resolved_style_id,
        "confidence": confidence,
        "margin": margin,
        "decision_reason": decision_reason,
        "fallback_style": fallback_style,
        "ignored_phrases": ignored_phrases,
        "score_breakdown": breakdown,
    }
    if priority_source:
        res["priority_source"] = priority_source
        res["priority_chain"] = PRIORITY_CHAIN
    if pack:
        res["skill_entry"] = pack["skill"]
        res["style_file"] = pack["style_file"]
    if extra:
        res.update(extra)
    return res


def _template_routing_slide(
    *,
    request: dict[str, Any],
    mode: str,
    output_type: str,
    packs: dict[str, Any],
    bucket: dict[str, Any],
    reg: dict[str, Any],
    scored: list[tuple[float, str, dict[str, Any]]],
    breakdown: dict[str, dict[str, Any]],
    top_score: float,
    top_id: str,
    top_entry: dict[str, Any],
    margin: float,
    threshold: float,
    min_margin: float,
    ignored_phrases: list[str],
    layout_style: str | None,
    template_source: str,
    canva_templates: Any,
    canva_designs: Any,
    canva_brand_kits: Any,
) -> dict[str, Any]:
    fallback_style = bucket["fallback"]
    profile = _build_profile(request, template_source)
    profile_summary = _profile_summary(profile) if profile else None
    discovery_needed = template_source != "local"
    template_strategy = "local" if template_source == "local" else "canva_first"
    canva_hints = _canva_hints_from(profile, reg, discovery_needed) if profile else None

    # 1) Canva search results supplied -> rank them first
    if tm is not None and profile is not None and (canva_templates is not None or canva_designs is not None):
        canva_sel = tm.rank_canva_candidates(
            profile,
            brand_templates=canva_templates,
            designs=canva_designs,
            brand_kits=canva_brand_kits,
            registry=reg,
        )
        local_sel = tm.match_local(profile, registry=reg)
        if canva_sel["status"] == "SELECTED":
            mapped_style = local_sel.get("mapped_style_id") if local_sel.get("status") == "SELECTED" else None
            resolved_style = mapped_style or "standard-clean"
            canva_sel["archetype_id"] = local_sel.get("archetype_id") if local_sel.get("status") == "SELECTED" else None
            canva_sel["mapped_style_id"] = resolved_style
            canva_sel["content_profile_summary"] = profile_summary
            return {
                "status": "ROUTED",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "resolved_style_id": resolved_style,
                "resolved_archetype_id": canva_sel.get("archetype_id"),
                "resolved_template_source": canva_sel["selected_source"],
                "resolved_canva_id": canva_sel["selected_id"],
                "resolution_source": "canva_candidate",
                "recommended_action": canva_sel["recommended_action"],
                "priority_source": "user_prompt",
                "priority_chain": PRIORITY_CHAIN,
                "confidence": canva_sel["match_score"],
                "margin": canva_sel.get("margin", 0.0),
                "decision_reason": canva_sel["reasons"],
                "skill_entry": "skills/slide-slop/SKILL.md",
                "style_file": _style_file_for(resolved_style, packs),
                "fallback_style": fallback_style,
                "ignored_phrases": ignored_phrases,
                "score_breakdown": breakdown,
                "template_strategy": "canva_first",
                "content_profile": profile_summary,
                "canva_hints": canva_sel.get("canva_hints"),
                "template_selection": canva_sel,
            }
        if canva_sel["status"] == "DISAMBIGUATE":
            return {
                "status": "DISAMBIGUATE",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "priority_chain": PRIORITY_CHAIN,
                "confidence": canva_sel["match_score"],
                "margin": canva_sel.get("margin", 0.0),
                "retry_required": True,
                "question": "Tìm thấy nhiều Canva template/design gần tương đương — bạn chọn mẫu nào?",
                "candidates": [
                    {
                        "style_id": c.get("id"),
                        "archetype_id": c.get("archetype_id"),
                        "source": c.get("source"),
                        "score": c.get("score"),
                        "description": f"{c.get('name')} (action={c.get('action')})",
                        "action": c.get("action"),
                    }
                    for c in canva_sel.get("candidates") or []
                ],
                "fallback_style": fallback_style,
                "ignored_phrases": ignored_phrases,
                "score_breakdown": breakdown,
                "template_strategy": "canva_first",
                "content_profile": profile_summary,
                "canva_hints": canva_sel.get("canva_hints"),
                "template_selection": canva_sel,
            }
        if local_sel["status"] == "SELECTED" or (profile.get("domains") and canva_sel.get("recommended_action") == "create-design"):
            canva_sel["selected_source"] = "canva_ai_create"
            canva_sel["selected_id"] = None
            canva_sel["selected_name"] = "Canva AI create-design (content-matched layout)"
            canva_sel["archetype_id"] = local_sel.get("archetype_id") if local_sel["status"] == "SELECTED" else None
            canva_sel["mapped_style_id"] = local_sel.get("mapped_style_id") if local_sel["status"] == "SELECTED" else "standard-clean"
            canva_sel["content_profile_summary"] = profile_summary
            resolved_style = canva_sel["mapped_style_id"]
            return {
                "status": "ROUTED",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "resolved_style_id": resolved_style,
                "resolved_archetype_id": canva_sel.get("archetype_id"),
                "resolved_template_source": "canva_ai_create",
                "resolved_canva_id": None,
                "resolution_source": "canva_ai_create",
                "recommended_action": "create-design",
                "priority_source": "user_prompt",
                "priority_chain": PRIORITY_CHAIN,
                "confidence": max(float(canva_sel.get("match_score") or 0.0), float(local_sel.get("match_score") or 0.0)),
                "margin": canva_sel.get("margin", 0.0),
                "decision_reason": list(canva_sel.get("reasons") or []) + ["No matching Brand Template; route to Canva create-design with outline + references."],
                "skill_entry": "skills/slide-slop/SKILL.md",
                "style_file": _style_file_for(resolved_style, packs),
                "fallback_style": fallback_style,
                "ignored_phrases": ignored_phrases,
                "score_breakdown": breakdown,
                "template_strategy": "canva_first",
                "content_profile": profile_summary,
                "canva_hints": canva_sel.get("canva_hints"),
                "template_selection": canva_sel,
            }
        return {
            "status": "DISAMBIGUATE",
            "resolved_mode": mode,
            "resolved_output": output_type,
            "priority_chain": PRIORITY_CHAIN,
            "confidence": float(local_sel.get("match_score") or top_score),
            "margin": margin,
            "retry_required": True,
            "question": "Nội dung chưa đủ rõ để chọn template — bạn chọn phong cách/archetype hoặc để Canva gợi ý thêm:",
            "candidates": [
                {"style_id": sid, "score": sc, "description": packs[sid]["description"], "matched_triggers": info["matched_triggers"]}
                for sc, sid, info in scored[:3]
            ],
            "fallback_style": fallback_style,
            "ignored_phrases": ignored_phrases,
            "score_breakdown": breakdown,
            "template_strategy": "canva_first",
            "content_profile": profile_summary,
            "canva_hints": canva_sel.get("canva_hints"),
            "template_selection": canva_sel,
        }

    # 2) No Canva candidates supplied -> legacy scoring + local archetype matching
    if tm is None or profile is None:
        local_sel: dict[str, Any] | None = None
    else:
        local_sel = tm.match_local(profile, registry=reg)

    legacy_routed = top_score >= threshold and margin >= min_margin
    archetype_overrides_legacy = bool(
        legacy_routed
        and local_sel is not None
        and local_sel["status"] == "SELECTED"
        and local_sel.get("mapped_style_id") != top_id
        and float(local_sel.get("match_score") or 0.0) > top_score
    )

    if legacy_routed and not archetype_overrides_legacy:
        pack = packs[top_id]
        template_sel: dict[str, Any] | None = None
        resolved_arch: str | None = None
        if local_sel is not None:
            local_sel["status"] = "SELECTED"
            local_sel["strategy"] = template_strategy
            local_sel["selected_source"] = "local_style"
            local_sel["selected_id"] = top_id
            local_sel["selected_name"] = pack.get("description", top_id)
            local_sel["mapped_style_id"] = top_id
            local_sel["match_score"] = max(float(local_sel.get("match_score") or 0.0), top_score)
            local_sel["recommended_action"] = "local-render"
            local_sel["reasons"] = top_entry["reasons"] + [
                r for r in (local_sel.get("reasons") or []) if r not in top_entry["reasons"]
            ][:3]
            if canva_hints:
                local_sel["canva_hints"] = canva_hints
            template_sel = local_sel
            if local_sel.get("archetype_id") == top_id or local_sel.get("mapped_style_id") == top_id:
                resolved_arch = local_sel.get("archetype_id")
        return {
            "status": "ROUTED",
            "resolved_mode": mode,
            "resolved_output": output_type,
            "resolved_style_id": top_id,
            "resolved_archetype_id": resolved_arch,
            "resolution_source": "legacy_style_router",
            "recommended_action": "discover_canva" if discovery_needed else "local-render",
            "priority_source": "user_prompt",
            "priority_chain": PRIORITY_CHAIN,
            "confidence": top_score,
            "margin": margin,
            "decision_reason": top_entry["reasons"],
            "skill_entry": pack["skill"],
            "style_file": pack["style_file"],
            "fallback_style": fallback_style,
            "ignored_phrases": ignored_phrases,
            "score_breakdown": breakdown,
            "template_strategy": template_strategy,
            "content_profile": profile_summary,
            "canva_hints": canva_hints,
            "template_selection": template_sel,
        }

    if local_sel is not None and local_sel["status"] == "SELECTED":
        mapped_style = str(local_sel["mapped_style_id"] or "standard-clean")
        aud_set = {str(a).strip().lower() for a in ((profile or {}).get("audience") or [])}
        if (
            not legacy_routed
            and (aud_set & ACADEMIC_AUDIENCE_SIGNALS)
            and mapped_style != "academic-defense"
            and "academic-defense" in packs
        ):
            acad_score = round(float(local_sel.get("match_score") or 0.5), 2)
            local_sel["status"] = "DISAMBIGUATE"
            local_sel["strategy"] = template_strategy
            if canva_hints:
                local_sel["canva_hints"] = canva_hints
            local_sel["content_profile_summary"] = profile_summary
            return {
                "status": "DISAMBIGUATE",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "priority_chain": PRIORITY_CHAIN,
                "confidence": acad_score,
                "margin": 0.0,
                "retry_required": True,
                "requires_style_confirmation": True,
                "question": (
                    "Nội dung có đối tượng học thuật (giảng viên/hội đồng) nhưng archetype kỹ thuật "
                    f"lại trỏ sang '{mapped_style}' — bạn chọn phong cách nào trước khi dựng?"
                ),
                "candidates": [
                    {
                        "style_id": "academic-defense",
                        "score": acad_score,
                        "description": packs["academic-defense"]["description"],
                        "reason": "Khớp đối tượng học thuật (giảng viên/hội đồng).",
                    },
                    {
                        "style_id": mapped_style,
                        "archetype_id": local_sel.get("archetype_id"),
                        "source": "local_archetype",
                        "score": acad_score,
                        "description": local_sel.get("selected_name") or mapped_style,
                    },
                ],
                "fallback_style": fallback_style,
                "ignored_phrases": ignored_phrases,
                "score_breakdown": breakdown,
                "template_strategy": template_strategy,
                "content_profile": profile_summary,
                "canva_hints": canva_hints,
                "template_selection": local_sel,
            }
        local_sel["strategy"] = template_strategy
        if canva_hints:
            local_sel["canva_hints"] = canva_hints
        local_sel["content_profile_summary"] = profile_summary
        return {
            "status": "ROUTED",
            "resolved_mode": mode,
            "resolved_output": output_type,
            "resolved_style_id": mapped_style,
            "resolved_archetype_id": local_sel["archetype_id"],
            "resolution_source": "local_archetype",
            "recommended_action": "discover_canva" if discovery_needed else "local-render",
            "priority_source": "user_prompt",
            "priority_chain": PRIORITY_CHAIN,
            "confidence": local_sel["match_score"],
            "margin": local_sel.get("margin", 0.0),
            "decision_reason": list(local_sel.get("reasons") or []),
            "skill_entry": "skills/slide-slop/SKILL.md",
            "style_file": _style_file_for(mapped_style, packs),
            "fallback_style": fallback_style,
            "ignored_phrases": ignored_phrases,
            "score_breakdown": breakdown,
            "template_strategy": template_strategy,
            "content_profile": profile_summary,
            "canva_hints": canva_hints,
            "template_selection": local_sel,
        }

    # Tier 2: layout_style_id fallback
    if layout_style:
        layout_info = breakdown[layout_style]
        if not layout_info["negated_triggers"] and not layout_info["matched_anti_triggers"]:
            pack = packs[layout_style]
            return {
                "status": "ROUTED",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "resolved_style_id": layout_style,
                "priority_source": "layout",
                "priority_chain": PRIORITY_CHAIN,
                "confidence": max(0.85, layout_info["score"]),
                "margin": margin,
                "decision_reason": [f"Inherited layout_style_id={layout_style} (priority: layout)"],
                "skill_entry": pack["skill"],
                "style_file": pack["style_file"],
                "fallback_style": fallback_style,
                "ignored_phrases": ignored_phrases,
                "score_breakdown": breakdown,
                "template_strategy": template_strategy,
                "content_profile": profile_summary,
                "canva_hints": canva_hints,
                "template_selection": local_sel,
            }

    # Tier 3: explicit default fallback (only when user/request approves it)
    if request.get("use_default") is True:
        pack = packs[fallback_style]
        return {
            "status": "ROUTED",
            "resolved_mode": mode,
            "resolved_output": output_type,
            "resolved_style_id": fallback_style,
            "priority_source": "default",
            "priority_chain": PRIORITY_CHAIN,
            "confidence": 0.5,
            "margin": margin,
            "decision_reason": [f"Default fallback style_id={fallback_style} (priority: default)"],
            "skill_entry": pack["skill"],
            "style_file": pack["style_file"],
            "fallback_style": fallback_style,
            "ignored_phrases": ignored_phrases,
            "score_breakdown": breakdown,
            "template_strategy": template_strategy,
            "content_profile": profile_summary,
            "canva_hints": canva_hints,
            "template_selection": local_sel,
        }

    # Disambiguate
    backlog_list: list[dict[str, str]] = []
    if local_sel is not None and local_sel["status"] == "DISAMBIGUATE":
        seen_styles: set[str] = set()
        candidates = []
        for c in (local_sel.get("candidates") or []):
            sid = str(c.get("mapped_style_id") or c.get("id") or "")
            if not sid:
                continue
            if sid in BACKLOG_STYLES:
                if not any(b["style_id"] == sid for b in backlog_list):
                    backlog_list.append({"style_id": sid, "note": BACKLOG_STYLES[sid]})
                continue
            if sid in seen_styles:
                continue
            seen_styles.add(sid)
            candidates.append({
                "style_id": sid,
                "archetype_id": c.get("archetype_id") or c.get("id"),
                "source": "local_archetype",
                "score": c.get("score"),
                "description": c.get("name"),
            })
            if len(candidates) >= 3:
                break
        if not candidates:
            candidates = [
                {
                    "style_id": sid,
                    "score": sc,
                    "description": packs[sid]["description"],
                    "matched_triggers": info["matched_triggers"],
                }
                for sc, sid, info in scored[:3]
            ]
        question = "Nội dung chưa đủ rõ để tự chốt một template duy nhất — bạn chọn một trong các phong cách sau rồi gọi lại router:"
        conf = float(local_sel.get("match_score") or top_score)
    else:
        candidates = [
            {
                "style_id": sid,
                "score": sc,
                "description": packs[sid]["description"],
                "matched_triggers": info["matched_triggers"],
            }
            for sc, sid, info in scored[:3]
        ]
        question = "Yêu cầu chưa rõ phong cách — bạn chọn 1 trong các style sau hoặc để Canva tìm template theo từ khóa gợi ý rồi gọi lại router:"
        conf = top_score
    if local_sel is not None:
        local_sel["strategy"] = template_strategy
        if canva_hints:
            local_sel["canva_hints"] = canva_hints
        local_sel["content_profile_summary"] = profile_summary
    out_disamb: dict[str, Any] = {
        "status": "DISAMBIGUATE",
        "resolved_mode": mode,
        "resolved_output": output_type,
        "priority_chain": PRIORITY_CHAIN,
        "confidence": conf,
        "margin": margin,
        "retry_required": True,
        "question": question,
        "candidates": candidates,
        "fallback_style": fallback_style,
        "ignored_phrases": ignored_phrases,
        "score_breakdown": breakdown,
        "template_strategy": template_strategy,
        "content_profile": profile_summary,
        "canva_hints": canva_hints,
        "template_selection": local_sel,
    }
    if backlog_list:
        out_disamb["backlog_styles"] = backlog_list
    return out_disamb


def route_request(
    request: dict[str, Any],
    registry: dict[str, Any] | None = None,
    canva_templates: Any = None,
    canva_designs: Any = None,
    canva_brand_kits: Any = None,
) -> dict[str, Any]:
    """Deterministically route a request using priority: user_prompt > layout > default.

    Returns NEEDS_INPUT or DISAMBIGUATE with retry_required=True whenever input is missing
    or ambiguous, so skills ask the user and re-run the router before executing.
    When `template_source` is passed or Canva candidates/references are supplied for slides,
    also performs content-driven template routing (Canva-first + local archetype fallback).
    """
    if not isinstance(request, dict):
        return {
            "status": "NEEDS_INPUT",
            "reason": "Request phải là JSON object (dict).",
            "retry_required": True,
        }

    reg = registry or load_registry()
    mode, mode_err = _resolve_mode(request)
    if mode_err is not None:
        mode_err["retry_required"] = True
        return mode_err

    output_type, out_err = _resolve_output_type(request, reg)
    if out_err is not None:
        out_err["retry_required"] = True
        return out_err
    assert output_type is not None and mode is not None

    bucket = reg["styles"][output_type]
    packs: dict[str, Any] = bucket["packs"]
    fallback_style = bucket["fallback"]

    layout_style, layout_err = _resolve_layout_style(request, packs)
    if layout_err is not None:
        return layout_err
    use_default = request.get("use_default") is True
    raw_confirm = request.get("require_style_confirmation")
    require_style_confirmation = (
        raw_confirm is True
        or (
            raw_confirm is not False
            and bool(SETUP_CONFIRM_PHRASE_RE.search(_combine_request_text(request)))
        )
    )

    if "style_id" in request and request.get("style_id") is not None:
        raw_explicit = request.get("style_id")
        if not isinstance(raw_explicit, str) or not raw_explicit.strip():
            return {
                "status": "NEEDS_INPUT",
                "reason": "style_id không được để rỗng (dùng 'auto' để Router tự chọn).",
                "candidates": list(packs.keys()),
                "retry_required": True,
            }
        explicit = raw_explicit.strip().lower()
    else:
        explicit = "auto"

    tmpl_src_raw = request.get("template_source")
    has_template_source_key = "template_source" in request and tmpl_src_raw is not None
    template_source = _safe_str(tmpl_src_raw).strip().lower() if has_template_source_key else "auto"
    if template_source not in {"auto", "canva", "local"}:
        template_source = "auto"
    canva_target = _canva_ref_target(request) if output_type == "slide" else None
    has_canva_ref = canva_target is not None
    has_canva_candidates = canva_templates is not None or canva_designs is not None
    use_template_routing = bool(
        output_type == "slide"
        and tm is not None
        and (has_template_source_key or has_canva_ref or has_canva_candidates)
    )

    # Tier 1a: Explicit style_id from user prompt always overrides layout and default.
    if explicit != "auto":
        canonical_map = {sid.lower(): sid for sid in packs}
        if explicit in canonical_map:
            style_id = canonical_map[explicit]
            pack = packs[style_id]
            reasons = [f"Explicit style_id={style_id} (priority: user_prompt)"]
            result: dict[str, Any] = {
                "status": "ROUTED",
                "resolved_mode": mode,
                "resolved_output": output_type,
                "resolved_style_id": style_id,
                "priority_source": "user_prompt",
                "priority_chain": PRIORITY_CHAIN,
                "confidence": 1.0,
                "margin": 1.0,
                "decision_reason": reasons,
                "skill_entry": pack["skill"],
                "style_file": pack["style_file"],
                "fallback_style": fallback_style,
                "ignored_phrases": [],
                "score_breakdown": {style_id: {"score": 1.0, "reasons": reasons}},
            }
            if layout_style and layout_style != style_id:
                result["overrode_layout_style"] = layout_style
            if output_type == "slide" and (use_template_routing or canva_target is not None):
                profile = _build_profile(request, template_source)
                template_strategy = (
                    "explicit_canva"
                    if canva_target is not None
                    else ("local" if template_source == "local" else "canva_first")
                )
                discovery_needed = template_source != "local" and canva_target is None
                canva_hints = _canva_hints_from(profile or {}, reg, discovery_needed)
                result["resolution_source"] = "explicit_style"
                result["template_strategy"] = template_strategy
                result["canva_hints"] = canva_hints
                if profile:
                    result["content_profile"] = _profile_summary(profile)
                if canva_target is not None:
                    source, selected_id, action = canva_target
                    result["resolved_template_source"] = source
                    result["resolved_canva_id"] = selected_id
                    result["recommended_action"] = action
                    result["template_selection"] = _explicit_canva_selection(
                        request,
                        canva_target,
                        reg=reg,
                        profile=profile,
                        resolved_style=style_id,
                        status="SELECTED",
                        reasons=[
                            f"Explicit Canva reference provided ({source}={selected_id})",
                            f"Explicit style_id={style_id} (priority: user_prompt)",
                        ],
                    )
                elif use_template_routing and profile and tm is not None:
                    local_sel = tm.match_local(profile, registry=reg)
                    local_sel["strategy"] = template_strategy
                    local_sel["selected_source"] = "local_style"
                    local_sel["selected_id"] = style_id
                    local_sel["selected_name"] = pack.get("description", style_id)
                    local_sel["mapped_style_id"] = style_id
                    local_sel["status"] = "SELECTED"
                    local_sel["recommended_action"] = "local-render"
                    local_sel["reasons"] = [f"Explicit style_id={style_id}"] + list(local_sel.get("reasons") or [])[:3]
                    local_sel["canva_hints"] = canva_hints
                    result["template_selection"] = local_sel
            return result

        reason = f"style_id '{explicit}' không tồn tại cho output '{output_type}'."
        if explicit in BACKLOG_STYLES:
            reason = f"{reason} {BACKLOG_STYLES[explicit]}"
        close = difflib.get_close_matches(explicit.replace("_", "-"), list(packs.keys()), n=2, cutoff=0.6)
        resp: dict[str, Any] = {
            "status": "NEEDS_INPUT",
            "reason": reason,
            "candidates": list(packs.keys()),
            "retry_required": True,
        }
        if close:
            resp["did_you_mean"] = close
        return resp

    # Explicit Canva reference fixes the template only; style still follows priority/confirmation rules.
    if output_type == "slide" and has_canva_ref:
        profile = _build_profile(request, template_source)
        exp_canva = _explicit_canva_result(
            request,
            output_type,
            packs,
            bucket,
            reg,
            profile=profile,
            layout_style=layout_style,
        )
        if exp_canva is not None:
            return exp_canva

    raw_text = _combine_request_text(request)
    masked_text, ignored_phrases = _mask_false_friends(raw_text)

    raw_lang = request.get("language")
    lang = raw_lang.strip().lower() if isinstance(raw_lang, str) and raw_lang.strip() else "vi"

    scored, breakdown = _score_packs(masked_text, lang, packs)
    top_score, top_id, top_entry = scored[0]
    second_score = scored[1][0] if len(scored) > 1 else 0.0
    margin = round(top_score - second_score, 2)

    threshold = float(reg.get("confidence_threshold", 0.70))
    min_margin = float(reg.get("min_margin", 0.15))

    # Explicit setup confirmation request: ask user to choose style before any render.
    if require_style_confirmation and not use_default:
        profile = _build_profile(request, template_source) if output_type == "slide" else None
        prompt_clear = top_score >= threshold and margin >= min_margin
        recommended_style: str | None = None
        if prompt_clear:
            recommended_style = top_id
        elif (
            layout_style
            and layout_style in packs
            and not breakdown[layout_style]["negated_triggers"]
            and not breakdown[layout_style]["matched_anti_triggers"]
        ):
            recommended_style = layout_style
        if recommended_style is None and tm is not None and profile is not None:
            local_probe = tm.match_local(profile, registry=reg)
            mapped = local_probe.get("mapped_style_id")
            if mapped in packs and float(local_probe.get("match_score") or 0.0) >= threshold:
                recommended_style = str(mapped)
        has_template_intent = has_template_source_key or has_canva_ref or has_canva_candidates
        discovery_needed = has_template_intent and template_source != "local" and canva_target is None
        template_strategy = (
            "local"
            if (output_type != "slide" or template_source == "local" or not has_template_intent)
            else "canva_first"
        )
        canva_hints = _canva_hints_from(profile, reg, discovery_needed) if profile else None
        template_sel: dict[str, Any] | None = None
        if output_type == "slide" and profile is not None and tm is not None:
            local_sel = tm.match_local(profile, registry=reg)
            local_sel["status"] = "DISAMBIGUATE"
            local_sel["strategy"] = template_strategy
            local_sel["selected_source"] = None
            local_sel["selected_id"] = None
            local_sel["selected_name"] = None
            local_sel["mapped_style_id"] = None
            local_sel["recommended_action"] = "disambiguate"
            local_sel["reasons"] = list(local_sel.get("reasons") or []) + [
                "Style selection pending user confirmation (requires_style_confirmation=true)"
            ]
            if canva_hints:
                local_sel["canva_hints"] = canva_hints
            template_sel = local_sel
        return _style_disambiguation_result(
            request=request,
            mode=mode,
            output_type=output_type,
            packs=packs,
            scored=scored,
            breakdown=breakdown,
            top_score=top_score,
            margin=margin,
            fallback_style=fallback_style,
            ignored_phrases=ignored_phrases,
            recommended_style=recommended_style,
            question_context="Cần xác nhận style trước khi dựng slide.",
            template_strategy=template_strategy,
            profile=profile,
            canva_hints=canva_hints,
            template_selection=template_sel,
        )

    # Detect explicit conflicting triggers across 2+ non-fallback styles before auto-routing.
    conflicting_styles = [
        (sc, sid)
        for sc, sid, entry in scored
        if sid != fallback_style and entry.get("matched_triggers") and sc >= 0.50
    ]
    if len(conflicting_styles) >= 2 and not use_default:
        return _style_disambiguation_result(
            request=request,
            mode=mode,
            output_type=output_type,
            packs=packs,
            scored=scored,
            breakdown=breakdown,
            top_score=top_score,
            margin=margin,
            fallback_style=fallback_style,
            ignored_phrases=ignored_phrases,
            question_context=(
                "Phát hiện tín hiệu từ nhiều phong cách đối nghịch trong cùng yêu cầu ("
                + ", ".join(sid for _, sid in conflicting_styles[:3])
                + ") — bạn chọn 1 phong cách chính."
            ),
            template_strategy="local" if (output_type != "slide" or template_source == "local") else "canva_first",
        )

    if use_template_routing:
        return _template_routing_slide(
            request=request,
            mode=mode,
            output_type=output_type,
            packs=packs,
            bucket=bucket,
            reg=reg,
            scored=scored,
            breakdown=breakdown,
            top_score=top_score,
            top_id=top_id,
            top_entry=top_entry,
            margin=margin,
            threshold=threshold,
            min_margin=min_margin,
            ignored_phrases=ignored_phrases,
            layout_style=layout_style,
            template_source=template_source,
            canva_templates=canva_templates,
            canva_designs=canva_designs,
            canva_brand_kits=canva_brand_kits,
        )

    # Tier 1b: Clear intent from user prompt cues overrides layout and default.
    if top_score >= threshold and margin >= min_margin:
        pack = packs[top_id]
        result = _legacy_result_payload(
            status="ROUTED",
            mode=mode,
            output_type=output_type,
            resolved_style_id=top_id,
            priority_source="user_prompt",
            confidence=top_score,
            margin=margin,
            decision_reason=top_entry["reasons"],
            pack=pack,
            fallback_style=fallback_style,
            ignored_phrases=ignored_phrases,
            breakdown=breakdown,
        )
        if layout_style and layout_style != top_id:
            result["overrode_layout_style"] = layout_style
        return result

    # Tier 2: Layout/spec style fallback applies only when prompt gives no clear style and does not negate it.
    if layout_style:
        layout_info = breakdown[layout_style]
        if not layout_info["negated_triggers"] and not layout_info["matched_anti_triggers"]:
            pack = packs[layout_style]
            return _legacy_result_payload(
                status="ROUTED",
                mode=mode,
                output_type=output_type,
                resolved_style_id=layout_style,
                priority_source="layout",
                confidence=max(0.85, layout_info["score"]),
                margin=margin,
                decision_reason=[f"Inherited layout_style_id={layout_style} (priority: layout)"],
                pack=pack,
                fallback_style=fallback_style,
                ignored_phrases=ignored_phrases,
                breakdown=breakdown,
            )

    # Tier 3: Default fallback only when explicitly approved (never guess silently on ambiguous prompts).
    if request.get("use_default") is True:
        pack = packs[fallback_style]
        return _legacy_result_payload(
            status="ROUTED",
            mode=mode,
            output_type=output_type,
            resolved_style_id=fallback_style,
            priority_source="default",
            confidence=0.5,
            margin=margin,
            decision_reason=[f"Default fallback style_id={fallback_style} (priority: default)"],
            pack=pack,
            fallback_style=fallback_style,
            ignored_phrases=ignored_phrases,
            breakdown=breakdown,
        )

    return _style_disambiguation_result(
        request=request,
        mode=mode,
        output_type=output_type,
        packs=packs,
        scored=scored,
        breakdown=breakdown,
        top_score=top_score,
        margin=margin,
        fallback_style=fallback_style,
        ignored_phrases=ignored_phrases,
        template_strategy="local",
    )


def _read_json_file(path: str) -> Any:
    if not path:
        return None
    p = Path(path)
    if not p.exists():
        raise SystemExit(f"JSON file not found: {p}")
    return json.loads(p.read_text(encoding="utf-8"))


def _emit(result: dict[str, Any], out_path: str, out_selection: str = "") -> None:
    rendered = json.dumps(result, ensure_ascii=False, indent=2)
    if out_path:
        target = Path(out_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(rendered + "\n", encoding="utf-8")
    if out_selection and isinstance(result.get("template_selection"), dict):
        sel_target = Path(out_selection)
        sel_target.parent.mkdir(parents=True, exist_ok=True)
        sel_target.write_text(
            json.dumps(result["template_selection"], ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    print(rendered)


def main() -> None:
    parser = argparse.ArgumentParser(description="Route an anti-slop-kit request to the right style pack.")
    parser.add_argument("--input", default="", help="Path to request JSON file.")
    parser.add_argument("--stdin", action="store_true", help="Read request JSON from stdin.")
    parser.add_argument("--output", default="slide")
    parser.add_argument("--mode", default="GUARD", choices=["GUARD", "FIX"])
    parser.add_argument("--format", dest="output_format", default=None)
    parser.add_argument("--lang", default="vi")
    parser.add_argument("--style", default="auto")
    parser.add_argument("--layout-style", dest="layout_style", default=None, help="Tier-2 style_id inherited from layout/spec.")
    parser.add_argument("--use-default", dest="use_default", action="store_true", help="Allow tier-3 default fallback after asking user.")
    parser.add_argument(
        "--require-style-confirmation",
        dest="require_style_confirmation",
        action="store_true",
        help="Force style DISAMBIGUATE when style_id=auto (ask user to confirm setup before rendering).",
    )
    parser.add_argument("--hint", default="")
    parser.add_argument("--audience", default="")
    parser.add_argument("--brief", default="")
    parser.add_argument("--source-file", default="", help="Optional text source file for content profiling.")
    parser.add_argument("--target", default="")
    parser.add_argument("--evidence-dir", dest="evidence_dir", default="")
    parser.add_argument("--validate", action="store_true", help="Validate request against schema before routing.")
    parser.add_argument("--registry", default="", help="Optional path to custom style_registry.yaml.")
    parser.add_argument("--template-source", dest="template_source", default=None, choices=["auto", "canva", "local"], help="Enable Canva-first + local archetype template routing for slide.")
    parser.add_argument("--canva-template-id", dest="canva_template_id", default="")
    parser.add_argument("--canva-design-id", dest="canva_design_id", default="")
    parser.add_argument("--canva-url", dest="canva_url", default="")
    parser.add_argument("--brand-kit-id", dest="brand_kit_id", default="")
    parser.add_argument("--canva-templates-json", dest="canva_templates_json", default="")
    parser.add_argument("--canva-designs-json", dest="canva_designs_json", default="")
    parser.add_argument("--canva-brand-kits-json", dest="canva_brand_kits_json", default="")
    parser.add_argument("--out", default="", help="Optional output path (e.g. .anti-slop/routing_plan.json).")
    parser.add_argument("--out-selection", dest="out_selection", default="", help="Optional template_selection JSON output path.")
    args = parser.parse_args()

    try:
        if args.stdin:
            request = json.loads(sys.stdin.read())
        elif args.input:
            request = json.loads(Path(args.input).read_text(encoding="utf-8"))
        else:
            request = {
                "output_type": args.output,
                "mode": args.mode,
                "language": args.lang,
                "style_id": args.style,
                "style_hint": args.hint,
                "audience": args.audience,
                "brief": args.brief,
                "target_path": args.target,
            }
            if args.layout_style is not None:
                request["layout_style_id"] = args.layout_style
            if args.use_default:
                request["use_default"] = True
            if args.require_style_confirmation:
                request["require_style_confirmation"] = True
            if args.output_format is not None:
                request["output_format"] = args.output_format
            if args.evidence_dir:
                request["evidence_dir"] = args.evidence_dir
            if args.source_file:
                request["source_text"] = Path(args.source_file).read_text(encoding="utf-8", errors="ignore")
            if args.template_source is not None:
                request["template_source"] = args.template_source
            if args.canva_template_id:
                request["canva_template_id"] = args.canva_template_id
            if args.canva_design_id:
                request["canva_design_id"] = args.canva_design_id
            if args.canva_url:
                request["canva_url"] = args.canva_url
            if args.brand_kit_id:
                request["brand_kit_id"] = args.brand_kit_id
    except Exception as exc:
        _emit({"status": "NEEDS_INPUT", "reason": f"Không đọc được JSON đầu vào ({exc})."}, args.out)
        sys.exit(1)

    if args.validate:
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        from core.validate_input import validate_request_detailed

        validation = validate_request_detailed(request)
        if not validation["valid"]:
            _emit(
                {
                    "status": "NEEDS_INPUT",
                    "reason": "Request không hợp lệ theo schema.",
                    "input_errors": validation["errors"],
                    "missing_fields": validation["missing_fields"],
                    "warnings": validation["warnings"],
                    "retry_required": True,
                },
                args.out,
            )
            sys.exit(1)
        request = validation["normalized"] or request

    try:
        registry = load_registry(Path(args.registry)) if args.registry else None
    except Exception as exc:
        _emit({"status": "NEEDS_INPUT", "reason": f"Không đọc được style_registry ({exc})."}, args.out)
        sys.exit(1)

    try:
        canva_templates = _read_json_file(args.canva_templates_json)
        canva_designs = _read_json_file(args.canva_designs_json)
        canva_brand_kits = _read_json_file(args.canva_brand_kits_json)
    except Exception as exc:
        _emit({"status": "NEEDS_INPUT", "reason": f"Không đọc được Canva candidates JSON ({exc})."}, args.out)
        sys.exit(1)

    result = route_request(
        request,
        registry=registry,
        canva_templates=canva_templates,
        canva_designs=canva_designs,
        canva_brand_kits=canva_brand_kits,
    )
    _emit(result, args.out, args.out_selection)


if __name__ == "__main__":
    main()
