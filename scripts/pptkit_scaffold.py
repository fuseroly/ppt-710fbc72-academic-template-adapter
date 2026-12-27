"""Create a legal, clearly-marked starter spec from a template audit.

This removes mechanical layout/key/timing authoring while never fabricating
paper content: every content slot is marked [[TODO: ...]] and lint rejects
unfilled markers.
"""
from __future__ import annotations

import os
from typing import Any, Dict, List, Optional

from pptkit_audit import audit_pptx
from pptkit_core import PPTKIT_SKILL_NAME, PPTKIT_VERSION, read_json, utc_now


def _walk_find(data: Any, names: tuple[str, ...]) -> Any:
    if isinstance(data, dict):
        lk = {str(k).lower(): k for k in data.keys()}
        for name in names:
            if name.lower() in lk:
                v = data[lk[name.lower()]]
                if not isinstance(v, (dict, list)):
                    return v
        for pref in ("constraints", "constraint", "requirements", "meta", "metadata", "task"):
            if pref in lk and isinstance(data[lk[pref]], dict):
                v = _walk_find(data[lk[pref]], names)
                if v is not None:
                    return v
    return None


def _roles(n: int) -> List[str]:
    if n <= 1:
        return ["cover"]
    if n == 2:
        return ["cover", "takeaway"]
    if n == 3:
        return ["cover", "key_result", "takeaway"]
    table = {
        4: ["cover", "question", "key_result", "takeaway"],
        5: ["cover", "question", "key_result", "supporting_evidence", "takeaway"],
        6: ["cover", "question", "approach", "key_result", "supporting_evidence", "takeaway"],
        7: ["cover", "question", "approach", "key_result", "supporting_evidence", "limitations", "takeaway"],
        8: ["cover", "question", "approach", "result_figure", "key_result", "supporting_evidence", "limitations", "takeaway"],
    }
    if n in table:
        return table[n]
    base = ["cover", "question", "approach", "result_figure", "key_result", "supporting_evidence", "limitations"]
    extras = ["additional_evidence"] * (n - len(base) - 1)
    return base + extras + ["takeaway"]


_WEIGHTS = {"cover": 0.08, "question": 0.14, "approach": 0.14, "result_figure": 0.18, "key_result": 0.18,
            "supporting_evidence": 0.15, "limitations": 0.12, "implications": 0.12, "takeaway": 0.12,
            "key_evidence": 0.40, "additional_evidence": 0.14}


def _allocate(seconds: float, roles: List[str]) -> List[int]:
    ws = [_WEIGHTS.get(r, 0.14) for r in roles]
    total = sum(ws)
    vals = [max(5, int(round(seconds * w / total))) for w in ws]
    vals[-1] += int(round(seconds)) - sum(vals)
    if vals[-1] < 5:
        deficit = 5 - vals[-1]
        vals[-1] = 5
        # Borrow from the largest earlier slide without going below 5 s.
        for i in sorted(range(len(vals) - 1), key=lambda j: -vals[j]):
            take = min(deficit, max(0, vals[i] - 5))
            vals[i] -= take
            deficit -= take
            if deficit <= 0:
                break
    return vals


def build_scaffold(template: str, case_path: Optional[str] = None, slides: Optional[int] = None,
                   duration_minutes: Optional[float] = None, language: Optional[str] = None,
                   title: Optional[str] = None) -> Dict[str, Any]:
    audit = audit_pptx(os.path.abspath(template), include_fonts=False)
    if audit.get("issues"):
        errs = [x for x in audit["issues"] if x.get("severity") == "error"]
        if errs:
            raise ValueError("Template has blocking audit issues: " + "; ".join(str(x.get("message")) for x in errs))
    case = read_json(case_path) if case_path and os.path.isfile(case_path) else {}
    n_val = slides if slides is not None else _walk_find(case, ("slide_count", "expected_slide_count", "num_slides", "slides_count"))
    try:
        n = int(n_val) if n_val is not None else 8
    except (TypeError, ValueError):
        n = 8
    n = max(1, min(40, n))
    dm = duration_minutes if duration_minutes is not None else _walk_find(case, ("duration_minutes", "talk_duration_minutes", "minutes"))
    ds = _walk_find(case, ("expected_duration_seconds", "duration_seconds", "talk_duration_seconds"))
    try:
        seconds = float(dm) * 60.0 if dm is not None else (float(ds) if ds is not None else max(1, n) * 45.0)
    except (TypeError, ValueError):
        seconds = max(1, n) * 45.0
    raw_lang = language or _walk_find(case, ("language", "talk_language", "locale")) or "en-US"
    try:
        from pptkit_finalize import _normalize_language_tag
        lang = _normalize_language_tag(raw_lang) or raw_lang
    except Exception:
        lang = raw_lang
    talk_title = title or _walk_find(case, ("talk_title", "paper_title")) or "[[TODO: talk title]]"
    layouts = [l for l in audit.get("layouts", []) if l.get("suggested_role") != "vertical"]
    def find_ph(layout, types):
        return next((p for p in layout.get("placeholders", []) if p.get("type") in types and p.get("ph", {}).get("orient") != "vert"), None)
    cover = next((l for l in layouts if l.get("suggested_role") == "cover"), None)
    if cover is None:
        cover = next((l for l in layouts if find_ph(l, ("ctrTitle", "title")) and find_ph(l, ("subTitle",))), None)
    content = next((l for l in layouts if l.get("suggested_role") == "title_and_content"
                    and len([p for p in l.get("placeholders", []) if p.get("type") in ("body", "obj")]) == 1), None)
    if content is None:
        content = next((l for l in layouts if find_ph(l, ("title", "ctrTitle")) and find_ph(l, ("body", "obj"))), None)
    if content is None:
        content = next((l for l in layouts if find_ph(l, ("title", "ctrTitle"))), layouts[0])
    figure_layout = next((l for l in layouts if l.get("suggested_role") == "title_only" and find_ph(l, ("title",))), content)
    if cover is None:
        cover = content
    roles = _roles(n)
    times = _allocate(seconds, roles)
    out_slides: List[Dict[str, Any]] = []
    for i, role in enumerate(roles, 1):
        is_figure = role in ("result_figure", "supporting_evidence")
        layout = cover if role == "cover" else (figure_layout if is_figure else content)
        title_ph = find_ph(layout, ("ctrTitle", "title"))
        body_ph = None if is_figure else find_ph(layout, ("subTitle", "body", "obj"))
        fill: Dict[str, Any] = {}
        if role == "cover":
            if title_ph:
                fill[title_ph["key"]] = {"paragraphs": ["[[TODO: exact talk/paper title from source]]"], "size": 32,
                                         "color": "dk1", "align": "center"}
            if body_ph:
                fill[body_ph["key"]] = {"paragraphs": ["[[TODO: verified authors / venue / context]]",
                                                        "[[TODO: audience-appropriate subtitle]]"],
                                         "size": 18, "color": "accent1", "align": "center"}
            sh = None
        else:
            if title_ph:
                fill[title_ph["key"]] = {"paragraphs": ["[[TODO: evidence-backed assertion title]]"], "size": 30,
                                         "color": "dk1", "align": "left"}
            if body_ph:
                fill[body_ph["key"]] = {"paragraphs": [
                    {"text": "[[TODO: key evidence-grounded point with exact value/unit if applicable]]", "size": 20, "color": "dk1", "bullet": "•", "space_after_pt": 8},
                    {"text": "[[TODO: second concise point tied to a source locator]]", "size": 20, "color": "dk1", "bullet": "•", "space_after_pt": 8},
                    {"text": "[[TODO: interpretation, scope, or limitation]]", "size": 20, "color": "dk1", "bullet": "•"}
                ]}
            if is_figure:
                ss = audit.get("slide_size") or {}
                slide_w = float(ss.get("width_in") or 10.0)
                slide_h = float(ss.get("height_in") or 7.5)
                geom = (title_ph or {}).get("geom") or {}
                left = float(geom.get("x_in", slide_w * 0.055))
                top = float(geom.get("y_in", 0.35)) + float(geom.get("h_in", slide_h * 0.14)) + 0.12
                right = float(geom.get("x_in", slide_w * 0.055)) + float(geom.get("w_in", slide_w * 0.89))
                box_w = max(2.0, min((right - left) * 0.62, slide_w - left - 0.5))
                box_h = max(1.5, slide_h - top - 0.60)
                sh = {"type": "picture", "source": "../input/assets/[[TODO_replace_with_real_figure]].png",
                      "x": round(left, 3), "y": round(top, 3), "w": round(box_w, 3), "h": round(box_h, 3), "fit": "contain",
                      "figure_label": "[[TODO: Figure N]]",
                      "alt": "[[TODO: accurate description of actual figure]]",
                      "figure_ref": {"source": "[[TODO: actual input paper filename]]", "locator": "[[TODO: page + figure/table locator]]"}}
            else:
                sh = None  # type: ignore[assignment]
        slide: Dict[str, Any] = {
            "layout": layout["name"], "role": role, "time_seconds": times[i - 1],
            "claim": "[[TODO: one-sentence claim grounded in cited source]]",
            "fill": fill,
            "notes": "[[TODO: 2-4 natural spoken sentences: point, evidence/number, caveat, transition]]",
            "source_refs": [{"source": "[[TODO_INPUT_FILENAME]]", "locator": "[[TODO: page/figure/section locator]]",
                             "quote": "[[TODO: exact supporting quote or reported value]]", "basis": "direct"}],
            "uncertainty": []
        }
        if isinstance(sh, dict):
            # Explicit geometry is a starting hint only; verify against the
            # audited content area and replace with a real extracted asset.
            slide["shapes"] = [sh]
        out_slides.append(slide)
    spec: Dict[str, Any] = {
        "schema": "slide-evidence-adapter/deck-spec-v1",
        "scaffold": {"generated_by": "pptkit scaffold %s" % PPTKIT_VERSION, "created_at_utc": utc_now(),
                     "warning": "Starter skeleton only. Replace every [[TODO...]] marker and all placeholder content with real source-backed facts; lint rejects unfilled markers."},
        "title": str(talk_title), "language": str(lang), "expected_slide_count": n,
        "slide_numbers": True, "cover_slide_number": False,
        "footer": "[[TODO: short footer or delete this field]]",
        "slides": out_slides
    }
    if abs(seconds - round(seconds / 60.0) * 60.0) < 0.01 and seconds >= 60:
        spec["duration_minutes"] = round(seconds / 60.0, 4)
    else:
        spec["expected_duration_seconds"] = round(seconds, 2)
    return spec
