"""Geometry/readability/content-contract linter for built presentations."""
from __future__ import annotations

import math
import os
import re
import json
from typing import Any, Dict, List, Optional, Tuple

from pptkit_core import EMU_PER_INCH, contrast_ratio, read_json, sha256_file, utc_now
from pptkit_audit import audit_pptx


def _measure_em(text: str, bold: bool = False) -> float:
    total = 0.0
    for ch in text:
        cp = ord(ch)
        if ch in (" ", "\t", "\u00a0"):
            w = 0.29
        elif cp >= 0x2E80 or ch in "“”‘’—…•→←↑↓×÷≥≤±≈μΩ°":
            w = 1.0 if cp >= 0x2E80 else 0.72
        elif ch.isdigit():
            w = 0.56
        elif ch.isupper():
            w = 0.64
        elif ch.isalpha():
            w = 0.515
        elif ch in "ilI.,:;'|!":
            w = 0.28
        elif ch in "mwMW@%&":
            w = 0.82
        else:
            w = 0.43
        total += w * (1.04 if bold else 1.0)
    return total


def _wrap_lines(text: str, size_pt: float, avail_pt: float, bold: bool = False) -> Tuple[int, float]:
    """Estimate wrapped line count and largest overflow beyond avail_pt."""
    if avail_pt <= 0:
        return 1, _measure_em(text, bold) * size_pt
    total_lines = 0
    max_word_overflow = 0.0
    # Keep Latin words/numbers intact; CJK characters and punctuation can break.
    for raw_line in text.split("\n"):
        tokens = re.findall(r"[A-Za-z0-9À-ÖØ-öø-ÿ]+(?:[.'’_\-/][A-Za-z0-9À-ÖØ-öø-ÿ]+)*|\s+|.", raw_line)
        lines = 1
        used = 0.0
        for tok in tokens:
            wtok = _measure_em(tok, bold) * size_pt
            if tok.isspace():
                if used > 0:
                    used += wtok
                continue
            if used > 0 and used + wtok > avail_pt * 1.005:
                lines += 1
                used = 0.0
            if wtok > avail_pt * 1.005:
                # Very long unbreakable token: wrapped character-wise by most renderers.
                extra = wtok / avail_pt
                pieces = max(1, int(math.ceil(extra)))
                max_word_overflow = max(max_word_overflow, wtok - avail_pt)
                lines += (pieces - 1)
                used = wtok - (pieces - 1) * avail_pt
            else:
                used += wtok
        total_lines += max(1, lines)
    return total_lines, max_word_overflow


def _style_level(shape: Dict[str, Any], level: int) -> Dict[str, Any]:
    styles = shape.get("style_levels") or {}
    return styles.get(level) or styles.get(str(level)) or {}


def _body_pr_attr(shape: Dict[str, Any], key: str, default: float) -> float:
    resolved = shape.get("resolved_body_pr") or {}
    attrs = resolved.get("attrs") if isinstance(resolved.get("attrs"), dict) else resolved
    try:
        return float(attrs.get(key, default))
    except (TypeError, ValueError):
        return default


def _paragraph_metrics(shape: Dict[str, Any], paragraphs: List[Dict[str, Any]], box_w_in: float, box_h_in: float,
                       default_size: float = 18.0) -> Dict[str, Any]:
    """Estimate text height, sizes, and per-paragraph overflow for one text frame."""
    left = _body_pr_attr(shape, "lIns", 91440.0) / EMU_PER_INCH
    right = _body_pr_attr(shape, "rIns", 91440.0) / EMU_PER_INCH
    top = _body_pr_attr(shape, "tIns", 45720.0) / EMU_PER_INCH
    bottom = _body_pr_attr(shape, "bIns", 45720.0) / EMU_PER_INCH
    base_w = max(1.0, (box_w_in - left - right) * 72.0)
    base_h = max(1.0, (box_h_in - top - bottom) * 72.0)
    total_h = 0.0
    min_size: Optional[float] = None
    max_size = 0.0
    bodies_with_text = 0
    very_long_tokens = 0
    per_para = []
    for para in paragraphs:
        text = para.get("text", "")
        if not text.strip():
            # Empty paragraphs still consume a line in our explicit XML.
            total_h += default_size * 1.2
            continue
        bodies_with_text += 1
        props = para.get("props") or {}
        lvl = int(para.get("level", props.get("level", 0)) or 0)
        inherited = _style_level(shape, lvl)
        sizes = []
        bold = False
        for run in para.get("runs") or []:
            if run.get("break"):
                continue
            if not str(run.get("text", "")).strip():
                continue
            sz = run.get("size_pt")
            if sz is None:
                sz = props.get("size_pt", inherited.get("size_pt", default_size))
            try:
                sz = float(sz)
            except (TypeError, ValueError):
                sz = default_size
            if sz > 0:
                sizes.append(sz)
                min_size = sz if min_size is None else min(min_size, sz)
                max_size = max(max_size, sz)
            braw = run.get("b", props.get("b", inherited.get("b")))
            if braw in ("1", "true", True, 1):
                bold = True
        size = max(sizes) if sizes else float(props.get("size_pt", inherited.get("size_pt", default_size)) or default_size)
        if not sizes:
            min_size = size if min_size is None else min(min_size, size)
            max_size = max(max_size, size)
        mar_l_emu = 0.0
        for source in (props, inherited):
            val = source.get("marL") if isinstance(source, dict) else None
            if val is not None:
                try:
                    mar_l_emu = float(val)
                except (TypeError, ValueError):
                    pass
                break
        avail = max(1.0, base_w - max(0.0, mar_l_emu) / EMU_PER_INCH * 72.0)
        lines, long_over = _wrap_lines(text, size, avail, bold)
        if long_over > 0:
            very_long_tokens += 1
        ls_pct = props.get("line_spacing_pct")
        factor = 1.2
        if ls_pct is not None:
            try:
                factor = max(0.5, float(ls_pct) / 100.0 * 1.2)
            except (TypeError, ValueError):
                pass
        before = float(props.get("space_before_pt") or 0.0)
        after = float(props.get("space_after_pt") or 0.0)
        ph = lines * size * factor + before + after
        total_h += ph
        per_para.append({"text": text[:120], "level": lvl, "size_pt": size, "lines_est": lines, "height_pt": round(ph, 2)})
    return {"available_width_pt": round(base_w, 2), "available_height_pt": round(base_h, 2),
            "estimated_height_pt": round(total_h, 2), "overflow_ratio": round(total_h / base_h, 4) if base_h else 0,
            "min_font_pt": min_size, "max_font_pt": max_size, "text_paragraphs": bodies_with_text,
            "very_long_tokens": very_long_tokens, "paragraphs": per_para}


def _overlap(a: Dict[str, Any], b: Dict[str, Any]) -> float:
    ax, ay, aw, ah = a["x"], a["y"], a["w"], a["h"]
    bx, by, bw, bh = b["x"], b["y"], b["w"], b["h"]
    iw = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
    ih = max(0.0, min(ay + ah, by + bh) - max(ay, by))
    return iw * ih


def lint_deck(pptx_path: str, spec: Dict[str, Any], manifest: Optional[Dict[str, Any]] = None,
              audit: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    manifest = manifest or {}
    audit = audit or audit_pptx(pptx_path, include_fonts=True)
    errors: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    overflow: List[Dict[str, Any]] = []
    overlaps: List[Dict[str, Any]] = []
    metrics: Dict[str, Any] = {}

    def err(code: str, message: str, slide: Optional[int] = None, **extra: Any) -> None:
        d = {"code": code, "message": message}
        if slide is not None:
            d["slide"] = slide
        d.update(extra)
        errors.append(d)

    def warn(code: str, message: str, slide: Optional[int] = None, **extra: Any) -> None:
        d = {"code": code, "message": message}
        if slide is not None:
            d["slide"] = slide
        d.update(extra)
        warnings.append(d)

    slides_spec = spec.get("slides") or []
    slides = audit.get("slides") or []
    ss = audit.get("slide_size") or {}
    slide_w, slide_h = float(ss.get("width_in") or 0), float(ss.get("height_in") or 0)
    metrics["slide_count"] = len(slides)
    metrics["spec_slide_count"] = len(slides_spec)
    if "[[TODO" in json.dumps({k: v for k, v in spec.items() if k not in ("slides", "scaffold")}, ensure_ascii=False):
        err("unfilled_scaffold_marker", "Top-level spec still contains a [[TODO...]] scaffold marker.")
    for i, sspec0 in enumerate(slides_spec):
        if "[[TODO" in json.dumps(sspec0, ensure_ascii=False):
            err("unfilled_scaffold_marker", "Slide %d still contains a [[TODO...]] scaffold marker; replace it with actual source-backed content." % (i + 1), i + 1)

    # Package/template integrity.
    for issue in audit.get("issues") or []:
        if issue.get("severity") == "error":
            err("package_" + str(issue.get("code")), str(issue.get("message")))
        else:
            warn("package_" + str(issue.get("code")), str(issue.get("message")))
    if manifest:
        if manifest.get("preserved_all_master_layout_theme_parts") is False:
            err("template_not_preserved", "One or more original master/layout/theme parts changed; the target template inheritance is not intact.")
        for w in manifest.get("warnings") or []:
            extra = {}
            if w.get("slide") is not None:
                extra["slide"] = w["slide"]
            if w.get("severity") == "error":
                err(str(w.get("code")), str(w.get("message")), **extra)
            else:
                warn(str(w.get("code")), str(w.get("message")), **extra)
        for c in manifest.get("contrast_checks") or []:
            ratio = float(c.get("contrast_ratio") or 0)
            if ratio < 3.0:
                err("low_contrast", "Contrast %.2f:1 is below 3:1 for %s on slide %s." % (ratio, c.get("name"), c.get("slide")),
                    c.get("slide"), foreground=c.get("foreground"), background=c.get("background"))
            elif ratio < 4.5:
                warn("contrast_below_4_5", "Contrast %.2f:1 is below 4.5:1 for normal-sized text (%s, slide %s)." % (ratio, c.get("name"), c.get("slide")),
                     c.get("slide"), foreground=c.get("foreground"), background=c.get("background"))
        metrics["original_template_parts_preserved"] = sum(1 for v in (manifest.get("preserved_template_parts") or {}).values() if v)
        metrics["original_template_parts_total"] = len(manifest.get("preserved_template_parts") or {})

    # Font availability is a portability warning, not a structural failure.
    missing_fonts = []
    langs = [str(spec.get("language") or spec.get("lang") or "en").lower()]
    for s in slides_spec:
        if isinstance(s, dict) and s.get("language"):
            langs.append(str(s["language"]).lower())
    relevant_scripts = set()
    for lang in langs:
        if lang.startswith(("zh-hant", "zh-tw", "zh-hk", "zh-mo")):
            relevant_scripts.add("Hant")
        elif lang.startswith("zh"):
            relevant_scripts.add("Hans")
        elif lang.startswith("ja"):
            relevant_scripts.add("Jpan")
        elif lang.startswith("ko"):
            relevant_scripts.add("Hang")
    for master in audit.get("masters") or []:
        for row in master.get("font_availability") or []:
            role = str(row.get("role") or "")
            script_suffix = next((sc for sc in ("Hans", "Hant", "Jpan", "Hang") if role.endswith("_" + sc)), None)
            if script_suffix and script_suffix not in relevant_scripts:
                continue
            if row.get("installed") is False:
                missing_fonts.append(row.get("font"))
                warn("font_not_installed", "Theme font %r (%s) is not installed locally; preserve the template theme but record renderer substitution." % (row.get("font"), role))
    metrics["theme_fonts_missing"] = sorted(set(missing_fonts))

    # Expected slide count from the authored contract/spec.
    expected = spec.get("expected_slide_count", spec.get("slide_count"))
    if expected is not None and _num_ok(expected):
        try:
            if int(expected) != len(slides):
                err("slide_count_mismatch", "Deck has %d slides but spec requires %d." % (len(slides), int(expected)))
        except Exception:
            pass

    # Content contract checks against the spec (one-to-one in order).
    if len(slides_spec) != len(slides):
        err("slide_count_audit_mismatch", "Built deck slide count (%d) differs from spec slide count (%d)." % (len(slides), len(slides_spec)))
    roles = []
    time_values: List[float] = []
    refs_total = 0
    notes_total = 0
    for i, slide in enumerate(slides):
        sn = slide.get("number", i + 1)
        sspec = slides_spec[i] if i < len(slides_spec) and isinstance(slides_spec[i], dict) else {}
        if not str(slide.get("title") or "").strip():
            err("missing_title", "Slide %d has no populated title placeholder/text." % sn, sn)
        if not str(slide.get("notes") or "").strip():
            err("empty_notes", "Slide %d has no speaker notes." % sn, sn)
        notes_total += 1 if str(slide.get("notes") or "").strip() else 0
        role = sspec.get("role")
        if role:
            roles.append(str(role))
        else:
            warn("role_missing", "Slide %d has no narrative role in spec." % sn, sn)
        refs = sspec.get("source_refs", sspec.get("evidence"))
        if not refs or not isinstance(refs, list):
            if not sspec.get("allow_no_source"):
                err("missing_source_refs", "Slide %d has no page-level source_refs evidence." % sn, sn)
        else:
            for j, ref in enumerate(refs):
                if not isinstance(ref, dict) or not str(ref.get("source") or "").strip() or not str(ref.get("locator") or "").strip():
                    err("malformed_source_ref", "Slide %d source_refs[%d] must include non-empty source and locator." % (sn, j), sn)
                    continue
                refs_total += 1
        tv = sspec.get("time_seconds", sspec.get("timing_seconds"))
        if _num_ok(tv) and float(tv) > 0:
            time_values.append(float(tv))
        elif sspec:
            warn("timing_missing", "Slide %d has no positive time_seconds." % sn, sn)
        # Explicit narrative role advice is non-blocking.
    metrics["source_refs_count"] = refs_total
    metrics["slides_with_notes"] = notes_total
    metrics["roles"] = roles
    if time_values:
        total_time = sum(time_values)
        metrics["timing_seconds_sum"] = round(total_time, 2)
        target = None
        if _num_ok(spec.get("expected_duration_seconds")):
            target = float(spec["expected_duration_seconds"])
        elif _num_ok(spec.get("duration_seconds")):
            target = float(spec["duration_seconds"])
        elif _num_ok(spec.get("duration_minutes")):
            target = float(spec["duration_minutes"]) * 60.0
        if target is not None:
            metrics["timing_target_seconds"] = target
            if abs(total_time - target) > max(1.0, target * 0.02):
                err("timing_mismatch", "Per-slide timing sums to %.1fs but target is %.1fs." % (total_time, target))
        if len(time_values) != len(slides):
            warn("timing_incomplete", "Only %d of %d slides declare positive timing." % (len(time_values), len(slides)))

    total_text_shapes = 0
    total_pics = 0
    total_tables = 0
    inherited_ph = 0
    explicit_ph = 0
    all_font_sizes: List[float] = []
    for slide in slides:
        sn = slide.get("number")
        boxes_for_overlap: List[Dict[str, Any]] = []
        for sh in slide.get("shapes") or []:
            role = sh.get("role") or ""
            kind = sh.get("shape_kind") or ""
            geom = sh.get("geom") or {}
            emu = geom.get("emu") or {}
            box = None
            if all(k in emu for k in ("x", "y", "w", "h")):
                box = {k: float(emu[k]) / EMU_PER_INCH for k in ("x", "y", "w", "h")}
            if box:
                tol = 0.025
                if box["x"] < -tol or box["y"] < -tol or box["x"] + box["w"] > slide_w + tol or box["y"] + box["h"] > slide_h + tol:
                    err("shape_out_of_bounds", "Shape %r on slide %d extends outside the slide (x=%.2f, y=%.2f, w=%.2f, h=%.2f; slide %.2f×%.2f)." %
                        (sh.get("name"), sn, box["x"], box["y"], box["w"], box["h"], slide_w, slide_h), sn, shape_id=sh.get("id"))
            if sh.get("ph"):
                if geom.get("source") in ("layout", "master"):
                    inherited_ph += 1
                elif geom.get("source") == "explicit":
                    explicit_ph += 1
                    if role not in ("picture", "table"):
                        warn("explicit_placeholder_geometry", "Placeholder %r on slide %d carries explicit geometry instead of inheriting layout geometry." % (sh.get("name"), sn), sn, shape_id=sh.get("id"))
            if kind == "pic":
                total_pics += 1
                ac = sh.get("aspect_check") or {}
                if ac.get("assessment") == "distorted":
                    err("picture_aspect_distortion", "Picture %r on slide %d is distorted (relative aspect error %.3f)." %
                        (sh.get("name"), sn, ac.get("relative_error") or 0), sn, shape_id=sh.get("id"))
                if box and role not in ("footer", "slide_number"):
                    boxes_for_overlap.append({"id": sh.get("id"), "name": sh.get("name"), "role": role or kind,
                                              "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"]})
                continue
            if kind == "graphicFrame" and sh.get("graphic_kind") == "table":
                total_tables += 1
                if box and role not in ("footer", "slide_number"):
                    boxes_for_overlap.append({"id": sh.get("id"), "name": sh.get("name"), "role": "table",
                                              "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"]})
                tbl = sh.get("table") or {}
                cols = [float(x) / EMU_PER_INCH for x in tbl.get("columns_emu") or []]
                rows = tbl.get("rows") or []
                for ri, row in enumerate(rows):
                    rh = float(row.get("height_emu") or 0) / EMU_PER_INCH
                    for ci, cell in enumerate(row.get("cells") or []):
                        cw = cols[ci] if ci < len(cols) else (box["w"] / max(1, len(row.get("cells") or [])) if box else 0)
                        if cw <= 0 or rh <= 0:
                            continue
                        cshape = {"resolved_body_pr": {"lIns": int(0.08 * EMU_PER_INCH), "rIns": int(0.08 * EMU_PER_INCH),
                                                       "tIns": int(0.035 * EMU_PER_INCH), "bIns": int(0.035 * EMU_PER_INCH)}}
                        pm = _paragraph_metrics(cshape, cell.get("paragraphs") or [], cw, rh, default_size=14.0)
                        if pm["min_font_pt"] is not None:
                            all_font_sizes.append(pm["min_font_pt"])
                            if pm["min_font_pt"] < 10.0:
                                err("table_font_too_small", "Table cell r%d c%d on slide %d uses %.1fpt (<10pt)." % (ri + 1, ci + 1, sn, pm["min_font_pt"]), sn, shape_id=sh.get("id"))
                            elif pm["min_font_pt"] < 12.5:
                                warn("table_font_small", "Table cell r%d c%d on slide %d uses %.1fpt; verify readability." % (ri + 1, ci + 1, sn, pm["min_font_pt"]), sn, shape_id=sh.get("id"))
                        if pm["overflow_ratio"] > 1.05:
                            err("table_cell_overflow", "Table cell r%d c%d on slide %d is estimated to overflow (%.2f× capacity)." %
                                (ri + 1, ci + 1, sn, pm["overflow_ratio"]), sn, shape_id=sh.get("id"), row=ri + 1, col=ci + 1, estimate=pm)
                        elif pm["overflow_ratio"] > 1.0:
                            warn("table_cell_tight", "Table cell r%d c%d on slide %d is estimated to be tight (%.2f× capacity)." %
                                 (ri + 1, ci + 1, sn, pm["overflow_ratio"]), sn, shape_id=sh.get("id"))
                continue
            if kind == "sp" and sh.get("text", "").strip():
                total_text_shapes += 1
                if not box:
                    warn("text_without_geometry", "Text shape %r on slide %d has no computable geometry." % (sh.get("name"), sn), sn, shape_id=sh.get("id"))
                    continue
                default_size = 40.0 if role == "title" else (28.0 if role in ("body", "subtitle") else 18.0)
                pm = _paragraph_metrics(sh, sh.get("paragraphs") or [], box["w"], box["h"], default_size=default_size)
                if pm["min_font_pt"] is not None:
                    all_font_sizes.append(pm["min_font_pt"])
                # Footer, date and slide-number fields are intentionally small.
                if role in ("footer", "slide_number", "dt", "hdr"):
                    continue
                if pm["text_paragraphs"] > 0:
                    if pm["overflow_ratio"] > 1.05:
                        err("text_overflow", "Text shape %r on slide %d is estimated to overflow (%.2f× capacity; %.1fpt vs %.1fpt available)." %
                            (sh.get("name"), sn, pm["overflow_ratio"], pm["estimated_height_pt"], pm["available_height_pt"]),
                            sn, shape_id=sh.get("id"), estimate={k: v for k, v in pm.items() if k != "paragraphs"})
                        overflow.append({"slide": sn, "shape": sh.get("name"), "role": role, **{k: v for k, v in pm.items() if k != "paragraphs"}})
                    elif pm["overflow_ratio"] > 1.0:
                        warn("text_tight", "Text shape %r on slide %d is estimated to be tight (%.2f× capacity)." %
                             (sh.get("name"), sn, pm["overflow_ratio"]), sn, shape_id=sh.get("id"))
                    if pm["very_long_tokens"]:
                        warn("long_unbroken_token", "Text shape %r on slide %d contains %d token(s) wider than a line; confirm wrapping." %
                             (sh.get("name"), sn, pm["very_long_tokens"]), sn, shape_id=sh.get("id"))
                    msz = pm["min_font_pt"] or 0
                    if msz < 10.0:
                        err("font_too_small", "Text on slide %d (%s) uses %.1fpt (<10pt readable floor)." % (sn, sh.get("name"), msz), sn, shape_id=sh.get("id"))
                    elif role == "title" and msz < 22.0:
                        warn("title_font_small", "Title on slide %d uses %.1fpt; confirm projection readability." % (sn, msz), sn, shape_id=sh.get("id"))
                    elif role == "body" and msz < 14.0:
                        warn("body_font_small", "Body text on slide %d uses %.1fpt; confirm readability for the requested audience." % (sn, msz), sn, shape_id=sh.get("id"))
                if role not in ("footer", "slide_number", "dt", "hdr"):
                    boxes_for_overlap.append({"id": sh.get("id"), "name": sh.get("name"), "role": role or "textbox",
                                              "x": box["x"], "y": box["y"], "w": box["w"], "h": box["h"]})
            elif kind == "grpSp":
                warn("grouped_shapes_present", "Slide %d contains grouped shapes; inspect rendered preview for inherited layout compatibility." % sn, sn)
        # Conservative pairwise overlap warnings on visible content boxes.
        for i in range(len(boxes_for_overlap)):
            for j in range(i + 1, len(boxes_for_overlap)):
                a, b = boxes_for_overlap[i], boxes_for_overlap[j]
                area_a, area_b = a["w"] * a["h"], b["w"] * b["h"]
                if area_a <= 0 or area_b <= 0:
                    continue
                inter = _overlap(a, b)
                frac = inter / min(area_a, area_b)
                if frac >= 0.12:
                    overlaps.append({"slide": sn, "a": a["name"], "b": b["name"], "intersection_fraction_of_smaller": round(frac, 3),
                                     "box_a": [round(a[k], 3) for k in ("x", "y", "w", "h")], "box_b": [round(b[k], 3) for k in ("x", "y", "w", "h")]})
                    warn("shape_overlap", "Slide %d shapes %r and %r overlap by %.0f%% of the smaller box; inspect rendered preview." %
                         (sn, a["name"], b["name"], frac * 100), sn)
    metrics["text_shapes"] = total_text_shapes
    metrics["pictures"] = total_pics
    metrics["native_tables"] = total_tables
    metrics["inherited_placeholder_shapes"] = inherited_ph
    metrics["explicit_placeholder_shapes"] = explicit_ph
    metrics["min_explicit_font_pt"] = min(all_font_sizes) if all_font_sizes else None
    metrics["max_explicit_font_pt"] = max(all_font_sizes) if all_font_sizes else None

    # Evidence-bearing figures should carry a locator, not only an image.
    if manifest:
        for sm in manifest.get("slides") or []:
            sn = sm.get("number")
            for fig in sm.get("figures") or []:
                fref = fig.get("figure_ref")
                if not (isinstance(fref, dict) and str(fref.get("source") or "").strip() and str(fref.get("locator") or "").strip()):
                    warn("figure_ref_missing", "Picture %r on slide %s has no figure_ref/source locator." % (fig.get("label") or fig.get("source_asset"), sn), sn,
                         shape_id=fig.get("shape_id"))

    status = "pass" if not errors else "fail"
    return {
        "schema": "pptkit.lint.v1",
        "generated_at_utc": utc_now(),
        "file": os.path.basename(pptx_path),
        "sha256": sha256_file(pptx_path) if os.path.exists(pptx_path) else None,
        "status": status,
        "summary": {"status": status, "error_count": len(errors), "warning_count": len(warnings),
                    "checks": {
                        "package_openable": not any(e["code"].startswith("package_") for e in errors),
                        "template_parts_preserved": metrics.get("original_template_parts_preserved") == metrics.get("original_template_parts_total") if manifest else None,
                        "notes_complete": notes_total == len(slides) and len(slides) > 0,
                        "evidence_refs_complete": refs_total > 0 and not any(e["code"] == "missing_source_refs" for e in errors),
                        "pictures_proportional": not any(e["code"] == "picture_aspect_distortion" for e in errors),
                        "text_overflow_free_estimate": not any(e["code"].endswith("overflow") for e in errors),
                        "timing_within_target": not any(e["code"] == "timing_mismatch" for e in errors),
                    }},
        "metrics": metrics,
        "errors": errors,
        "warnings": warnings,
        "overflow_estimates": overflow,
        "overlap_candidates": overlaps,
        "limitations": [
            "Overflow is a deterministic heuristic based on character widths, line wrapping and text-frame geometry; final rendered pages must still be visually inspected.",
            "Overlap candidates are conservative bounding-box warnings and may include intentional layering; inspect the PDF/PNG preview.",
            "The linter checks structure, readability risk and declared evidence references; it cannot independently prove every scientific claim without reading the sources."
        ],
    }


def _num_ok(x: Any) -> bool:
    if isinstance(x, bool) or x is None:
        return False
    try:
        float(x)
        return True
    except (TypeError, ValueError):
        return False


def lint_to_text(report: Dict[str, Any]) -> str:
    lines = ["PPTKIT LINT %s" % str(report.get("status", "")).upper()]
    m = report.get("metrics") or {}
    lines.append("slides=%s text_shapes=%s pictures=%s tables=%s inherited_placeholders=%s" %
                 (m.get("slide_count"), m.get("text_shapes"), m.get("pictures"), m.get("native_tables"), m.get("inherited_placeholder_shapes")))
    for e in report.get("errors") or []:
        lines.append("ERROR [%s] slide=%s %s" % (e.get("code"), e.get("slide", "-"), e.get("message")))
    for w in report.get("warnings") or []:
        lines.append("WARN  [%s] slide=%s %s" % (w.get("code"), w.get("slide", "-"), w.get("message")))
    lines.append("total: %d error(s), %d warning(s)" % (report["summary"]["error_count"], report["summary"]["warning_count"]))
    return "\n".join(lines) + "\n"
