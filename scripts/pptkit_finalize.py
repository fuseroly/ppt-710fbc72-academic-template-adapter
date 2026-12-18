"""Build the structured result, evidence map, QA report, and change log."""
from __future__ import annotations

import copy
import csv
import glob
import json
import os
import platform
import shutil
import sys
from typing import Any, Dict, Iterable, List, Optional, Tuple

from pptkit_audit import audit_pptx
from pptkit_core import PPTKIT_SKILL_NAME, PPTKIT_VERSION, ensure_dir, read_json, sha256_file, utc_now, write_json
from pptkit_lint import lint_deck
from pptkit_render import render_to_text
from pptkit_verify import verify_render


_MIME = {".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
         ".pdf": "application/pdf", ".png": "image/png", ".json": "application/json",
         ".md": "text/markdown", ".csv": "text/csv", ".txt": "text/plain"}


def _rel_posix(path: str, base: str) -> str:
    return os.path.relpath(path, base).replace("\\", "/")


def _safe_under(path: str, base: str) -> bool:
    try:
        return os.path.commonpath([os.path.abspath(path), os.path.abspath(base)]) == os.path.abspath(base)
    except ValueError:
        return False


def _artifact(path: str, out_dir: str, role: str) -> Dict[str, Any]:
    ext = os.path.splitext(path)[1].lower()
    return {"path": _rel_posix(path, out_dir), "role": role, "mime": _MIME.get(ext, "application/octet-stream"),
            "bytes": os.path.getsize(path), "sha256": sha256_file(path)}


def _extract_contract_requirements(oc: Any) -> Dict[str, List[str]]:
    req = {"files": [], "fields": []}
    def add(key: str, val: Any) -> None:
        target = "files" if any(x in key.lower() for x in ("file", "artifact", "path")) else "fields"
        if isinstance(val, str):
            req[target].append(val)
        elif isinstance(val, list):
            for v in val:
                if isinstance(v, str):
                    req[target].append(v)
                elif isinstance(v, dict):
                    for kk in ("name", "path", "field"):
                        if isinstance(v.get(kk), str):
                            req[target].append(v[kk])
    def walk(x: Any) -> None:
        if isinstance(x, dict):
            for k, v in x.items():
                lk = k.lower()
                if any(tok in lk for tok in ("required_file", "required_output", "required_result_field", "required_field", "result_fields", "expected_files")):
                    add(lk, v)
                else:
                    walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
    walk(oc)
    req["files"] = list(dict.fromkeys(req["files"]))
    req["fields"] = list(dict.fromkeys(req["fields"]))
    return req


def _load_optional(path: Optional[str]) -> Optional[Dict[str, Any]]:
    if path and os.path.isfile(path):
        try:
            return read_json(path)
        except Exception:
            return None
    return None


def finalize_result(case_path: Optional[str], spec_path: str, out_dir: str,
                    pptx_path: Optional[str] = None, pdf_path: Optional[str] = None,
                    png_dir: Optional[str] = None, work_dir: Optional[str] = None,
                    manifest_path: Optional[str] = None, render_manifest_path: Optional[str] = None,
                    status_override: Optional[str] = None) -> Dict[str, Any]:
    out_dir = ensure_dir(out_dir)
    spec = read_json(spec_path)
    work_dir = os.path.abspath(work_dir or os.path.dirname(os.path.abspath(spec_path)))
    ensure_dir(work_dir)
    pptx_path = os.path.abspath(pptx_path or os.path.join(out_dir, "presentation.pptx"))
    pdf_path = os.path.abspath(pdf_path or os.path.join(out_dir, "presentation.pdf"))
    png_dir = os.path.abspath(png_dir or os.path.join(out_dir, "previews"))
    manifest_path = manifest_path or os.path.join(work_dir, "build_manifest.json")
    render_manifest_path = render_manifest_path or os.path.join(work_dir, "render_manifest.json")
    manifest = _load_optional(manifest_path) or {}
    render_manifest = _load_optional(render_manifest_path) or {}
    case_data = _load_optional(case_path) or {}
    case_id = None
    for k in ("case_id", "caseId", "id", "input_id"):
        if isinstance(case_data.get(k), (str, int)) and str(case_data.get(k)).strip():
            case_id = case_data[k]
            break
    if case_id is None:
        case_id = spec.get("case_id") or spec.get("caseId") or (os.path.splitext(os.path.basename(case_path))[0] if case_path else "unknown")
    case_id = str(case_id)

    audit = audit_pptx(pptx_path, include_fonts=True) if os.path.isfile(pptx_path) else {"issues": [{"severity": "error", "code": "pptx_missing", "message": "PPTX missing"}], "slides": []}
    manifest_matches = bool(manifest.get("output", {}).get("sha256") == audit.get("sha256")) if manifest else False
    if manifest and not manifest_matches:
        manifest = dict(manifest)
        manifest["_stale_warning"] = "Build manifest hash differs from the final PPTX; template-preservation claims and figure records were not trusted."
        manifest_for_lint = {k: v for k, v in manifest.items() if k not in ("preserved_template_parts", "preserved_all_master_layout_theme_parts", "warnings", "contrast_checks", "slides")}
    else:
        manifest_for_lint = manifest
    lint = lint_deck(pptx_path, spec, manifest_for_lint, audit=audit) if os.path.isfile(pptx_path) else {
        "schema": "pptkit.lint.v1", "status": "fail", "summary": {"status": "fail", "error_count": 1, "warning_count": 0,
        "checks": {}}, "metrics": {}, "errors": [{"code": "pptx_missing", "message": "PPTX missing"}], "warnings": [], "limitations": []}
    write_json(os.path.join(work_dir, "lint_report.json"), lint)
    verify = verify_render(pptx_path, audit, pdf_path, png_dir,
                           language_hint=str(spec.get("language") or spec.get("lang") or "en")) if os.path.isfile(pptx_path) else {
        "schema": "pptkit.render-verification.v1", "status": "render_verification_failed",
        "pdf": {"available": False}, "png": {"available": False}, "warnings": ["PPTX missing"], "checks": {}, "limitations": []}
    write_json(os.path.join(work_dir, "render_verification.json"), verify)

    # Evidence map rows, one per source_ref plus figure refs.
    slides_spec = spec.get("slides") or []
    manifest_slides = manifest.get("slides") or [] if manifest_matches else []
    evidence_rows: List[Dict[str, Any]] = []
    result_slides: List[Dict[str, Any]] = []
    uncertainties: List[str] = []
    for i, aslide in enumerate(audit.get("slides") or []):
        sn = aslide.get("number", i + 1)
        ss = slides_spec[i] if i < len(slides_spec) and isinstance(slides_spec[i], dict) else {}
        ms = manifest_slides[i] if i < len(manifest_slides) and isinstance(manifest_slides[i], dict) else {}
        title = str(aslide.get("title") or ss.get("title") or "").strip()
        claim = str(ss.get("claim") or title).strip()
        refs = ss.get("source_refs", ss.get("evidence")) or []
        refs_norm: List[Dict[str, Any]] = []
        if isinstance(refs, list):
            for ref in refs:
                if not isinstance(ref, dict):
                    continue
                rn = {"source": str(ref.get("source") or ""), "locator": str(ref.get("locator") or ""),
                      "quote": ref.get("quote"), "value": ref.get("value"),
                      "basis": ref.get("basis") or ref.get("type") or "direct",
                      "status": "mapped" if ref.get("source") and ref.get("locator") else "incomplete"}
                refs_norm.append(rn)
                evidence_rows.append({
                    "slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "text_or_data_claim",
                    "source": rn["source"], "locator": rn["locator"], "evidence_note": rn.get("quote") or rn.get("value") or "",
                    "basis": rn["basis"], "status": rn["status"], "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or [])),
                })
        figures_record: List[Dict[str, Any]] = []
        for fig in ms.get("figures") or []:
            fref = fig.get("figure_ref") or {}
            rec = {"label": fig.get("label") or "", "source_asset": fig.get("source_asset"),
                   "media_part": fig.get("media_part"), "shape_id": fig.get("shape_id"),
                   "pixel_size": fig.get("pixel_size"), "placed_box_in": fig.get("box_in"),
                   "fit": fig.get("fit"), "crop": fig.get("crop"),
                   "relative_aspect_error": fig.get("relative_aspect_error"),
                   "figure_ref": fref or None, "alt_text": fig.get("alt")}
            figures_record.append(rec)
            if isinstance(fref, dict) and fref.get("locator"):
                evidence_rows.append({
                    "slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "figure_or_table_visual",
                    "source": str(fref.get("source") or fig.get("source_asset") or ""),
                    "locator": str(fref.get("locator") or ""),
                    "evidence_note": str(fref.get("caption") or fig.get("alt") or ""),
                    "basis": "visual_asset", "status": "mapped",
                    "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or [])),
                })
        if not refs_norm:
            evidence_rows.append({"slide_number": sn, "slide_title": title, "claim": claim, "evidence_kind": "text_or_data_claim",
                                  "source": "", "locator": "", "evidence_note": "", "basis": "", "status": "unsupported",
                                  "uncertainty": " | ".join(str(x) for x in (ss.get("uncertainty") or []))})
        su = ss.get("uncertainty") or []
        if isinstance(su, str):
            su = [su]
        for u in su:
            uncertainties.append("Slide %s: %s" % (sn, u))
        edits = ss.get("edit_actions") or ss.get("changes")
        if not edits and manifest_matches and ms.get("actions"):
            edits = ["%s%s" % (a.get("action"), (" key=" + str(a.get("placeholder_key"))) if a.get("placeholder_key") else "")
                     for a in ms.get("actions") or []]
        result_slides.append({
            "number": sn,
            "title": title,
            "claim": claim,
            "narrative_role": ss.get("role"),
            "time_seconds": ss.get("time_seconds", ss.get("timing_seconds")),
            "speaker_notes": aslide.get("notes") or "",
            "layout": {"name": aslide.get("layout_name"), "index": aslide.get("layout_index"),
                       "part": aslide.get("layout_part"), "master_part": aslide.get("master_part")},
            "source_refs": refs_norm,
            "figures": figures_record,
            "uncertainty": su,
            "edit_actions": edits or [],
            "actual_text": {"title": aslide.get("title"), "body": aslide.get("body_text")},
            "template_inheritance": {
                "layout_bound": bool(aslide.get("layout_part")),
                "master_bound": bool(aslide.get("master_part")),
                "inherited_placeholder_shape_ids": [s.get("id") for s in aslide.get("shapes") or []
                                                    if s.get("ph") and (s.get("geom") or {}).get("source") in ("layout", "master")],
                "explicit_shape_ids": [s.get("id") for s in aslide.get("shapes") or [] if not s.get("ph")],
            },
        })
    # Evidence maps.
    ev_json_path = os.path.join(out_dir, "evidence_map.json")
    ev_csv_path = os.path.join(out_dir, "evidence_map.csv")
    ev_doc = {"schema": "slide-evidence-adapter/evidence-map-v1", "case_id": case_id,
              "generated_at_utc": utc_now(),
              "summary": {"slides": len(audit.get("slides") or []), "rows": len(evidence_rows),
                          "mapped_rows": sum(1 for r in evidence_rows if r["status"] == "mapped"),
                          "unsupported_rows": sum(1 for r in evidence_rows if r["status"] == "unsupported")},
              "rows": evidence_rows}
    write_json(ev_json_path, ev_doc)
    with open(ev_csv_path, "w", encoding="utf-8-sig", newline="") as fh:
        fields = ["slide_number", "slide_title", "claim", "evidence_kind", "source", "locator", "evidence_note", "basis", "status", "uncertainty"]
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        for r in evidence_rows:
            w.writerow({k: r.get(k, "") for k in fields})

    # QA report is a self-contained human/machine record of invariant checks.
    qa_path = os.path.join(out_dir, "qa_report.json")
    qa = {
        "schema": "slide-evidence-adapter/qa-report-v1", "case_id": case_id, "generated_at_utc": utc_now(),
        "pptx_sha256": audit.get("sha256"), "lint": lint, "render_verification": verify,
        "render_provenance": {k: render_manifest.get(k) for k in ("schema", "generated_at_utc", "status", "pdf_renderer", "png", "duration_seconds", "warnings", "error") if k in render_manifest},
        "manifest_hash_matches": manifest_matches,
        "manifest_stale_warning": manifest.get("_stale_warning") if manifest_matches is False else None,
    }
    write_json(qa_path, qa)
    # Template preservation evidence.
    template_info: Dict[str, Any] = {}
    if manifest_matches and manifest.get("template"):
        ti = manifest["template"]
        template_info = {"source": os.path.basename(ti.get("path") or ""), "source_sha256": ti.get("sha256"),
                         "slide_size": ti.get("slide_size"), "available_layouts": ti.get("layouts")}
    if audit.get("masters"):
        template_info["master_count"] = len(audit.get("masters") or [])
        template_info["theme_fonts"] = (audit["masters"][0].get("theme") or {}).get("fonts") or {}
        template_info["theme_colors"] = (audit["masters"][0].get("theme") or {}).get("colors") or {}
    if manifest_matches:
        template_info["preserved_original_parts"] = sum(1 for v in (manifest.get("preserved_template_parts") or {}).values() if v)
        template_info["preserved_original_parts_total"] = len(manifest.get("preserved_template_parts") or {})
        template_info["all_master_layout_theme_parts_byte_preserved"] = bool(manifest.get("preserved_all_master_layout_theme_parts"))
    # Change log.
    cl_path = os.path.join(out_dir, "change_log.md")
    cl = ["# Change log and reproducibility record", "",
          "- Case: `%s`" % case_id,
          "- Generated (UTC): %s" % utc_now(),
          "- Final editable deck: `%s` (`%s` bytes, SHA-256 `%s`)" % (os.path.basename(pptx_path), audit.get("size_bytes"), audit.get("sha256")),
          "- Template source: `%s`%s" % (template_info.get("source"), (" (SHA-256 `%s`)" % template_info.get("source_sha256")) if template_info.get("source_sha256") else ""),
          "- Template preservation: %s original master/layout/theme/notes-master parts compared byte-for-byte; all preserved = %s." %
          (template_info.get("preserved_original_parts_total", "n/a"), template_info.get("all_master_layout_theme_parts_byte_preserved")),
          "- Method: copy target template package; remove prior slides only; serialize new slides on named template layouts; omit `<a:xfrm>` on text placeholders so geometry inherits; keep theme/fonts/colors intact.", "",
          "## Page-level operations", "", "| Slide | Layout | Narrative role | Operation / evidence |", "|---:|---|---|---|"]
    for rs, ss in zip(result_slides, slides_spec):
        ops = rs.get("edit_actions") or ["Reauthored from source material on the target layout; speaker notes and evidence mapping written."]
        cl.append("| %d | %s | %s | %s |" % (rs["number"], rs["layout"].get("name") or "", rs.get("narrative_role") or "", "; ".join(str(x) for x in ops).replace("|", "/")))
    cl += ["", "## Render and verify", "",
           "- Renderer: %s" % ((render_manifest.get("pdf_renderer") or {}).get("version") or (render_manifest.get("pdf_renderer") or {}).get("backend") or "not available"),
           "- PNG rasterizer: %s" % ((verify.get("png") or {}).get("backend") or (render_manifest.get("png") or {}).get("backend") or "not available"),
           "- Verification status: `%s`" % verify.get("status"),
           "- PDF pages: %s/%s; PNG previews: %s/%s; normalized title hits: %s/%s." %
           ((verify.get("pdf") or {}).get("pages"), (verify.get("pdf") or {}).get("expected_pages"),
            (verify.get("png") or {}).get("count"), (verify.get("png") or {}).get("expected"),
            (verify.get("pdf") or {}).get("title_presence_normalized_hits"), (verify.get("pdf") or {}).get("title_presence_checked")),
           "", "## Remaining warnings / limits", ""]
    lims = list(dict.fromkeys((lint.get("warnings") or []) and [w.get("message") for w in lint.get("warnings") or []] or []))
    lims += list(verify.get("warnings") or [])
    if lims:
        cl += ["- " + str(x) for x in lims]
    else:
        cl.append("- No automated warnings. Visual review is still required; heuristic checks do not prove scientific correctness.")
    cl += ["", "## Reproduce", ""]
    for line in spec.get("reproduce_commands") or []:
        cl += ["```bash", str(line), "```", ""]
    if not spec.get("reproduce_commands"):
        cl += ["```bash",
               "python3 /skills/weekly-skill/scripts/pptkit.py build --template TEMPLATE.pptx --spec work/deck_spec.json --out output/presentation.pptx --manifest work/build_manifest.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py lint --pptx output/presentation.pptx --spec work/deck_spec.json --manifest work/build_manifest.json --out work/lint_report.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py render --pptx output/presentation.pptx --pdf output/presentation.pdf --png-dir output/previews --manifest work/render_manifest.json",
               "python3 /skills/weekly-skill/scripts/pptkit.py finalize --case /input/case.json --spec work/deck_spec.json --out output --work work",
               "```"]
    with open(cl_path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(cl) + "\n")

    # Determine honest completion state.
    lint_ok = lint.get("summary", {}).get("error_count", 99) == 0
    render_status = verify.get("status")
    if os.path.isfile(pptx_path) and lint_ok and render_status == "verified_pptx_pdf_png":
        overall = "completed"
    elif os.path.isfile(pptx_path):
        overall = "partial"
    else:
        overall = "failed"
    if status_override:
        overall = status_override
    limitations = []
    for w in lint.get("warnings") or []:
        limitations.append("%s: %s" % (w.get("code"), w.get("message")))
    limitations += list(verify.get("warnings") or [])
    limitations += list(lint.get("limitations") or []) + list(verify.get("limitations") or [])
    if manifest.get("_stale_warning"):
        limitations.append(manifest["_stale_warning"])
    if not manifest_matches and not manifest.get("_stale_warning"):
        limitations.append("No matching build manifest; byte-preservation and figure placement records may be incomplete.")
    limitations = list(dict.fromkeys(limitations))
    global_uncertainty = spec.get("uncertainty") or []
    if isinstance(global_uncertainty, str):
        global_uncertainty = [global_uncertainty]
    uncertainties = list(dict.fromkeys([str(x) for x in global_uncertainty] + uncertainties))

    # Inputs.
    input_dir = os.path.dirname(os.path.abspath(case_path)) if case_path else None
    inputs_out: List[Dict[str, Any]] = []
    discovery = _load_optional(os.path.join(work_dir, "discovery.json"))
    if discovery and discovery.get("files"):
        for f in discovery["files"]:
            inputs_out.append({k: f.get(k) for k in ("id", "path", "kind", "role_guess", "bytes", "sha256")})
    elif input_dir and os.path.isdir(input_dir):
        for root, dirs, files in os.walk(input_dir):
            dirs[:] = sorted(d for d in dirs if not d.startswith("."))
            for f in sorted(files):
                p = os.path.join(root, f)
                inputs_out.append({"path": _rel_posix(p, input_dir), "bytes": os.path.getsize(p), "sha256": sha256_file(p)})
    evidence_index = _load_optional(os.path.join(work_dir, "evidence_index.json"))
    extraction_status = []
    if evidence_index:
        for s in evidence_index.get("sources") or []:
            extraction_status.append({"path": s.get("path"), "kind": s.get("kind"), "status": s.get("status"),
                                      "method": s.get("method"), "pages": s.get("pages"), "chars": s.get("chars"),
                                      "warnings": s.get("warnings") or []})

    # Artifacts list before writing result.json.
    artifacts: List[Dict[str, Any]] = []
    if os.path.isfile(pptx_path) and _safe_under(pptx_path, out_dir):
        artifacts.append(_artifact(pptx_path, out_dir, "editable_presentation"))
    if os.path.isfile(pdf_path) and _safe_under(pdf_path, out_dir):
        artifacts.append(_artifact(pdf_path, out_dir, "rendered_pdf"))
    if os.path.isdir(png_dir) and _safe_under(png_dir, out_dir):
        for p in sorted(glob.glob(os.path.join(png_dir, "slide-*.png"))):
            artifacts.append(_artifact(p, out_dir, "rendered_slide_png"))
    for p, role in ((ev_json_path, "evidence_map_json"), (ev_csv_path, "evidence_map_csv"), (qa_path, "qa_report"), (cl_path, "change_log")):
        if os.path.isfile(p):
            artifacts.append(_artifact(p, out_dir, role))

    case_meta = {}
    for k in ("title", "title_zh", "audience", "duration_minutes", "duration_seconds", "slide_count", "language", "task_type"):
        if k in case_data:
            case_meta[k] = case_data[k]
    result: Dict[str, Any] = {
        "schema": "slide-evidence-adapter/result-v1",
        "skill": {"name": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION},
        "case_id": case_id,
        "status": overall,
        "summary": {
            "title": spec.get("title") or case_meta.get("title") or "",
            "slide_count": len(audit.get("slides") or []),
            "language": spec.get("language") or case_meta.get("language"),
            "duration_minutes": spec.get("duration_minutes", case_meta.get("duration_minutes")),
            "timing_seconds_sum": lint.get("metrics", {}).get("timing_seconds_sum"),
            "template_layouts_used": sorted({s.get("layout_name") or "" for s in audit.get("slides") or []}),
            "pictures": lint.get("metrics", {}).get("pictures"),
            "native_tables": lint.get("metrics", {}).get("native_tables"),
            "evidence_rows": len(evidence_rows),
            "notes_complete": lint.get("summary", {}).get("checks", {}).get("notes_complete"),
            "render_status": render_status,
        },
        "case_metadata": case_meta,
        "inputs": inputs_out,
        "extraction": extraction_status,
        "template": template_info,
        "presentation": {
            "pptx": _rel_posix(pptx_path, out_dir) if _safe_under(pptx_path, out_dir) else pptx_path,
            "pdf": _rel_posix(pdf_path, out_dir) if os.path.isfile(pdf_path) and _safe_under(pdf_path, out_dir) else None,
            "previews_dir": _rel_posix(png_dir, out_dir) if os.path.isdir(png_dir) and _safe_under(png_dir, out_dir) else None,
            "slide_count": len(audit.get("slides") or []),
            "slide_size": audit.get("slide_size"),
            "sha256": audit.get("sha256"),
            "size_bytes": audit.get("size_bytes"),
            "editable": True,
            "master_count": (audit.get("summary") or {}).get("master_count"),
            "layout_count": (audit.get("summary") or {}).get("layout_count"),
            "notes_count": (audit.get("summary") or {}).get("notes_count"),
            "picture_count": (audit.get("summary") or {}).get("picture_count"),
            "table_count": (audit.get("summary") or {}).get("table_count"),
        },
        "slides": result_slides,
        "evidence_map": {"json": _rel_posix(ev_json_path, out_dir), "csv": _rel_posix(ev_csv_path, out_dir),
                          "summary": ev_doc["summary"]},
        "render": verify,
        "render_provenance": {k: render_manifest.get(k) for k in ("schema", "generated_at_utc", "status", "pdf_renderer", "png", "duration_seconds", "warnings", "error") if k in render_manifest},
        "qa": {"lint_status": lint.get("status"), "error_count": lint.get("summary", {}).get("error_count"),
               "warning_count": lint.get("summary", {}).get("warning_count"), "checks": lint.get("summary", {}).get("checks"),
               "metrics": lint.get("metrics"), "errors": lint.get("errors"), "report": _rel_posix(qa_path, out_dir)},
        "uncertainty": uncertainties,
        "limitations": limitations,
        "changes": {"log": _rel_posix(cl_path, out_dir), "template_preserved": bool(manifest.get("preserved_all_master_layout_theme_parts")) if manifest_matches else None,
                    "slides_rebuilt_on_layouts": True, "notes_generated": True},
        "artifacts": artifacts,
        "runtime": {"skill": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION, "generated_at_utc": utc_now(),
                    "python": platform.python_version(), "platform": platform.platform(),
                    "generator": "pptkit pure-stdlib OOXML engine", "native_trace_note": "This file is an artifact record, not a substitute for the platform-captured native execution trace."},
    }
    # Preserve all original output_contract fields and merge author-supplied extras.
    oc = case_data.get("output_contract", case_data.get("outputContract"))
    if oc is None and isinstance(case_data.get("task"), dict):
        oc = case_data["task"].get("output_contract")
    extras = spec.get("result_extras") or spec.get("output_fields") or {}
    if isinstance(extras, dict):
        for k, v in extras.items():
            result[k] = v
    if oc is not None:
        result["output_contract"] = copy.deepcopy(oc)
        if isinstance(oc, dict):
            for k, v in oc.items():
                if k not in result:
                    result[k] = copy.deepcopy(v)
    requirements = _extract_contract_requirements(oc)
    missing_fields = [f for f in requirements["fields"] if f not in result]
    # Check declared file requirements against both result keys and the output directory.
    missing_files = []
    for f in requirements["files"]:
        if f in result or os.path.abspath(os.path.join(out_dir, f)) == os.path.abspath(os.path.join(out_dir, "result.json")) or os.path.exists(os.path.join(out_dir, f)):
            continue
        missing_files.append(f)
    result["contract_check"] = {
        "output_contract_present": oc is not None,
        "declared_required_fields": requirements["fields"],
        "declared_required_files": requirements["files"],
        "missing_declared_fields": missing_fields,
        "missing_declared_files": missing_files,
        "note": "Heuristically discovered contract keys; the executing agent must read case.json/task.md and place any extra required outputs/fields exactly as specified.",
    }
    # Missing declared files/fields are honest incompleteness, not fabricated values.
    if missing_fields or missing_files:
        if result["status"] == "completed":
            result["status"] = "partial"
        msg = "Declared output contract items still missing: fields=%s files=%s" % (missing_fields, missing_files)
        result["limitations"].append(msg)
    result["case_id"] = case_id
    # Final write last.
    write_json(os.path.join(out_dir, "result.json"), result)
    return result


def finalize_to_text(r: Dict[str, Any]) -> str:
    lines = ["PPTKIT FINALIZE status=%s case_id=%s" % (r.get("status"), r.get("case_id"))]
    lines.append("slides=%s render=%s evidence_rows=%s" % (r.get("summary", {}).get("slide_count"), r.get("summary", {}).get("render_status"), r.get("summary", {}).get("evidence_rows")))
    lines.append("pptx=%s" % (r.get("presentation") or {}).get("pptx"))
    if r.get("limitations"):
        lines.append("limitations: %d recorded (see result.json)" % len(r["limitations"]))
    return "\n".join(lines) + "\n"
