"""Runnable stdlib self-test using any user-supplied real template.pptx."""
from __future__ import annotations

import copy
import json
import os
import shutil
import tempfile
from typing import Any, Dict, Optional

from pptkit_audit import audit_pptx
from pptkit_build import build_deck
from pptkit_core import PPTKIT_SKILL_NAME, PPTKIT_VERSION, sha256_file, utc_now, write_json
from pptkit_finalize import finalize_result
from pptkit_ingest import discover_inputs, extract_evidence
from pptkit_lint import lint_deck
from pptkit_render import render_pptx
from pptkit_scaffold import build_scaffold


def run_selftest(template: str, work_dir: Optional[str] = None, do_render: bool = False) -> Dict[str, Any]:
    template = os.path.abspath(template)
    if not os.path.isfile(template):
        raise ValueError("Template not found: " + template)
    base = os.path.abspath(work_dir) if work_dir else tempfile.mkdtemp(prefix="pptkit_selftest_")
    if os.path.exists(base) and work_dir:
        # Only clear an explicitly requested dedicated self-test directory.
        if os.path.basename(base).startswith("pptkit_selftest"):
            shutil.rmtree(base)
    inp = os.path.join(base, "input"); work = os.path.join(base, "work"); out = os.path.join(base, "output")
    for d in (inp, work, out):
        os.makedirs(d, exist_ok=True)
    tcopy = os.path.join(inp, "template.pptx"); shutil.copyfile(template, tcopy)
    with open(os.path.join(inp, "selftest_source.txt"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("Synthetic self-test source.\n"
                 "This file is not scientific evidence. It checks only template adaptation and provenance plumbing.\n")
    case = {"case_id": "SYNTHETIC-PPTKIT-SELFTEST", "synthetic": True, "title": "Synthetic Skill self-test case (not official)",
            "template": "template.pptx", "slide_count": 3, "duration_minutes": 0.75, "language": "en-US",
            "output_contract": {"required_files": ["presentation.pptx", "evidence_map.csv", "result.json"],
                                "required_fields": ["case_id", "status", "summary", "slides", "evidence_map", "render", "uncertainty", "changes"]}}
    case_path = os.path.join(inp, "case.json"); write_json(case_path, case)
    discovery = discover_inputs(inp, work)
    ev_index = extract_evidence(inp, work)
    spec = build_scaffold(tcopy, case_path=case_path)
    quote = "Synthetic self-test source."
    spec["title"] = "Synthetic template adaptation self-test"
    spec["footer"] = "PPTKIT SYNTHETIC SELF-TEST · NOT SCIENTIFIC EVIDENCE"
    contents = [
        {"role": "cover", "title": "Synthetic template adaptation self-test",
         "subtitle": ["Core build, evidence, provenance and honest-gating check", "Synthetic fixture only · not an official case"],
         "notes": "This is a synthetic self-test. It checks template inheritance, evidence verification and final status gates without presenting scientific findings."},
        {"role": "key_result", "title": "A compact check of the adaptation path",
         "bullets": ["Editable slides are built on real audited template layouts.",
                     "Source claims are checked against extracted evidence text.",
                     "Outputs are only marked complete when provenance is bound."],
         "notes": "The synthetic check exercises native placeholders, notes and evidence text matching. It contains no real research result."},
        {"role": "takeaway", "title": "One command verifies the core contract",
         "bullets": ["Run this self-test with any supplied .pptx template.",
                     "Replace synthetic content with actual source-backed case facts."],
         "notes": "Use this self-test as an installation smoke check, then author the actual talk from the provided case material."},
    ]
    for i, s in enumerate(spec["slides"]):
        c = contents[i]
        s["claim"] = c["title"]; s["notes"] = c["notes"]
        s["source_refs"] = [{"source": "selftest_source.txt", "locator": "p. 1, Synthetic self-test source",
                             "quote": quote, "basis": "direct"}]
        s["fill"] = {}
        layout = next(l for l in audit_pptx(tcopy, include_fonts=False)["layouts"] if l["name"] == s["layout"])
        phs = layout["placeholders"]
        title_ph = next((p for p in phs if p["type"] in ("title", "ctrTitle")), None)
        body_ph = next((p for p in phs if p["type"] in ("subTitle", "body", "obj")), None)
        if title_ph:
            s["fill"][title_ph["key"]] = {"paragraphs": [c["title"]], "size": 30 if c["role"] != "cover" else 32,
                                           "color": "dk1", "align": "center" if c["role"] == "cover" else "left"}
        if body_ph:
            if c["role"] == "cover":
                s["fill"][body_ph["key"]] = {"paragraphs": c["subtitle"], "size": 18, "color": "accent1", "align": "center"}
            else:
                s["fill"][body_ph["key"]] = {"paragraphs": [
                    {"text": x, "size": 20, "color": "dk1", "bullet": "•", "space_after_pt": 8} for x in c["bullets"]]}
    spec_path = os.path.join(work, "deck_spec.json"); write_json(spec_path, spec)
    pptx = os.path.join(out, "presentation.pptx"); build_manifest = os.path.join(work, "build_manifest.json")
    bm = build_deck(tcopy, spec_path, pptx, manifest_path=build_manifest, extra_asset_dirs=[work, inp])
    final_audit = audit_pptx(pptx, include_fonts=True); lint = lint_deck(pptx, spec, bm, audit=final_audit)
    write_json(os.path.join(work, "lint_report.json"), lint)
    pdf = os.path.join(out, "presentation.pdf"); png_dir = os.path.join(out, "previews"); render_mf_path = os.path.join(work, "render_manifest.json")
    render_state = "not_requested"
    if do_render:
        rm = render_pptx(pptx, pdf, png_dir, manifest_path=render_mf_path, work_dir=os.path.join(work, "render_tmp"), dpi=110, timeout=120)
        render_state = rm.get("status")
    result = finalize_result(case_path, spec_path, out, work_dir=work)
    # Negative evidence gate: a fabricated quote must not return completed.
    bad_spec = copy.deepcopy(spec); bad_spec["slides"][1]["source_refs"][0]["quote"] = "This sentence is absent from the synthetic source"
    bad_spec_path = os.path.join(work, "bad_spec.json"); write_json(bad_spec_path, bad_spec)
    bad_out = os.path.join(base, "negative_output"); os.makedirs(bad_out, exist_ok=True)
    # Reuse the same valid PPTX for evidence-gate isolation (build manifest hash is still bound).
    for fn in ("presentation.pptx", "presentation.pdf"):
        srcp = os.path.join(out, fn)
        if os.path.isfile(srcp): shutil.copyfile(srcp, os.path.join(bad_out, fn))
    if os.path.isdir(png_dir): shutil.copytree(png_dir, os.path.join(bad_out, "previews"), dirs_exist_ok=True)
    bad = finalize_result(case_path, bad_spec_path, bad_out, work_dir=work)
    checks = {
        "template_parts_preserved": bool(bm.get("preserved_all_master_layout_theme_parts")),
        "slide_count_matches_case": (final_audit.get("summary") or {}).get("slide_count") == 3,
        "notes_complete": (final_audit.get("summary") or {}).get("notes_count") == 3,
        "lint_no_errors": lint.get("status") == "pass",
        "evidence_all_verified": result.get("evidence_verification", {}).get("verified_rows", 0) >= 3 and result.get("evidence_verification", {}).get("hard_problem_rows") == 0,
        "negative_quote_rejected": bad.get("status") == "partial" and bad.get("evidence_verification", {}).get("status_counts", {}).get("quote_mismatch", 0) >= 1,
        "honest_status_gate": (result.get("status") == "completed" and result.get("render_provenance_bound")) if do_render and render_state == "rendered_pdf_and_png" else (result.get("status") == "partial"),
    }
    report = {
        "schema": "pptkit.selftest.v1", "generated_at_utc": utc_now(), "skill": PPTKIT_SKILL_NAME, "version": PPTKIT_VERSION,
        "synthetic_only": True, "not_official_score": True, "template_input_sha256": sha256_file(template),
        "pptx_sha256": sha256_file(pptx), "render_requested": do_render, "render_state": render_state,
        "lint": {"status": lint.get("status"), "errors": lint.get("summary", {}).get("error_count"), "warnings": lint.get("summary", {}).get("warning_count")},
        "template_preservation": {"preserved": sum(1 for v in bm.get("preserved_template_parts", {}).values() if v), "total": len(bm.get("preserved_template_parts", {}))},
        "result_status": result.get("status"), "render_provenance_bound": result.get("render_provenance_bound"),
        "evidence": result.get("evidence_verification"), "negative_evidence_status": bad.get("status"),
        "checks": checks, "passed": all(checks.values()),
        "work_dir": base if work_dir else None,
    }
    write_json(os.path.join(work, "selftest_report.json"), report)
    return report
