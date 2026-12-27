#!/usr/bin/env python3
"""slide-evidence-adapter command line (pure standard library core)."""
from __future__ import annotations

import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pptkit_core import PPTKIT_SKILL_NAME, PPTKIT_VERSION, read_json, write_json
from pptkit_ingest import discover_inputs, extract_evidence
from pptkit_audit import audit_to_markdown, write_audit
from pptkit_imageops import crop_image, extract_media
from pptkit_build import build_deck
from pptkit_lint import lint_deck, lint_to_text
from pptkit_render import rasterize_pdf_pages, register_external_render, render_pptx, render_to_text
from pptkit_verify import verify_render, verification_to_text
from pptkit_finalize import finalize_result, finalize_to_text
from pptkit_scaffold import build_scaffold
from pptkit_selftest import run_selftest


def _cmd_discover(a: argparse.Namespace) -> int:
    r = discover_inputs(a.input, a.out)
    print("DISCOVERY input=%s files=%d case=%s" % (a.input, len(r["files"]), r.get("case_path")))
    print("template_candidates=%s" % r["hints"]["template_candidates"])
    print("starting_deck_candidates=%s" % r["hints"]["starting_deck_candidates"])
    print("editable_presentations=%s" % r["hints"]["editable_presentations"])
    print("wrote %s and %s" % (os.path.join(a.out, "discovery.json"), os.path.join(a.out, "discovery.md")))
    return 0


def _cmd_extract(a: argparse.Namespace) -> int:
    r = extract_evidence(a.input, a.out)
    for s in r["sources"]:
        print("%s %-22s %-18s method=%s pages=%s chars=%s" % (s["id"], s["path"], s["status"], s.get("method"), s.get("pages"), s.get("chars")))
        for w in s.get("warnings") or []:
            print("  WARN: " + w)
    print("wrote %s and %s" % (os.path.join(a.out, "evidence_index.json"), os.path.join(a.out, "evidence_index.md")))
    return 0


def _cmd_inspect(a: argparse.Namespace) -> int:
    os.makedirs(a.out, exist_ok=True)
    stem = os.path.splitext(os.path.basename(a.pptx))[0]
    jp, mp, audit = write_audit(a.pptx, os.path.join(a.out, stem), title=a.title, include_fonts=not a.no_fonts)
    s = audit.get("summary") or {}
    print("INSPECT %s: masters=%s layouts=%s slides=%s pictures=%s tables=%s charts=%s notes_empty=%s" %
          (os.path.basename(a.pptx), s.get("master_count"), s.get("layout_count"), s.get("slide_count"),
           s.get("picture_count"), s.get("table_count"), s.get("chart_count"), s.get("notes_empty_slides")))
    print("wrote %s\nwrote %s" % (jp, mp))
    return 0 if not [i for i in audit.get("issues") or [] if i.get("severity") == "error"] else 1


def _cmd_assets(a: argparse.Namespace) -> int:
    r = extract_media(a.pptx, a.out)
    print("ASSETS extracted=%d from=%s" % (len(r["assets"]), os.path.basename(a.pptx)))
    for asset in r["assets"]:
        print("  %-42s %sx%s %s bytes used_by_slides=%s" % (
            asset["file"], asset.get("width"), asset.get("height"), asset["bytes"],
            sorted({u["slide"] for u in asset["used_by"] if u.get("slide") is not None})))
    print("wrote " + os.path.join(os.path.abspath(a.out), "assets_index.json"))
    return 0


def _cmd_crop_image(a: argparse.Namespace) -> int:
    box = None
    if a.box:
        parts = [p.strip() for p in a.box.split(",")]
        if len(parts) != 4:
            raise SystemExit("--box must be x0,y0,x1,y1")
        box = tuple(float(x) for x in parts)  # type: ignore[assignment]
    r = crop_image(a.input, a.out, box=box, normalized=not a.pixels, trim_white=a.trim_white, pad=a.pad)
    if a.manifest:
        write_json(a.manifest, r)
    print("CROP %s -> %s  input=%sx%s output=%sx%s decoder=%s trimmed=%s" % (
        os.path.basename(a.input), os.path.basename(a.out), r["input_size_px"][0], r["input_size_px"][1],
        r["output_size_px"][0], r["output_size_px"][1], r["decoder"], r["trimmed"]))
    if a.manifest:
        print("wrote " + a.manifest)
    return 0


def _cmd_build(a: argparse.Namespace) -> int:
    manifest_path = a.manifest or os.path.splitext(os.path.abspath(a.out))[0] + ".build-manifest.json"
    m = build_deck(a.template, a.spec, a.out, manifest_path=manifest_path, strict=a.strict, extra_asset_dirs=a.asset_dir or [])
    print("BUILD status=ok slides=%d sha256=%s bytes=%s" %
          (len(m["slides"]), m["output"]["sha256"], m["output"]["size_bytes"]))
    print("template_parts_preserved=%s (%d/%d)" % (m["preserved_all_master_layout_theme_parts"],
          sum(1 for v in m["preserved_template_parts"].values() if v), len(m["preserved_template_parts"])))
    for w in m["warnings"]:
        print("%s [%s] slide=%s %s" % ("ERROR" if w.get("severity") == "error" else "WARN", w.get("code"), w.get("slide", "-"), w.get("message")))
    print("wrote %s\nwrote %s" % (a.out, manifest_path))
    return 0


def _cmd_scaffold(a: argparse.Namespace) -> int:
    spec = build_scaffold(a.template, case_path=a.case, slides=a.slides,
                          duration_minutes=a.duration_minutes, language=a.language, title=a.title)
    write_json(a.out, spec)
    print("SCAFFOLD slides=%d language=%s duration=%s layouts=%s" % (
        len(spec["slides"]), spec["language"], spec.get("duration_minutes", spec.get("expected_duration_seconds")),
        sorted({s["layout"] for s in spec["slides"]})))
    print("wrote %s\nNext: replace EVERY [[TODO...]] marker with actual source-backed content; lint rejects unfilled markers." % a.out)
    return 0


def _cmd_selftest(a: argparse.Namespace) -> int:
    r = run_selftest(a.template, work_dir=a.work_dir, do_render=a.render)
    print("SELF-TEST passed=%s synthetic_only=True not_official_score=True" % r["passed"])
    for k, v in r["checks"].items():
        print("  %-32s %s" % (k, "PASS" if v else "FAIL"))
    print("template_preserved=%s/%s lint_errors=%s result_status=%s render_provenance_bound=%s" % (
        r["template_preservation"]["preserved"], r["template_preservation"]["total"], r["lint"]["errors"],
        r["result_status"], r["render_provenance_bound"]))
    if a.work_dir:
        print("report " + os.path.join(os.path.abspath(a.work_dir), "work", "selftest_report.json"))
    return 0 if r["passed"] else 1


def _cmd_lint(a: argparse.Namespace) -> int:
    spec = read_json(a.spec)
    manifest = read_json(a.manifest) if a.manifest and os.path.isfile(a.manifest) else None
    report = lint_deck(a.pptx, spec, manifest)
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.manifest or a.spec)), "lint_report.json")
    write_json(out, report)
    print(lint_to_text(report), end="")
    print("wrote " + out)
    return 1 if report["status"] == "fail" and not a.allow_fail else 0


def _cmd_render(a: argparse.Namespace) -> int:
    manifest_path = a.manifest or os.path.splitext(os.path.abspath(a.pdf))[0] + ".render-manifest.json"
    m = render_pptx(a.pptx, a.pdf, a.png_dir, manifest_path=manifest_path, work_dir=a.work_dir, prefer=a.prefer,
                    dpi=a.dpi, timeout=a.timeout)
    print(render_to_text(m), end="")
    print("wrote %s\nwrote %s" % (a.pdf if os.path.isfile(a.pdf) else "(no PDF)", manifest_path))
    return 0 if m.get("status") in ("rendered_pdf_and_png", "rendered_pdf_only") else 1


def _cmd_pdf_pages(a: argparse.Namespace) -> int:
    m = rasterize_pdf_pages(a.pdf, a.out, work_dir=a.work_dir, dpi=a.dpi, prefix=a.prefix,
                            timeout=a.timeout, manifest_path=a.manifest)
    if m["status"] == "rasterized":
        print("PDF_PAGES status=ok backend=%s pages=%d dpi=%d prefix=%s" % (m.get("backend"), m["pages"], a.dpi, a.prefix))
        for f in m["files"][:6]:
            print("  " + f["name"])
        if len(m["files"]) > 6:
            print("  ... %d more" % (len(m["files"]) - 6))
        return 0
    print("PDF_PAGES status=failed error=%s" % m.get("error"))
    return 1


def _cmd_register_render(a: argparse.Namespace) -> int:
    m = register_external_render(a.pptx, a.pdf, a.png_dir, a.manifest, backend=a.backend,
                                 tool_version=a.tool_version, notes=a.notes)
    print("REGISTER_RENDER status=ok files=%d pdf_sha256=%s manifest=%s" % (
        m["png"]["png_count"], m["pdf"]["sha256"], os.path.abspath(a.manifest)))
    return 0


def _cmd_verify(a: argparse.Namespace) -> int:
    from pptkit_audit import audit_pptx
    audit = audit_pptx(a.pptx, include_fonts=False)
    v = verify_render(a.pptx, audit, a.pdf, a.png_dir, language_hint=getattr(a, "language", None))
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.pdf)), "render_verification.json")
    write_json(out, v)
    print(verification_to_text(v), end="")
    print("wrote " + out)
    return 0 if v["status"] == "verified_pptx_pdf_png" else 2


def _cmd_finalize(a: argparse.Namespace) -> int:
    r = finalize_result(a.case, a.spec, a.out, pptx_path=a.pptx, pdf_path=a.pdf, png_dir=a.png_dir,
                        work_dir=a.work, manifest_path=a.manifest, render_manifest_path=a.render_manifest)
    print(finalize_to_text(r), end="")
    print("wrote " + os.path.join(os.path.abspath(a.out), "result.json"))
    return 0 if r.get("status") in ("completed", "partial") else 1


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pptkit", description="Evidence-first editable academic PPT template adapter (pure-stdlib core).")
    p.add_argument("--version", action="version", version="%s %s" % (PPTKIT_SKILL_NAME, PPTKIT_VERSION))
    sub = p.add_subparsers(dest="command", required=True)

    q = sub.add_parser("discover", help="Inventory /input, parse case.json and guess file roles")
    q.add_argument("--input", required=True)
    q.add_argument("--out", required=True)
    q.set_defaults(func=_cmd_discover)

    q = sub.add_parser("extract", help="Extract page/section text and provenance from PDF/OOXML/text sources")
    q.add_argument("--input", required=True)
    q.add_argument("--out", required=True)
    q.set_defaults(func=_cmd_extract)

    q = sub.add_parser("inspect", help="Audit masters, layouts, placeholders, themes, slides, notes and pictures")
    q.add_argument("--pptx", required=True)
    q.add_argument("--out", required=True, help="Output directory for <stem>.audit.json/.md")
    q.add_argument("--title", default="PPTX audit")
    q.add_argument("--no-fonts", action="store_true")
    q.set_defaults(func=_cmd_inspect)

    q = sub.add_parser("assets", help="Export embedded raster media from a draft PPTX, with slide provenance")
    q.add_argument("--pptx", required=True)
    q.add_argument("--out", required=True)
    q.set_defaults(func=_cmd_assets)

    q = sub.add_parser("crop-image", help="Crop a rendered paper page/figure to PNG; pure-stdlib PNG, optional Pillow for other inputs")
    q.add_argument("--input", required=True)
    q.add_argument("--out", required=True)
    q.add_argument("--box", help="x0,y0,x1,y1; normalized fractions by default, or source pixels with --pixels")
    q.add_argument("--pixels", action="store_true", help="Interpret --box as source pixel coordinates")
    q.add_argument("--trim-white", type=int, nargs="?", const=248, default=None,
                   help="Trim outer near-white border inside the selected box (threshold 0-255, default 248)")
    q.add_argument("--pad", type=int, default=0, help="Padding pixels preserved inside requested box")
    q.add_argument("--manifest", help="Optional JSON crop record path")
    q.set_defaults(func=_cmd_crop_image)

    q = sub.add_parser("build", help="Build editable deck from template + JSON deck spec")
    q.add_argument("--template", required=True)
    q.add_argument("--spec", required=True)
    q.add_argument("--out", required=True)
    q.add_argument("--manifest")
    q.add_argument("--strict", action="store_true")
    q.add_argument("--asset-dir", action="append", default=[])
    q.set_defaults(func=_cmd_build)

    q = sub.add_parser("scaffold", help="Create a legal starter deck_spec.json from template audit + case constraints (all TODOs must be replaced)")
    q.add_argument("--template", required=True)
    q.add_argument("--case", help="Optional case.json to infer slide count/duration/language")
    q.add_argument("--out", required=True)
    q.add_argument("--slides", type=int)
    q.add_argument("--duration-minutes", type=float)
    q.add_argument("--language")
    q.add_argument("--title")
    q.set_defaults(func=_cmd_scaffold)

    q = sub.add_parser("self-test", help="Run a synthetic stdlib-only build/evidence/negative-gate smoke test against any real template PPTX")
    q.add_argument("--template", required=True, help="Any readable .pptx template with standard title/body layouts")
    q.add_argument("--work-dir", help="Optional dedicated scratch directory for generated synthetic fixtures")
    q.add_argument("--render", action="store_true", help="Also run render/verify/full completion gate if a renderer is available")
    q.set_defaults(func=_cmd_selftest)

    q = sub.add_parser("lint", help="Check inheritance, overflow estimates, aspect, contrast, timing and evidence fields")
    q.add_argument("--pptx", required=True)
    q.add_argument("--spec", required=True)
    q.add_argument("--manifest")
    q.add_argument("--out")
    q.add_argument("--allow-fail", action="store_true")
    q.set_defaults(func=_cmd_lint)

    q = sub.add_parser("render", help="Export PPTX -> PDF and PDF -> numbered PNG previews")
    q.add_argument("--pptx", required=True)
    q.add_argument("--pdf", required=True)
    q.add_argument("--png-dir", required=True)
    q.add_argument("--manifest")
    q.add_argument("--work-dir")
    q.add_argument("--prefer", choices=["auto", "libreoffice", "soffice", "powerpoint", "com"], default="auto")
    q.add_argument("--dpi", type=int, default=120)
    q.add_argument("--timeout", type=int, default=180)
    q.set_defaults(func=_cmd_render)

    q = sub.add_parser("pdf-pages", help="Rasterize a paper PDF into page-XX.png previews for figure inspection/cropping")
    q.add_argument("--pdf", required=True)
    q.add_argument("--out", required=True)
    q.add_argument("--dpi", type=int, default=150)
    q.add_argument("--prefix", default="page")
    q.add_argument("--work-dir")
    q.add_argument("--timeout", type=int, default=180)
    q.add_argument("--manifest")
    q.set_defaults(func=_cmd_pdf_pages)

    q = sub.add_parser("register-render", help="Hash-bind PDF/PNGs produced by harness office/PDF tools to the final PPTX")
    q.add_argument("--pptx", required=True)
    q.add_argument("--pdf", required=True)
    q.add_argument("--png-dir", required=True)
    q.add_argument("--manifest", required=True)
    q.add_argument("--backend", default="harness-external")
    q.add_argument("--tool-version")
    q.add_argument("--notes")
    q.set_defaults(func=_cmd_register_render)

    q = sub.add_parser("verify", help="Verify rendered PDF/PNG against the PPTX audit")
    q.add_argument("--pptx", required=True)
    q.add_argument("--pdf", required=True)
    q.add_argument("--png-dir", required=True)
    q.add_argument("--out")
    q.add_argument("--language", help="BCP-47 language hint for relevant theme script fonts (e.g. zh-CN, en-US)")
    q.set_defaults(func=_cmd_verify)

    q = sub.add_parser("finalize", help="Write result.json, evidence_map, QA report, change log")
    q.add_argument("--case", required=True)
    q.add_argument("--spec", required=True)
    q.add_argument("--out", required=True)
    q.add_argument("--pptx")
    q.add_argument("--pdf")
    q.add_argument("--png-dir")
    q.add_argument("--work")
    q.add_argument("--manifest")
    q.add_argument("--render-manifest")
    q.set_defaults(func=_cmd_finalize)
    return p


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
