# slide-evidence-adapter

**English** | [简体中文](README.zh-CN.md)

> Evidence-first academic PowerPoint template and layout adaptation Skill for Agentic Science Playground challenge `ppt-710fbc72` (学术 PPT 模板与格式适配).  
> **Status:** v1.1.0 complete open-source Skill with local synthetic regression evidence. No official score is claimed; the platform's frozen three-case evaluation is authoritative.

## What this project is

`slide-evidence-adapter` turns **actual supplied academic materials** into an editable talk that genuinely uses a supplied PowerPoint template. It is a reusable Agent Skill, not a prebuilt deck or a collection of hard-coded case answers. At execution time the Agent reads `/input/case.json`, the task brief, the paper/figures, the target `.pptx` template, and any starting draft, then authors a page-level evidence spec. A deterministic toolkit builds native slides on the template's real layouts and emits PDF/PNG renders, page-level evidence maps, QA records, and `result.json` under `/app/output`.

The project targets five failure modes common in generated academic slides:

1. **Fake template adaptation** — stock theme recolored instead of real master/layout/placeholder inheritance.
2. **Unreadable layout** — text overflow hidden by shrinking fonts to unreadable sizes.
3. **Broken evidence** — values, figure numbers, claims, and citations no longer match the paper.
4. **Distorted figures** — stretched plots, lost axes/legends, missing speaker notes.
5. **Unverifiable delivery** — no structured result, no render provenance, failures hidden.

## Core capabilities

- **Template-native OOXML without third-party runtime packages.** The core uses only the Python standard library (`zipfile`, `xml.etree.ElementTree`, etc.). It copies the target template package and leaves original master/layout/theme parts byte-for-byte unchanged. New slides are registered as real OOXML parts/relationships/content types.
- **Verifiable inheritance.** Text placeholders carry `<p:ph>` and omit explicit `<a:xfrm>`, so geometry inherits from layout/master. The audit resolves layout/master geometry, style levels, theme colors/fonts, and notes.
- **Editable objects.** Paragraphs/runs/bullets, theme colors, tables, pictures, rounded callouts, rules, speaker notes, footer and real slide-number fields are native editable PowerPoint content. No whole-slide screenshots.
- **Evidence-first narrative.** A JSON deck spec records claim, role, speaking time, notes, source refs (source + precise locator + quote/value + basis), uncertainty and figure refs for every page. Finalization produces JSON/CSV evidence maps and a structured result with `case_id`.
- **Evidence is checked, not just declared.** Finalization resolves each cited source against the actual input inventory/extracted text, checks quote/value token containment (preserving signs, decimals, percent and comparison operators; structured value leaves are checked without JSON keys), checks cited pages when available, and records transparent statuses. Fabricated/missing quotes, missing sources, incomplete refs or a missing evidence index prevent `completed`.
- **Readable layout rules and aspect-safe media.** `contain` keeps whole figures; `cover` crops proportionally through `<a:srcRect>`; `stretch` is refused. Tables/layouts have deterministic overflow estimates, font readability floors, bounds/overlap checks, custom fill/text contrast checks, timing and contract checks.
- **Zero-dependency source-figure preparation.** `pptkit assets` exports embedded media from a draft with slide/shape provenance; `pptkit pdf-pages` renders a paper PDF to page PNGs with whichever real rasterizer is available; `pptkit crop-image` crops a figure region and optionally trims outer white margins using a pure-stdlib PNG decoder/encoder (pixel-exact tested), with optional Pillow only for JPEG/exotic formats. Draft native charts are audited with cached categories/values and series names.
- **Real rendering and honest status.** Renders PPTX to PDF through LibreOffice headless or Windows PowerPoint COM, rasterizes the actual PDF to `slide-XX.png` via available tools, then verifies page count/aspect (actual count required, not inferred from header), normalized title text, font names, PNG count/resolution/nonblank. Full render verification is `verified_pptx_pdf_png`; otherwise overall result is `partial`/`failed` with specific limitations.
- **Hash-bound provenance and contract-aware completion.** Final `completed` requires a matching build manifest, matching authoritative case constraints (slide count, duration, language, template SHA), machine-verified evidence, and a render manifest whose PPTX/PDF/PNG SHA-256 values equal the final outputs. Harness-produced exports can be hash-bound with `register-render`, transparently marked externally declared. Changed PPTX or tampered/stale previews downgrade to `partial`.
- **Low-friction authoring.** `scaffold` creates a legal layout/key/timing skeleton from the audited template and case constraints; every content slot is a `[[TODO...]]` marker rejected by lint until replaced. `self-test` is a runnable synthetic smoke test against any supplied real template.
- **Reusable across templates/languages.** Tested with a customized 4:3 library template with no notes master and a native Microsoft PowerPoint 16 16:9 Chinese template with DengXian fonts. Runtime accepts any valid template layout names via its audit.

## Repository layout

```text
.
├── SKILL.md                         # Agent-facing trigger, rules, runbook (main entry)
├── SUBMISSION.md                    # Chinese competition statement: task/work/evidence
├── README.md / README.zh-CN.md      # English main README + Chinese counterpart
├── GITHUB_URL.txt                   # Public repository and work entry path
├── LICENSE.txt                      # MIT license (text resource)
├── references/
│   ├── deck-spec.md                 # Complete authoring schema
│   ├── workflow-and-qa.md           # Narrative, typography, lint errors, render loop
│   ├── ooxml-contract.md            # Structural guarantees, tools, limits, provenance
│   └── validation.md                # Local synthetic evidence and honest scope
├── examples/
│   ├── example_case.json            # Illustrative input only
│   ├── example_deck_spec.json       # Illustrative spec/interface only
│   └── example_output_notes.md      # Invocation + schematic example output
├── validation/
│   ├── README.md                    # Runnable pure-stdlib self-test instructions
│   ├── selftest_report.json         # Machine-generated author-local synthetic report
│   └── gate_results.json            # Provenance/evidence/contract negative-gate outcomes
└── scripts/
    ├── pptkit.py                    # CLI entry
    ├── pptkit_core.py               # stdlib OPC/XML/color/image/font utilities
    ├── pptkit_audit.py              # Template/draft/final deck audit
    ├── pptkit_ingest.py             # Discovery + evidence text extraction
    ├── pptkit_imageops.py           # Stdlib PNG crop/trim + embedded draft-media export
    ├── pptkit_scaffold.py           # Template/case-aware starter spec generator (TODO-marked)
    ├── pptkit_selftest.py           # Runnable synthetic smoke/negative-gate test
    ├── pptkit_build.py              # Editable PPTX builder
    ├── pptkit_lint.py               # Layout/content/render-risk checks
    ├── pptkit_render.py             # Office/PDF/PNG rendering with provenance
    ├── pptkit_verify.py             # Render/PPTX consistency verification
    ├── pptkit_finalize.py           # result.json, evidence maps, QA, change log
    ├── notes_master_fallback.xml.txt  # Complete Office-validated notes master skeleton (text)
    └── render_com_pdf.ps1.txt         # Windows PowerPoint COM export helper (materialized to temp .ps1 at runtime)
```

All repository files are UTF-8 text/code. Runtime outputs are not committed.

## Requirements

- **Core build/audit/lint/discover/finalize:** Python **≥3.10**, standard library only. No `pip install`, `python-pptx`, `lxml`, or `PyYAML`.
- **Optional PDF/text extraction:** installed PyMuPDF, pypdf/PyPDF2, or Poppler `pdftotext`; otherwise use the harness PDF-text/OCR tools.
- **Rendering:** LibreOffice/`soffice` (Linux) or Microsoft PowerPoint COM (Windows); harness `office-renderer` may be used if local renderer differs.
- **PNG rasterization:** any of PyMuPDF, pypdfium2, `pdftoppm`, `mutool`, or Ghostscript; harness `pdf-render-tool` may be used instead.

No API keys, credentials, tokens, or private files are required by the Skill.

## Quick start

The platform installs the Skill under `/skills/weekly-skill`. For a manual run, put this directory there (or set `SKILL_DIR` to its path).

```bash
SKILL_DIR=/skills/weekly-skill
KIT="$SKILL_DIR/scripts/pptkit.py"
mkdir -p /app/work /app/output

python3 "$KIT" discover --input /input --out /app/work
python3 "$KIT" extract  --input /input --out /app/work
python3 "$KIT" inspect  --pptx /input/target_template.pptx --out /app/work/audit

# Optional: legal layout/key/timing skeleton; replace every [[TODO...]].
python3 "$KIT" scaffold --template /input/target_template.pptx \
  --case /input/case.json --out /app/work/deck_spec.json

# Read actual sources and audit, then author /app/work/deck_spec.json.
python3 "$KIT" build --template /input/target_template.pptx \
  --spec /app/work/deck_spec.json --out /app/output/presentation.pptx \
  --manifest /app/work/build_manifest.json --asset-dir /app/work --asset-dir /input

python3 "$KIT" lint --pptx /app/output/presentation.pptx \
  --spec /app/work/deck_spec.json --manifest /app/work/build_manifest.json \
  --out /app/work/lint_report.json

python3 "$KIT" render --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json --work-dir /app/work/render_work

python3 "$KIT" verify --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --out /app/work/render_verification.json --language en-US

# After zero lint errors and visual inspection:
python3 "$KIT" finalize --case /input/case.json --spec /app/work/deck_spec.json \
  --out /app/output --work /app/work --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews
```

If the case uses other filenames or extra `result.json` fields, follow its contract: place extra fields in spec `result_extras`, create exact required files under `/app/output`, and pass their actual paths to `finalize`.

If PDF/PNGs were produced by harness tools instead of `pptkit render`, bind their hashes first:

```bash
python3 "$KIT" register-render --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json --backend harness-office-renderer
```

### Minimal spec shape

```json
{
  "schema": "slide-evidence-adapter/deck-spec-v1",
  "language": "en-US",
  "expected_slide_count": 2,
  "expected_duration_seconds": 90,
  "slides": [
    {
      "layout": "Title Slide",
      "role": "cover",
      "time_seconds": 20,
      "fill": {"ctrTitle": {"paragraphs": ["Verified paper title"], "size": 32},
               "1": {"paragraphs": ["Authors and venue from the paper"], "size": 18}},
      "notes": "Spoken opening grounded in the title page.",
      "source_refs": [{"source": "paper.pdf", "locator": "p. 1, title page", "basis": "direct"}],
      "uncertainty": []
    }
  ]
}
```

The snippet only shows structure. Real runs must use the audited layout names/placeholder keys and actual evidence. Full schema, paragraph fields, pictures/grids, native tables, callouts and evidence objects are in [`references/deck-spec.md`](references/deck-spec.md); marked examples are in [`examples/`](examples/).

## Outputs

Under `/app/output` on real inputs:

| File | Role |
|---|---|
| `presentation.pptx` | Editable template-native deck (or contract-specified name) |
| `presentation.pdf` | Actual Office-rendered PDF |
| `previews/slide-01.png …` | Rasterized previews for page-by-page visual review |
| `result.json` | `case_id`, honest status, per-slide claims/notes/refs/figures/inheritance, render/QA evidence, uncertainties, limitations, changes, hashes, original `output_contract` |
| `evidence_map.json` / `evidence_map.csv` | Page → source/locator/value/figure mapping |
| `qa_report.json` | Full lint + render verification + provenance |
| `change_log.md` | Operations, template preservation statement, reproduction commands |

## Local validation evidence (synthetic, not official)

The task bundle exposed no downloadable official cases. Validation therefore uses explicitly synthetic fixtures on Windows PowerPoint 16 + pypdfium2/pypdf plus an additional stdlib-only Python 3.15 run. Full detail and limitations: [`references/validation.md`](references/validation.md).

| Synthetic regression | Result |
|---|---|
| English 4:3 themed template, 5 slides / 4 min, notes-master fallback, wide figure + callout + 2-image grid + native table | `completed`; **25/25** template parts byte-preserved; 5/5 notes; **17 inherited placeholders**; 3 pictures proportional; 1 native table; 9 mapped evidence rows; lint 0 errors (2 conservative font-probe warnings); PDF 5/5, normalized titles 5/5, PNG 5/5 at 1200×900; visually inspected |
| Native Microsoft PowerPoint 16:9 Chinese template, 3 slides / 100 s | `completed`; **25/25** native parts preserved; 10 inherited placeholders; 3/3 notes; lint **0 errors / 0 warnings** in `zh-CN` mode; PDF 3/3, title hits 3/3, PNG 3/3 at 1200×675; DengXian embedded; visually inspected after one wrap-driven revision |
| Independent stdlib-only check | System Python 3.15 without `pptx/lxml/pypdf/fitz/pypdfium2`: build + lint pass; all 62 archive member payloads/CRCs identical to Python 3.12 build |
| v1.1 source-asset pipeline | `assets` exported draft PNG with slide provenance; `pdf-pages` rendered 5 actual PDF pages at 150 dpi; `crop-image` ran under `python -S` with Pillow unavailable, pixel-exact stdlib decode verified against Pillow on four PNGs, and produced a clean 745×408 figure crop with recorded geometry/hash; native chart audit recovered 2 series × 3 cached values |
| Negative-path suite | Missing layout/placeholder, invalid/missing images, missing title, overflow and stretch request produced expected visible warnings/errors; JPEG cover crop error 0.0; old-slide cleanup preserved 28/28 protected parts |
| Naive scripted control vs guided output (synthetic, not platform base Agent) | Target protected parts **0/25 vs 25/25**; format **4:3 vs native 16:9**; notes **0/3 vs 3/3**; evidence rows **0 vs 4**; distorted pictures **1 vs 0**; baseline visibly used unrelated theme/layouts and stretched image |
| Final v1.1 self-test + negative gates | `python -S pptkit.py self-test --template ... --render`: 7/7 checks pass; 25/25 template parts, lint 0 errors, 3/3 evidence quotes verified, bad quote rejected as `partial`, final `completed` with hash-bound provenance. Tampered PNG, stale export, missing manifest, case count conflict and target-template mismatch each correctly downgraded to `partial`. |

**No efficiency percentage is claimed without a timed human study.** Automation removes manual OOXML/relationship editing and repeats deterministic checks; the controlled platform comparison determines actual usage gain. The Skill reports honest failure/partial states and never fabricates PDFs/PNGs or benchmark results.

## Applicability and limits

Best for standard OOXML `.pptx` templates with readable PDF/OOXML/text sources, raster figures, and an available Office/PDF render tool. It preserves existing masters/layouts; it does not fabricate missing layouts, create new native data charts/SmartArt/animations, or embed fonts. Vector PDF/SVG/EMF figures and legacy/encrypted files require conversion with suitable tools first. Overflow/overlap estimates are heuristics; rendered PNGs must still be inspected. Linux LibreOffice conversion branch was not executed in the Windows authoring sandbox; harness render tools and honest partial fallback cover backend absence. See [`references/ooxml-contract.md`](references/ooxml-contract.md).

## Competition and compliance

- Challenge: `ppt-710fbc72` — Academic Presentation Template and Layout Adaptation / 学术 PPT 模板与格式适配.
- Deliverable: **Skill source and text resources only**. No binary PPTX/PDF/PNG, no pre-generated official answers, no symlinks, no credentials or API keys. Well within ≤50 UTF-8 files / ≤500 KB each / ≤2 MB total.
- Challenge value, usage, design innovations and measured synthetic evidence are summarized in [`SUBMISSION.md`](SUBMISSION.md).
- Original work authored for this challenge; no hidden grading data, other participants' answers, or private materials were used. The generic notes-master skeleton is standard OOXML structure, bundled as text.

## License

MIT — see [`LICENSE.txt`](LICENSE.txt).
