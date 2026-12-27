---
name: slide-evidence-adapter
description: "Evidence-first academic PowerPoint template and layout adaptation. Use for 学术 PPT 模板与格式适配, paper-to-slides, or slide redesign tasks: read /input/case.json and task.md, adapt actual papers and draft decks into a supplied editable PPTX template, with source-located page claims, speaker notes, PDF/PNG export, and result.json. Pure Python standard-library core; no pip install required."
---

# Academic Slide Template & Evidence Adapter

Turn **the actual supplied materials** into an editable, template-native academic talk whose pages, figures, notes, and source locations can be audited. The goal is not "a file that looks like slides"; it is a reproducible evidence-to-page artifact.

## When to use

Use for academic PPT template/layout adaptation, restyling a draft deck, paper-to-presentation, or research-report slide redesign whenever `/input/case.json` and task instructions are available. The fixed evaluation asks for a reusable Skill, not hand-authored answers: do **not** hard-code this document's example or invent case content. Read the runtime inputs.

## Non-negotiable rules

1. **Inputs are facts; labels are not.** Read `/input/task.md`, `/input/case.json`, the actual paper/figures, and the actual PPTX files. Never infer numerical results, authors, sample sizes, figure trends, or domain conclusions from a filename or topic label. If material is missing or unreadable, say so and mark the affected output/field as uncertain or partial.
2. **The case contract overrides defaults.** Extract exact required filenames, `output_contract` fields, slide count, time, audience, language, and template/draft roles from the case. Put all work under `/app/work`, all final artifacts under `/app/output`, and `result.json` at `/app/output/result.json`. Do not alter `/input`.
3. **Use the target template for real.** Copy it as the OOXML package; preserve master, layout, theme, and (when present) notes-master parts byte-for-byte. Build slides on its real layouts and placeholders. Do not draw a visual imitation on blank slides, replace masters, or paste a flattened slide image.
4. **Editable, not rasterized.** Slide text and tables remain native editable PowerPoint text/tables; figures are placed as separate editable objects. Text placeholders omit `<a:xfrm>` so geometry inherits from the layout/master. Use pictures only for genuine visual assets (figures/plots/photos/logos), never for whole slides.
5. **Evidence on every page.** Every slide in the spec must have `source_refs` with a real source and precise locator (page/table/figure/section). Copy exact numbers; mark synthesis/uncertainty. Slides without a source are flagged.
6. **No silent failure or cosmetic hiding.** Never edit the linter to pass, drop required slides, hide an unavailable figure, claim a PDF/PNG was rendered when it was not, or invent benchmark scores. Builder placeholders and fallback actions are explicit warnings; resolve them or disclose them.
7. **Do not use isolated Python packages as a prerequisite.** The included engine uses only the Python standard library. Do not run `pip install` in the evaluation sandbox. Use installed/harness-provided PDF, OCR, Office-render, and image tools for optional capabilities.

## Toolkit

The Skill directory is the directory containing this file (normally `/skills/weekly-skill`).

```bash
SKILL_DIR=/skills/weekly-skill
KIT="$SKILL_DIR/scripts/pptkit.py"
python3 "$KIT" --help
mkdir -p /app/work /app/output
```

Core commands: `discover`, `extract`, `inspect`, `assets`, `pdf-pages`, `crop-image`, `scaffold`, `build`, `lint`, `render`, `verify`, `finalize`.

Read [references/deck-spec.md](references/deck-spec.md) before authoring a non-trivial spec, [references/workflow-and-qa.md](references/workflow-and-qa.md) for the decision playbook and error handling, and [references/ooxml-contract.md](references/ooxml-contract.md) for the structural guarantees. A marked synthetic input/call/output example is in `examples/`.

## Runbook

### 0. Budget and first safe deliverable

The platform budget is finite (about 64 model requests, 900 s, 16384 tokens per response). Work in small tool calls backed by files in `/app/work`. Do not retype an entire paper in reasoning. Aim to produce a first complete deck early, then improve it. If time runs out, keep a valid editable PPTX and an honest `result.json` marked `partial`; never trade away validity for extra prose.

### 1. Discover and extract facts

```bash
python3 "$KIT" discover --input /input --out /app/work
python3 "$KIT" extract  --input /input --out /app/work
```

Read `/app/work/discovery.md`, `/input/case.json` and `/input/task.md` directly. Roles returned by `discover` are filename heuristics only; confirm whether each `.pptx` is the target template, a starting draft, or both. The target template is usually explicitly named by the case. If only a starting deck exists and is itself the designated editable base, use it as `--template`; the builder clears prior slides and rebuilds clean ones on its retained layouts. If a separate target template exists, always use that target, not the old draft.

Write down the binding constraints in `/app/work/constraints.md`: case id, output filenames/fields, required slide count, talk duration, audience, language, template/draft paths, source files. Any extra required result fields go in the spec's `result_extras`.

`extract` writes page/section text under `/app/work/extracted/` and an `evidence_index.json`. Read those extracted files. If it reports `extractor_unavailable`, `empty_text_layer`, few characters, or scanned pages, use the harness-provided PDF-text/PDF-render/OCR/vision tools on the original PDF. Do not guess from a caption or abstract. For actual scientific figures, render/inspect the relevant PDF page and save the real figure region as PNG/JPEG under `/app/work/assets/`; record the page/figure locator. Never redraw or fabricate a scientific chart without its underlying data.

**Turn real source assets into clean files without extra packages:**

```bash
# 1) Embedded raster media already inside a supplied draft/template:
python3 "$KIT" assets --pptx /input/starting_deck.pptx --out /app/work/assets/draft
# -> files + assets_index.json: source part, pixel size, hash, shapes/slides using each image

# 2) Render the real paper PDF to page PNGs (or use the harness pdf-render-tool):
python3 "$KIT" pdf-pages --pdf /input/paper.pdf --out /app/work/pages --dpi 150 \
  --manifest /app/work/pages_manifest.json

# 3) Crop a figure from the actual rendered page (page-05.png -> fig2.png):
python3 "$KIT" crop-image --input /app/work/pages/page-05.png \
  --out /app/work/assets/fig2.png \
  --box 0.08,0.12,0.92,0.58 --trim-white --pad 4 \
  --manifest /app/work/assets/fig2.crop.json
```

`--box x0,y0,x1,y1` uses normalized fractions of the rendered page by default (or source pixel coordinates with `--pixels`). Cropping and white-margin trimming are pure Python stdlib for non-interlaced 8/16-bit PNG (pixel-exact tested); JPEG/other formats use Pillow only if installed. Inspect the cropped PNG: keep all axes, labels, units, legend, and panel identifiers; do not accidentally cut them. In the slide picture's `figure_ref`, cite the actual paper PDF/page/figure—not merely the temporary crop file. Draft media are original bytes and may be stale; cross-check every one against the paper before reuse. Never treat a whole-page screenshot as a journal figure unless the task explicitly asks for it.

### 2. Audit template and starting deck

```bash
python3 "$KIT" inspect --pptx /input/target_template.pptx --out /app/work/audit
# If a draft exists, inspect it too (use its actual path):
python3 "$KIT" inspect --pptx /input/starting_deck.pptx --out /app/work/audit
```

Read `*.audit.md` and query `*.audit.json`. Record:

- slide size (inches) and aspect;
- exact layout **names**, their `suggested_role`, placeholder `key`/type/effective inches and inherited style sizes;
- theme colors (hex) and theme major/minor fonts; installed-font availability;
- which layout each existing draft slide used, and what text/imagery in the draft is useful. Cross-check draft claims against the paper; do not inherit errors.

Choose layouts by exact name from the audit. Common roles: `cover`, `section`, `title_and_content`, `two_column`, `picture`, `title_only`, `blank`. Fill existing placeholders by their audited `key` (`"title"`, `"ctrTitle"`, `"1"`, `"2"`, etc.). Do not create a new master/layout. `build` resolves alias/index refs as a convenience but logs fallback warnings; avoid needing them.

### 3. Storyboard from evidence

Author one main claim per slide. Titles are assertions, not generic labels ("Signal rises 0.27 units", not "Results"). Match the fixed slide count, talk duration, audience, and language from the case. A typical academic arc is:

`cover -> question/gap -> approach or study design -> key result figure(s) -> supporting result/table -> limitations -> conclusion/so-what`.

Compress or expand for the required count. Include the cover-to-conclusion page types the task needs; keep a references/uncertainty statement where appropriate. Allocate `time_seconds` per slide so the sum equals the target duration (within 2%). Speaker notes should be natural spoken prose: 2-4 concise sentences per slide, stating what to emphasize, how numbers are anchored, and the transition. Notes belong in the notesSlide, not on the slide face unless projected as key content.

**Density and readability**

- Content slide title normally 26-32 pt; body 18-24 pt; captions/sources 10.5-12 pt. Do not solve overflow by shrinking body below 14 pt (hard floor 10 pt; captions/footers may use 10-11 pt). Prefer shortening to evidence-faithful phrasing or rebalancing columns.
- 3-5 bullets or one focused figure plus a takeaway is usually enough for one slide. Keep one idea per bullet and exact units.
- For inherited titles/body, set explicit `size`, `color`, and paragraph spacing in the spec so renders are predictable while the layout still controls geometry and theme controls fonts. Keep theme font names rather than overriding typeface; do not rewrite the theme to substitute missing fonts.
- Use theme hex colors from the audit for callouts/tables (`accent1`, `dk1`, etc.). Set both the shape default `color` and paragraph/run colors when overriding on filled callouts; check text/background contrast (target ≥4.5:1 normal, ≥3:1 large).

**Evidence records**

Every slide gets:

```json
{
  "role": "result_figure",
  "claim": "One-sentence takeaway tied to evidence.",
  "time_seconds": 55,
  "source_refs": [
    {"source": "paper.pdf", "locator": "p. 5, Fig. 2 / Results §3.2",
     "quote": "Exact source phrase or reported value", "basis": "direct"}
  ],
  "uncertainty": ["Only if genuinely uncertain; otherwise []"]
}
```

Use `basis: "direct"` for stated facts/quotes/values, `"synthesis"` for a cross-page conclusion with underlying refs, `"visual_asset"` for a figure image. For figures/tables also attach the locator in `figure_ref` on the picture or grid item. Never cite a figure that does not exist in the actual material; if a useful asset is illustrative rather than from the paper, label that explicitly in uncertainty.

**Finalize actually checks these references.** It resolves each `source` against the input inventory produced by `extract`, reads the extracted document/page text, normalizes ligatures/whitespace/letter-hyphenation, and tests the supplied `quote` (or scalar leaves of `value`) as an exact token sequence while preserving numeric signs, decimals, percent and comparison operators (`−0.27` ≠ `0.27`, `p < 0.05` ≠ `p > 0.05`). If the locator includes a page number and per-page text exists, it checks that cited page. Evidence rows receive transparent statuses such as `verified_quote_on_cited_page`, `verified_quote_in_document`, `located_no_quote`, `source_unparsed`, `quote_on_different_page`, `quote_mismatch`, `source_missing`, or `visual_source_located`. `source_missing`, `quote_mismatch`, incomplete refs, or missing evidence index prevent `completed`; source-located/unparsed rows are declared-only, not falsely called quote-verified. If a quote fails, correct the exact wording/value or page from the actual source—never weaken the checker. A page-number mismatch may reflect printed vs PDF indexing or an incorrect locator; inspect and update `locator`/quote.

### 4. Author the deck spec and build

Copy `/skills/weekly-skill/examples/example_deck_spec.json` as a schema reminder only; replace everything with case content. Put the authored spec at `/app/work/deck_spec.json`. Full field reference: `references/deck-spec.md`.

Optional authoring accelerator after inspecting the template/constraints:

```bash
python3 "$KIT" scaffold --template /input/target_template.pptx \
  --case /input/case.json --out /app/work/deck_spec.json
```

`scaffold` chooses real audited layouts, exact placeholder keys, requested slide count/timing skeleton and safe content slots. It **fabricates no content**: every slot is marked `[[TODO: ...]]`, figures/refs are placeholders, and lint fails `unfilled_scaffold_marker` until replaced with actual evidence-backed titles, bullets, notes, images and locators. Use it to remove mechanical layout/key/timing work, not as a ready answer.

Minimal shape:

```json
{
  "schema": "slide-evidence-adapter/deck-spec-v1",
  "title": "Talk title",
  "language": "en-US",
  "expected_slide_count": 8,
  "duration_minutes": 10,
  "slide_numbers": true,
  "cover_slide_number": false,
  "footer": "Short footer if the template supports it",
  "result_extras": {"any_case_required_field": "value"},
  "slides": [
    {
      "layout": "Title Slide",
      "role": "cover",
      "time_seconds": 25,
      "title": "Exact paper title",
      "fill": {"ctrTitle": {"paragraphs": ["Exact paper title"], "size": 32},
               "1": {"paragraphs": ["Authors / venue from source"], "size": 18}},
      "notes": "Spoken opening.",
      "source_refs": [{"source": "paper.pdf", "locator": "Title page", "basis": "direct"}],
      "uncertainty": []
    }
  ]
}
```

Use `fill` (preferred) keyed by audited placeholder key. A value can be a string/list, `{"paragraphs": [...]}`, `{"pictures": [...]}` for a picture placeholder, or `{"table": {...}}` for a real table placeholder. `title`, `subtitle`, and `body` shorthand fill the matching layout placeholders automatically. For images and callouts outside a layout placeholder, use `shapes`:

- `{"type":"picture","source":"../input/assets/fig2.png","x":0.55,"y":1.4,"w":6.0,"h":3.4,"fit":"contain","figure_label":"Fig. 2","alt":"...","figure_ref":{"source":"paper.pdf","locator":"p. 5, Fig. 2"}}`. Coordinates are inches relative to slide top-left. `contain` preserves the whole image; `cover` crops proportionally without distortion. `stretch` is coerced to `contain` and warned.
- `{"type":"pictures","images":[...],"columns":2,"gap_in":0.15,"x":...,"y":...,"w":...,"h":...}` for equal grids.
- `{"type":"callout","x":...,"y":...,"w":...,"h":...,"fill":"accent1","color":"FFFFFF","valign":"middle","paragraphs":[{"text":"Key number","size":26,"bold":true,"color":"FFFFFF","align":"center"}]}` for an editable rounded highlight.
- `{"type":"textbox",...}` for captions/source notes; `{"type":"table","headers":[...],"rows":[[...]],...,"header_fill":"accent1","header_color":"FFFFFF","body_color":"dk1"}` for an editable native table.
- `{"type":"rule",...}` for a simple colored accent bar.

Coordinates must lie inside the slide. Use audit geometry to align with template content; reserve space for footer/slide number. Assets resolve relative to the spec directory first, then each `--asset-dir` (pass `/app/work` and `/input`).

Build:

```bash
python3 "$KIT" build \
  --template /input/target_template.pptx \
  --spec /app/work/deck_spec.json \
  --out /app/output/presentation.pptx \
  --manifest /app/work/build_manifest.json \
  --asset-dir /app/work --asset-dir /input
```

The builder is deterministic for identical inputs in the same runtime (repeated builds produced the same SHA-256 in regression) and records SHA-256, paragraph/shape actions, original-template preservation booleans, crop/aspect measurements, contrast checks, and warnings. A non-empty `warnings` list is actionable. If the case contract requires a different deck filename, use it in `--out` and pass the same path later.

### 5. Lint, repair, rebuild

```bash
python3 "$KIT" lint --pptx /app/output/presentation.pptx \
  --spec /app/work/deck_spec.json --manifest /app/work/build_manifest.json \
  --out /app/work/lint_report.json
```

The linter checks package integrity, template part preservation, slide count, titles, notes, evidence refs, timing, placeholder inheritance, font readability floors, text/table overflow estimates, shape bounds/overlaps, picture aspect distortion, contrast, and figure locators. Fix **all ERRORs** in the spec/assets, then rerun `build` and `lint`. Use `lint_report.json` geometry/paragraph estimates to decide whether to shorten text, move a figure, or split content while respecting the fixed slide count. Address relevant WARNs; font-not-found is a portability warning—do not alter the master/theme, record substitution risk instead. If a warning is truly intentional (layered decor), inspect the preview rather than suppressing it silently.

### 6. Export and inspect real renders

```bash
python3 "$KIT" render \
  --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf \
  --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json \
  --work-dir /app/work/render_work --dpi 120
```

`render` prefers LibreOffice headless on Linux, attempts installed Microsoft PowerPoint COM on Windows, records stdout/stderr/hashes/renderer version, then rasterizes the actual PDF with any available PyMuPDF/pypdfium2/poppler/mutool/Ghostscript backend. If no renderer/rasterizer is available here, use the harness `office-renderer`/`pdf-render-tool` on the **exact built PPTX** to produce `/app/output/presentation.pdf` and `/app/output/previews/slide-01.png`, `slide-02.png`, …. Before verification/finalization, hash-bind those harness outputs to the exact final PPTX:

```bash
python3 "$KIT" register-render --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json \
  --backend harness-office-renderer --notes "PDF/PNG generated from the final built PPTX by harness tool"
```

`register-render` records your declared external renderer and SHA-256 binds the PPTX, PDF and every PNG; the final result explicitly labels that backend as externally declared rather than observed by pptkit. Then run:

```bash
python3 "$KIT" verify --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --out /app/work/render_verification.json --language en-US
```

Use the actual talk language for `--language` (for example `zh-CN`, `zh-TW`, `ja`, `ko`) so the font report includes the relevant East Asian theme script rather than unused fallback scripts. `finalize` passes this hint automatically.

Visually inspect the rendered PNG pages (not just JSON): every title/body inside its box, no unintended overlaps, figures undistorted/not obscure, captions/figure numbers and in-text calls agree, readable fonts/contrast, speaker notes not leaking onto slide faces, footer/page numbers consistent, theme retained. If a page needs repair, edit spec/assets → rebuild → lint → re-render. Never fabricate PDF/PNG bytes or label an absent export as verified. If export genuinely cannot run, report `partial` with the exact failed backend/log excerpt in limitations.

### 7. Finalize structured evidence and contract

```bash
python3 "$KIT" finalize \
  --case /input/case.json --spec /app/work/deck_spec.json \
  --out /app/output --work /app/work \
  --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews
```

This writes:

- `/app/output/result.json`: `case_id`, honest `status`, summary, inputs, template preservation evidence, per-slide claim/notes/refs/figures/inheritance, render verification/provenance, QA metrics, uncertainties, limitations, change log, artifact hashes, and all original `output_contract` fields.
- `/app/output/evidence_map.json` + `.csv`: page-by-page source/value/figure locators.
- `/app/output/qa_report.json`: full lint + render verification.
- `/app/output/change_log.md`: operations and reproduction commands.

Inspect `result.json`: `status` is `completed` only with zero lint errors, `verified_pptx_pdf_png`, and `render_provenance_bound=true` (the render manifest's PPTX/PDF/PNG hashes match the final files); otherwise it is honestly `partial`/`failed`. If you rebuild or replace any output file, rerender or re-register and rerun `finalize`—stale exports cannot complete. Read `contract_check`: if the case declares extra required fields, add them to `result_extras` in the spec and rerun `finalize`; if it declares other filenames, create the exact artifact at `/app/output/<required>` and pass its path with `--pptx/--pdf/--png-dir`. Case `case_id` must never be generic or omitted. Do not add credentials/tokens to outputs.

## Failure playbook (summary)

| Situation | Required action |
|---|---|
| Layout name not present | Choose an actual audited layout by role; never invent one. Builder alias fallback logs `layout_fallback`; fix spec to the actual name. |
| Placeholder/type missing | Put text in another real content placeholder if available, else explicit safe box in bounds; record fallback. Table into non-table placeholder becomes an explicit native table with warning. |
| Text estimated overflow / too small | Shorten without changing facts, use less-indented bullets, rebalance columns, or split/reallocate within fixed count. Do not go below readability floors or hide overflow. |
| Theme font absent | Keep template theme intact; preserve master typography, avoid explicit missing fonts on custom shapes, record renderer/font substitution risk. |
| Image missing/corrupt/unsupported | Find real asset or render the actual PDF/vector page to PNG; if impossible, the visible `Figure unavailable` placeholder + lint error requires an honest partial limitation. Never stretch or substitute fake data. |
| Scanned/empty PDF | Use OCR/vision on rendered pages; mark unverifiable values uncertain; never guess. |
| LibreOffice/PPT export fails | Try harness office tool; if PDF exists but PNG doesn't, use PDF render tool. If still absent, `partial` and include log excerpt. |
| Ambiguous draft vs template | Confirm from case/task and audits. Use target template as package; draft only as evidence of existing content. |
| No source refs / wrong timing | Fill every slide's refs and allocate durations to target before delivering. |
| Stale PDF/PNG after rebuild or replaced output | Re-run `render` on the final PPTX (or `register-render` for harness outputs), then `finalize`; hash mismatch otherwise forces `partial`. |
| Quote/value fails evidence check | Read the actual extracted source page, correct exact wording/value/sign/operator/locator or mark uncertainty; do not alter the verifier or omit `extract`. |
| Scaffold TODO markers remain | Replace every `[[TODO...]]` with real authored content/asset/locator; lint rejects them. |

## Submission packaging characteristics

Skill resources are plain UTF-8 text, no symlinks, well under 50 files / 500 KB each / 2 MB total. Runtime PPTX/PDF/PNG artifacts are produced under `/app/output` and are **not** themselves included inside the Skill package. The executing agent should return/record the artifact paths in `result.json`; the platform captures native traces independently. See `SUBMISSION.md` for task value, usage, and measured local (non-official) evidence.
