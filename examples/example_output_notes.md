# Minimal invocation example — illustrative only

> **EXAMPLE ONLY.** Nothing in this directory is an official case, a real scientific result, or a prepared answer. The example uses synthetic labels and a placeholder asset path so it documents the interface without bundling binary artifacts or hidden test data.

## 1. Example input set

After installation as `/skills/weekly-skill`, an illustrative `/input` could contain:

```text
/input/case.json                 # example_case.json structure (synthetic)
/input/task.md                   # actual case brief in a real run
/input/template.pptx             # supplied target template (real layouts)
/input/paper.pdf                 # actual scientific source in a real run
/input/assets/example_figure.png # illustrative asset; replace with real extracted figure
```

Only `example_case.json` and `example_deck_spec.json` are bundled here; the PPTX/PDF/figure files are created by the executing Skill on **real** case inputs and are not part of the text Skill package.

## 2. Illustrative invocation

```bash
SKILL_DIR=/skills/weekly-skill
KIT="$SKILL_DIR/scripts/pptkit.py"
mkdir -p /app/work /app/output

python3 "$KIT" discover --input /input --out /app/work
python3 "$KIT" extract  --input /input --out /app/work
python3 "$KIT" inspect  --pptx /input/template.pptx --out /app/work/audit

# After reading the actual paper and audit, author the real spec.
python3 "$KIT" build \
  --template /input/template.pptx \
  --spec /app/work/deck_spec.json \
  --out /app/output/presentation.pptx \
  --manifest /app/work/build_manifest.json \
  --asset-dir /app/work --asset-dir /input

python3 "$KIT" lint \
  --pptx /app/output/presentation.pptx --spec /app/work/deck_spec.json \
  --manifest /app/work/build_manifest.json --out /app/work/lint_report.json

python3 "$KIT" render \
  --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --png-dir /app/output/previews --manifest /app/work/render_manifest.json \
  --work-dir /app/work/render_work

python3 "$KIT" finalize \
  --case /input/case.json --spec /app/work/deck_spec.json \
  --out /app/output --work /app/work \
  --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --png-dir /app/output/previews
```

## 3. Schematic illustrative output (not an official result)

On actual inputs with all checks passing, `/app/output` has this shape:

```text
/app/output/
├── presentation.pptx       # editable slide deck built on the target template
├── presentation.pdf        # real render of that deck
├── previews/
│   ├── slide-01.png
│   ├── slide-02.png
│   └── slide-03.png
├── result.json             # case_id, status, per-slide claims/refs/notes, render QA
├── evidence_map.json       # page-level mapping rows
├── evidence_map.csv
├── qa_report.json
└── change_log.md
```

Illustrative `result.json` excerpt (structure, **not measured data**):

```json
{
  "schema": "slide-evidence-adapter/result-v1",
  "case_id": "EXAMPLE-NOT-A-CHECKED-CASE",
  "status": "completed",
  "summary": {"slide_count": 3, "render_status": "verified_pptx_pdf_png"},
  "slides": [
    {"number": 1, "claim": "Example claim", "source_refs": [{"source": "paper.pdf", "locator": "p. 1"}]}
  ],
  "render": {"status": "verified_pptx_pdf_png", "pdf": {"pages": 3}, "png": {"count": 3}},
  "limitations": ["Any real warning or renderer substitution is recorded here."]
}
```

`status` is illustrative of a fully verified run only; a real run with missing assets, no renderer, unresolved lint errors, or missing contract items reports `partial` or `failed` honestly. Actual measured local synthetic regression evidence is separate in `../references/validation.md`; it is not a score prediction.
