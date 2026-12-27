# Reproducible synthetic self-test

Everything here is **development validation for the Skill**, not an official case output and not a score prediction. The shipped runtime Skill contains only text/code under `../scripts`, `../references`, `../examples`, and root documentation; runtime PPTX/PDF/PNG files are produced in the execution sandbox under `/app/output`.

## Run the stdlib-only smoke test

Requirements: Python ≥3.10 and **any real `.pptx` template you are allowed to use**. The template is copied to a temporary synthetic fixture; the input is not modified. No `python-pptx`, `lxml`, pip, network, or credentials are needed.

```bash
python3 ../scripts/pptkit.py self-test \
  --template /path/to/your_template.pptx \
  --work-dir ./_selftest_run
```

The command creates a synthetic three-slide case/source/spec in `_selftest_run`, builds a real editable deck on the supplied template's audited layouts/placeholders, and checks:

1. original template master/layout/theme parts are preserved;
2. slide count matches the synthetic case;
3. notes exist for every slide;
4. lint has zero errors;
5. real extracted-source quotes verify for every slide;
6. a deliberately fabricated quote forces the result to `partial` rather than `completed`;
7. without render files the result is honestly `partial` (not falsely complete).

If LibreOffice or Windows PowerPoint and a PDF rasterizer are installed, add `--render` to also run real export/verify/finalize. With a working renderer, the report should show `result_status=completed`, `render_provenance_bound=true`, and all 7 checks true.

```bash
python3 ../scripts/pptkit.py self-test \
  --template /path/to/your_template.pptx \
  --work-dir ./_selftest_run --render
```

## Bundled machine-generated evidence (author-local, synthetic)

- `selftest_report.json`: sanitized copy of the report emitted by `pptkit self-test --render` on 2026-12-27 using the author's synthetic themed 4:3 template. It records the actual template/PPTX SHA-256, 25/25 preserved parts, zero lint errors (two conservative Aptos registry warnings), 3/3 verified evidence rows, negative quote rejection, completed positive run, and hash-bound provenance. The local absolute `work_dir` was removed for publication.
- `gate_results.json`: machine-derived summary of eight local finalization regressions: baseline completes; flipping one PNG byte, rebuilding without rerendering, removing the build manifest, changing a quote to an absent sentence, conflicting case slide count, and declaring a different target template each correctly yield `partial`; hash-bound external harness registration can complete transparently as `external_declared`.
- `../references/validation.md` documents additional asset extraction/cropping, native-chart audit, stdlib PNG pixel-exact comparisons, cross-Python part-byte checks, visual inspection and the native Chinese widescreen fixture. These additional fixtures/renders are intentionally not shipped as binary files.

Report hashes describe the author-local run; rerunning in a different environment may produce a different PPTX container hash (runtime zlib) or different font warnings. The pass/fail gate semantics remain the same.
