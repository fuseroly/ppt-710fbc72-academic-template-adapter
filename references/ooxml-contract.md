# OOXML adaptation contract, dependencies, and limits

## 1. Why a template-native engine

Many slide generators only populate a default `Presentation()` theme. That fails real academic template adaptation: master/layout/theme relationships are absent or ignored, slide geometry stops inheriting, fonts/colors drift, and verifying the result becomes guesswork. This Skill therefore treats the supplied `.pptx` as an OPC package and builds on its real layouts.

The core `scripts/pptkit_core.py`, `pptkit_audit.py`, `pptkit_build.py`, `pptkit_lint.py`, `pptkit_ingest.py`, `pptkit_imageops.py`, and `pptkit_finalize.py` use **only the Python standard library**. `pptkit_render.py`/`pptkit_verify.py` also run with the stdlib and discover optional installed tools for rendering and PDF inspection. No `python-pptx`, `lxml`, or `pip install` is required at runtime.

Tested authoring runtime: Python 3.12.14 on Windows with Microsoft PowerPoint 16 COM export, pypdfium2 PDF rasterization, pypdf text/font inspection, plus an independent `python-pptx 1.0.2` read-back. Code targets Python ≥3.10 (type-annotation syntax). The Linux runtime is expected to use headless LibreOffice and any harness PDF-renderer; these were not available in the authoring Windows sandbox, so the renderer selection/logging path is implemented generically rather than claiming a Linux run here.

## 2. Package mutation and preservation

`DeckBuilder` loads the target template archive into an in-memory `Package` preserving every unchanged part byte-for-byte.

1. **Base selection:** `--template` must be the actual target template. Output path must differ from input; overwriting the input is refused.
2. **Existing-slide cleanup:** Removes `ppt/slides/**`, `ppt/notesSlides/**`, `ppt/comments/**`, slide/notesSlide presentation relationships, corresponding content-type overrides, stale slide-ID entries and custom-show lists. Original drafts are not modified on disk.
3. **Preserve masters/layouts:** Never writes `ppt/slideMasters/**`, `ppt/slideLayouts/**`, or `ppt/theme/themeN.xml`. Their bytes from the target template remain identical. (`notesMasters` are preserved unless the template has none.)
4. **Template without notes master:** Desktop PowerPoint rejected a hand-trimmed partial notes master during authoring. The Skill therefore ships a complete, Office-validated text skeleton `scripts/notes_master_fallback.xml.txt` and a dedicated copied notes theme part; this path was verified by PowerPoint opening/exporting a generated deck.
5. **New slides:** Each slide part `ppt/slides/slideN.xml` contains `p:sld / p:cSld / p:spTree`. It is linked via:
   - `ppt/slides/_rels/slideN.xml.rels`: layout (`rId1`), notesSlide (`rId2`), images (`rId3+`);
   - `ppt/_rels/presentation.xml.rels`: relationship Type `.../slide`;
   - `ppt/presentation.xml` `p:sldIdLst`: unique slide id and relationship id;
   - `[Content_Types].xml`: `Override` for `.../slide+xml`.
6. **Layout inheritance:** A text placeholder emits `<p:sp>` with `<p:nvSpPr><p:nvPr><p:ph type="…" idx="…"/></p:nvPr>…` and `<p:spPr/>` **without** `<a:xfrm>`. Its position/size is therefore resolved from the layout placeholder (or master when the layout inherits it), as audited by `geom.source = layout|master`. Explicit picture/table shapes carry EMU geometry only for their actual objects; picture placeholders may include explicit fitted display boxes while retaining `<p:ph>`.
7. **Editable text:** Runs are real `<a:r><a:rPr>…</a:rPr><a:t>…</a:t></a:r>` inside paragraphs; bullets/levels/spacing use DrawingML paragraph properties. Theme font inheritance is retained when font is unset; explicit size/color overrides only the stated property.
8. **Notes:** Every generated slide gets a real `ppt/notesSlides/notesSlideN.xml` + rels linked back to the slide and notes master, and to the slide via presentation. Notes text is stored in the body placeholder; it is not drawn on the slide face.
9. **Media:** PNG/JPEG/GIF/BMP is identified from bytes (not extension), stored under `ppt/media/pptkit_NNNN.ext`, deduplicated by SHA-256, registered by Default extension/ContentType, and linked per slide image relationship. Aspect is preserved by computed geometry (`contain`) or `srcRect` crop (`cover`). `stretch` is forbidden.
10. **Native tables:** Emitted as `<p:graphicFrame><a:graphic><a:graphicData uri=".../table"><a:tbl>` with explicit grid/cell runs, fills, borders, margins. Editable cell-by-cell in PowerPoint/LibreOffice.
11. **Properties:** `docProps/app.xml` slide/notes count and core modified time are updated defensively; stale thumbnail is not claimed to reflect new content and is irrelevant to slide render.
12. **Archive write:** Fixed ZIP timestamps, deflate; saved atomically via temp file then replace. Python `zipfile` CRC/readability and Office/PowerPoint opening tested. In the same runtime identical inputs produced identical SHA-256; across Python 3.12 vs 3.15 regression all 62 member payloads/CRCs were identical while differing zlib compression produced a different container hash, so reproducibility claims are scoped to the same runtime.

## 3. Structural audit

`pptkit audit_pptx()` produces an independent read-only JSON/Markdown report including:

- slide dimensions/aspect and notes size; package CRC/issues;
- master order, theme colors/fonts, color map, master text styles;
- layouts in master-relationship order with names, layout type, suggested role, placeholders with key/type/idx/orientation/effective geometry/bodyPr/style levels; vertical layouts marked `vertical`;
- slides: shape tree with ids/names/z-order, placeholder link, explicit/inherited geometry, paragraphs/runs, fonts/sizes/colors, pictures/media/crop/aspect diagnostics, tables, notes text;
- summary counts, missing title/notes slides, distorted pictures, installed-font probe.

The final lint reruns audit on the actual final file and compares the build manifest's SHA-256 before trusting manifest preservation/figure records. Stale manifest data is not reported as fact.

## 4. Lint semantics and limits

The linter is deterministic and heuristic. It is evidence for triage, not a replacement for real rendering/proofreading.

- **Overflow:** sums wrapped-line estimates using Unicode width classes, bold/size, text-frame geometry and margins, inherited `marL`, explicit paragraph spacing/line spacing; flags >1.05× as error, >1.0× warning. It cannot know every font's exact metrics, kerning, shaping, or renderer auto-fit.
- **Overlap:** axis-aligned content bounding boxes intersection ≥12% of smaller box → warning. It may flag intentional layering. It does not detect visual crowding below the threshold, nor text-on-text irregular shapes.
- **Contrast:** checks explicitly recorded custom-shape/table fill+text pairs from the build manifest using WCAG relative luminance. It does not certify inherited-theme text on complex image backgrounds or gradients.
- **Picture aspect:** compares placed box aspect with visible image aspect after `srcRect`; relative error >2% is an error (builder produces near-zero error).
- **Content contract:** slide count, title presence, notes, `source_refs` shape, timing, figure locators, manifest warnings. It cannot prove factual accuracy or that a quoted locator is real; the executing agent must read the sources and map honestly.
- **Editability/inheritance:** package structure/preservation measured from bytes and resolved relationships. Technical checks do not certify presentation science or aesthetic quality; visual inspection is required.

## 5. Rendering and verification

`render_pptx()` attempts real Office export, never synthesizing PDF/PNG content:

- **LibreOffice headless:** discovers `soffice`/`libreoffice` on PATH/standard paths; uses isolated temporary `UserInstallation` profile, `--headless --convert-to pdf:impress_pdf_Export`, timeout, captures logs, relocates produced PDF.
- **Microsoft PowerPoint COM (Windows fallback):** `scripts/render_com_pdf.ps1.txt` is materialized as a temporary `.ps1` only in runtime work; it opens the exact PPTX read-only/no window, calls `SaveAs(...,32)` PDF, logs app version and slide count, closes/quits. Authoring test produced a valid 5-page PDF from a generated synthetic deck. Shipping the helper as `.txt` keeps every Skill resource in a conservative text extension accepted by package preflight.
- **PDF rasterization:** tries PyMuPDF, pypdfium2, `pdftoppm`, `mutool`, Ghostscript; outputs `slide-01.png`, … at 120 DPI default. Authoring test used pypdfium2 4.30.1 (locally installed only for test, not bundled/required) and inspected all five 1200×900 PNGs.
- **Verification:** PDF header/bytes/SHA, actual page count via PyMuPDF/pypdf/pdftotext+pdfinfo (unknown count cannot yield full verification), page aspect vs slide aspect, normalized title text occurrence per page, PDF font names vs theme fonts, PNG count/dimensions/nonblank heuristic, hashes. Missing rasterizer yields `rendered_pdf_only`; missing PDF yields failed. `finalize` also requires a render manifest bound by SHA-256 to the final PPTX/PDF/PNGs; `register-render` hash-binds external harness outputs and marks them as externally declared. Missing/stale/tampered artifacts mark partial.

The harness-provided `office-renderer`, `pdf-render-tool`, `pdf-text-tool`, `ocr-tool`, fonts/browser tools can be used at execution time for capabilities absent locally; this package does not bundle any binary.

## 6. Input extraction tools and provenance

- **PDF text/pages:** text extraction tries PyMuPDF → pypdf/PyPDF2 → `pdftotext`; `pptkit pdf-pages` explicitly rasterizes real paper pages with installed PyMuPDF/pypdfium2/`pdftoppm`/`mutool`/Ghostscript. Page text is saved separately and combined. If unavailable or a page has no text layer, status/warnings say so and instruct harness OCR/vision/PDF-render. No OCR engine or pretrained weights bundled.
- **PDF images:** optional PyMuPDF `extract_image` into `extracted/Sxx/images/` when installed. Layout/visual figure cropping is left to harness PDF render tool + agent inspection to avoid silently using decorative/raw masks as scientific figures.
- **Source asset extraction/cropping:** `pptkit assets` exports every `ppt/media/*` byte unchanged to a work asset directory plus `assets_index.json` with hash, dimensions, and slide/shape usage. `pptkit crop-image` decodes non-interlaced 8/16-bit PNG (gray, RGB, palette, gray-alpha, RGBA) with pure stdlib `zlib`/filters and writes a fresh RGB PNG; optional Pillow handles JPEG/exotic formats. Regression compared stdlib RGB decode byte-for-byte with Pillow on four rendered/asset PNGs (1200×900, 1200×675, 900×1100, 760×960) and round-tripped encoded PNGs. White-margin trimming only removes outer pixels within the user-selected box and records exact crop coordinates/hashes.
- **Authoring/scaffold:** `pptkit scaffold` uses template audit + case constraints to emit legal layout names, exact placeholder keys, requested slide count/timing skeleton and non-overlapping title-only figure slot hints. All content slots are `[[TODO...]]`; lint rejects unfilled markers, so scaffold cannot masquerade as an answer. **Evidence gate:** `EvidenceVerifier` resolves refs against input inventory/extracted text; normalized token containment preserves signs/operators, checks structured scalar leaves, and verifies cited extracted pages when parseable. Statuses are explicit (`verified_quote_on_cited_page`, `located_no_quote`, `source_unparsed`, `quote_mismatch`, etc.); hard source/quote issues block `completed`.
- **DOCX/PPTX/XLSX:** direct stdlib ZIP+XML text extraction (paragraphs/tables/shared strings/slide text+notes). Complex charts/comments/headers/equations may not extract as text; inspect original when relevant.
- **Text/HTML/XML/Markdown/CSV:** UTF-8-safe reading and light tag stripping.
- **Legacy `.ppt/.doc/.xls` or macros:** flagged `needs_conversion`; convert using harness office tool before auditing. Encrypted/password-protected files, unusual DRM/IRM packages, or damaged archives are outside automatic support and must be reported honestly.

All resources are original code/templates authored for this task; no external source text, hidden test data, or participant answers are bundled. The validated notes-master skeleton is generic OOXML generated by `python-pptx`'s default template and copied as text during development; it contains no case data.

## 7. Known limits and safe degradation

| Area | Supported here | Honest limit / fallback |
|---|---|---|
| PPTX templates | Standard OOXML `.pptx`, multiple masters/layouts/themes preserved | Macro `.pptm`, encrypted, legacy `.ppt`, WPS-only constructs may need conversion; untested unusual extensions remain |
| New slide content | Text placeholders, rich paragraphs, pictures/grids, callouts/shapes/rules, native tables, notes, auto footer/number | No new native charts/SmartArt/animations from raw data; embed a real source figure or use table. Existing template master decorations retained. |
| Fonts | Theme inheritance; explicit sizes/colors/fonts; availability probe; PDF font name report | Does not embed fonts or rewrite master/theme. Renderer substitution possible; verify PNG glyphs. |
| Layouts | Existing target layouts; missing layout/placeholder fallback with warnings | Does not fabricate a new master/layout. Complex grouped/alternate layout shapes not edited individually. |
| Images | Raster PNG/JPEG/GIF/BMP with aspect-safe contain/cover crop | Vector PDF/SVG/EMF must be rendered/converted first. Missing/corrupt image becomes visible placeholder + error; no fake data. |
| Overflow | Heuristic estimate + visual review loop | Not exact shaping metrics; auto-fit may behave differently per renderer. Always inspect PNG. |
| Render | LibreOffice/PowerPoint COM + rasterizers detection | No Office renderer/rasterizer in environment → use harness tools; otherwise partial with logs, never fabricated export. Linux path not exercised in authoring sandbox. |

## 8. Resource inventory and reproducibility

The package contains only UTF-8 text/code:

- `SKILL.md`, `SUBMISSION.md`, `README.md`, `README.zh-CN.md`, optional `GITHUB_URL.txt`;
- `references/deck-spec.md`, `references/workflow-and-qa.md`, `references/ooxml-contract.md`, `references/validation.md`;
- `validation/README.md`, `validation/selftest_report.json`, `validation/gate_results.json` (author-local synthetic self-test evidence, no official case data);
- `scripts/pptkit.py`, `pptkit_core.py`, `pptkit_audit.py`, `pptkit_build.py`, `pptkit_lint.py`, `pptkit_ingest.py`, `pptkit_imageops.py`, `pptkit_scaffold.py`, `pptkit_selftest.py`, `pptkit_render.py`, `pptkit_verify.py`, `pptkit_finalize.py`, `notes_master_fallback.xml.txt`, `render_com_pdf.ps1.txt`;
- `examples/example_case.json`, `examples/example_deck_spec.json`, `examples/example_output_notes.md` (clearly synthetic interface examples, not answers).

No binary, symlink, credentials, or generated official artifacts are in the Skill submission package. Runtime outputs remain under `/app/output`.
