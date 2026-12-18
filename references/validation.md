# Local validation record (synthetic regression only)

> **Not an official score or benchmark.** The Playground CLI download contained no fixed original cases, datasets, starter templates, or `environment/resources.yaml`; only `task.md`, `challenge.json`, and an empty `config.json` were available. Everything below was produced from explicitly synthetic fixtures on the authoring Windows machine to test the Skill implementation. It does not claim results on hidden cases or future score. The platform's three-case comparison is authoritative.

Date: 2026-12-19 (Asia/Shanghai) · authoring Python 3.12.14 for the full render runs, plus independent Python 3.15.2 stdlib-only build/lint check.

## 1. End-to-end synthetic case A — themed 4:3 template, notes-master fallback

**Fixture.** A synthetic 10×7.5 in editable template built from stock PowerPoint layouts with customized theme accents/fonts; a synthetic 3-slide old draft; synthetic `paper.md` + `companion.docx`; synthetic figure PNGs (wide, tall, portrait, wide/small) and deliberately invalid image. Labels explicitly say synthetic/not official. The spec authored **from those synthetic facts** has 5 slides / 4 minutes / 240 s allocated:

`cover → question_and_approach → result_figure (wide figure + callout) → supporting_evidence (2-image grid + native table) → limitations_and_takeaway`.

The template had no notes master; the validated fallback notes-master path was exercised.

### Result (`status = completed`, synthetic case id `synthetic-e2e-001`)

| Check | Measured result |
|---|---|
| Slide count / timing | 5 slides; timing sum 240.0 s vs target 240.0 s |
| Editable native objects | 20 non-empty text shapes, 1 native table, 3 embedded pictures; **17 inherited placeholder shapes**, 0 explicit-xfrm placeholders |
| Speaker notes | 5/5 slides non-empty, real notesSlide parts |
| Source mapping | 6 text/data `source_refs` + 3 figure refs = **9 evidence rows**; all mapped, no unsupported row |
| Template preservation | **25/25** original master/layout/theme parts byte-identical (`all_master_layout_theme_parts_byte_preserved=true`) |
| Picture geometry | All 3 placed visibly proportional; audit relative aspect error 0.0 for each |
| Lint | 0 errors; 2 warnings: local registry/fontconfig probe did not list theme `Aptos`; rendered PDF actually embedded Aptos/ArialMT and inspected pages showed no missing glyphs. This is why font warnings are portability flags and visual/PDF verification is required. |
| PDF render | Microsoft PowerPoint 16.0 COM (Windows) exported actual PDF, 5/5 pages, page/slide aspect match, normalized title text hit **5/5** pages. |
| PNG previews | pypdfium2 rasterized actual PDF to **5/5** slides at 120 dpi, 1200×900; nonblank heuristics pass; all five PNGs visually inspected during authoring. |
| Final verification status | `verified_pptx_pdf_png` |
| Repeatability | Two consecutive builds in Python 3.12 produced identical PPTX SHA-256 `6e9989d8890f69652a614af34384cb4c6788a70ace4d1cb094d42ffdb25a4904`. |

Inspected render examples included the cover, bullet page, wide-figure + rounded theme-colored callout page, two-image grid + editable table page, and limitation/takeaway page. After shortening the footer and giving auto footer/slide-number explicit small sizes, the footer stayed on one line and all five pages rendered cleanly.

## 2. End-to-end synthetic case B — native PowerPoint 16:9 Chinese template

**Fixture.** A real template created and saved by Microsoft PowerPoint 16 (`720×405 pt` = 10×5.625 in, 16:9, 11 Chinese-named layouts, DengXian theme fonts). Synthetic Chinese spec with 3 slides / target 100 s: cover, Chinese bullet page, contained figure + theme-colored Chinese callout. This checks non-English layout names, East Asian script font reporting, CJK wrapping, and widescreen geometry—not just the default library template.

### Result (`status = completed`, synthetic case id `synthetic-widescreen-zh-001`)

| Check | Measured result |
|---|---|
| Output | 3 slides, 3/3 notes, 10 inherited placeholders, 1 proportional picture, 0 explicit placeholder geometry |
| Template preservation | **25/25** native master/layout/theme parts byte-identical |
| Lint | **0 errors, 0 warnings** in `zh-CN` language mode |
| Evidence | 3 text/data refs + 1 figure ref = 4 mapped rows |
| PDF render | PowerPoint 16.0 COM, **3/3 pages**, aspect matches 16:9, normalized Chinese title text hits **3/3** |
| PDF fonts embedded | `DengXian`, `DengXian-Bold`, `DengXian-Light`, `ArialMT` (theme faces present; no tofu/missing boxes observed in PNG) |
| PNG previews | pypdfium2, **3/3**, 120 dpi, **1200×675** each |
| Visual review | All three PNGs inspected; Chinese glyphs, title/body inheritance, contained figure, callout contrast, footer/page number rendered cleanly. The first draft had an awkward single-character wrap in the narrow callout; visual review caught it, the spec wording was shortened, rebuilt, re-rendered and reviewed. This demonstrates the lint→render→human-like inspection loop rather than treating heuristic lint as sufficient. |
| Final verification | `verified_pptx_pdf_png` |

## 3. Pure-stdlib check (no document/PDF libraries)

Using system Python **3.15.2** in an environment where `pptx`, `lxml`, `pypdf`, `fitz`, and `pypdfium2` were all absent, `pptkit build` produced a valid 5-slide editable deck and `pptkit lint` returned PASS with 0 errors on the synthetic case A spec. The 62 ZIP member payloads and CRCs were identical to the Python 3.12 build; only compressed bytes differed because of runtime zlib compression. This confirms the core authoring path (audit/build/lint/ingest/finalize) does not require `python-pptx`, `lxml`, pip, or PDF packages; renderer/rasterizer/PDF inspection are optional tool-dependent steps with honest degradation.

## 4. Negative-path regression

A separate deliberately flawed synthetic spec/template run verified that failures are visible and not disguised as success:

- missing requested layout → warning `layout_fallback` and fallback to a real available layout;
- missing placeholder key → warning `placeholder_missing` plus explicit safe fallback box;
- missing image and invalid/corrupt “PNG” → errors `image_not_found` / `image_format_unsupported`, red-dashed visible `Figure unavailable` shapes inserted, linter fails with `image_placeholder_inserted`;
- missing title, estimated title/text overflow → explicit lint errors;
- `fit:"stretch"` → warning `image_fit_fallback`, coerced to proportional `contain`;
- wide JPEG requested as `cover` → 25% crop each side computed by `srcRect`, audited visible aspect error 0.0;
- template originally containing old slides and notes → old slides removed and replaced on preserved layouts/notes master; 28/28 protected template parts retained after cleanup.

The negative fixture intentionally produced 7 lint errors and multiple warnings; it is a test of detection, not a deliverable. Existing-template re-open/export was also exercised by PowerPoint COM on decks with the validated notes-master fallback and retained native master.

## 5. Local control: naive scripted baseline vs guided Skill on the same synthetic brief

To avoid an unsupported anecdote, a small **naive** baseline was generated with an unrelated stock `python-pptx` default presentation: same synthetic Chinese titles/body text, text placed on default layouts, no notes/source refs, and the wide figure forced to 4.8×3.0 in (aspect 1.6 instead of 2.222). This is a scripted lower-bound baseline, **not** the platform's base Agent and not an official paired evaluation. Both baseline and guided outputs were opened/exported by the same PowerPoint COM environment; baseline was also rasterized/visually inspected.

| Observable | Naive scripted baseline | Guided Skill on native target | Direction |
|---|---:|---:|---|
| Target native template parts preserved (of 25) | **0/25** byte-equal; stock theme `Calibri`/different accents | **25/25** byte-equal; native DengXian theme retained | Guided uses actual target |
| Slide format | Stock **4:3** (10×7.5 in) | Native **16:9** (10×5.625 in) | Guided follows template |
| Talk-language layout names used | Generic stock English layouts, not target native names | Actual `标题幻灯片` / `标题和内容` / `仅标题` | Guided resolves real template |
| Speaker notes | **0/3** | **3/3** | Guided supplies notes |
| Source/evidence rows | 0 | **4 mapped** (3 text/data + 1 figure) | Guided preserves provenance |
| Distorted pictures | **1/1** flagged (`distorted_picture_slides=[3]`) | **0/1**, relative error 0.0 | Guided forbids stretch |
| Native theme-color callout/number consistency | Absent; long title/subtitle wrapped awkwardly in inspected render | Theme accent card, consistent footer/number, contained figure; inspected render clean | Quality improvement observed locally |
| Lint result | Not a guided deliverable; audit shows missing notes + distortion | **0 errors, 0 warnings**; render `verified_pptx_pdf_png` | Not a score |

**Efficiency claim boundary.** No timed human-subject study was performed, so this package does not claim an unsupported percentage reduction in labor hours. The reproducible automation replaces manual XML/relationship edits and repeat page-by-page checks with deterministic tool calls; on the authoring machine the 5-slide synthetic render+raster stage took 8.646 s and one authored spec regenerated deck/build manifest/hash records. The negative regression automatically surfaced missing assets/layout/placeholder/overflow errors before delivery. Broader efficiency/value remains to be judged by the platform's controlled three-case comparison.

## 6. What remains unverified locally / honest limits

- **Official cases and score:** not accessible in the downloaded bundle; no official score is claimed. Actual `case.json` schema/filenames may vary; the executing agent must follow its contract and use `result_extras`/specified paths as documented.
- **Linux LibreOffice path:** authoring host was Windows with Microsoft PowerPoint 16 COM; the LibreOffice discovery/headless conversion branch was not run here. It is implemented with standard CLI flags, isolated profile, timeout/log capture, and `render` cleanly falls back/report partial if no backend succeeds. Harness `office-renderer`/`pdf-render-tool` should be used if system LibreOffice differs.
- **PDF title matching:** normalized extracted title text hit 5/5 and 3/3 for these generated decks; this is a consistency signal, not a general OCR/visual-equivalence proof. Outlined/glyph-missing/font-substituted text must be visually inspected.
- **Heuristic lint:** overflow/overlap/contrast are deterministic approximations; visual review caught the awkward CJK wrap in the first synthetic draft, not the estimator alone. No automated check replaces scientific fact-checking against actual inputs.
- **Fonts:** no font embedding. Aptos registry warning on synthetic case A contrasted with embedded Aptos/ArialMT in PDF and clean render; font substitution behavior can vary by machine/renderer.
- **Scripts outside the published Skill package:** synthetic fixture generators, old draft, baseline PPTX, temporary renders, and large logs are development evidence only and are not bundled as Skill resources or official answers.
