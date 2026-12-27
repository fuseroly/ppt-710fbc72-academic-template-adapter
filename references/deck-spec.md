# Deck spec reference (`slide-evidence-adapter/deck-spec-v1`)

The deck spec is authored by the executing agent **after** reading the actual case inputs and auditing the template. It is JSON (UTF-8). It deliberately separates evidence/narrative metadata from slide rendering, so the same authored content can be rebuilt, linted, mapped to sources, and rendered deterministically.

## 1. Top-level object

| Field | Type | Purpose |
|---|---|---|
| `schema` | string | `"slide-evidence-adapter/deck-spec-v1"` |
| `title` | string | Talk title for reports |
| `language` | string | Default run language, e.g. `en-US`, `zh-CN` |
| `expected_slide_count` | int | Linter fails if built slide count differs |
| `duration_minutes` **or** `expected_duration_seconds` | number | Linter compares with sum of slide `time_seconds` (2% tolerance) |
| `slide_numbers` | bool | Auto-populate template `sldNum` placeholders where present (default true) |
| `cover_slide_number` | bool | Keep slide number on cover layouts (default false) |
| `footer` | string | Auto-populate template `ftr` placeholders (default none) |
| `footer_size_pt`, `slide_number_size_pt` | number | Explicit sizes for auto footer/number, defaults 10/11 pt |
| `footer_color`, `slide_number_color` | string | Hex or theme alias (`dk1`, `dk2`, `tx2`, …); default `tx2` |
| `uncertainty` | string[] | Global honest limitations/uncertainties |
| `result_extras` | object | Any additional top-level fields required by the case's `output_contract`; finalizer merges them into `result.json` |
| `reproduce_commands` | string[] | Optional exact commands included in `change_log.md` |
| `slides` | object[] | Non-empty ordered list (see below) |

Do not include credentials, tokens, or private environment values in the spec or any output.

## 2. Slide object

| Field | Type | Purpose |
|---|---|---|
| `layout` | string/int | **Exact layout name** from `template.audit.md` (or numeric index). Alias names like `cover` only as last resort; fallbacks are warned. |
| `role` | string | Narrative function: `cover`, `question`, `methods`, `result_figure`, `supporting_evidence`, `limitations`, `conclusion`, etc. Used by fallback and reports. |
| `time_seconds` | number | Allocated speaking time; positive, sums to target |
| `claim` | string | One-sentence takeaway. Defaults to actual title if omitted, but an explicit claim is strongly recommended. |
| `title` | string/object | Shorthand for the layout's title placeholder (`title`/`ctrTitle`). Object may carry `paragraphs`, `size`, `color`, `align`, … |
| `subtitle` | string/object/list | Shorthand for `subTitle` placeholder |
| `body` | string/object/list | Shorthand for the first body/obj placeholder |
| `fill` | object | Preferred explicit map: placeholder **key** → value (see §3) |
| `shapes` | object[] | Explicit pictures/callouts/tables/text boxes (see §4) |
| `notes` | string/list | Speaker notes written into a real notesSlide. Lint fails if empty. |
| `source_refs` | object[] | Page evidence list (see §5). Required for every slide unless `allow_no_source: true` is deliberately justified. |
| `uncertainty` | string[] | Per-slide caveats; copied to result/evidence map |
| `edit_actions` | string[] | Optional human-readable change record for this page; reported in change log/result |
| `slide_number` | bool | Per-slide override for auto number field |
| `footer` | string/false | Per-slide footer override or false to suppress |
| `language` | string | Per-slide run language override |
| `fallback_box` | object | Optional safe box (`x`,`y`,`w`,`h` inches) for unresolved fill keys |
| `fallback_boxes` | object | Optional `{title,subtitle,body: box}` overrides when shorthand target placeholder is absent |
| `allow_no_source` | bool | Only for explicit non-claim pages if the case permits; otherwise leave unset |

### Placeholder keys

Read them directly from `template.audit.json` → `layouts[i].placeholders[j].key`.

- A title placeholder without `idx` gets key `title` or `ctrTitle`.
- Numbered content placeholders get keys such as `1`, `2`.
- `_find_ph` also accepts `idx:1`, `type:title`, a placeholder type string, or a case-insensitive name. Prefer the audited key.
- Filling an existing placeholder creates a native text shape with `<p:ph>` and **no explicit xfrm**, so position/size/typography inheritance remains verifiable. Geometry resolves through layout then master.
- Auto footer/slide-number shapes use the template placeholders and real `<a:fld type="slidenum">`; footer/date placeholders are never filled with fabricated dates.

## 3. `fill` values

### 3.1 Text

Any of:

- string → one paragraph per newline;
- list of strings/paragraph objects;
- object `{"paragraphs": [...], "size": 20, "color": "dk1", "bold": false, ...}`.

Paragraph object fields:

| Field | Type | Notes |
|---|---|---|
| `text` | string | Plain text; `\n` becomes a line break within the paragraph |
| `runs` | object[] | Optional rich inline runs `[{"text":"0.27","bold":true,"color":"accent1"}, ...]`; each can carry formatting fields |
| `level` | int 0-8 | Indentation level; defaults inherited. Use sparingly; master body styles define per-level sizes. |
| `size` (alias `size_pt`, `font_size`) | number | Points, e.g. 30 title, 20 body, 11 caption |
| `color` (alias `font_color`) | string | 6-digit hex with/without `#`, or theme alias `dk1`, `dk2`, `accent1`, etc. |
| `bold`, `italic`, `underline` | bool/string | Override inherited style only when specified |
| `font`, `ea_font`, `cs_font` | string | Prefer omitting so theme fonts inherit. `+mj-lt`/`+mn-lt` theme references are valid. |
| `align` (alias `alignment`) | string | `left/l/center/ctr/right/r/justify/distribute` |
| `bullet` | string/bool | Omitted = inherit template bullet for placeholders; `false`/`"none"` = no bullet; `"•"`, `"–"` etc. = explicit char. Custom free shapes default no bullet. |
| `space_before_pt`, `space_after_pt` | number | Paragraph spacing |
| `line_spacing_percent` (or `line_spacing`) | number | e.g. 100 or 0.95 factor; renders `a:spcPct` |
| `lang` | string | Optional BCP-47 language override |

Formatting on a fill-level object (`size`,`color`,`bold`, …) is inherited by runs unless overridden in a paragraph/run. For deterministic rendering the builder sets explicit run size/color when supplied; geometry still comes from the layout placeholder.

### 3.2 Picture in a picture placeholder

```json
{
  "pictures": [{
    "source": "../input/assets/fig1.png",
    "fit": "contain",
    "alt": "Figure 1. Response curves from the supplied paper.",
    "figure_label": "Figure 1",
    "figure_ref": {"source": "paper.pdf", "locator": "p. 4, Fig. 1", "caption": "Response curves"}
  }]
}
```

Only the first picture fits a single placeholder; extras are warned. Effective placeholder geometry is the container. PNG/JPEG/GIF/BMP raster bytes are detected by signature. SVG/PDF/EMF must first be rendered/converted to PNG/JPEG with a real tool.

**Source-asset preparation commands.** `pptkit pdf-pages --pdf PAPER.pdf --out WORK/pages --dpi 150` rasterizes the real paper into `page-01.png`, … using installed PyMuPDF/pypdfium2/poppler/mutool/Ghostscript (or use the harness pdf-render-tool). `pptkit assets --pptx DRAFT.pptx --out WORK/assets/draft` exports embedded media unchanged with `assets_index.json` provenance (source media part, hash, dimensions, slides/shapes using it). `pptkit crop-image --input page-05.png --out figure.png --box x0,y0,x1,y1 [--trim-white] [--pad PIXELS]` crops a rendered paper page to a clean PNG; normalized page fractions are default, `--pixels` uses source pixels, and an optional `--manifest` records exact crop geometry/hashes. The crop command is stdlib-only for non-interlaced 8/16-bit PNG and falls back to Pillow for JPEG/exotic PNG when available. Always inspect the result for unclipped axes/labels/legend, and cite the original source locator in `figure_ref`.

### 3.3 Table in a table placeholder

If the layout placeholder type is `tbl`, `{"table": {...}}` inserts a native `<p:graphicFrame><a:tbl>`. For a non-table placeholder the builder warns and places an explicit native table in the inherited box without pretending it filled the placeholder. Table schema is in §4.3.

## 4. Explicit `shapes`

All explicit geometry (`x`,`y`,`w`,`h`) is **inches from slide top-left**. Get slide dimensions and content boxes from the audit. Use explicit shapes for images/callouts/captions that have no matching placeholder.

### 4.1 Text box / callout / rule

```json
{
  "type": "callout",
  "name": "Key result",
  "x": 6.6, "y": 1.55, "w": 2.95, "h": 2.1,
  "fill": "accent1", "color": "FFFFFF",
  "size": 16, "valign": "middle",
  "paragraphs": [
    {"text": "0.41 → 0.68", "size": 26, "bold": true, "color": "FFFFFF", "align": "center", "space_after_pt": 4},
    {"text": "synthetic arbitrary units", "size": 12, "color": "E0F2FE", "align": "center"}
  ]
}
```

- `type`: `"textbox"`, `"text"`, `"callout"`, `"shape"`, `"rule"`/`"divider"`/`"line"` (a thin editable filled rectangle).
- `shape_type`/`geometry`: `rect`, `roundRect`, `ellipse`, etc.; callouts default `roundRect`.
- `fill`/`fill_color`/`background`: hex/theme alias; omitted textboxes are unfilled. `fill_alpha` 0-1 optional.
- `line`/`border_color`: hex/theme alias; `line_width_pt`, `dashed` optional. Omitted line means no outline.
- `margin_in` (default 0.03 textbox / 0.08 callout), `margin_y_in`, `valign` (`top/middle/bottom`).
- `name`, `alt`/`description`: recorded in shape properties/reports.
- Paragraph fields same as §3.1. On filled callouts set both `"color"` at shape level and each paragraph/run color so contrast checking and rendering are unambiguous.
- `autofit`: optional `"norm"` may add `<a:normAutofit/>`, but linter estimates pre-shrink readability; do not rely on it to rescue dense text.

### 4.2 Picture

```json
{
  "type": "picture",
  "name": "Figure 2 panel A",
  "source": "../input/assets/fig2.png",
  "x": 0.55, "y": 1.45, "w": 6.1, "h": 3.3,
  "fit": "contain",
  "halign": "center", "valign": "center",
  "figure_label": "Figure 2",
  "alt": "Descriptive alt text from the actual figure.",
  "figure_ref": {"source": "paper.pdf", "locator": "p. 6, Fig. 2A", "caption": "..."},
  "border_color": "BFC7D5", "border_width_pt": 0.75
}
```

| Field | Behavior |
|---|---|
| `source`/`path`/`file` | Resolved absolute, or relative to spec dir then each `--asset-dir`, then cwd |
| `fit: "contain"` | Engine computes actual display box centered/aligned inside the requested container, preserving image aspect; whole figure remains visible |
| `fit: "cover"` | Display box fills container; engine computes `<a:srcRect>` crop fractions on the long dimension, preserving visible aspect; use only when non-essential borders can be cropped |
| `fit: "stretch"` or unknown | Rejected/coerced to `contain`, warning `image_fit_fallback`; never distorts |
| `halign`, `valign` | `left/start`, `center`, `right/end` (horizontal); `top/start`, `center`, `bottom/end` (vertical) |
| `figure_label`/`label` | Used for shape naming, manifest figure record |
| `alt` | `descr` attribute; should describe actual content/trend and cite figure when applicable |
| `figure_ref` | `{source, locator, caption}` carried into build manifest/evidence map/result |
| Missing/invalid bytes | No exception/crash: logs error, leaves a visible red-dashed “Figure unavailable” editable text box, and lint fails until resolved or honestly left partial |

Picture grid:

```json
{
  "type": "pictures",
  "x": 0.55, "y": 1.4, "w": 8.9, "h": 2.7,
  "columns": 2, "gap_in": 0.18, "fit": "contain",
  "images": [
    {"source": "...", "figure_ref": {...}, "alt": "..."},
    {"source": "...", "figure_ref": {...}, "alt": "..."}
  ]
}
```

Each gets an equal cell; rows computed from count. Per-item keys override top-level fit/alt/figure_ref. A failed cell is replaced with a visible unavailable placeholder and lint error.

### 4.3 Native editable table

```json
{
  "type": "table",
  "name": "Reported metrics",
  "x": 0.55, "y": 4.25, "w": 8.9, "h": 1.6,
  "headers": ["Endpoint", "Reported value", "Source"],
  "rows": [
    ["Primary endpoint", "0.68 AU", "Table 2, p. 7"],
    ["Responder count", "12/48", "Results §3.2"]
  ],
  "col_widths_in": [4.2, 2.0, 2.7],
  "font_size": 14, "header_font_size": 14,
  "header_fill": "accent1", "header_color": "FFFFFF",
  "body_fill": "FFFFFF", "alt_fill": "F2F6FA", "body_color": "dk1",
  "border_color": "D0D7DE", "band_rows": true,
  "alt": "Editable table of values reported in the paper."
}
```

- `headers` optional; if present it becomes the header row (`firstRow=1`). `rows` is a list of rows; cells may be strings/numbers or `{"text": "...", "bold": true, "color": "…", "fill": "…", "align": "…"}`.
- `col_widths_in` and optional `row_heights_in` are normalized to fit exactly `w`/`h`. Otherwise equal columns/rows.
- All data must come from the source material; table numbers need source refs on the slide/figure row. Native text is editable, not a screenshot.
- The linter estimates every cell; if content overflows, increase row height/reduce columns or shorten faithfully, don't shrink below 10-12 pt.

## 5. Evidence objects

`source_refs` item:

| Field | Required | Meaning |
|---|---|---|
| `source` | yes | Relative path/name of actual input source, e.g. `paper.pdf`, `supplement.xlsx` |
| `locator` | yes | Specific locator: page (state whether PDF index or printed page), figure/table number, section/heading, slide number of draft, or data sheet/row |
| `quote` | recommended | Exact short quote or reported value backing a direct claim; do not paraphrase inside `quote` |
| `value` | optional | Structured exact value/unit for numerical claims |
| `basis` | recommended | `direct`, `synthesis`, `visual_asset`, etc. `synthesis` must include the underlying direct refs as separate items |

Picture `figure_ref` uses `{source, locator, caption?}` and is copied to `evidence_map` as a `figure_or_table_visual` row. Every non-exempt slide needs at least one `source_refs` or lint fails `missing_source_refs`. Cover may cite the title page; conclusion must cite the results/limitations it synthesizes. If a claim cannot be located, write uncertainty and consider omitting it rather than fabricating support.

## 6. Output contract extras

The finalizer preserves `case.json`'s `output_contract` verbatim at `result.json.output_contract`, copies missing top-level literal fields from it, and reports heuristic `contract_check`. It cannot guess arbitrary nested schema. Before finalizing:

1. Read actual `case.json`/`task.md` to find required files and `result.json` fields.
2. Create required files under `/app/output/` (naming deck/pdf/previews accordingly).
3. Put extra required result fields in `spec.result_extras`; finalizer merges them at result top level.
4. Inspect `result.json.contract_check.missing_declared_fields/files`; resolve any missing item and rerun finalize.

## 7. Path resolution

- `--template`, `--spec`, `--out`, `--manifest`: OS paths; create output directories.
- Picture `source`: if absolute, used directly; otherwise tried relative to the spec file directory, then each `--asset-dir` (can repeat), then current working directory. In the runtime recommended call pass `--asset-dir /app/work --asset-dir /input`.
- Runtime should use portable relative references in reports where possible; build manifest stores absolute template path for local reproducibility while `result.json` records basenames and SHA-256.
