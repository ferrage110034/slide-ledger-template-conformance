# SlideLedger `deck_plan.json` reference

`plan.json` is the only editable input to `build`; the script generates the PPTX. Paths are resolved relative to the plan directory, then `--input-dir`, then the current working directory. Use `--template`/`--base` on the command line to override plan paths.

## Top-level fields

| field | required | meaning |
|---|---|---|
| `schema_version` | recommended | use `slide-plan/1.0` |
| `case_id` | required | copied verbatim from `/input/case.json` |
| `mode` | recommended | `build` (new deck) or `edit` (starting deck). If omitted, `edit` when `base_deck`/`operations` exist, otherwise `build`. |
| `title`, `author` | optional | deck metadata and title-slide defaults |
| `paper` | recommended | paper PDF/TXT/DOCX/MD used by the case |
| `paper_json` | recommended | path to the output of `pptforge.py paper extract`; build also looks for `paper.json` next to the plan and input |
| `template` | build | template `.pptx`/`.potx`; must be the case template when one is supplied |
| `base_deck` | edit | starting `.pptx` |
| `input` | optional | `{paper, template, starting_deck, paper_json}` alias |
| `constraints` | recommended | audience, duration/talk time, slide count, language, footer/number settings, allowed numbers |
| `slides` | build / edit final-order | final deck in order (build) or final-order specification (edit) |
| `operations` | edit | explicit keep/edit/delete/new/move/replace operations |
| `keep_unlisted` | edit | operations mode defaults `true`; final-order mode defaults `false` |
| `version` | optional | `{label, note}`; CLI `--label`/`--note` overrides |
| `uncertainties`, `limitations`, `changes` | optional | list of strings copied into the result |
| `allowed_numbers`, `numeric_exceptions`, `derived_numbers` | optional | numbers that are legitimately derived (with rationale in the text) |

`constraints` examples:

```json
{
  "audience": "lab meeting",
  "duration_min": 10,
  "slide_count": 10,
  "language": "en",
  "show_source_footer": true,
  "show_slide_number": false,
  "allowed_numbers": ["5.2 percentage points (91.4 - 86.2)"]
}
```

`slide_count` may be an integer, a string like `"8-10"`, or an object `{"min":8,"max":10}`. A hard count from `case.json` should be respected.

## Slide fields

| field | meaning |
|---|---|
| `id` / `slide_id` | stable page id used in evidence/version records |
| `role` | title, background, methods, results, limitations, conclusion, references, section, thank_you, custom; used for narrative/layout heuristics |
| `layout` | exact layout name from `inspect-deck`, or 0-based layout index. Omit to auto-select. |
| `title` | page title; write a claim, not a generic section label |
| `subtitle` | subtitle/kicker; on title/section slides uses the template subtitle/body placeholder when present |
| `bullets` | list of strings or `{text, level, bold, italic, color, no_bullet}` |
| `notes` / `speaker_notes` | talk track; required for content/result/method slides by the audit |
| `source` / `sources` | source object(s) for the page; see below |
| `claims` | list of `{claim, source}`; preferred over one page-level `source` when claims differ |
| `evidence` | `{claims:[...]}` or source object(s); merged with `claims` |
| `visual` | an image/figure block; see below |
| `table` | a native editable table block |
| `chart` | a native editable chart block |
| `left`, `right` | two content columns; each is a block with `title`, `bullets`, `visual`/`table`/`chart`, `caption`, `source` |
| `footer` | custom footer text; overrides generated source footer |
| `show_source_footer`, `show_slide_number` | per-slide overrides |
| `visual_caption` | caption when using top-level visual/table/chart |
| `content_top_in`, `content_bottom_in` | optional content-area overrides (inches) |
| `allowed_numbers`, `numeric_exceptions`, `derived_numbers` | per-slide numeric-trace exceptions |

Source object fields (all optional except a locator/quote when you have one):

```json
{
  "type": "text | figure | table | equation | data",
  "page": 4,
  "section": "Results",
  "label": "Fig. 2",
  "quote": "Exact source text",
  "locator": "p. 4, Fig. 2"
}
```

`quote` is verified against the extracted paper text by `audit`. Use the exact original text (whitespace differences are normalized); do not put a paraphrase in `quote`. If the page is a scanned image or the text extractor is unreliable, mark the uncertainty in `notes`/`limitations`.

## Visual / image

```json
{
  "type": "image",
  "path": "fig2.png",
  "caption": "Figure 2: Method overview.",
  "alt": "Diagram of the method",
  "source": {"type": "figure", "page": 4, "label": "Fig. 2", "quote": "Figure 2 shows ..."},
  "name": "Figure 2"
}
```

Or render a page/crop directly from the paper:

```json
{
  "pdf": "paper.pdf",
  "page": 4,
  "bbox": [0.08, 0.18, 0.92, 0.72],
  "caption": "Figure 2: ...",
  "source": {"type": "figure", "page": 4, "label": "Fig. 2"}
}
```

- `bbox` is `[x0,y0,x1,y1]` as fractions of the page; `bbox_points` is the same in PDF points. `crop` crops an existing image; `dpi` controls PDF rendering.
- Images are fitted into the target region, aspect ratio preserved and centered. Missing images are reported; the script never draws a fake replacement chart.
- If the paper figure is a bitmap, use the highest-resolution page PNG/crop available. Vector figures may need a page renderer (PyMuPDF/poppler); if unavailable, use the harness `pdf-render-tool` and pass a PNG path.

## Native table

```json
{
  "columns": ["Group", "n", "Mean", "SD"],
  "rows": [["Baseline", "120", "86.2", "4.1"], ["AdaSample", "120", "91.4", "3.2"]],
  "caption": "Table 1: Sample sizes and mean accuracy.",
  "source": {"type": "table", "page": 5, "label": "Table 1"},
  "col_widths": [1.2, 0.5, 0.8, 0.8],
  "font_size": 14
}
```

`data_path` (CSV/TSV) with `header` is supported instead of inline `rows`. The exact data used is copied to `assets/data/` and included in numeric-trace checks.

## Native chart

```json
{
  "type": "bar",
  "categories": ["Baseline", "AdaSample"],
  "series": [{"name": "Accuracy (%)", "values": [86.2, 91.4]}],
  "title": "Mean accuracy (%)",
  "x_title": "Method",
  "y_title": "Accuracy (%)",
  "legend": false,
  "caption": "Redrawn from Table 1; uncertainty is in the paper text.",
  "source": {"type": "table", "page": 5, "label": "Table 1"},
  "data_labels": false
}
```

Types: `column`, `bar`, `column_stacked`, `bar_stacked`, `line`, `line_smooth`, `pie`, `doughnut`, `area`, `scatter`/`xy`. For scatter use `x` (list) and `series` with `y`/`values`. `data_path` supports `category_column` and `value_columns` (or `series_columns`). Always state units in titles/captions/axis labels; never present a redrawn chart as a new measurement.

## Build vs edit

### Build (new deck)

```json
{"mode":"build", "template":"template.pptx", "slides":[ ... ]}
```

The template's sample slides are removed; masters, layouts, theme, fonts and colours are retained. `slides` is the final order.

### Edit with explicit operations

```json
{
  "mode": "edit",
  "base_deck": "starter.pptx",
  "paper": "paper.pdf",
  "keep_unlisted": true,
  "operations": [
    {"action":"keep", "base_index":1, "source":{"type":"text","page":1,"quote":"..."}},
    {"action":"edit", "base_index":4,
     "title":"Updated claim",
     "bullets":["..."],
     "notes":"Updated talk track ...",
     "source":{"type":"text","page":6,"quote":"..."}},
    {"action":"delete", "base_index":6},
    {"action":"new", "insert_after":4, "layout":"Title and Content",
     "title":"New page", "bullets":["..."], "notes":"...",
     "source":{"type":"text","page":7,"quote":"..."}},
    {"action":"move", "base_index":7, "to_index":6},
    {"action":"replace", "base_index":3, "layout":"Two Content", "...":"..."}
  ]
}
```

- `keep_unlisted: true` defaults in operations mode. Explicitly list every page that needs a source mapping; unlisted pages otherwise show `evidence_status: missing` and the audit will flag them.
- `base_index` is 1-based in the starting deck.
- `edit` only replaces fields you provide; images, other shapes, layout and notes are preserved unless you provide a replacement.
- `new`/`replace` accept the same fields as a build slide. `insert_after`/`insert_before` accept a base index or a plan `id`; `position` is 1-based in the current list. `to_index` is 1-based after removal.
- `replace` discards the old page and uses a new slide on the chosen layout; prefer `edit` when the layout must stay.
- A build of an edit plan writes `diff_from_base.json/md` and checks `theme_preserved`.

### Edit with final order

```json
{
  "mode": "edit",
  "base_deck": "starter.pptx",
  "keep_unlisted": false,
  "slides": [
    {"base_index":1, "action":"keep", "source":{"...":"..."}},
    {"base_index":2, "action":"edit", "title":"..."},
    {"action":"new", "layout":"Title and Content", "title":"...", "notes":"...", "source":{}},
    {"base_index":4, "action":"keep", "source":{}}
  ]
}
```

Omitted old pages are removed unless `keep_unlisted: true`; listed order is final order. Use this mode when you need a specific reorder or many page changes.

## Verification commands

```bash
python pptforge.py plan-check plan.json --input-dir /input
python pptforge.py build plan.json --out /app/work/deck_v1 --case /input/case.json --input-dir /input --label v1
python pptforge.py render /app/work/deck_v1/deck.pptx
python pptforge.py audit /app/work/deck_v1 --case /input/case.json
python pptforge.py diff /app/work/deck_v1/deck.pptx /app/work/deck_v2/deck.pptx --out-json /app/work/diff.json
```

`plan-check` catches missing files, missing titles/notes/evidence, malformed table/chart blocks and path mistakes before spending a model/build step.
