# Template, layout and render guide

## 1. Read the real template first

```bash
python pptforge.py inspect-deck /input/template.pptx --out /app/work/template.json --with-shapes
```

The JSON reports:

- slide size in EMU and inches;
- each master's title/body base sizes;
- every layout: index, name, placeholder idx/type/name and geometry;
- every existing slide: layout, title, pictures/tables/charts, notes, text, and (with `--with-shapes`) shape ids for targeted edits;
- theme fonts/colours and a local font-availability check.

Placeholder types printed by the tool include `TITLE`, `CENTER_TITLE`, `SUBTITLE`, `BODY`, `OBJECT`, `PICTURE`, `CHART`, `TABLE`, `DATE`, `FOOTER`, `SLIDE_NUMBER` and `HEADER`.

## 2. How the builder chooses a layout

1. If the slide has `layout` and it resolves by exact/normalized name or 0-based index, that layout is used.
2. Otherwise the builder scores layouts on: title/subtitle presence, number of content placeholders, whether a picture placeholder exists, and names such as Title Slide, Section Header, Title and Content, Two Content, Picture with Caption.
3. A record of requested-vs-used layout fallbacks is written to `build_report.json`.

For fidelity, prefer the template's own layout for a page type (e.g. a section divider, a two-column result, a picture-with-caption page). If you omit `layout`, inspect the chosen layout in the render and adjust the content/plan if the fallback is wrong.

## 3. What the builder preserves and what it changes

**Preserved in build mode**

- the template's masters, layouts, theme fonts/colours, background and footer styling;
- placeholder/theme text properties; the builder sets font sizes only when fitting requires it;
- the template's title/body hierarchy; text is placed in placeholders whenever possible.

**Changed/added**

- template sample slides are removed before new slides are created;
- unused placeholders are removed so no “Click to add ...” prompt remains;
- a small source footer text box is added when source evidence exists (unless `show_source_footer: false`);
- captions/alt text are added for figures/tables/charts;
- native table/chart data and the data files are stored under `assets/data/`.

**Preserved in edit mode**

- every page you do not list (or `keep` in operations mode); its layout, shapes, images, notes and footers;
- layout and master of edited pages; only the fields you provide are replaced;
- the starting deck theme; `diff_from_base.json` checks `theme_preserved`.

`replace` and `new` use a layout from the starting deck (so its theme is retained), but the page's old custom content is not preserved.

## 4. Text fitting and overflow

The builder estimates text height from character width, font size, line wrap and box margins, then reduces the font size conservatively. It records every fit attempt in `build_report.json` under `fit_records`. `audit` reports frames whose estimated height exceeds the frame.

If `audit` reports overflow, **shorten/restructure the plan text** and rebuild. Do not edit the PPTX by hand. Keep titles to a few words, bullets short, and notes in speaker notes rather than on the slide.

## 5. Fonts

- Theme fonts are read from `ppt/theme/theme*.xml`; explicit run fonts are collected from slides.
- `pptforge.py fonts <deck>` reports used, available and missing families. `audit` calls the same check.
- On Linux, availability uses `fc-list`; on Windows, the font registry. If no font list is available the audit says availability is unknown.
- If a template font is missing, the renderer will substitute it. Record the substitution in `limitations`/`uncertainties` or choose an available equivalent and record the change. Do not silently claim the original font was preserved.
- The builder does not embed fonts. If the case requires embedded fonts, export with Office/LibreOffice after building and record that step.

## 6. Rendering

`render` tries:

1. an explicitly supplied `--existing-pdf` and/or `--existing-png-dir`;
2. LibreOffice (`soffice`/`libreoffice`) headless PDF conversion;
3. Windows PowerPoint COM (PDF via SaveAs, PNG via Export).

Then it converts the PDF to PNG with PyMuPDF, `pdftoppm`, or `mutool`. A `contact_sheet.png` and `preview.html` are generated when Pillow is available. `render_manifest.json` records the renderer, commands, page count, whether PDF pages equal slides, PNG files and PDF fonts.

If your Harness exposes `office-renderer`/`pdf-render-tool`, produce real PDF/PNG with that tool and pass them in:

```bash
python pptforge.py render deck.pptx --existing-pdf /tmp/out/deck.pdf --existing-png-dir /tmp/out/png
```

The render is the source of truth for “does it open/display”. A failed render must be reported as `partial`/`failed`, not hidden.

## 7. Edit locality checklist

- `inspect-deck --with-shapes` the starting deck; note `base_index`, layout names and shape ids.
- Use `keep` for pages you do not need to touch.
- Use `edit` with only `title`, `bullets`, `notes`, `visual`, `table`, `chart`, `footer` or evidence fields you intend to change.
- Prefer editing an existing body placeholder to adding a new text box. `body_shape_id`/`title_shape_id` can target a specific shape when the automatic choice is wrong.
- If you change a page's source but keep its old source footer, update `footer` or rebuild the footer; the builder only adds a source footer to pages it creates. For edit pages, include the new `source` and set `footer` explicitly if the on-slide footer must change.
- After editing, inspect `diff_from_base.json`: confirm only the intended pages are `modified`, and that `theme_preserved` is true.
- Never claim an unchanged page was re-checked against the paper if it was not. Add evidence mapping for kept pages in the plan.

## 8. Files the evaluator can inspect

- `deck.pptx` — editable source;
- `deck.pdf` and `preview/png/slide_XX.png` — real export/preview;
- `plan.json` — the exact declarative rules used;
- `evidence_map.json` — per-slide claims, quotes, source locators, figure/table/data links;
- `render_manifest.json`, `audit_report.json`, `build_report.json`, `version.json`, `diff_from_base.*`, `versions/`, `diffs/` — run and version evidence;
- `assets/` — embedded images and exact table/chart data;
- `sources/` — input snapshots when `publish` copies them;
- `result.json`, `contract_check.json`, `output_manifest.json` — contract-facing result and checks.
