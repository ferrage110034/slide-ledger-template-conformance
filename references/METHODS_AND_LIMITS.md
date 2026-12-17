# Methods, formulas and limits

## 1. Evidence chain

The pipeline keeps five linked layers:

1. **Input snapshot** — source file paths, SHA-256, byte size; `publish` copies paper/template/starting deck and paper extraction into `sources/`.
2. **Extraction** — PDF pages via PyMuPDF → pypdf → PyPDF2 → `pdftotext -layout` → `mutool`; DOCX via python-docx; text/markdown directly. A supplied externally extracted text file (`--text`) is accepted and recorded as the extractor.
3. **Plan** — explicit slide order, roles, claims, source objects, captions, table/chart data, notes; copied to `plan.json`.
4. **Artifacts** — editable PPTX, PDF and page PNGs, evidence map, build/render/audit reports, version records and diffs.
5. **Contract result** — `result.json` with all `output_contract` fields where known, plus source snapshot, uncertainties and limitations.

Every slide claim is expected to have a source object. `audit` checks presence and, when paper text is available, checks each `quote` verbatim after whitespace/ligature normalization. It also checks numbers on the page against cited page text, source labels and the exact table/chart data files.

## 2. Numbers and quotes

- Numeric trace extracts number-like tokens from visible slide text (excluding the source footer), including table cells and chart values/categories. It checks them against cited page text, quoted strings, source labels and data files copied to `assets/data/`.
- A number is considered traceable if its normalized token occurs in that source text. Commas, percent signs and common minus signs are normalized; rounding transformations are **not** accepted silently (e.g. 0.321 → 32.1% is a derived value). Add such derivations to `allowed_numbers` with a rationale in the text, or cite the exact original value.
- `quote` verification is intentionally strict: a verbatim quotation must be found in the extracted paper text (or supplied text). If the extractor loses text, the audit warns; use a better extractor/OCR rather than inventing quotes.
- Numeric/quote checks are warnings, not automatic proof of scientific correctness. A human/agent should still verify units, comparison groups, denominators, and whether a value refers to the same population.

## 3. Layout and typography

- Layouts are chosen from the real template. Explicit names/indexes win; otherwise a structural/name score chooses a layout. The chosen layout and any fallback are recorded.
- Text fitting estimates wrapped line count from a character-width model (CJK ≈ 1 unit, Latin ≈ 0.55 unit), then reduces font size uniformly until the estimated height fits or the role minimum is reached. It records final sizes and overflow estimates. This is a conservative estimate, not a PowerPoint layout engine; inspect the rendered PNGs.
- Title/body base sizes come from the template/master text styles, with layout `lstStyle` overrides and stored `normAutofit` scale. The builder does not change theme fonts/colours.
- Unused placeholders are removed; source footers are added as small text boxes when source evidence exists. In edit mode the builder avoids covering existing content on a kept page.

## 4. Tables and charts

- Tables are native, editable tables. Column widths can be specified by relative `col_widths`. Row heights are content-sized, the table+caption group is vertically centered, and rows are scaled down if the available region is too small.
- Charts are native, editable charts built from explicit categories/series or a CSV/TSV via `data_path`. Types: clustered/stacked column and bar, line, line-smooth, area, pie, doughnut, scatter/xy. Series colours use the template’s theme accent colours when available.
- The exact table/chart data is written to `assets/data/` (CSV copied with a hash prefix, or a JSON snapshot for inline data). This is the data source used by the numeric audit.
- Chart axis/unit text should be explicit. Redrawn charts are labelled as redrawn from the source table/figure; uncertainty not shown in the chart must be stated in the text/caption.

## 5. Evidence mapping

`evidence_map.json` contains, per final slide:

- `slide_number`, `slide_id`, `role`, `title`, `layout`, `action`, `base_index`;
- `claims`: normalized claims with their source object(s);
- `visuals`: image/table/chart blocks with sources;
- `sources` and `source_labels`;
- `notes`, `notes_present`, `notes_words`;
- optional `data`: exact table/chart data records;
- `status`: `mapped`, `partial` or `missing` (`mapped` means every visible string is
  registered to a source object; it does **not** mean the mapping is semantically
  correct — see `verification_status: unverified`).

A claim without a source makes the slide partial; a content slide with no sources is `missing` and is an audit error. Title/section/reference pages may be partial/missing with a warning, but providing a source is still preferred.

## 6. Audit severity

**Errors** (force `partial`/`failed`):

- deck missing/unopenable; slide count violates a hard constraint;
- missing visible title on any slide (the builder expects a title; remove/restructure deliberately if a design page needs no title);
- content slide without speaker notes; content slide with missing evidence;
- render missing/failed or PDF page count ≠ slide count;
- edit theme not preserved; build errors;
- `layout_inheritance`: an orphan placeholder or a slide on a layout the deck's own master does not declare;
- `template_adopted`: a supplied template part is missing or changed in the output;
- `export_parity`: text lost or added between the PPTX and its PDF, or page count/aspect mismatch;
- `figure_aspect`: a picture or chart was stretched past 1.5% or cropped;
- `package_integrity`: zip unreadable or a relationship points at a missing part.

**Warnings** (review and fix where possible):

- quote not found verbatim; numeric token not found in source/data;
- text density (title >16 words, >7 paragraphs, paragraph >32 words);
- partial evidence; missing alt text; estimated text overflow; shape outside slide;
- missing fonts; no PNG preview; narrative roles missing (methods/results/limitations/conclusion/takeaway);
- talk time far from target; language heuristic mismatch; template fallback;
- `page_geometry`: title/footer bands drift within one layout, a shape sits outside the slide, or text drops below 8 pt;
- pre-publish contract fields not filled (removed by `publish` once filled).

`audit` reads `conformance.json`, `export_parity.json` and `batch_audit.json`; run
`pptforge.py conformance` and `pptforge.py consistency` first to refresh them. If
they are absent, `audit` warns rather than passing silently.

`audit_report.json` includes every check, severity, pass flag and details. `publish` reruns audit and filters the stale pre-publish contract warning only after it fills the fields.

## 7. Versioning and diffs

`build` writes `version.json` (label, note, plan hash, deck hash, slide count, parent hashes). `publish --history v1 v2 ...` builds `version_record.json` and per-step diffs. `diff` matches slides by exact content fingerprint first, then by title/text similarity; it reports unchanged, modified, moved, added and removed pages, plus theme preservation and master/layout counts.

Diff is semantic (text/notes/layout/images/tables/charts), not a binary diff. It is possible for two visually different decks to have the same text signature; inspect the rendered PNGs too.

## 8. Known limits

- No PowerPoint animations/transitions, macros, embedded fonts, equation objects, or custGeom drawings are authored.
- Images must be PNG/JPEG (SVG support depends on the installed python-pptx/PowerPoint version); page crops need a PDF renderer.
- The builder edits text/placeholder content, pictures, native tables/charts, notes and source/footer text. It does not perform arbitrary shape-level geometry editing, master/layout editing, or merging of two existing decks.
- No automatic OCR, translation, or scientific re-analysis. Use the harness OCR/PDF tools and record it; do not fabricate missing data.
- No statistical inference beyond the numbers/values supplied or extracted from the paper; redrawing a reported mean is not a new analysis.
- Font substitution by the renderer cannot be fully controlled; check `fonts`/`render_manifest` and report it.
- Automatic layout fitting is heuristic. Always inspect rendered pages; fix content/plan, not the generated PPTX.
- The built-in PDF parser (`pptlib/pdftext.py`) does not decode LZW or ASCII85
  streams and does not handle encrypted PDFs; it reports those rather than
  returning empty pages.
- Export parity compares word sets, not pixels. It catches lost/extra text, page
  count and aspect mismatch; it does not detect a purely visual shift such as a
  font substitution that keeps the same words. `fonts` covers that risk separately.
- Page-geometry consistency is banded (title/footer/side margins within one
  layout), not a per-pixel visual diff.
- The `/app` paths and contract are resolved from the actual runtime. This Skill never claims a platform score or hidden-test result.
