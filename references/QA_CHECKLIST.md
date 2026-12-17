# QA checklist before publishing

Work through this list for every case. It mirrors the checks in `audit` and the challenge’s six-element expectation (paper mainline, page structure, figure/table citation, talk logic, template constraints, export/render).

## Input and contract

- [ ] `case_id` is copied verbatim from `/input/case.json`.
- [ ] `task.md`, `case.json`, data dictionaries and all provided materials were actually read.
- [ ] `output_contract` fields, file names, status enum and slide/time/audience/language constraints are copied into the plan/notes.
- [ ] The supplied template and/or starting deck is used; no invented template or script-specific content replaces it.
- [ ] No credentials/API keys appear in any file.

## Content and narrative

- [ ] Title slide has the paper/deck title, authors/venue and a clear framing.
- [ ] The deck states the research question/gap, method/design, key results, limitations and take-home.
- [ ] Each slide has one claim; titles are assertions, not generic labels.
- [ ] Slide count and order match the case requirement; section/divider pages are intentional.
- [ ] Numbers, units, comparison groups, denominators, p-values/effect sizes and confidence intervals are exact and consistent.
- [ ] No impression-based rounding, invented trends, or fabricated figures/tables.
- [ ] Speaker notes exist for every content/result/method slide and fit the target duration (~130 words/min).
- [ ] References/acknowledgements (if required) use real paper metadata.

## Evidence mapping

- [ ] Every content page has at least one source object or claim with source.
- [ ] Each `quote` is verbatim (or clearly marked as a paraphrase outside `quote`).
- [ ] Page/figure/table/equation locators are correct.
- [ ] Figure/table captions include the source label and enough unit/uncertainty information.
- [ ] Table/chart numbers are traceable to the paper text, a source table/figure, or the provided data file in `assets/data/`.
- [ ] Derived values are listed in `allowed_numbers` with a rationale.
- [ ] `evidence_map.json` status is `complete` for all content pages.

## Template and layout

- [ ] Layout names/placeholders exist in the actual template (checked with `inspect-deck`).
- [ ] Masters, theme fonts/colours, background and footer style are preserved.
- [ ] No unfilled “Click to add...” placeholders or stray empty title/body boxes remain.
- [ ] Titles/bullets are within the text area and not clipped; no shape is outside the slide.
- [ ] Images preserve aspect ratio; axes/labels are not cropped; image resolution is adequate.
- [ ] Tables/charts are native/editable and use readable font sizes and units.
- [ ] On-slide source footers do not cover content or template footer marks.

## Edit cases

- [ ] Starting deck is the base; unchanged pages are kept.
- [ ] Only intended fields/pages changed; `diff_from_base.json` was inspected.
- [ ] `theme_preserved` is true; layout/master is not silently replaced.
- [ ] Every kept page has evidence mapping (not just an assertion that it is unchanged).
- [ ] New pages use the starting deck’s layouts/theme.
- [ ] Rollback path exists: version directories and diffs are preserved.

## Render and audit

- [ ] `pptforge.py render` produced a real PDF (or the harness office renderer did).
- [ ] `render_manifest.json` status is success; PDF page count equals slide count.
- [ ] `preview/contact_sheet.png` and `preview/png/slide_XX.png` were inspected page by page.
- [ ] `audit` errors are zero; warnings are fixed or explicitly documented.
- [ ] Fonts are available/recorded; missing fonts are not silently substituted.
- [ ] `result.json` status is honest; partial results identify what is missing.
- [ ] `contract_check.json` has no missing required fields; non-standard output fields are filled via `contract_values.json`.

## Version and publish

- [ ] At least one draft and one revised version exist when time permits; `version_record.json` and `diffs/` are present.
- [ ] Final deck is the latest version and is named/located as the contract requires.
- [ ] `/app/output` contains `result.json`, source snapshot, export/preview, evidence map, plan, render/audit/version records.
- [ ] `output_manifest.json` lists the final files with hashes.
- [ ] No claim of a platform score, hidden-test result, or unperformed verification.
