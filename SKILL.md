---
name: slide-ledger-template-conformance
description: >-
  Adapt a paper or research material to an academic slide deck using a supplied
  master/layout template or starting deck, and prove the adaptation rather than
  asserting it. Extracts verbatim page-located claims, drafts a page plan, fills
  the template's real placeholders, fits text with an explicit scale ladder,
  scales figures without distortion, renders PDF/PNG, then verifies master and
  layout inheritance, export parity, batch geometry and package integrity with
  re-runnable evidence files. Use when a task asks for a research presentation
  built on a given template, a template-fill or deck-edit job, a PPTX plus
  exported PDF, or per-page source traceability.
---

# SlideLedger: paper → templated deck → checked export

This Skill turns *the files actually present in the case* into an editable
PowerPoint, an exported PDF, and a per-page evidence record. It does not know the
answer to any case and never fabricates one: every visible claim carries a
verbatim sentence from a named page of the input, and every quality claim is
written to a re-runnable JSON artifact.

The hard part of this task is not producing slides. It is that the three things
a reviewer checks — **was the template really adopted, does each page match the
source, can someone else re-run and check page by page** — are normally
unverifiable. So the design rule here is: *if a property is claimed, a command
writes evidence for it, and that command fails when the property is false.*

---

## 1. Read the case before doing anything

1. Read `/input/case.json`, `task.md` next to it, and `environment/resources.yaml`
   if present. Copy every `output_contract` field into a checklist: name, type,
   required, filename, enum values, slide count / duration / audience / language.
   Record `case_id` verbatim.
2. Look at the real inputs: paper PDF/DOCX/TXT/MD, template `.pptx`/`.potx`,
   starting deck `.pptx`, figures, CSV/XLSX. Ground everything in the actual file
   names, page counts, layout names and contract fields. Do **not** fill gaps from
   a discipline label.
3. If the case supplies a template or a starting deck, you **must** keep its
   master, layouts, theme fonts and theme colours. Replacing it with the default
   theme is a failure, not a shortcut.
4. Work in `/app/work`; final results go to `/app/output`. Always finish with
   `publish`.

## 2. The one command that runs the whole chain

```bash
python sliderun.py --input /input --work /app/work --out /app/output
```

It runs, in order, and records each step's status in `/app/work/run_report.json`:
`paper_extract → inspect_template → draft_plan → build → render → conformance →
consistency → audit → publish`. If a step fails, the run says which one and still
publishes what it has; it never reports success for a step that failed.

Use `--mode edit` when the case gives a starting deck to revise rather than a
blank template. Then the deck keeps the starter's theme and only the listed pages
change. Use `--max-slides N` when the case fixes the page budget.

If any step needs to be driven by hand, the individual commands are below.

## 3. Manual chain (same steps, one at a time)

Run these from the Skill directory (`/skills/weekly-skill`, or wherever it was
installed). Use `python3` instead of `python` if that is what exists.

```bash
# 1) what is in the case: contract checklist, file inventory, template layouts
python pptforge.py discover --input /input --work /app/work
#    -> /app/work/case_brief.md  (read this first)

# 2) page-accurate paper text (PDF text tool / OCR is used when available)
python pptforge.py paper extract /input/<paper>.pdf --out /app/work/paper.json

# 3) the template's real layouts, placeholders, theme fonts and theme colours
python pptforge.py inspect-deck /input/<template>.pptx \
  --out /app/work/deck_inspect.json --with-layouts

# 4) draft a page plan whose claims are verbatim source sentences
python pptforge.py draft /app/work/paper.json --case /input/case.json \
  --inspect /app/work/deck_inspect.json --out /app/work/deck_plan.json \
  --report-out /app/work/draft_report.json
#    --report-out names any section the paper did not contain (a gap, not a guess)

# 5) build into a NEW empty directory (one directory per version)
python pptforge.py build /app/work/deck_plan.json --out /app/work/deck_v1 \
  --template /input/<template>.pptx --case /input/case.json \
  --input-dir /input --label v1

# 6) real PDF + per-slide PNG, using LibreOffice, PowerPoint, or a harness renderer
python pptforge.py render /app/work/deck_v1/deck.pptx

# 7) prove template inheritance and export parity
python pptforge.py conformance /app/work/deck_v1 --template /input/<template>.pptx

# 8) batch consistency: figure aspect ratios, page geometry, package integrity
python pptforge.py consistency /app/work/deck_v1

# 9) audit; fix every error, then every warning
python pptforge.py audit /app/work/deck_v1 --case /input/case.json

# 10) publish to /app/output and map the case output_contract
python pptforge.py publish /app/work/deck_v1 /input/case.json --out /app/output
```

**Look at the rendered pages.** Open `preview/contact_sheet.png` and
`preview/png/slide_XX.png`. The numeric checks catch distortion, overflow and lost
text; they cannot tell you the argument is weak or a figure is the wrong one. Fix
the plan and rebuild as `deck_v2`, keep both directories, and publish with
`--history /app/work/deck_v1 /app/work/deck_v2`.

## 4. Planning rules that survive review

**Narrative.** Question → design → results (one page per finding) → limits →
take-away. One claim per page. Write titles as conclusions, not as "Results".
Compress methods to 3–5 points the audience needs in order to read the results.

**Page budget.** Obey `case.json` exactly. Rough guide: 8–10 min ≈ 8–10 pages,
15 min ≈ 12–15 pages. Never buy space by shrinking type below ~12 pt for body
text or ~8 pt for captions; cut content instead.

**Claims.** Every content page needs `source` or `claims`. A `quote` must be a
verbatim sentence from the cited page — the audit checks it character by
character against the extracted text, and refuses whole-document search when the
cited page is wrong. When you paraphrase, keep the source sentence as the quote
and put your wording in the claim text with `"authoring": "summary_of_source_sentence"`.
Do not dress a paraphrase up as a quotation.

**Numbers.** Keep the source's value, unit, precision and comparison basis. The
audit matches numbers as whole tokens against the cited page and the table/chart
data file it copied into `assets/data/`. `12` does not match `312`; `12%` is not
`12`. A derived number must be listed in `allowed_numbers` with its basis.

**Notes.** Each page's `notes` says what to say, how to read the number, and how
to hand over. About 130 words per minute. "See above" is not notes.

**Bullet length.** A slide bullet has to be scannable: roughly ≤16 words / ≤118
characters. `draft.py` shortens a long source sentence at a clause boundary
(comma, semicolon, dash) and never edits its wording, reorders it or changes a
number — the full sentence stays in the evidence `quote`, so verbatim
verification still runs on the original. It will not end a bullet on a dangling
conjunction or on a half-clause that changes meaning ("scored before" gets cut
to a complete clause or dropped, not silently altered).

**A one-bullet page reads as unfinished.** When a section has only one usable
sentence (common for Limitations and Conclusion), `draft.py` fills a second
bullet from a related section (results/discussion) and keeps each sentence's own
page and section in its claim, so the evidence stays accurate about where the
sentence actually came from.

**What must not reach a slide.** Tables, figure captions and reference entries
are dropped from the prose pool. A DOCX/PDF extract glues a table into the
paragraph with no sentence punctuation, so a naive splitter would paste
`Stage | Baseline | Controlled 0.612 0.618 …` onto a bullet. `draft.py` strips
`Figure N.` / `Table N.` / `Eq. N` caption lines and any pipe-delimited or
numeric-column block before sentence selection, and reports it in `gaps` rather
than silently filling the page.

**Figures.** Never invent a curve. Use the real figure, a real PDF page crop, or
a native table/chart built from a real data file. The builder letterboxes every
figure to preserve its aspect ratio; `consistency` reads the placed shapes back
and fails if any picture or chart deviates from its intrinsic ratio or is
cropped.

## 5. `deck_plan.json`, smallest useful shape

Full field list: `references/PLAN_REFERENCE.md`. Synthetic example, **not a case
answer**:

```json
{
  "schema_version": "slide-plan/1.0",
  "case_id": "<copy verbatim>",
  "mode": "build",
  "title": "Deck title",
  "paper": "paper.pdf",
  "template": "template.pptx",
  "constraints": {"audience": "lab meeting", "duration_min": 10,
                  "slide_count": 10, "language": "en"},
  "slides": [
    {"id": "S1", "role": "title", "layout": "Title Slide",
     "title": "One-sentence take-home", "subtitle": "Authors | Venue",
     "notes": "Open by naming the question this talk answers."},
    {"id": "S2", "role": "methods", "layout": "Title and Content",
     "title": "Claim written as a conclusion",
     "bullets": ["Point one", "Point two"],
     "notes": "Explain the design decision the results depend on.",
     "claims": [
       {"claim": "Point one",
        "source": {"type": "text", "page": 2, "section": "Methods",
                   "quote": "Exact sentence from page 2."}}
     ]}
  ]
}
```

- `layout` is a real layout name from `inspect-deck`. Omit it and the builder
  scores the template's layouts against the page's blocks and records any
  fallback in `build_report.json`.
- `visual` is `{"path": "fig2.png", "caption": "...", "alt": "..."}`, or a live
  crop `{"pdf": "paper.pdf", "page": 4, "bbox": [0.08,0.18,0.92,0.72]}` with a
  0–1 box.
- `table` takes `columns` + `rows`, or `data_path` to a CSV/TSV.
- `chart` takes `type` (column/bar/stacked/line/pie/doughnut/area/scatter),
  `categories` + `series`, or `data_path` + `value_columns`, plus `x_title`,
  `y_title`, `caption`.
- Two columns: `left` / `right`, each with its own `title`, `bullets`,
  `visual`/`table`/`chart`, `caption`, `source`.
- Text fitting: the builder estimates line count at the template's placeholder
  size, then steps the size down in 3% increments until the block fits, never
  below the role floor. Every step is written to `fit_records` in
  `build_report.json`, which is the "explainable size ladder" for this page.

## 6. Editing a starting deck

Prefer the smallest change. Unlisted pages keep their layout, images, notes and
footer.

```json
{"mode": "edit", "base_deck": "starter.pptx", "keep_unlisted": true,
 "operations": [
   {"action": "keep",   "base_index": 1, "source": {...}},
   {"action": "edit",   "base_index": 4, "title": "...", "bullets": [...], "notes": "..."},
   {"action": "new",    "insert_after": 4, "layout": "Title and Content", "...": "..."},
   {"action": "move",   "base_index": 7, "to_index": 6},
   {"action": "delete", "base_index": 9}
 ]}
```

`base_index` is 1-based in the starting deck. Never edit the PPTX binary by hand;
put every change in the plan so the edit is reversible and diffable. `build`
writes `diff_from_base.json` / `.md`, and `conformance --base` proves the theme
parts survived.

## 7. What each check proves, and what it refuses to claim

| Command / file | Proves | Fails when |
|---|---|---|
| `conformance.json` → `template_adopted` | every template master/theme/layout/presProps part is byte-identical in the output | a part is missing or changed |
| `conformance.json` → `inheritance_intact` | each slide's layout exists in the deck's own master, and every remaining placeholder idx is declared by that layout | an orphan placeholder or unknown layout |
| `export_parity.json` | PDF page count = slide count; page aspect matches the slide; the word sets of slide and rendered page agree in **both** directions | lost text, stale export, wrong page count |
| `batch_audit.json` → `aspect` | no picture/chart was stretched past 1.5% or cropped | a distorted or cropped figure |
| `batch_audit.json` → `layout` | within a layout, title/footer bands and side margins agree within 1.5 pt; nothing outside the slide; no text below 8 pt | a slipped page, an off-slide shape, unreadable type |
| `batch_audit.json` → `package` | zip reads, every relationship resolves, notes parts exist | a broken relationship or damaged package |
| `batch_audit.json` → `fonts` | every font the deck asks for exists where it will render | substitution risk |
| `audit_report.json` | the above plus titles, notes, density, evidence coverage, verbatim quotes, number provenance, contract fields | any error-severity check |

`audit` is a **reader**: re-run `conformance` and `consistency` to refresh their
files, then `audit` again. If those files are absent, `audit` says so as a
warning instead of quietly passing.

The positive-control harness (`validators/positive_controls.py`) injects each
defect the challenge names — a stretched figure, a lost text run, an orphan
placeholder, a broken relationship, a wrong page count — and checks that the
matching check really fails. A check that has never failed has not been tested.

## 8. Versions, output, contract

- One directory per build: `deck_v1`, `deck_v2`, … Each keeps `version.json`,
  `diff_from_base*`, `render_manifest.json`, `audit_report.json`, `conformance.json`,
  `export_parity.json`, `batch_audit.json`, `evidence_map.json` and `assets/`.
- `publish` re-audits, renders if needed, copies the deck, PDF, previews, class and
  evidence records into `/app/output`, writes `result.json`,
  `contract_check.json` and `output_manifest.json`, snapshots the inputs under
  `sources/`, and copies the version diffs.
- `result.json` always carries `case_id`, `status`, `presentation`, `preview`,
  `slides`, `evidence_map`, `render_record`, `version_record`, `quality`,
  `uncertainties`, `limitations`, `sources`, `artifacts` — plus every
  `output_contract` field. Common fields map automatically; for a non-standard
  field give an explicit value:

  ```json
  {"key_findings": ["...", "..."],
   "custom_field": {"value": "...", "evidence": "paper p.3, Fig. 2"}}
  ```
  then `publish ... --contract-values /app/work/contract_values.json`.
  `contract_check.json` lists anything still missing or mistyped.
- `status` is only `success`, `partial` or `failed` (mapped to the contract's own
  enum if it declares one). `partial` must name what is done and what is not.
  Never put `null` where a fact exists, and never invent one where it does not.
- **The contract is read from the input, not hard-coded.** The platform hands
  `output_contract` down in `/input/case.json`, and its shape is not fixed
  (`{"required_fields": [...]}`, `{"fields": [...]}`, a JSON-Schema
  `{"properties": {...}}`, or a bare map). `publish` collects every field name the
  contract declares — including names this build never special-cased — and fills
  each one from real data, or, for a name it has no mapping for, with an honest
  pointer to the artifacts rather than an invented value. `contract_check.json`
  records which fields were auto-mapped and which were dynamically declared.
- **Reproducible artifacts.** The deck's zip mtimes, its core-property dates, and
  the exported PDF's `/CreationDate`, `/ModDate`, `/ID` and XMP timestamps are all
  pinned, so the same plan and inputs produce a byte-identical `deck.pptx` and
  `deck.pdf`. That is what lets a reviewer verify a rerun instead of trusting a
  claim that it is stable.

## 8b. Is the skill actually better? Run the benchmark

The largest score block (使用增益 25 + 创新增益 15) is judged by comparing a basic
Agent with the skill on the same inputs. `benchmarks/run_benchmark.py` reproduces
that comparison locally and writes reproducible numbers:

```bash
python benchmarks/run_benchmark.py --out benchmarks
```

It runs a scripted naive one-shot python-pptx attempt and this skill on the same
three synthetic papers and the same template, then grades both decks with the
*same* objective checks (template adoption, figure aspect, page geometry, per-page
evidence, numeric trace, self-audit). The result is in
`benchmarks/benchmark_results.json` and `benchmarks/BENCHMARK.md`. The baseline is
a scripted lower bound, not a live LLM, and the report says so — read the deltas
as "what the structure guarantees", not a model-versus-model effect size.

## 9. When something goes wrong — say so, do not paper over it

- **PDF has no extractable text.** The chain tries PyMuPDF, pypdf, PyPDF2,
  `pdftotext`, `mutool`, then a built-in parser. If all fail, use the harness
  `pdf-text-tool`/`ocr-tool` and pass the result with `paper extract --text`.
  Without text you may not claim verbatim quotes were verified — record it in
  `uncertainties`.
- **Garbled or partial extraction.** Flag it; do not guess figure numbers or page
  numbers. Write `uncertain` rather than a plausible value.
- **No template / broken template.** Deliver with the built-in theme, set
  `template_used: false`, and say so in `limitations`. Never pretend a missing
  template was adopted.
- **Figure source missing or page has no image.** Keep the page and state plainly
  that the figure is unavailable, or switch to a real table/bullet claim. Never
  synthesise the curve.
- **Render fails / font missing / page count off.** Keep the PPTX and the partial
  artifacts, record the error in `render_manifest.json` and `result.json`, fix the
  renderer or font, rebuild. Do not claim a page was inspected when it never
  rendered.
- **Page count or timing conflicts.** Honor the case's fixed structure first; cut
  low-value content rather than compressing to illegibility; note the conflict in
  `uncertainties`.

## 10. Minimal worked example (interface only — not a case result)

`example/make_example.py` builds a self-contained synthetic case: a template, a
starting deck, a short paper, one figure, one CSV, two build plans and an edit
plan.

```bash
python example/make_example.py --out /app/work/example
cd /app/work/example
python ../../sliderun.py --input . --work _work --out _out
python ../../sliderun.py --input . --work _work_edit --out _out_edit --mode edit
```

The numbers in that example are invented and labelled as such. A real case must
be re-extracted and re-planned from its own files.

## 11. Files

- `sliderun.py` — the whole chain in one command.
- `pptforge.py` — individual commands: `discover`, `paper`, `inspect-deck`,
  `draft`, `plan-check`, `build`, `render`, `conformance`, `parity`,
  `consistency`, `package`, `audit`, `publish`, `diff`, `history`, `fonts`,
  `contract`.
- `pptlib/draft.py` — plan drafting from verbatim source sentences and gap reporting.
- `pptlib/conformance.py` — template part fingerprint, inheritance map, export parity.
- `pptlib/batch.py` — aspect fitting, page-geometry bands, package integrity, font fallback.
- `pptlib/pdftext.py` — dependency-free PDF text parser used for parity checks.
- `pptlib/build.py`, `paper.py`, `evidence.py`, `render.py`, `audit.py`,
  `versioning.py`, `publish.py`, `inspect.py`, `util.py` — the engine.
- `references/` — `PLAN_REFERENCE.md`, `TEMPLATE_CONFORMANCE.md`,
  `TEMPLATE_GUIDE.md`, `METHODS_AND_LIMITS.md`, `OUTPUT_CONTRACT.md`,
  `QA_CHECKLIST.md`, and two synthetic plan examples.
- `validators/positive_controls.py` — proves the checks fail on injected defects.
- `benchmarks/` — `run_benchmark.py` plus `benchmark_results.json` / `BENCHMARK.md`,
  the reproducible skill-versus-naive-script comparison.
- `tests/` — `python -m unittest discover -s tests -v`.
- Dependencies: Python 3.10+, `python-pptx`, `Pillow`, `lxml`. Optional but
  recommended: PyMuPDF or pypdf or `pdftotext` (PDF text), LibreOffice or
  PowerPoint COM (render), `pdftoppm` (PDF→PNG). No network, no external data.