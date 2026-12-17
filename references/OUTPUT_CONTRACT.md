# Result and output-contract mapping

`publish` writes the runtime result to `/app/output/result.json`. Every field named by the case’s `output_contract` must be present (unless the contract marks it optional). Unknown/non-standard fields must be supplied explicitly through `contract_values.json`; do not invent values.

## Generic result fields (always produced)

| field | content |
|---|---|
| `case_id` | verbatim case identifier |
| `status` | `success` / `partial` / `failed` (or the contract’s enum; see below) |
| `title`, `task`, `mode` | deck title, task label, build/edit mode |
| `presentation` | path to the editable `.pptx` (plus file/slide_count/sha256 in the generic view) |
| `preview` | rendered PDF path/status/page count/page count match/PNG dir/renderer/fonts |
| `slides` | per-slide role/title/layout/action/claims/visuals/sources/notes/evidence_status |
| `evidence_map` | path and full object under `evidence_map_data` |
| `evidence_map_path` | path to `evidence_map.json` |
| `render_record` | path and object under `render_manifest_data` |
| `version_record` | full version history object |
| `quality` | audit status/summary/checks/warnings |
| `sources` | input snapshot records (paper, template, starting_deck, paper_extract, data_files) |
| `artifacts` | paths to deck/PDF/preview/evidence/render/audit/version/plan/data |
| `uncertainties`, `limitations`, `changes` | declared limits and what changed |
| `contract_mapping` | which contract fields were auto-mapped/user-supplied/missing |

The contract may use different names. `publish` auto-maps common ones:

- `presentation`, `deck`, `pptx`, `presentation_path`, `deck_path`, `file` → deck path (or object if the contract says object);
- `preview`, `pdf`, `preview_pdf`, `exported_pdf`, `rendered_preview` → PDF path;
- `slides`, `slide_plan`, `outline`, `slide_structure`, `slide_level` → per-slide list;
- `evidence_map`, `slide_evidence`, `page_evidence`, `citation_map` → evidence object (or path if the spec asks for a path);
- `render_record`, `render_manifest`, `render_log` → render manifest object/path;
- `version_record`, `version_history`, `versions` → version object/path;
- `quality`, `quality_checks`, `checks`, `audit` → audit report/summary;
- `sources`, `source_snapshot`, `input_snapshot` → source snapshot;
- `uncertainties`, `limitations`, `limits` → lists;
- `changes`, `change_log` → changes;
- `key_findings`, `findings` → up to three claims prioritised from conclusion/result slides;
- `claims`, `key_claims`, `evidence_claims` → all claims;
- `notes`, `speaker_notes` → note metadata;
- `audit_trail`, `log`, `run_log` → audit checks;
- `slide_count`, `presentation_title`, `subtitle`-like fields where derivable.

The mapping is recorded in `contract_mapping` and `contract_check.json`. If the contract expects a different type (e.g. an object vs path), use `contract_values.json` to override.

## `contract_values.json`

```json
{
  "values": {
    "key_findings": [
      "Finding 1 ...",
      "Finding 2 ...",
      "Finding 3 ..."
    ],
    "custom_deliverable": {
      "value": "actual value computed/observed",
      "source": "slide 7 / evidence_map.json"
    }
  },
  "files": {
    "deck.pptx": "academic_slides.pptx",
    "deck.pdf": "academic_slides.pdf"
  }
}
```

Flat JSON is also accepted (all keys are values). `files` copies/renames an output file; values are merged into the top-level result. Re-run `publish` after changing it.

## Status semantics

- `success`: deck built, real preview exists, audit has no errors, and all required contract fields are present.
- `partial`: deck/preview exist but something is missing or unresolved (render failure, missing contract field, audit error, missing evidence). The result must list the limits in `limitations`/`uncertainties` and keep the partial artifacts.
- `failed`: no usable deck/result; state the cause and what remains.

If the contract’s `status` description lists `success | warning | error`, `publish` maps `success→success`, `partial→warning`, `failed→error`. If it lists `success | partial | failed`, it uses those values. The mapping is in `contract_check.json`/`_contract_mapping`.

## Sources and evidence

- `sources` records are copied into `sources/`; each record keeps `original_path`, `snapshot_file`, `sha256`, `bytes` and `copied`.
- `sources/paper_extract.json` is the page text used for quote/numeric checks (when available).
- `assets/data/` holds the exact table/chart data used.
- `evidence_map_data` (and `evidence_map.json`) holds per-slide claims, quotes, visual sources and data records.
- If a field cannot be computed (e.g. no OCR, no renderer), write `null`/`not_available` and explain in `limitations`; never fabricate a quote, page number, figure, chart or score.

## Pre-publish vs post-publish

The draft `result.json` in the deck directory is generic and may show `status: partial` and `contract_awareness` warnings. `publish` reruns audit, fills contract fields, filters the stale pre-publish warning, stages source/diff files, and writes the final result and `contract_check.json`. The final result should be the one reviewed by a human or grader.
