# Behaviour notes: the strictness rules this package follows

This package inherits SlideLedger's strict-audit behaviour and adds the template
conformance layer. The notes below say what the code refuses to do, because most
of the failure modes in this task come from a tool quietly accepting something it
should have flagged.

## Evidence

- `evidence_map` statuses are `mapped / partial / missing`, plus
  `verification_status: unverified`. `mapped` means every visible string is
  registered to a source object; it is **not** a claim of semantic correctness.
  The legacy `summary.complete` field is always 0; use `summary.mapped`.
- Titles, subtitles, left/right bullets, captions and table/chart captions are
  registered individually. Anything unmapped appears in `unmapped_text`.
- A quote must occur on the cited page. `page` is the PDF physical page;
  `pages` is an explicit list, not a range. There is no whole-document search
  fallback. A wrong locator, or a quote absent from the cited pages, is an error.
  A non-structured source string does not participate in number verification.

## Numbers

- Whole-token matching, percent preserved: `12` does not match `312`; `12%` is not
  the same fact as `12`. A quote that failed verification cannot supply a number.
  `allowed_numbers` does not exempt anything from the audit.
- Derived numbers (percent change, difference of two reported means) are not
  inferred. Give the real data and a rationale in `allowed_numbers`, or cite the
  original value.

## Skips are not passes

- A missing text extract or a font-check exception is `skipped` with
  `passed: null`, and it counts as not-success. A run with any skipped check
  cannot report `success`.
- Publish-stage exceptions (audit, history, snapshot, contract read) are written
  into the final `errors` and mark the run `failed`; a previous success is never
  reused silently.

## Contract

- Supports explicit `type`, nested `properties`/`items`/`required`, `enum` and
  `nullable`. A bool does not pass as integer/number. Description text is never
  used to guess a type. A type mismatch forces `partial`.
- Not a full JSON Schema implementation: `$ref`, `oneOf` and regex patterns are
  not supported.

## Editing

- No guessing when a target is ambiguous. Use `title_shape_id`, `body_shape_id`,
  `visual_shape_id` to name the object; an invalid id is refused, with no fallback
  to "largest picture" or "largest text box". If a title placeholder is absent you
  must name the existing text box; the builder will not stack a second title on top.
- Prefer the smallest change: unlisted pages keep layout, images, notes and footer.
  `diff_from_base` reports `theme_preserved`, and `conformance --base` re-proves it
  at the part level.

## Template and export (new in this package)

- Template adoption is a per-part SHA-256 comparison of the template's own theme,
  master, layout, presProps and tableStyles parts. The comparison deliberately does
  not use the whole part-set hash, because python-pptx legitimately adds a
  notes-master theme part on save.
- Inheritance is checked per slide: the bound layout part must exist in the deck's
  own master inventory, and every remaining placeholder `idx` must be declared by
  that layout.
- Export parity compares slide and PDF word sets in both directions, plus page
  count and page aspect. An unreadable PDF is a **failure**, not a skip.
- `slide.shapes.title` returns a fresh proxy per access, so identity comparison
  never matches; geometry code compares `shape_id`. `tests/test_conformance.py`
  pins this because the bug is silent — the check would pass while measuring
  nothing.

## Running the regression

```bash
python -m unittest discover -s tests -v
python validators/positive_controls.py --work /tmp/pc --out /tmp/pc/validation_report.json
```

The second command must exit 0: it injects each named defect and asserts the
matching check fails.

## Capability limits

No semantic entailment model, no automatic whole-document fact checking, no
derived-number formula execution, no full JSON Schema, no multi-master
restructuring, no render-hash binding, no per-shape visual diff. Evidence
verification is text-location plus number-presence; it does not prove that an
experimental condition, group or unit relationship is correct. Numbers inside
images are not OCR-checked. Linux, LibreOffice and the official cases were not
exercised on the authoring machine.