# Template conformance and export parity

This is the reference for the checks that make "the template was really used"
testable. All commands are in `pptforge.py`; every one writes JSON you can diff,
archive and hand to a reviewer.

## Why these checks exist

A deck that looks templated can still fail the three things a reviewer checks:

1. **Adoption.** The deck's theme, master and layouts are not the supplied ones —
   the content was pasted into a look-alike. Common cause: opening the template
   and letting the tool re-save it through a default theme.
2. **Inheritance.** A slide carries a placeholder its layout never declared, so it
   inherits no position, type or size. It looks fine until the template changes or
   the file reopens in another renderer.
3. **Parity.** The exported PDF is stale, has the wrong page count, or a
   renderer dropped a text box, so the PDF and the PPTX disagree.

Each check below turns one of those into a number.

## `conformance`

```bash
python pptforge.py conformance <deck-dir> --template <template.pptx> [--base <starter.pptx>]
```

Writes `conformance.json` and, when a PDF exists, `export_parity.json`.

| Field | Meaning |
|---|---|
| `template.part_sha256[name]` | SHA-256 of each template part: theme(s), masters, layouts, `presProps.xml`, `tableStyles.xml` |
| `template_parts_preserved` | true only when every one of those parts exists in the deck with the same hash |
| `template_part_diff` | per-part `missing from deck` / `content changed`, so a failure names the part |
| `base_theme_preserved` | same test against a starting deck, for edit mode |
| `slides[].layout_partname` | the layout part each slide actually binds to |
| `slides[].placeholders[].idx` | placeholder indices present on the slide |
| `slides[].orphans` | indices the layout does not declare |
| `problems` | `unknown layout` or `orphan placeholder`, with slide number |
| `type_scale[]` | per-slide min/max/distinct run sizes — the realised size ladder |
| `fonts.missing` | families the deck asks for that are not installed where it renders |
| `verdict` | `template_adopted`, `inheritance_intact`, `slides_on_known_layouts` |

**How adoption is judged.** python-pptx may add a notes-master theme part of its
own when it saves a deck, so the whole part *set* legitimately differs. The check
therefore compares the template's own parts by name and hash, not the set hash.
That is the only comparison that separates "the template survived" from "a
similar-looking theme was substituted".

## `parity`

```bash
python pptforge.py parity <deck.pptx> --pdf <deck.pdf> [--png-dir preview/png] [--out FILE]
```

| Field | Meaning |
|---|---|
| `page_count` / `slide_count` / `page_count_matches` | structural equality |
| `geometry.deck_pt` / `pdf_pt` / `aspect_delta` | page aspect vs slide aspect; `aspect_delta < 0.01` is the pass bar |
| `per_page[].missing_words` | words on the slide that the page does not contain → lost text |
| `per_page[].extra_words` | words on the page that the slide does not contain → stale export |
| `text_missing_from_pdf` / `text_added_by_render` | the same, grouped for reading |
| `png.count` / `png.page_count_matches` | preview completeness |
| `verdict.export_matches` | all of the above together |

**Why words, not substrings.** A substring test against whitespace-stripped page
text passes whenever a word is merely re-wrapped, and fails whenever the renderer
kerns differently. Comparing the *set of words of 4+ characters* in both
directions is insensitive to wrapping and hyphenation (which only changes where
the break falls) while still catching a dropped text box or a PDF that predates
the last edit. If a word is genuinely split across lines in the PDF, the slide
side still has it whole, so a legitimate deck does not trip the check.

**Extractor.** Parity reads the PDF with `pptlib/pdftext.py`, a dependency-free
parser, so the check behaves the same on a machine with no PyMuPDF/pypdf/poppler.
If the PDF cannot be read at all, `pdf_unreadable` is set and the verdict is
**false** — an unreadable export is not a pass.

## `consistency`

```bash
python pptforge.py consistency <deck-dir>
```

Writes `batch_audit.json`.

**Aspect.** Every placed picture is opened and its intrinsic pixel ratio compared
with the placed shape's ratio; `ASPECT_TOL = 0.015` (1.5%). Charts are measured
against their category count. A shape with a non-zero crop is reported as
cropped, because cropping axes is the failure the task names. `fit_box()` in
`pptlib/batch.py` is the only placement path and it letterboxes — it never
stretches.

**Page geometry.** For each slide: title top/left, content top/bottom, footer
top/left, minimum side margin, out-of-bounds shapes, minimum font size. Bands are
computed **within a layout**, never across layouts: a template is allowed to place
a cover title differently from a content title, and flagging that would reject
every legitimate template. `BAND_TOL_PT = 1.5` pt.

> Implementation note worth keeping: `slide.shapes.title` returns a *new proxy*
> on each access, so `shape is title` never matches. The band code compares
> `shape_id`. Without this the check silently measures nothing and reports
> "consistent" for every deck — a check that cannot fail. `tests/test_conformance.py`
> pins this.

**Package.** Zip readable, every `.rels` target resolves to a real part, notes
parts exist. `broken_relationships` names the `.rels` file, the target string and
the resolved path that is missing.

**Fonts.** Families used, families installed, embedded fonts, and a per-family
`risk` note explaining that a missing face causes the renderer to substitute a
metrically different one, so line breaks and box fitting computed at build time no
longer hold.

## Reading a failure

| Symptom | Look at | Likely cause |
|---|---|---|
| `template_adopted: false` | `template_part_diff` | content built on a default theme; build with `--template` |
| `inheritance_intact: false` | `problems[].slide`, `.idx` | a placeholder was pasted from another layout |
| `export_matches: false`, `text_lost > 0` | `per_page[].missing_words` | renderer dropped a box, or the PDF predates the deck |
| `export_matches: false`, `text_extra > 0` | `per_page[].extra_words` | stale PDF, or a font substitution that changed glyphs |
| `aspect` distorted | `distorted[].ratio_delta` | a figure was stretched to fill a box |
| `layout` drift | `drift[].values` | one page's title or footer moved |
| `package` broken | `broken_relationships` | a media/layout part was lost in a batch edit |
| `fonts` missing | `risk[].font` | the deck names a face this machine does not have |

## Reproducing on a clean machine

```bash
python -m unittest discover -s tests -v          # unit tests
python validators/positive_controls.py --work /tmp/pc --out /tmp/pc/report.json
# exit 0 means every injected defect was caught
```

The positive-control run builds a correct deck, then injects: a stretched picture,
unrendered sentinel text, an orphan placeholder, a broken relationship, and a
truncated PDF. Each must flip its own check. `validation_report.json` records
`caught: true/false` per control.