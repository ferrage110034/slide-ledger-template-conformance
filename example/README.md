# Minimal runnable example (synthetic)

**All numbers, figures and tables here are invented solely to test the interface. This is not a platform case and not a scientific result.**

```bash
# 1) Create a template, a starting deck, a synthetic paper, a figure, a CSV,
#    two build plans (v1/v2) and an edit plan
python example/make_example.py --out example/_run

# 2) Build, render and audit a six-slide deck
cd example/_run
python ../../pptforge.py build deck_plan.json --out deck_build_v1 --input-dir . --label v1
python ../../pptforge.py render deck_build_v1/deck.pptx
python ../../pptforge.py audit deck_build_v1

# 3) Build a second version of the same deck and publish with a version diff
python ../../pptforge.py build deck_plan_v2.json --out deck_build_v2 --input-dir . --label v2
python ../../pptforge.py render deck_build_v2/deck.pptx
python ../../pptforge.py audit deck_build_v2
python ../../pptforge.py publish deck_build_v2 --out output_build \
  --history deck_build_v1 deck_build_v2

# 4) Build an edited five-slide deck from the synthetic starting deck
python ../../pptforge.py build edit_plan.json --out deck_edit_v1 --input-dir . --label e1
python ../../pptforge.py render deck_edit_v1/deck.pptx
python ../../pptforge.py audit deck_edit_v1
```

The build example exercises:

- template use and layout selection;
- title, methods, results, figure+bullets (two-column), table, limitations and conclusion pages;
- exact quotes and numeric trace against the synthetic paper and CSV;
- notes, evidence completeness, page-level evidence mapping, talk-time and narrative checks;
- rendering to PDF and per-page PNGs (renderer availability depends on the environment);
- two versions of the same deck and a `version_record.json` with a diff.

The edit example exercises:

- keeping unchanged pages while editing one page;
- inserting two new pages with starting-deck layouts and theme;
- page roles and evidence for every final page;
- `diff_from_base.json` and `theme_preserved`.

If this environment has no LibreOffice/PowerPoint or PDF-to-PNG converter, `render` will report that honestly. Use the harness office/PDF renderer with `--existing-pdf`/`--existing-png-dir` if available.

The example plan files are also published as `resources/EXAMPLE_DECK_PLAN.json` and `resources/EXAMPLE_EDIT_PLAN.json` for reference.
