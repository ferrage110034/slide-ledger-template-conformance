#!/usr/bin/env python3
"""Create a self-contained synthetic slide example (not a challenge case).

Requires python-pptx and Pillow. All numbers are invented for interface testing.
"""
from __future__ import annotations

import argparse
import copy
import csv
import json
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches


PAPER = """# A Synthetic Example for SlideLedger

Authors: Example Author, Second Author

## Abstract
This synthetic note exists only to exercise the SlideLedger commands. It is not a research result.

## Methods
We compare a baseline method with a proposed method on a synthetic dataset. The baseline uses n = 40 examples and the proposed method uses n = 40 examples. We report the mean of three synthetic runs.

## Results
The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02). Figure 1 shows the two means. Table 1 reports the same values. The effect is small and the example is not designed to establish significance.

## Limitations
The example has only two groups and no external validation. The numbers are invented for testing. The interval is not reported because this is a synthetic example.

## Conclusion
The two reported means are 70.0% and 75.0%. The difference is 5.0 percentage points. Any real conclusion would require a real dataset, a pre-specified analysis and independent validation.
"""


def make_template(path: Path):
    prs = Presentation()
    prs.core_properties.title = "Synthetic SlideLedger template"
    prs.save(str(path))


def make_starter(path: Path):
    prs = Presentation()
    prs.core_properties.title = "Synthetic starting deck"
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Synthetic result"
    s1.placeholders[1].text_frame.text = "Baseline: 70.0\nProposed: 75.0"
    s1.notes_slide.notes_text_frame.text = ("A synthetic starting page used to test editing. "
                                            "The two invented means are 70.0 and 75.0 percent; "
                                            "this page is kept as the title page.")

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Synthetic table"
    s2.placeholders[1].text_frame.text = "The table is kept in this starting deck."
    s2.notes_slide.notes_text_frame.text = ("A synthetic content page used to test editing. "
                                            "The title and bullets will be replaced while the "
                                            "starting-deck layout and theme stay in place.")

    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = "Synthetic take-home"
    s3.placeholders[1].text_frame.text = "The synthetic difference is 5.0 percentage points."
    s3.notes_slide.notes_text_frame.text = ("A synthetic closing page used to test editing. "
                                            "The claimed difference is 5.0 percentage points, "
                                            "but the example is not a real experiment.")
    prs.save(str(path))


def make_figure(path: Path):
    im = Image.new("RGB", (1100, 650), "white")
    d = ImageDraw.Draw(im)
    d.line((90, 560, 1040, 560), fill="black", width=3)
    d.line((90, 60, 90, 560), fill="black", width=3)
    vals = [70.0, 75.0]
    labels = ["Baseline", "Proposed"]
    for i, v in enumerate(vals):
        x = 250 + i * 330
        y = 560 - int(v * 5)
        d.rectangle((x, y, x + 160, 560), fill=(70, 120, 190))
        d.text((x + 40, y - 28), f"{v:.1f}%", fill="black")
        d.text((x, 580), labels[i], fill="black")
    d.text((300, 25), "Synthetic Figure 1: mean accuracy (invented data)", fill="black")
    im.save(str(path))


def write_csv(path: Path):
    with path.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Group", "n", "Mean"])
        w.writerow(["Baseline", "40", "70.0"])
        w.writerow(["Proposed", "40", "75.0"])


def build_plan():
    def claim(text, quote):
        return {"claim": text, "source": {"type": "text", "page": 1, "section": "Results",
                                           "quote": quote}}
    return {
        "schema_version": "slide-plan/1.0",
        "case_id": "synthetic-example",
        "mode": "build",
        "title": "Synthetic Example: 70.0% to 75.0%",
        "paper": "paper.md",
        "template": "template.pptx",
        "constraints": {"audience": "synthetic test", "duration_min": 3, "slide_count": 6,
                        "language": "en", "show_source_footer": True},
        "slides": [
            {
                "id": "S1", "role": "title", "layout": "Title Slide",
                "title": "Synthetic Example: 70.0% to 75.0%",
                "subtitle": "Example Author, Second Author | Synthetic test",
                "notes": "This is a synthetic example, not a research result. The two invented means are 70.0 percent and 75.0 percent. I will use it only to demonstrate the command chain from a paper to an editable deck with evidence and a rendered preview.",
                "source": {"type": "text", "page": 1, "section": "Abstract",
                           "quote": "This synthetic note exists only to exercise the SlideLedger commands."},
            },
            {
                "id": "S2", "role": "methods", "layout": "Title and Content",
                "title": "The synthetic comparison uses two groups",
                "bullets": [
                    "Baseline uses n = 40 synthetic examples.",
                    "Proposed method uses n = 40 synthetic examples.",
                    "Report the mean of three synthetic runs.",
                ],
                "notes": "The comparison is deliberately simple so the commands are easy to inspect. Both groups use 40 synthetic examples. The numbers are invented and are not designed to support a scientific claim. The next page shows the two invented means and the stated difference.",
                "claims": [
                    claim("Baseline uses n = 40 synthetic examples.",
                          "The baseline uses n = 40 examples and the proposed method uses n = 40 examples."),
                    claim("Proposed method uses n = 40 synthetic examples.",
                          "The baseline uses n = 40 examples and the proposed method uses n = 40 examples."),
                    claim("Report the mean of three synthetic runs.",
                          "We report the mean of three synthetic runs."),
                ],
            },
            {
                "id": "S3", "role": "results", "layout": "Two Content",
                "title": "The invented difference is 5.0 points",
                "bullets": [
                    "Baseline: 70.0%.",
                    "Proposed: 75.0%.",
                    "Difference: 5.0 percentage points, p = 0.02.",
                ],
                "visual": {
                    "type": "image", "path": "figure1.png",
                    "caption": "Synthetic Figure 1: mean accuracy (invented data).",
                    "alt": "Bar chart of two invented means, 70.0 and 75.0 percent.",
                    "source": {"type": "figure", "page": 1, "label": "Figure 1",
                               "quote": "Figure 1 shows the two means."},
                },
                "notes": "The figure is synthetic. The baseline mean is 70.0 percent and the proposed mean is 75.0 percent, a stated difference of 5.0 percentage points. The note also reports p equals 0.02, but the text says the example is not designed to establish significance. I would not draw a scientific conclusion from this example.",
                "claims": [
                    claim("Baseline: 70.0%.",
                          "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."),
                    claim("Proposed: 75.0%.",
                          "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."),
                    claim("Difference: 5.0 percentage points, p = 0.02.",
                          "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."),
                ],
            },
            {
                "id": "S4", "role": "results", "layout": "Title and Content",
                "title": "Table 1 repeats the invented means",
                "table": {
                    "data_path": "table1.csv", "header": True,
                    "caption": "Synthetic Table 1: invented group sizes and means.",
                    "source": {"type": "table", "page": 1, "label": "Table 1",
                               "quote": "Table 1 reports the same values."},
                },
                "notes": "This is a native editable table built from the CSV in the example folder. It repeats the same invented values as the figure: 70.0 and 75.0. The table is auto-sized and vertically centered. The audit reads the CSV copy under assets/data to trace the two means.",
                "claims": [
                    claim("Table 1 repeats the invented means.",
                          "Table 1 reports the same values."),
                ],
            },
            {
                "id": "S5", "role": "limitations", "layout": "Title and Content",
                "title": "Limitations: synthetic and narrow",
                "bullets": [
                    "Only two groups and no external validation.",
                    "The numbers are invented for interface testing.",
                    "No confidence interval is reported.",
                ],
                "notes": "The limitations are part of the example. There are only two groups, no external validation and no reported confidence interval. Every number is invented to test the command chain. I would not use this as evidence for any scientific claim.",
                "claims": [
                    claim("Only two groups and no external validation.",
                          "The example has only two groups and no external validation."),
                    claim("The numbers are invented for interface testing.",
                          "The numbers are invented for testing."),
                    claim("No confidence interval is reported.",
                          "The interval is not reported because this is a synthetic example."),
                ],
            },
            {
                "id": "S6", "role": "conclusion", "layout": "Title and Content",
                "title": "Take-home: the example is synthetic",
                "bullets": [
                    "The two means are 70.0% and 75.0%.",
                    "The difference is 5.0 percentage points.",
                    "A real conclusion would need a real dataset and independent validation.",
                ],
                "notes": "To close, this example only demonstrates the workflow. The two invented means are 70.0 and 75.0 percent, a difference of 5.0 percentage points. The limitations state that there are only two groups and no external validation. I would need a real dataset, a pre-specified analysis and independent validation before making any claim.",
                "claims": [
                    claim("The two means are 70.0% and 75.0%.",
                          "The two reported means are 70.0% and 75.0%."),
                    claim("The difference is 5.0 percentage points.",
                          "The difference is 5.0 percentage points."),
                    claim("A real conclusion would need a real dataset and independent validation.",
                          "Any real conclusion would require a real dataset, a pre-specified analysis and independent validation."),
                ],
            },
        ],
        "uncertainties": ["Synthetic example; all numbers are invented."],
        "limitations": ["Not a formal challenge case and not a scientific result."],
    }


def build_plan_v2():
    plan = copy.deepcopy(build_plan())
    plan["slides"][2]["title"] = "The invented difference is 5.0 percentage points"
    plan["slides"][2]["notes"] = plan["slides"][2]["notes"] + \
        " This revised title names the unit explicitly."
    plan["version"] = {"label": "v2", "note": "clarify the unit in the result title"}
    return plan


def edit_plan():
    return {
        "schema_version": "slide-plan/1.0",
        "case_id": "synthetic-example",
        "mode": "edit",
        "title": "Synthetic Example (edited)",
        "paper": "paper.md",
        "base_deck": "starter.pptx",
        "keep_unlisted": True,
        "constraints": {"audience": "synthetic test", "duration_min": 2, "slide_count": 5,
                        "language": "en"},
        "operations": [
            {"action": "keep", "base_index": 1, "role": "title",
             "source": {"type": "text", "page": 1, "section": "Results",
                        "quote": "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."}},
            {"action": "edit", "base_index": 2, "role": "methods",
             "title": "Synthetic methods (edited)",
             "bullets": [
                 "Baseline uses n = 40 synthetic examples.",
                 "Proposed method uses n = 40 synthetic examples.",
                 "Report the mean of three synthetic runs.",
             ],
             "notes": "This page keeps the starting-deck layout. Only the title, bullets and notes are replaced. The two groups both use 40 synthetic examples, and the example reports the mean of three synthetic runs.",
             "claims": [
                 {"claim": "Both groups use n = 40 synthetic examples.",
                  "source": {"type": "text", "page": 1, "section": "Methods",
                             "quote": "The baseline uses n = 40 examples and the proposed method uses n = 40 examples."}},
                 {"claim": "Report the mean of three synthetic runs.",
                  "source": {"type": "text", "page": 1, "section": "Methods",
                             "quote": "We report the mean of three synthetic runs."}},
             ]},
            {"action": "new", "id": "R1", "insert_after": 2, "layout": "Title and Content",
             "role": "results",
             "title": "Synthetic result (inserted)",
             "bullets": [
                 "Baseline: 70.0%.",
                 "Proposed: 75.0%.",
                 "Difference: 5.0 percentage points, p = 0.02.",
             ],
             "notes": "This page was inserted after the methods page using a starting-deck layout. The invented means are 70.0 and 75.0 percent, a difference of 5.0 percentage points. The p value is part of the synthetic note and should not be interpreted as evidence.",
             "claims": [
                 {"claim": "Baseline: 70.0%.",
                  "source": {"type": "text", "page": 1, "section": "Results",
                             "quote": "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."}},
                 {"claim": "Proposed: 75.0%.",
                  "source": {"type": "text", "page": 1, "section": "Results",
                             "quote": "The baseline reaches 70.0% accuracy, while the proposed method reaches 75.0% (difference 5.0 percentage points, p = 0.02)."}},
             ]},
            {"action": "new", "id": "L1", "insert_after": "R1", "layout": "Title and Content",
             "role": "limitations",
             "title": "Synthetic limitations (inserted)",
             "bullets": [
                 "Only two groups.",
                 "No external validation.",
                 "The numbers are invented.",
             ],
             "notes": "This page was inserted after the new result page. It states the boundaries: only two groups, no external validation and invented numbers. The example is not designed to support a scientific conclusion.",
             "claims": [
                 {"claim": "Only two groups and no external validation.",
                  "source": {"type": "text", "page": 1, "section": "Limitations",
                             "quote": "The example has only two groups and no external validation."}},
                 {"claim": "The numbers are invented.",
                  "source": {"type": "text", "page": 1, "section": "Limitations",
                             "quote": "The numbers are invented for testing."}},
             ]},
            {"action": "keep", "base_index": 3, "role": "conclusion",
             "source": {"type": "text", "page": 1, "section": "Conclusion",
                        "quote": "The difference is 5.0 percentage points."}},
        ],
        "uncertainties": ["Synthetic edit example only."],
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="_run")
    args = ap.parse_args()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    (out / "paper.md").write_text(PAPER, encoding="utf-8")
    make_template(out / "template.pptx")
    make_starter(out / "starter.pptx")
    make_figure(out / "figure1.png")
    write_csv(out / "table1.csv")
    (out / "deck_plan.json").write_text(json.dumps(build_plan(), ensure_ascii=False, indent=2) + "\n",
                                        encoding="utf-8")
    (out / "deck_plan_v2.json").write_text(json.dumps(build_plan_v2(), ensure_ascii=False, indent=2) + "\n",
                                           encoding="utf-8")
    (out / "edit_plan.json").write_text(json.dumps(edit_plan(), ensure_ascii=False, indent=2) + "\n",
                                        encoding="utf-8")
    print("Example written to", out)
    print("  paper.md  template.pptx  starter.pptx  figure1.png  table1.csv")
    print("  deck_plan.json  deck_plan_v2.json  edit_plan.json")
    print("All numbers and figures are synthetic. This is not a formal challenge case.")


if __name__ == "__main__":
    main()
