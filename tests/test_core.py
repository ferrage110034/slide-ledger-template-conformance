"""Fast verification of SlideLedger's core, evidence, contract and build paths."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from pptlib.audit import contract_keys, contract_report
from pptlib.build import build_deck
from pptlib.evidence import build_evidence_entry
from pptlib.util import normalize_for_match, text_units
from pptlib.versioning import diff_decks


class CoreTests(unittest.TestCase):
    def test_normalization_and_width(self):
        self.assertEqual(normalize_for_match("alpha-\nbeta"), "alphabeta")
        self.assertGreater(text_units("中文"), text_units("ab"))

    def test_contract_detection(self):
        case = {"case_id": "x", "output_contract": {"case_id": "string", "status": "string",
                                                     "items": "list of objects"}}
        keys = contract_keys(case["output_contract"])
        self.assertEqual([k["name"] for k in keys], ["case_id", "status", "items"])
        report = contract_report({"case_id": "x", "status": "success", "items": "not-a-list"}, case)
        self.assertIn("items: expected list, got str", report["type_warnings"])
        self.assertEqual(report["missing"], [])

    def test_evidence_entry(self):
        plan = {
            "title": "A claim",
            "bullets": ["first point", "second point"],
            "notes": "A talk track with enough words for the audit.",
            "claims": [{"claim": "first point", "source": {"type": "text", "page": 2,
                                                           "quote": "Exact source"}}],
        }
        entry = build_evidence_entry(plan, 1, "S1", "results", "A claim", "Title and Content",
                                     action="new", notes=plan["notes"])
        self.assertEqual(entry["status"], "partial")
        self.assertIn("second point", entry["unmapped_text"])
        self.assertEqual(entry["claims"][0]["claim"], "first point")
        self.assertTrue(entry["notes_present"])

    def test_build_small_deck(self):
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("python-pptx is not installed")
        with tempfile.TemporaryDirectory(prefix="slide-test-") as td:
            tmp = Path(td)
            (tmp / "paper.md").write_text(
                "# Title\n\n## Results\nThis is the exact source sentence. The value is 42.\n",
                encoding="utf-8")
            prs = Presentation()
            prs.save(str(tmp / "template.pptx"))
            plan = {
                "schema_version": "slide-plan/1.0", "case_id": "unit-test", "mode": "build",
                "paper": "paper.md", "template": "template.pptx",
                "constraints": {"slide_count": 2, "show_source_footer": True},
                "slides": [
                    {"id": "S1", "role": "title", "layout": "Title Slide",
                     "title": "A unit test deck",
                     "notes": "Opening narration for a unit test deck with enough words to pass the notes check.",
                     "source": {"type": "text", "page": 1, "quote": "This is the exact source sentence."}},
                    {"id": "S2", "role": "results", "layout": "Title and Content",
                     "title": "The value is 42",
                     "bullets": ["The exact source sentence.", "The value is 42."],
                     "notes": "This talk track explains the exact source sentence and the reported value of 42 for the unit test.",
                     "claims": [{"claim": "The value is 42.",
                                 "source": {"type": "text", "page": 1,
                                            "quote": "This is the exact source sentence. The value is 42."}}]},
                ],
            }
            plan_path = tmp / "plan.json"
            plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
            out = tmp / "deck"
            result = build_deck(plan_path, out, input_dir=tmp)
            self.assertEqual(result["slide_count"], 2)
            self.assertTrue((out / "deck.pptx").exists())
            self.assertTrue((out / "evidence_map.json").exists())
            self.assertEqual(result["evidence_summary"]["complete"], 0)
            self.assertEqual(result["evidence_summary"]["mapped"], 1)

    def test_diff_detects_modification(self):
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("python-pptx is not installed")
        with tempfile.TemporaryDirectory(prefix="slide-diff-") as td:
            tmp = Path(td)
            a = Presentation()
            s = a.slides.add_slide(a.slide_layouts[1])
            s.shapes.title.text = "Old title"
            a.save(str(tmp / "a.pptx"))
            b = Presentation()
            s = b.slides.add_slide(b.slide_layouts[1])
            s.shapes.title.text = "New title"
            b.save(str(tmp / "b.pptx"))
            d = diff_decks(tmp / "a.pptx", tmp / "b.pptx")
            self.assertEqual(d["summary"]["modified"], 1)
            self.assertTrue(d["theme_preserved"])
            self.assertEqual(d["modified"][0]["changed"][0], "title")


if __name__ == "__main__":
    unittest.main()
