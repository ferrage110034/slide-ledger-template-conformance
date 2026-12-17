"""Tests for the draft, conformance, batch and PDF-parser modules.

These are unit tests over small synthetic inputs, not case results. They exist to
pin the behaviour the checks claim: a verbatim claim verifies, a distorted
figure fails, a lost text run fails, and the builtin PDF parser reads text that
the third-party tools would have read.
"""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))

from pptlib import batch, conformance, draft  # noqa: E402
from pptlib.util import read_json, write_json  # noqa: E402


def _make_deck(path, n_slides=3, picture=False):
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    layout = prs.slide_layouts[1]
    for i in range(n_slides):
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = f"Slide {i + 1} title"
        body = slide.placeholders[1]
        body.text = f"Body text number {i + 1}"
        for p in body.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(20)
        slide.notes_slide.notes_text_frame.text = "Notes for slide %d." % (i + 1)
        if picture and i == 0:
            from PIL import Image
            img = Path(path).parent / "fig.png"
            Image.new("RGB", (600, 300), (200, 220, 240)).save(str(img))
            slide.shapes.add_picture(str(img), Inches(1), Inches(4), Inches(3), Inches(1.5))
    prs.save(str(path))
    return path


class DraftTests(unittest.TestCase):
    def test_verbatim_claims_and_gap_reporting(self):
        paper = {
            "source": {"path": "p.md", "name": "p.md"},
            "pages": [
                {"page": 1, "text": "# Title Here\nAbstract\nWe test a thing. It works well."},
                {"page": 2, "text": "Methods\nWe ran forty trials on the first dataset. "
                                   "Each trial used a fixed seed for reproducibility."},
                {"page": 3, "text": "Results\nThe method improved accuracy by 12 percent "
                                   "over the baseline across all trials."},
            ],
        }
        plan, report = draft.draft_plan(paper, {"case_id": "c1"}, {"layouts": []})
        self.assertGreaterEqual(len(plan["slides"]), 3)
        # Every claim must be a sentence that really occurs in its cited page.
        pages = {p["page"]: p["text"] for p in paper["pages"]}
        for slide in plan["slides"]:
            for claim in slide.get("claims") or []:
                src = claim["source"]
                self.assertIn(src["page"], pages)
                self.assertIn(src["quote"][:40], pages[src["page"]])
        # A role with no source section is reported, not invented.
        self.assertIn("limitations", report["fallback_roles"])

    def test_no_sections_still_reports_gap(self):
        paper = {"source": {"path": "x"}, "pages": [{"page": 1, "text": ""}]}
        plan, report = draft.draft_plan(paper, {"case_id": "c2"}, {})
        self.assertTrue(report["gaps"])
        self.assertEqual(len(plan["slides"]), 1)  # only the cover survives

    def test_fixed_slide_budget_is_honoured(self):
        text = "\n".join([
            "Abstract", "A short abstract sentence about the study and its purpose.",
            "Introduction", "We study a question that matters for the field today.",
            "Methods", "We used a controlled design with forty independent samples.",
            "Results", "The measured effect was 12 percent with a narrow interval.",
            "Limitations", "The sample is small and comes from a single site only.",
            "Conclusion", "The finding supports the main hypothesis of the study.",
        ])
        paper = {"source": {"path": "p"}, "pages": [{"page": 1, "text": text}]}
        plan, _ = draft.draft_plan(paper, {"case_id": "c3",
                                           "constraints": {"slide_count": 4}}, {})
        self.assertEqual(len(plan["slides"]), 4)


class ConformanceTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="sl-test-"))

    def test_template_of_a_fresh_deck_is_preserved(self):
        deck = _make_deck(self.tmp / "deck.pptx")
        conf = conformance.conformance_report(deck, template_path=deck)
        # Comparing a deck with itself is the strictest case: everything survives.
        self.assertTrue(conf["verdict"]["template_adopted"])
        self.assertTrue(conf["verdict"]["inheritance_intact"])

    def test_orphan_placeholder_fails_inheritance(self):
        deck = _make_deck(self.tmp / "deck.pptx")
        from pptx import Presentation
        prs = Presentation(str(deck))
        slide = prs.slides[0]
        layout_idx = {ph.placeholder_format.idx for ph in slide.slide_layout.placeholders}
        body = [sh for sh in slide.shapes if getattr(sh, "is_placeholder", False)][-1]
        body._element.ph.set("idx", str(max(layout_idx) + 50))
        out = self.tmp / "orphan.pptx"
        prs.save(str(out))
        conf = conformance.conformance_report(out)
        self.assertFalse(conf["verdict"]["inheritance_intact"])
        self.assertTrue(conf["problems"])

    def test_page_count_mismatch_is_reported(self):
        deck = _make_deck(self.tmp / "deck.pptx", n_slides=3)
        pdf = self.tmp / "fake.pdf"
        pdf.write_bytes(b"%PDF-1.4\n%%EOF\n")
        par = conformance.export_parity(deck, pdf)
        # An unreadable export is not a pass.
        self.assertFalse(par["verdict"]["export_matches"])
        self.assertFalse(par["page_count_matches"])
        self.assertTrue(par["pdf_unreadable"])


class BatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="sl-batch-"))

    def test_clean_deck_has_no_distortion(self):
        deck = _make_deck(self.tmp / "deck.pptx", picture=True)
        audit = batch.aspect_audit(deck)
        self.assertTrue(audit["figures"])
        self.assertTrue(audit["verdict"]["all_aspect_ratios_preserved"])

    def test_stretched_picture_is_caught(self):
        deck = _make_deck(self.tmp / "deck.pptx", picture=True)
        from pptx import Presentation
        prs = Presentation(str(deck))
        for slide in prs.slides:
            for shape in slide.shapes:
                if "PICTURE" in str(getattr(shape, "shape_type", "")).upper():
                    shape.width = int(shape.width * 1.5)
        out = self.tmp / "stretched.pptx"
        prs.save(str(out))
        audit = batch.aspect_audit(out)
        self.assertFalse(audit["verdict"]["all_aspect_ratios_preserved"])
        self.assertTrue(audit["distorted"])

    def test_fit_box_never_changes_ratio(self):
        left, top, w, h = batch.fit_box((0, 0, 400, 100), (800, 200))
        self.assertAlmostEqual(w / h, 4.0, places=3)
        # Contained: the box is centred, not stretched.
        left2, top2, w2, h2 = batch.fit_box((0, 0, 100, 400), (800, 200))
        self.assertAlmostEqual(w2 / h2, 4.0, places=3)
        self.assertLessEqual(h2, 400)
        self.assertGreaterEqual(left2, 0)
        self.assertGreaterEqual(top2, 0)

    def test_broken_relationship_is_caught(self):
        deck = _make_deck(self.tmp / "deck.pptx")
        out = self.tmp / "broken.pptx"
        with zipfile.ZipFile(deck) as zin:
            names = zin.namelist()
            data = {n: zin.read(n) for n in names}
        rel = next(n for n in names if n.startswith("ppt/slides/_rels/"))
        # Point the layout relationship at a part that does not exist.
        original = data[rel].decode("utf-8")
        broken = original.replace("../slideLayouts/slideLayout", "../slideLayouts/gone")
        self.assertNotEqual(original, broken, "test did not modify the relationship")
        data[rel] = broken.encode("utf-8")
        with zipfile.ZipFile(out, "w") as zout:
            for n, blob in data.items():
                zout.writestr(n, blob)
        pkg = batch.package_integrity(out)
        self.assertTrue(pkg["broken_relationships"])

    def test_layout_drift_is_caught(self):
        deck = _make_deck(self.tmp / "deck.pptx", n_slides=3)
        from pptx import Presentation
        from pptx.util import Inches
        prs = Presentation(str(deck))
        # Move one title far from where the other pages put theirs.
        prs.slides[1].shapes.title.top = Inches(2.5)
        out = self.tmp / "drift.pptx"
        prs.save(str(out))
        laid = batch.layout_consistency(out)
        self.assertTrue(laid["drift"])
        self.assertFalse(laid["verdict"]["title_band_consistent"])


class PdfTextTests(unittest.TestCase):
    def test_builtin_parser_reads_exported_text(self):
        from pptlib.pdftext import extract_text
        tmp = Path(tempfile.mkdtemp(prefix="sl-pdf-"))
        deck = _make_deck(tmp / "deck.pptx", n_slides=2)
        # Render with whatever is available; skip honestly if nothing is.
        from pptlib.render import render_deck
        out = render_deck(deck, to_png=False, renderer="auto")
        if out.get("status") != "success":
            self.skipTest("no PPTX renderer available on this machine")
        pages, report = extract_text(out["pdf"]["path"])
        self.assertEqual(report["page_count"], 2)
        joined = " ".join(pages).lower()
        self.assertIn("body text", joined)


if __name__ == "__main__":
    unittest.main()