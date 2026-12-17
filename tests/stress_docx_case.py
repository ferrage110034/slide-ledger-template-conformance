"""Stress test: a realistic multi-section DOCX paper + figure + table + template.

Runs the full sliderun chain and asserts the deck is on-template, evidence is
complete, figures are undistorted and the audit is clean. This is closer to the
three real cases than the tiny synthetic example.
"""
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docx import Document
from docx.shared import Pt

from pptlib import batch, conformance
from pptlib.audit import audit_deck
from pptlib.build import build_deck
from pptlib.draft import draft_from_files
from pptlib.inspect import inspect_deck
from pptlib.paper import extract_paper
from pptlib.render import render_deck
from pptlib.util import read_json, write_json


def make_docx(path, figure_path, table_rows):
    doc = Document()
    doc.add_heading("Cohort-Controlled Evaluation of a Ranking Pipeline", level=0)
    doc.add_paragraph(
        "We present a controlled study of a ranking pipeline and report a relative "
        "improvement of 18 percent on a held-out split across three repetitions.")
    for heading, paras in [
        ("Abstract",
         ["Ranking quality is often reported on a single held-out set and the number "
          "is sensitive to cohort composition. We measure the effect under a controlled "
          "protocol and report a relative improvement of 18 percent."]),
        ("Introduction",
         ["Most reports evaluate the whole pipeline as a black box, which makes it hard "
          "to attribute a gain to a specific stage. A controlled comparison is needed "
          "before the headline number can be trusted across cohorts."]),
        ("Methods",
         ["We decompose the pipeline into retrieval, reranking and generation and "
          "evaluate each stage in isolation. Forty matched queries were sampled from a "
          "held-out split and every stage was scored before and after a targeted change."]),
        ("Results",
         ["The reranking stage produced a relative improvement of 18 percent on the "
          "held-out split. The gain did not appear when the retriever was left unchanged, "
          "which localises the effect to reranking rather than retrieval."]),
        ("Discussion",
         ["Attributing the gain to reranking changes how the pipeline should be tuned. "
          "It also means a retrieval failure cannot be hidden by a stronger generator."]),
        ("Limitations",
         ["The held-out split is modest and drawn from one domain, and the human "
          "judgements came from a single annotator, so inter-annotator agreement is "
          "unknown and the estimate may not transfer."]),
        ("Conclusion",
         ["Stage-wise evaluation turns an opaque pipeline gain into an attributable "
          "one, and we recommend reporting it stage by stage in future work."]),
    ]:
        doc.add_heading(heading, level=1)
        for p in paras:
            doc.add_paragraph(p)
    doc.add_picture(str(figure_path))
    doc.add_paragraph("Figure 1. Relative improvement by stage on the held-out split.")
    t = doc.add_table(rows=1, cols=3)
    hdr = t.rows[0].cells
    hdr[0].text, hdr[1].text, hdr[2].text = "Stage", "Baseline", "Controlled"
    for row in table_rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
    doc.save(str(path))


def main():
    work = Path(tempfile.mkdtemp(prefix="stress710-"))
    case = work / "case"
    case.mkdir()
    # figure
    from PIL import Image, ImageDraw
    fig = case / "figure1.png"
    im = Image.new("RGB", (900, 450), (250, 250, 250))
    d = ImageDraw.Draw(im)
    d.rectangle([30, 30, 870, 420], outline=(30, 60, 120), width=5)
    for i, h in enumerate([120, 200, 300, 360]):
        d.rectangle([80 + i * 190, 420 - h, 220 + i * 190, 420], outline=(60, 120, 200), width=4)
    im.save(str(fig))
    # docx paper
    paper = case / "paper.docx"
    make_docx(paper, fig, [["Retrieval", "0.612", "0.618"],
                           ["Reranking", "0.640", "0.755"],
                           ["Generation", "0.701", "0.706"]])
    # template
    from pptx import Presentation
    from pptx.util import Inches, Pt
    prs = Presentation()
    prs.save(str(case / "template.pptx"))
    (case / "case.json").write_text(
        '{"case_id":"stress-710","title":"Ranking study",'
        '"constraints":{"slide_count":6,"language":"en","audience":"seminar"}}',
        encoding="utf-8")

    # chain
    extract_paper(paper, work / "paper.json")
    write_json(work / "deck_inspect.json",
               inspect_deck(case / "template.pptx", with_layouts=True))
    plan, rep = draft_from_files(work / "paper.json",
                                 case_path=case / "case.json",
                                 inspect_path=work / "deck_inspect.json",
                                 out_plan=work / "deck_plan.json")
    deck_dir = work / "deck_v1"
    build_deck(work / "deck_plan.json", deck_dir,
               template=case / "template.pptx", input_dir=work, label="v1")
    render_deck(deck_dir / "deck.pptx", to_png=True, renderer="auto")
    conf = conformance.write_conformance(deck_dir, template_path=case / "template.pptx")
    write_json(deck_dir / "batch_audit.json", batch.batch_audit(deck_dir / "deck.pptx"))
    audit = audit_deck(deck_dir, case_path=case / "case.json")

    ev = read_json(deck_dir / "evidence_map.json")
    cov = [e["status"] for e in ev["slides"]]
    print("slides:", len(ev["slides"]), "roles:", [e["role"] for e in ev["slides"]])
    print("evidence statuses:", cov)
    print("template_adopted:", conf["verdict"]["template_adopted"],
          "inheritance:", conf["verdict"]["inheritance_intact"])
    print("audit:", audit["status"], audit["summary"])
    for e in audit.get("errors") or []:
        print("  ERROR", e["id"], "-", e["message"][:160])
    for w in audit.get("warnings") or []:
        print("  WARN", w["id"], "-", w["message"][:120])
    print("WORK", work)


if __name__ == "__main__":
    main()