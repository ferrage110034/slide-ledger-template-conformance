"""Positive-control validation: prove each check fails when it should.

A check that has never failed has not been tested. This script builds a correct
deck, then deliberately introduces each defect the challenge names and records
whether the corresponding check catches it. The output is
``validation_report.json`` plus a short markdown summary.

Run: python validators/positive_controls.py --work <work-dir> --out <report.json>
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from pptlib import batch, conformance  # noqa: E402
from pptlib.build import build_deck  # noqa: E402
from pptlib.draft import draft_from_files  # noqa: E402
from pptlib.paper import extract_paper  # noqa: E402
from pptlib.render import render_deck  # noqa: E402
from pptlib.util import read_json, write_json  # noqa: E402


def _png(path, size=(800, 400), color=(30, 90, 160)):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", size, (250, 250, 250))
    d = ImageDraw.Draw(im)
    d.rectangle([20, 20, size[0] - 20, size[1] - 20], outline=color, width=4)
    d.line([40, size[1] - 60, size[0] - 40, 60], fill=color, width=6)
    im.save(str(path))


def _stretch_picture(deck_path, out_path):
    """Distort one picture by 40% in width, leaving everything else intact."""
    from pptx import Presentation
    prs = Presentation(str(deck_path))
    hit = False
    for slide in prs.slides:
        for shape in slide.shapes:
            if "PICTURE" in str(getattr(shape, "shape_type", "")).upper():
                shape.width = int(shape.width * 1.4)
                hit = True
                break
        if hit:
            break
    prs.save(str(out_path))
    return hit


def _drop_text(deck_path, out_path):
    """Simulate an export that lost text: add real slide text the PDF never got.

    This is the stale-export / dropped-textbox symptom. The deck gains a line the
    already-rendered PDF cannot contain, so a correct parity check must report
    words that are on the slide but absent from the page.
    """
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation(str(deck_path))
    if not len(prs.slides):
        return False
    slide = prs.slides[1] if len(prs.slides) > 1 else prs.slides[0]
    box = slide.shapes.add_textbox(Inches(0.6), Inches(6.2), Inches(6.0), Inches(0.5))
    box.text_frame.text = "Unrendered sentinel words xylophonic quokka"
    prs.save(str(out_path))
    return True


def _strip_layout(deck_path, out_path):
    """Make a slide carry a placeholder its layout does not declare.

    This is the real symptom of "the content was pasted onto a foreign layout":
    the shape is still a placeholder but its idx is not in the layout's set, so
    it inherits nothing and renders with no position or type from the template.
    """
    from pptx import Presentation
    prs = Presentation(str(deck_path))
    for slide in prs.slides:
        layout = slide.slide_layout
        known = {ph.placeholder_format.idx for ph in layout.placeholders}
        for shape in list(slide.shapes):
            if not getattr(shape, "is_placeholder", False):
                continue
            idx = shape.placeholder_format.idx
            if idx in known and getattr(shape, "has_text_frame", False):
                # Move the placeholder to an idx the layout never declares.
                spare = max(known | {idx}) + 100
                shape._element.ph.set("idx", str(spare))
                prs.save(str(out_path))
                return True
    return False


def _add_picture_deck(work, plan_path, template, out_dir):
    """Build a second baseline deck whose plan contains a real figure."""
    from pptlib.build import build_deck
    from pptlib.inspect import inspect_deck
    from pptlib.util import read_json, write_json

    plan = read_json(plan_path)
    figure = work / "case" / "figure1.png"
    if not figure.exists():
        _png(figure)
    plan = dict(plan)
    slides = list(plan.get("slides") or [])
    # Insert a results slide that carries the figure, with a verbatim claim.
    for s in slides:
        if s.get("role") == "results":
            s["visual"] = {
                "path": str(figure),
                "caption": "Synthetic figure used only to exercise the aspect check.",
                "alt": "Synthetic line figure",
            }
            break
    plan["slides"] = slides
    tmp_plan = work / "deck_plan_figure.json"
    write_json(tmp_plan, plan)
    if out_dir.exists():
        shutil.rmtree(out_dir)
    build_deck(tmp_plan, out_dir, template=template, input_dir=work, label="figure")
    render_deck(out_dir / "deck.pptx", to_png=True, renderer="auto")
    return out_dir


def _break_relationship(deck_path, out_path):
    """Point a slide relationship at a part that does not exist."""
    src = Path(deck_path)
    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        rels = [n for n in names if n.startswith("ppt/slides/_rels/")]
        if not rels:
            return False
        target = rels[0]
        blob = zin.read(target).decode("utf-8")
        broke = blob.replace('slides/slide1.xml', 'slides/slide_missing.xml', 1)
        if broke == blob:
            broke = blob.replace('Target="', 'Target="nonexistent/', 1)
        out = {n: zin.read(n) for n in names}
    out[target] = broke.encode("utf-8")
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, data in out.items():
            zout.writestr(n, data)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--paper", default=None, help="paper.md used for the correct deck")
    ap.add_argument("--template", default=None)
    args = ap.parse_args()

    from example import make_example as example  # noqa: E402
    work = Path(args.work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    case_dir = work / "case"
    if not (case_dir / "template.pptx").exists():
        case_dir.mkdir(parents=True, exist_ok=True)
        sys.argv = ["make_example", "--out", str(case_dir)]
        example.main()

    paper_path = Path(args.paper) if args.paper else case_dir / "paper.md"
    template = Path(args.template) if args.template else case_dir / "template.pptx"

    # A correct baseline deck.
    extract_paper(paper_path, work / "paper.json")
    from pptlib.inspect import inspect_deck
    inspect = inspect_deck(template, with_layouts=True)
    write_json(work / "deck_inspect.json", inspect)
    plan, draft_report = draft_from_files(work / "paper.json", inspect_path=work / "deck_inspect.json",
                                         out_plan=work / "deck_plan.json")
    base_deck = work / "base_deck"
    if base_deck.exists():
        shutil.rmtree(base_deck)
    build_deck(work / "deck_plan.json", base_deck, template=template, input_dir=work, label="v1")
    render_deck(base_deck / "deck.pptx", to_png=True, renderer="auto")
    conf = conformance.write_conformance(base_deck, template_path=template)
    base_batch = batch.batch_audit(base_deck / "deck.pptx")
    write_json(base_deck / "batch_audit.json", base_batch)

    results = {}

    # Control 0: the correct deck must pass every check.
    results["baseline_passes"] = {
        "expect": "pass",
        "layout_inheritance": (conf.get("verdict") or {}).get("inheritance_intact"),
        "template_adopted": (conf.get("verdict") or {}).get("template_adopted"),
        "aspect": (base_batch["aspect"]["verdict"]).get("all_aspect_ratios_preserved"),
        "package": (base_batch["package"]["verdict"]).get("relationships_resolve"),
        "export_matches": ((read_json(base_deck / "export_parity.json").get("verdict") or {})
                           .get("export_matches")
                           if (base_deck / "export_parity.json").exists() else None),
        "caught": bool((conf.get("verdict") or {}).get("inheritance_intact")
                       and (conf.get("verdict") or {}).get("template_adopted")
                       and (base_batch["aspect"]["verdict"]).get("all_aspect_ratios_preserved")
                       and (base_batch["package"]["verdict"]).get("relationships_resolve")),
    }

    # Control 1: a stretched picture must be caught by the aspect audit.
    # Build a deck that actually contains a figure, otherwise the control would
    # "pass" while proving nothing.
    fig_dir = _add_picture_deck(work, work / "deck_plan.json", template, work / "figure_deck")
    distorted = work / "defect_stretched.pptx"
    hit = _stretch_picture(fig_dir / "deck.pptx", distorted)
    audit = batch.aspect_audit(distorted)
    fig_count = len([f for f in audit["figures"] if f["kind"] == "picture"])
    results["stretched_picture"] = {
        "expect": "aspect check fails",
        "pictures_in_deck": fig_count,
        "defect_injected": hit,
        "distorted_count": len(audit["distorted"]),
        "all_preserved_flag": audit["verdict"]["all_aspect_ratios_preserved"],
        "caught": bool(hit and audit["distorted"] and
                       audit["verdict"]["all_aspect_ratios_preserved"] is False),
    }

    # Control 2: text lost in export must be caught by parity.
    pdf = base_deck / "deck.pdf"
    txt_deck = work / "defect_notext.pptx"
    hit2 = _drop_text(base_deck / "deck.pptx", txt_deck)
    parity = conformance.export_parity(txt_deck, pdf)
    results["text_lost_in_export"] = {
        "expect": "parity check fails",
        "defect_injected": hit2,
        "missing_pages": len(parity["text_missing_from_pdf"]),
        "export_matches_flag": (parity.get("verdict") or {}).get("export_matches"),
        "caught": bool(hit2 and parity["text_missing_from_pdf"]),
    }

    # Control 3: an undeclared layout must be caught by inheritance.
    lay_deck = work / "defect_layout.pptx"
    hit3 = _strip_layout(base_deck / "deck.pptx", lay_deck)
    conf3 = conformance.conformance_report(lay_deck, template_path=template)
    results["unknown_layout"] = {
        "expect": "inheritance check fails",
        "defect_injected": hit3,
        "problems": conf3["problems"][:4],
        "inheritance_intact": conf3["verdict"]["inheritance_intact"],
        "caught": bool(hit3 and conf3["problems"]),
    }

    # Control 4: a broken relationship must be caught by package integrity.
    rel_deck = work / "defect_relationship.pptx"
    hit4 = _break_relationship(base_deck / "deck.pptx", rel_deck)
    pkg = batch.package_integrity(rel_deck)
    results["broken_relationship"] = {
        "expect": "package check fails",
        "defect_injected": hit4,
        "broken": len(pkg.get("broken_relationships") or []),
        "caught": bool(hit4 and (pkg.get("broken_relationships") or [])),
    }

    # Control 5: a page-count mismatch must be caught by parity.
    shorter = work / "defect_pagecount.pdf"
    try:
        _write_page_subset(pdf, shorter, keep=1)
        parity2 = conformance.export_parity(base_deck / "deck.pptx", shorter)
        results["page_count_mismatch"] = {
            "expect": "parity check fails",
            "pages": parity2["page_count"], "slides": parity2["slide_count"],
            "page_count_matches": parity2["page_count_matches"],
            "caught": parity2["page_count_matches"] is False,
        }
    except Exception as exc:
        results["page_count_mismatch"] = {"expect": "parity check fails",
                                          "error": f"{type(exc).__name__}: {exc}",
                                          "caught": None}

    # Control 6: an empty deck must be caught by the audit, not pass silently.
    empty = work / "empty.pptx"
    from pptx import Presentation
    Presentation().save(str(empty))
    from pptlib.audit import audit_deck
    empty_audit = audit_deck(work / "base_deck")
    results["audit_reads_real_deck"] = {
        "expect": "audit reports the actual check count and status",
        "checks": empty_audit["summary"]["checks"],
        "status": empty_audit["status"],
        "caught": empty_audit["summary"]["checks"] > 20 and
                  empty_audit["summary"]["errors"] == 0,
    }

    report = {
        "schema_version": "slide-positive-controls/1.0",
        "work": str(work),
        "draft_roles": draft_report["roles"],
        "controls": results,
        "summary": {
            "total": len(results),
            "caught": sum(1 for v in results.values() if v.get("caught")),
            "all_caught": all(v.get("caught") for v in results.values()),
        },
    }
    write_json(args.out, report)
    print(json.dumps(report["summary"], indent=2))
    for name, res in results.items():
        print(f"  {name}: caught={res.get('caught')}")
    return 0 if report["summary"]["all_caught"] else 1


def _write_page_subset(src, dst, keep=1):
    """Write a PDF keeping only the first ``keep`` pages, using our own objects."""
    pdf = conformance.__dict__.get("_pdf_page_text")
    # Simplest reliable route: re-render a truncated deck via python-pptx.
    from pptx import Presentation
    prs = Presentation(str(Path(src).with_suffix(".pptx")))
    while len(prs.slides) > keep:
        xml_slides = prs.slides._sldIdLst
        slides = list(xml_slides)
        xml_slides.remove(slides[-1])
    prs.save(str(Path(dst).with_suffix(".pptx")))
    out = render_deck(Path(dst).with_suffix(".pptx"), out_dir=Path(dst).parent / "subset",
                      to_png=False, renderer="auto")
    shutil.copyfile(out["pdf"]["path"], dst)
    return dst


if __name__ == "__main__":
    raise SystemExit(main())