#!/usr/bin/env python3
"""One-command end-to-end run: paper + template -> pptx + PDF + evidence.

This is the script the Skill's SKILL.md tells an agent to run, and what a third
party re-runs to confirm a deck. It is deliberately linear so every step's
artifact is on disk and inspectable:

  discover -> paper extract -> inspect template -> draft plan -> build
  -> render -> conformance -> consistency -> audit -> publish

Failures are recorded per step and the run continues where it can, so a partial
deliverable is always produced with the failing step named.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from pptlib import batch, conformance, draft  # noqa: E402
from pptlib.audit import audit_deck  # noqa: E402
from pptlib.build import build_deck  # noqa: E402
from pptlib.inspect import inspect_deck  # noqa: E402
from pptlib.paper import extract_paper  # noqa: E402
from pptlib.publish import publish_deck  # noqa: E402
from pptlib.render import render_deck  # noqa: E402
from pptlib.util import read_json, write_json, write_text  # noqa: E402


def _find_one(root, suffixes, prefer=()):
    """Pick the most likely input of a kind, honouring a filename preference."""
    root = Path(root)
    hits = [p for p in sorted(root.rglob("*"))
            if p.is_file() and p.suffix.lower() in suffixes
            and not any(part.startswith(".") for part in p.relative_to(root).parts)]
    for term in prefer:
        for p in hits:
            if term in p.name.lower():
                return p
    return hits[0] if hits else None


def run(input_dir, work_dir, output_dir, template=None, starter=None, paper=None,
        case=None, max_slides=None, language=None, mode="build", renderer="auto",
        publish=True):
    input_dir = Path(input_dir).resolve()
    # Accept either the input directory or a path to case.json (some harnesses
    # pass the case file directly). Derive the true input dir so sibling files
    # (paper, template) are still found.
    if input_dir.is_file():
        if case is None and input_dir.suffix.lower() == ".json":
            case = str(input_dir)
        input_dir = input_dir.parent
    work_dir = Path(work_dir).resolve()
    output_dir = Path(output_dir).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    steps = []
    t0 = time.time()

    def step(name, fn):
        started = time.time()
        try:
            value = fn()
            steps.append({"step": name, "status": "ok",
                          "seconds": round(time.time() - started, 2)})
            return value
        except Exception as exc:
            steps.append({"step": name, "status": "failed",
                          "error": f"{type(exc).__name__}: {exc}",
                          "seconds": round(time.time() - started, 2)})
            return None

    case_path = Path(case) if case else (input_dir / "case.json"
                                         if (input_dir / "case.json").exists() else None)
    case_data = read_json(case_path) if case_path else {}

    paper_path = Path(paper) if paper else _find_one(
        input_dir, {".pdf", ".docx", ".txt", ".md", ".markdown"}, prefer=("paper", "article", "manuscript"))
    template_path = Path(template) if template else _find_one(
        input_dir, {".pptx", ".potx"}, prefer=("template", "master"))
    starter_path = Path(starter) if starter else _find_one(
        input_dir, {".pptx", ".potx"}, prefer=("starter", "starting", "draft", "current"))

    if not paper_path:
        raise SystemExit(f"no paper-like file found under {input_dir}")

    paper_json = work_dir / "paper.json"
    step("paper_extract", lambda: extract_paper(paper_path, paper_json))

    inspect_path = work_dir / "deck_inspect.json"
    inspect_data = step("inspect_template",
                        lambda: inspect_deck(template_path, with_layouts=True)
                        if template_path else inspect_deck(starter_path, with_layouts=True)
                        if starter_path else {"layouts": []})
    if inspect_data:
        write_json(inspect_path, inspect_data)

    plan_path = work_dir / "deck_plan.json"
    plan = step("draft_plan", lambda: draft.draft_from_files(
        paper_json, case_path=case_path, inspect_path=inspect_path,
        out_plan=plan_path, max_slides=max_slides, language=language)[0])

    if plan is not None and mode == "edit" and starter_path:
        # In edit mode the drafted content is applied to the starting deck: the
        # cover is kept from the starting deck, the rest replaces its pages.
        plan = dict(plan)
        plan["mode"] = "edit"
        plan["base_deck"] = str(starter_path)
        plan["keep_unlisted"] = False
        write_json(plan_path, plan)

    deck_v1 = work_dir / "deck_v1"
    if deck_v1.exists():
        shutil.rmtree(deck_v1)
    build_ok = step("build", lambda: build_deck(
        plan_path, deck_v1,
        template=template_path if mode == "build" else None,
        base=starter_path if mode == "edit" else None,
        case_path=case_path, input_dir=input_dir, label="v1"))

    render_ok = step("render", lambda: render_deck(deck_v1 / "deck.pptx", to_png=True,
                                                   renderer=renderer))
    step("conformance", lambda: conformance.write_conformance(
        deck_v1, template_path=template_path if mode == "build" else None,
        base_path=starter_path if mode == "edit" else None))
    step("consistency", lambda: write_json(
        deck_v1 / "batch_audit.json", batch.batch_audit(deck_v1 / "deck.pptx")))
    audit = step("audit", lambda: audit_deck(deck_v1, case_path=case_path))

    published = None
    if publish:
        published = step("publish", lambda: publish_deck(
            deck_v1, case_path, output_dir, history_dirs=None))

    summary = {
        "schema_version": "slide-run/1.0",
        "input_dir": str(input_dir),
        "work_dir": str(work_dir),
        "output_dir": str(output_dir),
        "inputs": {"paper": str(paper_path), "template": str(template_path) if template_path else None,
                   "starting_deck": str(starter_path) if starter_path else None,
                   "case": str(case_path) if case_path else None},
        "mode": mode,
        "steps": steps,
        "audit": audit,
        "total_seconds": round(time.time() - t0, 2),
        "status": "success" if all(s["status"] == "ok" for s in steps) else "partial",
    }
    write_json(work_dir / "run_report.json", summary)
    return summary


def main():
    ap = argparse.ArgumentParser(description="SlideLedger end-to-end run")
    ap.add_argument("--input", required=True, help="case input directory")
    ap.add_argument("--work", required=True, help="intermediate work directory")
    ap.add_argument("--out", required=True, help="final output directory")
    ap.add_argument("--template", default=None)
    ap.add_argument("--starter", default=None)
    ap.add_argument("--paper", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--mode", default="build", choices=["build", "edit"])
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--language", default=None)
    ap.add_argument("--renderer", default="auto")
    ap.add_argument("--no-publish", action="store_true")
    args = ap.parse_args()
    summary = run(args.input, args.work, args.out, template=args.template,
                  starter=args.starter, paper=args.paper, case=args.case,
                  max_slides=args.max_slides, language=args.language,
                  mode=args.mode, renderer=args.renderer,
                  publish=not args.no_publish)
    print(json.dumps({"status": summary["status"],
                      "steps": [{"step": s["step"], "status": s["status"],
                                 "error": s.get("error")} for s in summary["steps"]],
                      "audit": (summary.get("audit") or {}).get("summary")}, indent=2))
    return 0 if summary["status"] == "success" else 1


if __name__ == "__main__":
    raise SystemExit(main())