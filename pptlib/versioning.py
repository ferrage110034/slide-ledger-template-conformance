"""Deck version comparison and rendering-aware history records."""
from __future__ import annotations

import difflib
import hashlib
import json
from pathlib import Path

from .util import file_record, norm_space, read_json, sha256_bytes, write_json, write_text


def _iter_shapes(shapes):
    for sh in shapes:
        yield sh
        try:
            if sh.shape_type is not None and "GROUP" in str(sh.shape_type).upper():
                yield from _iter_shapes(sh.shapes)
        except Exception:
            pass


def _chart_signature(sh):
    try:
        chart = sh.chart
        title = ""
        if chart.has_title and chart.chart_title.has_text_frame:
            title = chart.chart_title.text_frame.text
        series = []
        for s in chart.series:
            try:
                values = [round(float(v), 6) if v is not None else None for v in s.values]
            except Exception:
                values = []
            series.append({"name": s.name, "values": values})
        cats = []
        try:
            cats = [str(c.label) for c in chart.plots[0].categories]
        except Exception:
            pass
        return {"title": norm_space(title), "categories": cats, "series": series}
    except Exception:
        return {"error": "chart signature unavailable"}


def slide_fingerprint(slide):
    title = ""
    try:
        if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
            title = slide.shapes.title.text_frame.text
    except Exception:
        pass
    texts = []
    images = []
    tables = []
    charts = []
    shapes_meta = []
    for sh in _iter_shapes(slide.shapes):
        try:
            shapes_meta.append({"name": sh.name, "type": str(sh.shape_type)})
        except Exception:
            pass
        if getattr(sh, "has_text_frame", False):
            texts.append(sh.text_frame.text or "")
        if getattr(sh, "has_table", False):
            tables.append([[cell.text for cell in row.cells] for row in sh.table.rows])
        if getattr(sh, "has_chart", False):
            charts.append(_chart_signature(sh))
        try:
            if "PICTURE" in str(getattr(sh, "shape_type", "")).upper() and hasattr(sh, "image"):
                images.append(sha256_bytes(sh.image.blob))
        except Exception:
            pass
    notes = ""
    try:
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        pass
    text = "\n".join(t for t in texts if t)
    layout = ""
    try:
        layout = slide.slide_layout.name
    except Exception:
        pass
    fp_obj = {
        "layout": layout, "title": norm_space(title), "text": norm_space(text),
        "notes": norm_space(notes), "images": sorted(images), "tables": tables,
        "charts": charts, "shapes": sorted(shapes_meta, key=lambda x: x["name"]),
    }
    shape_hash = hashlib.sha256(json.dumps(fp_obj, ensure_ascii=False, sort_keys=True,
                                            default=str).encode("utf-8")).hexdigest()
    return {
        "index": None,
        "slide_id": getattr(slide, "slide_id", None),
        "layout": layout,
        "title": norm_space(title),
        "text": text,
        "notes": notes,
        "images": sorted(images),
        "tables": tables,
        "charts": charts,
        "shapes": shapes_meta,
        "fingerprint": shape_hash,
    }


def deck_summary(path):
    from pptx import Presentation
    prs = Presentation(str(path))
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        s = slide_fingerprint(slide)
        s["index"] = i
        slides.append(s)
    return {
        "path": str(path),
        "file": file_record(path),
        "slide_count": len(slides),
        "slide_size": [int(prs.slide_width), int(prs.slide_height)],
        "master_count": len(prs.slide_masters),
        "layout_count": len(prs.slide_layouts),
        "theme": _theme_hash(path),
        "slides": slides,
    }


def _theme_hash(path):
    import zipfile
    try:
        with zipfile.ZipFile(path) as zf:
            blobs = []
            for name in sorted(zf.namelist()):
                if name.startswith("ppt/theme/theme") and name.endswith(".xml"):
                    blobs.append(zf.read(name))
            return {"sha256": sha256_bytes(b"".join(blobs)), "files": len(blobs)}
    except Exception as exc:
        return {"error": str(exc)}


def _sim(a, b):
    return difflib.SequenceMatcher(None, str(a or ""), str(b or "")).ratio()


def _pair_slides(old, new):
    old_slides = old["slides"]
    new_slides = new["slides"]
    old_used = set()
    new_used = set()
    pairs = {}
    # Exact fingerprint matches first (these include moved slides).
    for oi, o in enumerate(old_slides):
        for ni, n in enumerate(new_slides):
            if ni in new_used:
                continue
            if o["fingerprint"] == n["fingerprint"] and o["fingerprint"]:
                pairs[ni] = oi
                old_used.add(oi)
                new_used.add(ni)
                break
    # Pair the rest by title/text similarity.
    candidates = []
    for oi, o in enumerate(old_slides):
        if oi in old_used:
            continue
        for ni, n in enumerate(new_slides):
            if ni in new_used:
                continue
            title_eq = o["title"] and o["title"] == n["title"]
            score = 0.55 * _sim(o["title"], n["title"]) + 0.35 * _sim(o["text"], n["text"]) + \
                    0.10 * _sim(o["notes"], n["notes"])
            if title_eq:
                score += 0.20
            if o["layout"] == n["layout"]:
                score += 0.03
            candidates.append((score, oi, ni, title_eq))
    candidates.sort(reverse=True)
    for score, oi, ni, title_eq in candidates:
        if oi in old_used or ni in new_used:
            continue
        if title_eq or score >= 0.48:
            pairs[ni] = oi
            old_used.add(oi)
            new_used.add(ni)
    return pairs, old_used, new_used


def _changed_fields(o, n):
    fields = []
    for key in ("title", "text", "notes", "layout"):
        if norm_space(o.get(key)) != norm_space(n.get(key)):
            fields.append(key)
    if o.get("images") != n.get("images"):
        fields.append("images")
    if o.get("tables") != n.get("tables"):
        fields.append("tables")
    if o.get("charts") != n.get("charts"):
        fields.append("charts")
    if o.get("layout") != n.get("layout"):
        if "layout" not in fields:
            fields.append("layout")
    return fields


def diff_decks(old_path, new_path, out_json=None, out_md=None):
    old = deck_summary(old_path)
    new = deck_summary(new_path)
    pairs, old_used, new_used = _pair_slides(old, new)
    old_slides = old["slides"]
    new_slides = new["slides"]
    modified = []
    moved = []
    unchanged = []
    for ni, oi in sorted(pairs.items()):
        o = old_slides[oi]
        n = new_slides[ni]
        changed = _changed_fields(o, n)
        original_moved = (oi + 1) != (ni + 1)
        if not changed:
            if original_moved:
                moved.append({"from_index": oi + 1, "to_index": ni + 1,
                              "title": n["title"], "slide_id": n.get("slide_id")})
            else:
                unchanged.append({"index": ni + 1, "title": n["title"]})
        else:
            modified.append({
                "from_index": oi + 1, "to_index": ni + 1, "title": n["title"],
                "old_title": o["title"], "changed": changed,
                "old": {k: o.get(k) for k in ("title", "text", "notes", "layout")},
                "new": {k: n.get(k) for k in ("title", "text", "notes", "layout")},
            })
    added = [{"index": ni + 1, "title": new_slides[ni]["title"]}
             for ni in range(len(new_slides)) if ni not in new_used]
    removed = [{"index": oi + 1, "title": old_slides[oi]["title"]}
               for oi in range(len(old_slides)) if oi not in old_used]
    data = {
        "schema_version": "slide-diff/1.0",
        "old": {"path": str(old_path), "slide_count": old["slide_count"],
                "theme": old.get("theme"), "master_count": old.get("master_count"),
                "layout_count": old.get("layout_count")},
        "new": {"path": str(new_path), "slide_count": new["slide_count"],
                "theme": new.get("theme"), "master_count": new.get("master_count"),
                "layout_count": new.get("layout_count")},
        "theme_preserved": old.get("theme") == new.get("theme"),
        "summary": {
            "unchanged": len(unchanged), "modified": len(modified),
            "moved": len(moved), "added": len(added), "removed": len(removed),
        },
        "unchanged": unchanged, "modified": modified, "moved": moved,
        "added": added, "removed": removed,
    }
    if out_json:
        write_json(out_json, data)
    if out_md:
        lines = ["# Deck diff", "",
                 f"- Old: `{old_path}` — {old['slide_count']} slides",
                 f"- New: `{new_path}` — {new['slide_count']} slides",
                 f"- Theme preserved: {data['theme_preserved']}",
                 f"- Summary: {data['summary']}", ""]
        if added:
            lines.append("## Added slides")
            lines.extend(f"- Slide {a['index']}: {a['title']}" for a in added)
            lines.append("")
        if removed:
            lines.append("## Removed slides")
            lines.extend(f"- Old slide {r['index']}: {r['title']}" for r in removed)
            lines.append("")
        if moved:
            lines.append("## Moved slides")
            lines.extend(f"- {m['title']} ({m['from_index']} → {m['to_index']})" for m in moved)
            lines.append("")
        if modified:
            lines.append("## Modified slides")
            for m in modified:
                lines.append(f"### Old {m['from_index']} → New {m['to_index']}: {m['title']}")
                lines.append(f"Changed fields: {', '.join(m['changed'])}")
                if "title" in m["changed"]:
                    lines.append(f"- Old title: {m['old']['title']}")
                    lines.append(f"- New title: {m['new']['title']}")
                if "notes" in m["changed"]:
                    lines.append("- Notes changed.")
                lines.append("")
        if not any([added, removed, moved, modified]):
            lines.append("No slide-level differences were found.")
        write_text(out_md, "\n".join(lines) + "\n")
    return data


def history(dirs, out_json, out_md=None):
    dirs = [Path(d) for d in dirs]
    versions = []
    for d in dirs:
        deck = d / "deck.pptx"
        vfile = d / "version.json"
        if not deck.exists():
            continue
        v = read_json(vfile) if vfile.exists() else {}
        versions.append({
            "dir": str(d.resolve()),
            "label": v.get("label") or d.name,
            "note": v.get("note") or "",
            "generated_at": v.get("generated_at"),
            "slide_count": v.get("slide_count"),
            "deck_sha256": v.get("deck_sha256") or file_record(deck)["sha256"],
            "mode": v.get("mode"),
            "plan_sha256": v.get("plan_sha256"),
        })
    diffs = []
    for i in range(1, len(versions)):
        old_dir = Path(versions[i - 1]["dir"])
        new_dir = Path(versions[i]["dir"])
        diff_out_json = new_dir / f"diff_{versions[i-1]['label']}_to_{versions[i]['label']}.json"
        diff_out_md = new_dir / f"diff_{versions[i-1]['label']}_to_{versions[i]['label']}.md"
        try:
            d = diff_decks(old_dir / "deck.pptx", new_dir / "deck.pptx",
                           diff_out_json, diff_out_md)
            diffs.append({"from": versions[i - 1]["label"], "to": versions[i]["label"],
                          "summary": d["summary"], "path": str(diff_out_json),
                          "md": str(diff_out_md)})
        except Exception as exc:
            diffs.append({"from": versions[i - 1]["label"], "to": versions[i]["label"],
                          "error": str(exc)})
    data = {
        "schema_version": "slide-version-record/1.0",
        "versions": versions,
        "diffs": diffs,
    }
    write_json(out_json, data)
    if out_md:
        lines = ["# Version record", ""]
        for v in versions:
            lines.append(f"## {v['label']}")
            lines.append(f"- Directory: `{v['dir']}`")
            lines.append(f"- Generated: {v.get('generated_at')}")
            lines.append(f"- Slides: {v.get('slide_count')}")
            lines.append(f"- Deck SHA-256: `{v.get('deck_sha256')}`")
            if v.get("note"):
                lines.append(f"- Note: {v['note']}")
            lines.append("")
        for d in diffs:
            lines.append(f"## Diff: {d['from']} → {d['to']}")
            if "summary" in d:
                lines.append(f"- Summary: {d['summary']}")
                lines.append(f"- JSON: `{d['path']}`")
            else:
                lines.append(f"- Error: {d.get('error')}")
            lines.append("")
        write_text(out_md, "\n".join(lines) + "\n")
    return data
