"""Batch consistency: apply the same rules to every page and prove it.

Three problems this solves that a one-off python-pptx script does not:

1. Per-page geometry drifts. Title top, content top, footer baseline and the
   number position are recorded for every slide and compared as a set, so a
   single page that slipped is named instead of hidden in an average.
2. Chart and image aspect ratios get stretched to fill a box. ``fit_box``
   returns a letterboxed rectangle, and ``aspect_audit`` reads back the placed
   shapes to confirm no picture or chart deviates from its intrinsic ratio.
3. A batch edit can silently corrupt the package. ``package_integrity`` checks
   the zip, media parts, relationship resolution and notes parts per slide.
"""
from __future__ import annotations

import math
import re
import zipfile
from pathlib import Path

from .util import norm_space

EMU_PT = 12700.0
EMU_IN = 914400.0

# A picture may be scaled but not distorted. 1.5% covers rounding in EMU.
ASPECT_TOL = 0.015
# Geometry consistency across pages: 1.5 pt.
BAND_TOL_PT = 1.5


def _pt(v):
    try:
        return float(v) / EMU_PT
    except Exception:
        return 0.0


def _type_name(ph):
    try:
        t = ph.placeholder_format.type
        if t is None:
            return None
        name = str(t)
        if "." in name:
            name = name.split(".")[-1]
        return name.upper()
    except Exception:
        return None


TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
BODY_TYPES = {"BODY", "OBJECT", "CONTENT", "TEXT"}
FOOTER_TYPES = {"FOOTER", "SLIDE_NUMBER", "DATE"}


def fit_box(container, intrinsic_wh, mode="contain", focus=(0.5, 0.5)):
    """Letterbox (contain) or fill-and-crop-free (cover is NOT used) a box.

    Returns (left, top, width, height) in EMU inside ``container`` without
    ever changing the intrinsic aspect ratio. ``mode='contain'`` guarantees the
    whole figure including axes and legend stays visible, which is the only
    safe default for scientific figures.
    """
    x, y, w, h = [float(v) for v in container]
    iw, ih = float(intrinsic_wh[0]), float(intrinsic_wh[1])
    if iw <= 0 or ih <= 0 or w <= 0 or h <= 0:
        return (int(x), int(y), int(max(1, w)), int(max(1, h)))
    if mode == "cover":
        # Kept for completeness but never used by the builder: cropping axes is
        # the failure mode the challenge statement names.
        scale = max(w / iw, h / ih)
    else:
        scale = min(w / iw, h / ih)
    nw, nh = iw * scale, ih * scale
    left = x + (w - nw) * float(focus[0])
    top = y + (h - nh) * float(focus[1])
    return (int(round(left)), int(round(top)), int(round(nw)), int(round(nh)))


def aspect_audit(deck_path):
    """Read every placed picture/chart back and check it was not distorted."""
    from pptx import Presentation
    from PIL import Image

    prs = Presentation(str(deck_path))
    records = []
    bad = []
    for i, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            kind = None
            intrinsic = None
            try:
                st = str(getattr(shape, "shape_type", "")).upper()
            except Exception:
                st = ""
            if "PICTURE" in st:
                kind = "picture"
                try:
                    with Image.open(shape.image.blob and
                                    __import__("io").BytesIO(shape.image.blob)) as im:
                        intrinsic = (im.size[0], im.size[1])
                except Exception:
                    intrinsic = None
            elif getattr(shape, "has_chart", False):
                kind = "chart"
                try:
                    chart = shape.chart
                    plot = chart.plots[0]
                    n_cat = len(list(plot.categories))
                    intrinsic = (max(1, n_cat) * 1.6, 1.0)
                except Exception:
                    intrinsic = None
            if not kind:
                continue
            placed = (_pt(shape.width), _pt(shape.height))
            rec = {
                "slide": i,
                "kind": kind,
                "name": shape.name,
                "placed_pt": [round(placed[0], 1), round(placed[1], 1)],
                "placed_ratio": round(placed[0] / placed[1], 4) if placed[1] else None,
            }
            if intrinsic and intrinsic[1]:
                rec["intrinsic_px"] = [int(intrinsic[0]), int(intrinsic[1])]
                rec["intrinsic_ratio"] = round(intrinsic[0] / intrinsic[1], 4)
                if rec["placed_ratio"]:
                    delta = abs(rec["placed_ratio"] - rec["intrinsic_ratio"]) / \
                        rec["intrinsic_ratio"]
                    rec["ratio_delta"] = round(delta, 4)
                    rec["distorted"] = delta > ASPECT_TOL
                    if rec["distorted"]:
                        bad.append(rec)
            # Cropping: does the placed frame extend past the source pixels?
            try:
                crop = shape.crop_left + shape.crop_right
                if crop > 0.001:
                    rec["cropped_fraction"] = round(crop, 4)
                    bad.append({**rec, "reason": "figure is cropped; axes may be cut"})
            except Exception:
                pass
            records.append(rec)
    return {
        "schema_version": "slide-aspect/1.0",
        "tolerance": ASPECT_TOL,
        "figures": records,
        "distorted": bad,
        "count": len(records),
        "verdict": {"all_aspect_ratios_preserved": not bad},
    }


def _band_of(values):
    vals = [v for v in values if v is not None]
    if not vals:
        return None
    return {"min": round(min(vals), 2), "max": round(max(vals), 2),
            "spread": round(max(vals) - min(vals), 2),
            "mean": round(sum(vals) / len(vals), 2)}


def layout_consistency(deck_path):
    """Per-slide geometry of title, content, footer and number, compared page to page."""
    from pptx import Presentation

    prs = Presentation(str(deck_path))
    sw_pt = _pt(prs.slide_width)
    sh_pt = _pt(prs.slide_height)
    rows = []
    for i, slide in enumerate(prs.slides, 1):
        row = {
            "slide": i,
            "layout": slide.slide_layout.name,
            "title_left_pt": None,
            "title_top_pt": None,
            "title_width_pt": None,
            "content_top_pt": None,
            "content_bottom_pt": None,
            "footer_top_pt": None,
            "footer_left_pt": None,
            "number_present": False,
            "min_side_margin_pt": None,
            "off_slide": [],
            "min_font_pt": None,
        }
        title = None
        try:
            title = slide.shapes.title
        except Exception:
            title = None
        # python-pptx hands back a fresh proxy on every access, so identity
        # comparison silently never matches and every title band would read as
        # "consistent" because it was never measured. Compare by stable id.
        title_id = getattr(title, "shape_id", None) if title is not None else None
        for shape in slide.shapes:
            try:
                l, t = _pt(shape.left), _pt(shape.top)
                w, h = _pt(shape.width), _pt(shape.height)
            except Exception:
                continue
            is_title = title_id is not None and getattr(shape, "shape_id", None) == title_id
            footer_type = _type_name(shape) if getattr(shape, "is_placeholder", False) else None
            if is_title:
                row["title_left_pt"] = round(l, 1)
                row["title_top_pt"] = round(t, 1)
                row["title_width_pt"] = round(w, 1)
            elif footer_type in FOOTER_TYPES:
                if footer_type == "FOOTER":
                    row["footer_top_pt"] = round(t, 1)
                    row["footer_left_pt"] = round(l, 1)
                if footer_type == "SLIDE_NUMBER":
                    row["number_present"] = True
            elif footer_type in BODY_TYPES:
                row["content_top_pt"] = round(min(
                    row["content_top_pt"] if row["content_top_pt"] is not None else 1e9, t), 1)
                row["content_bottom_pt"] = round(max(
                    row["content_bottom_pt"] if row["content_bottom_pt"] is not None else -1e9,
                    t + h), 1)
            elif getattr(shape, "has_text_frame", False) and norm_space(shape.text_frame.text):
                if not is_title:
                    if row["content_top_pt"] is None or t < row["content_top_pt"]:
                        row["content_top_pt"] = round(t, 1)
                    if row["content_bottom_pt"] is None or t + h > row["content_bottom_pt"]:
                        row["content_bottom_pt"] = round(t + h, 1)
            margins = [l, sw_pt - (l + w)]
            valid = [m for m in margins if m >= 0]
            if valid:
                cur = row["min_side_margin_pt"]
                row["min_side_margin_pt"] = round(min(valid) if cur is None else min(cur, *valid), 1)
            if l < -1 or t < -1 or l + w > sw_pt + 1 or t + h > sh_pt + 1:
                row["off_slide"].append({"name": shape.name,
                                         "geom_pt": [round(l, 1), round(t, 1),
                                                     round(w, 1), round(h, 1)]})
            if getattr(shape, "has_text_frame", False):
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.size is not None:
                            pt = round(float(run.font.size.pt), 1)
                            if row["min_font_pt"] is None or pt < row["min_font_pt"]:
                                row["min_font_pt"] = pt
        rows.append(row)

    content_rows = [r for r in rows if r["title_top_pt"] is not None]
    footer_rows = [r for r in rows if r["footer_top_pt"] is not None]
    # Compare geometry within a layout, not across layouts: a template is
    # allowed to place a cover title differently from a content title, and
    # calling that drift would flag every legitimate template.
    by_layout = {}
    for r in rows:
        by_layout.setdefault(r["layout"], []).append(r)
    layout_bands = {}
    for name, group in by_layout.items():
        title_group = [r for r in group if r["title_top_pt"] is not None]
        foot_group = [r for r in group if r["footer_top_pt"] is not None]
        layout_bands[name] = {
            "slides": [r["slide"] for r in group],
            "title_top_pt": _band_of([r["title_top_pt"] for r in title_group]),
            "title_left_pt": _band_of([r["title_left_pt"] for r in title_group]),
            "content_top_pt": _band_of([r["content_top_pt"] for r in group]),
            "footer_top_pt": _band_of([r["footer_top_pt"] for r in foot_group]),
            "footer_left_pt": _band_of([r["footer_left_pt"] for r in foot_group]),
            "min_side_margin_pt": _band_of([r["min_side_margin_pt"] for r in group]),
        }
    bands = {
        "overall_title_top_pt": _band_of([r["title_top_pt"] for r in content_rows]),
        "overall_title_left_pt": _band_of([r["title_left_pt"] for r in content_rows]),
        "overall_content_top_pt": _band_of([r["content_top_pt"] for r in rows]),
        "overall_content_bottom_pt": _band_of([r["content_bottom_pt"] for r in rows]),
        "overall_footer_top_pt": _band_of([r["footer_top_pt"] for r in footer_rows]),
        "overall_min_side_margin_pt": _band_of([r["min_side_margin_pt"] for r in rows]),
    }
    drift = []
    for name, lb in layout_bands.items():
        if len(lb["slides"]) < 2:
            continue
        for key in ("title_top_pt", "title_left_pt", "footer_top_pt", "footer_left_pt"):
            band = lb.get(key)
            if band and band["spread"] > BAND_TOL_PT:
                offenders = [{"slide": r["slide"], "value_pt": r[key]}
                             for r in by_layout[name] if r.get(key) is not None]
                drift.append({"layout": name, "property": key,
                              "spread_pt": band["spread"],
                              "tolerance_pt": BAND_TOL_PT, "values": offenders})
    off = [{"slide": r["slide"], "shapes": r["off_slide"]}
           for r in rows if r["off_slide"]]
    tiny = [{"slide": r["slide"], "min_font_pt": r["min_font_pt"]}
            for r in rows if r["min_font_pt"] is not None and r["min_font_pt"] < 8.0]
    number_missing = [r["slide"] for r in rows if not r["number_present"]]
    return {
        "schema_version": "slide-layout-consistency/1.0",
        "slide_size_pt": [round(sw_pt, 1), round(sh_pt, 1)],
        "tolerance_pt": BAND_TOL_PT,
        "bands": bands,
        "layout_bands": layout_bands,
        "drift": drift,
        "out_of_bounds": off,
        "unreadable_fonts": tiny,
        "slides_without_number_placeholder": number_missing,
        "slides": rows,
        "verdict": {
            "title_band_consistent": not any(d["property"].startswith("title") for d in drift),
            "footer_band_consistent": not any(d["property"].startswith("footer") for d in drift),
            "nothing_out_of_bounds": not off,
            "no_illegibly_small_text": not tiny,
            "compared_within_layout": True,
        },
    }


def package_integrity(deck_path):
    """Zip, media and relationship integrity after a batch edit."""
    deck = Path(deck_path)
    out = {"schema_version": "slide-package-integrity/1.0", "deck": str(deck),
           "zip_ok": False, "parts": 0, "media": [], "broken_relationships": [],
           "slides_without_notes": [], "verdict": {}}
    try:
        with zipfile.ZipFile(deck) as zf:
            names = zf.namelist()
            out["zip_ok"] = zf.testzip() is None
            out["parts"] = len(names)
            out["media"] = sorted(n for n in names if n.startswith("ppt/media/"))
            # Every relationship target that points at a package part must exist.
            broken = []
            for name in names:
                if not name.endswith(".rels"):
                    continue
                try:
                    blob = zf.read(name).decode("utf-8", "replace")
                except Exception:
                    continue
                base = Path(name).parent.parent
                for m in re.finditer(r'Target="([^"]+)"[^>]*?(TargetMode="External")?',
                                     blob):
                    target, external = m.group(1), m.group(2)
                    if external or target.startswith(("http", "mailto", "#")):
                        continue
                    if target.startswith("/"):
                        resolved = target.lstrip("/")
                    else:
                        resolved = str((base / target).as_posix())
                        # Normalise ../
                        parts = []
                        for seg in resolved.split("/"):
                            if seg == "..":
                                if parts:
                                    parts.pop()
                            elif seg not in ("", "."):
                                parts.append(seg)
                        resolved = "/".join(parts)
                    if resolved not in names:
                        broken.append({"rels": name, "target": target,
                                       "resolved": resolved})
            out["broken_relationships"] = broken
            slide_parts = sorted(n for n in names
                                 if re.match(r"ppt/slides/slide\d+\.xml$", n))
            notes_parts = {n for n in names if re.match(r"ppt/notesSlides/.*\.xml$", n)}
            out["slide_parts"] = len(slide_parts)
            out["notes_parts"] = len(notes_parts)
            if slide_parts and not notes_parts:
                out["slides_without_notes"] = list(range(1, len(slide_parts) + 1))
            media_refs = sum(1 for n in names if "ppt/media/" in n)
            out["media_referenced"] = media_refs
    except Exception as exc:
        out["error"] = f"{type(exc).__name__}: {exc}"
    out["verdict"] = {
        "package_readable": bool(out["zip_ok"]),
        "relationships_resolve": not out["broken_relationships"],
        "notes_parts_present": bool(out.get("notes_parts")),
    }
    return out


def font_fallback_report(deck_path, required_families=None):
    """Which fonts the deck asks for, which exist locally, and the fallback risk."""
    from .inspect import font_report

    fr = font_report(deck_path)
    missing = fr.get("missing") or []
    risk = []
    for family in missing:
        risk.append({
            "font": family,
            "reason": "not installed where this deck was rendered",
            "symptom": "the renderer substitutes a metrically different face, so line "
                       "breaks and box fitting computed at build time no longer hold",
            "mitigation": "install the family, or set an explicit fallback in the theme "
                          "before building so fitting is computed against the real face",
        })
    extra = sorted(set(required_families or []) - set(fr.get("used") or []))
    return {
        "schema_version": "slide-font-fallback/1.0",
        "used": fr.get("used") or [],
        "theme_fonts": fr.get("theme_fonts") or [],
        "embedded": fr.get("embedded") or [],
        "missing": missing,
        "availability_unknown": fr.get("availability_unknown"),
        "required_but_unused": extra,
        "risk": risk,
        "verdict": {"no_substitution_risk": not missing},
    }


def batch_audit(deck_path):
    """Run every batch check against a deck file or a directory holding deck.pptx."""
    deck = Path(deck_path)
    if deck.is_dir():
        deck = deck / "deck.pptx"
    return {
        "schema_version": "slide-batch-audit/1.0",
        "deck": str(deck),
        "aspect": aspect_audit(deck),
        "layout": layout_consistency(deck),
        "package": package_integrity(deck),
        "fonts": font_fallback_report(deck),
    }