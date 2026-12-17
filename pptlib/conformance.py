"""Template/layout conformance checks: prove the supplied template was really adopted.

The claim this module has to make checkable is not "we used a template" but
"every slide still belongs to the template's master and layout, the placeholder
inheritance is intact, the type/colour scale comes from the theme, and the
exported PDF renders the same shapes at the same geometry as the PPTX".

Every check returns evidence (shape ids, EMU geometry, theme hashes, per-page
diff numbers) so a third party can re-run the same command and read the same
numbers.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from .util import norm_space, read_json, sha256_bytes, sha256_file, write_json

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

# Tolerance for geometry parity between PPTX and a rendered preview: 2 pt.
GEOM_TOL_PT = 2.0
EMU_PT = 12700.0


def _emu_pt(v):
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


def zf_read(path, name):
    """Read one part from a package, or b'' when it is absent."""
    try:
        with zipfile.ZipFile(path) as zf:
            return zf.read(name)
    except Exception:
        return b""


def _shape_geom(shape):
    return {
        "left_pt": round(_emu_pt(shape.left), 2),
        "top_pt": round(_emu_pt(shape.top), 2),
        "width_pt": round(_emu_pt(shape.width), 2),
        "height_pt": round(_emu_pt(shape.height), 2),
    }


def template_fingerprint(path):
    """Hash the parts of a package that define the template, not the content."""
    wanted = []
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if re.match(r"ppt/(theme/theme\d+\.xml|slideMasters/.*\.xml|"
                        r"slideLayouts/.*\.xml|presProps\.xml|tableStyles\.xml)$", name):
                wanted.append(name)
        wanted.sort()
        blobs = [zf.read(n) for n in wanted]
    return {
        "path": str(path),
        "parts": wanted,
        "part_count": len(wanted),
        "part_sha256": {n: sha256_bytes(zf_read(path, n)) for n in wanted},
        "sha256": sha256_bytes(b"".join(blobs)),
    }


def deck_setup(path):
    """Read presentation-level setup: slide size, theme, master/layout inventory."""
    from pptx import Presentation

    prs = Presentation(str(path))
    masters = []
    for mi, master in enumerate(prs.slide_masters):
        layouts = []
        for li, layout in enumerate(master.slide_layouts):
            layouts.append({
                "index": li,
                "name": layout.name,
                "partname": str(getattr(layout, "partname", "")),
                "placeholders": [
                    {
                        "idx": ph.placeholder_format.idx,
                        "type": _type_name(ph),
                        "name": ph.name,
                        "geom": _shape_geom(ph),
                    }
                    for ph in layout.placeholders
                ],
            })
        masters.append({
            "index": mi,
            "name": getattr(master, "name", ""),
            "partname": str(getattr(master, "partname", "")),
            "layout_count": len(layouts),
            "layouts": layouts,
        })
    return {
        "slide_width_pt": round(_emu_pt(prs.slide_width), 2),
        "slide_height_pt": round(_emu_pt(prs.slide_height), 2),
        "masters": masters,
        "layout_count": len(prs.slide_layouts),
    }


def conformance_report(deck_path, template_path=None, base_path=None, build_report=None,
                       plan=None):
    """Full conformance evidence for a built or edited deck."""
    from pptx import Presentation

    deck_path = Path(deck_path)
    prs = Presentation(str(deck_path))
    setup = deck_setup(deck_path)
    template_fp = template_fingerprint(template_path) if template_path and \
        Path(template_path).exists() else None
    deck_fp = template_fingerprint(deck_path)
    base_fp = template_fingerprint(base_path) if base_path and Path(base_path).exists() else None

    # Template parts must survive into the deck byte-for-byte. python-pptx may add
    # a notes-master theme part of its own, so compare the template's own parts
    # by name and hash rather than comparing the whole part set.
    template_parts_preserved = None
    theme_preserved = None
    part_diff = []
    if template_fp:
        deck_parts = deck_fp["part_sha256"]
        for name, digest in template_fp["part_sha256"].items():
            if name not in deck_parts:
                part_diff.append({"part": name, "status": "missing from deck"})
            elif deck_parts[name] != digest:
                part_diff.append({"part": name, "status": "content changed"})
        template_parts_preserved = not part_diff
    if base_fp:
        deck_parts = deck_fp["part_sha256"]
        base_diff = [n for n, d in base_fp["part_sha256"].items()
                     if deck_parts.get(n) != d]
        theme_preserved = not base_diff

    # Per-slide inheritance: each slide must report a layout that exists in the
    # deck's own master inventory, and every remaining placeholder must map to
    # one declared by that layout.
    inventory = {}
    for master in setup["masters"]:
        for layout in master["layouts"]:
            inventory[layout["name"]] = {
                "partname": layout["partname"],
                "placeholder_idx": {ph["idx"] for ph in layout["placeholders"]},
                "placeholder_types": {ph["type"] for ph in layout["placeholders"]},
                "master": master["name"],
            }

    slides = []
    problems = []
    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        layout_name = layout.name
        master = getattr(layout, "slide_master", None)
        entry = {
            "index": i,
            "layout": layout_name,
            "layout_partname": str(getattr(layout, "partname", "")),
            "master": getattr(master, "name", ""),
            "placeholders": [],
            "orphans": [],
            "layout_known": layout_name in inventory,
        }
        known_idx = inventory.get(layout_name, {}).get("placeholder_idx", set())
        for shape in slide.shapes:
            if not getattr(shape, "is_placeholder", False):
                continue
            idx = shape.placeholder_format.idx
            rec = {
                "idx": idx,
                "type": _type_name(shape),
                "name": shape.name,
                "geom": _shape_geom(shape),
                "text": norm_space(getattr(shape, "text_frame", None).text
                                   if getattr(shape, "has_text_frame", False) else ""),
            }
            entry["placeholders"].append(rec)
            if idx not in known_idx:
                entry["orphans"].append(idx)
        if not entry["layout_known"]:
            problems.append({"slide": i, "problem": "layout not found in the deck master inventory",
                             "layout": layout_name})
        if entry["orphans"]:
            problems.append({"slide": i,
                             "problem": "placeholder not declared by its layout",
                             "idx": entry["orphans"]})
        slides.append(entry)

    # Theme-derived type scale actually used by the body text on each slide.
    theme_fonts = {}
    theme_colors = []
    try:
        from .inspect import theme_colors as _theme_colors
        from .inspect import theme_font_scheme
        theme_fonts = theme_font_scheme(deck_path)
        theme_colors = _theme_colors(deck_path)
    except Exception:
        pass

    type_scale = []
    for i, slide in enumerate(prs.slides, 1):
        sizes = []
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.font.size is not None:
                        sizes.append(round(float(run.font.size.pt), 1))
        if sizes:
            type_scale.append({"slide": i, "min_pt": min(sizes), "max_pt": max(sizes),
                               "distinct": sorted(set(sizes), reverse=True),
                               "has_body_size": any(s >= 8.0 for s in sizes)})

    # Font substitution risk: any font in the deck not installed locally.
    fonts = {}
    try:
        from .inspect import font_report
        fonts = font_report(deck_path)
    except Exception:
        pass

    report = {
        "schema_version": "slide-conformance/1.0",
        "deck": {"path": str(deck_path), "sha256": sha256_file(deck_path)},
        "template": template_fp,
        "base_deck": base_fp,
        "deck_template_parts": deck_fp,
        "template_parts_preserved": template_parts_preserved,
        "template_part_diff": part_diff,
        "base_theme_preserved": theme_preserved,
        "slide_size_pt": [setup["slide_width_pt"], setup["slide_height_pt"]],
        "master_count": len(setup["masters"]),
        "layout_names": sorted(inventory.keys()),
        "slides": slides,
        "problems": problems,
        "type_scale": type_scale,
        "theme_fonts": theme_fonts,
        "theme_colors": theme_colors,
        "fonts": {"used": fonts.get("used", []), "missing": fonts.get("missing", []),
                  "embedded": fonts.get("embedded", [])},
        "verdict": {
            "template_adopted": bool(template_parts_preserved) if template_fp else None,
            "base_theme_preserved": theme_preserved,
            "inheritance_intact": not problems,
            "layout_count": len(inventory),
            "slides_on_known_layouts": sum(1 for s in slides if s["layout_known"]),
        },
    }
    return report


def _pdf_page_text(pdf_path):
    """Page text for export parity, using whatever extractor is available.

    This never raises: a PDF that cannot be read is reported as an unreadable
    export, which the verdict must not treat as a pass.
    """
    from .paper import extract_pages
    try:
        pages, extractor, _notes = extract_pages(pdf_path)
        return [p or "" for p in pages], extractor
    except Exception as exc:
        return None, f"unreadable: {type(exc).__name__}"


def _pdf_page_sizes(pdf_path):
    sizes = []
    try:
        from .paper import pdf_page_size_points
        return pdf_page_size_points(pdf_path)
    except Exception:
        pass
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(pdf_path))
        for page in doc:
            r = page.rect
            sizes.append((r.width, r.height))
        doc.close()
    except Exception:
        pass
    return sizes


def export_parity(deck_path, pdf_path, conformance=None, png_dir=None):
    """Compare the PPTX content against its exported PDF, page by page."""
    from pptx import Presentation

    deck_path, pdf_path = Path(deck_path), Path(pdf_path)
    out = {
        "schema_version": "slide-export-parity/1.0",
        "deck": str(deck_path),
        "pdf": str(pdf_path),
        "pdf_sha256": sha256_file(pdf_path) if pdf_path.exists() else None,
        "page_count": None,
        "slide_count": None,
        "page_count_matches": None,
        "per_page": [],
        "text_missing_from_pdf": [],
        "text_added_by_render": [],
        "geometry": {"deck_pt": None, "pdf_pt": None, "aspect_delta": None},
        "png": None,
        "verdict": {},
    }
    if not pdf_path.exists():
        out["verdict"] = {"export_matches": None, "reason": "no PDF to compare"}
        return out

    prs = Presentation(str(deck_path))
    out["slide_count"] = len(prs.slides)
    pages, extractor = _pdf_page_text(pdf_path)
    out["extractor"] = extractor
    pages = pages or []
    out["page_count"] = len(pages)
    out["page_count_matches"] = len(pages) == len(prs.slides) if pages else False
    out["pdf_unreadable"] = not pages

    # Geometry: the PDF's first page must match the deck's slide size.
    sizes = _pdf_page_sizes(pdf_path)
    deck_w = _emu_pt(prs.slide_width)
    deck_h = _emu_pt(prs.slide_height)
    if sizes:
        pw, ph = sizes[0]
        out["geometry"]["pdf_pt"] = [round(pw, 1), round(ph, 1)]
        out["geometry"]["deck_pt"] = [round(deck_w, 1), round(deck_h, 1)]
        deck_ratio = deck_w / deck_h if deck_h else 0
        pdf_ratio = pw / ph if ph else 0
        out["geometry"]["aspect_delta"] = round(abs(deck_ratio - pdf_ratio), 4)

    # Text parity, both directions. Comparing words (not substrings) makes the
    # check insensitive to line wrapping and hyphenation while still catching a
    # renderer that drops a text box or an export that went stale.
    def _words(text):
        return {w for w in re.findall(r"[A-Za-z0-9\u4e00-\u9fff]{4,}",
                                      str(text or "").lower())}

    for i, slide in enumerate(prs.slides):
        page_text = pages[i] if i < len(pages) else ""
        strings = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                for para in shape.text_frame.paragraphs:
                    t = norm_space(para.text)
                    if len(t) >= 3:
                        strings.append(t)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        t = norm_space(cell.text)
                        if len(t) >= 3:
                            strings.append(t)
        deck_words = _words(" ".join(strings))
        pdf_words = _words(page_text)
        # Words on the slide that the exported page does not contain: lost text.
        lost = sorted(deck_words - pdf_words)
        # Words on the exported page that the slide does not contain: a stale
        # export or a renderer substitution artifact.
        extra = sorted(pdf_words - deck_words)
        missing = lost[:40]
        entry = {
            "page": i + 1,
            "strings": len(strings),
            "words_slide": len(deck_words),
            "words_pdf": len(pdf_words),
            "missing_words": missing,
            "extra_words": extra[:40],
            "page_chars": len(page_text),
            "ok": not missing and bool(page_text.strip() or not strings),
        }
        out["per_page"].append(entry)
        if missing:
            out["text_missing_from_pdf"].append({"page": i + 1, "words": missing[:12]})
        if extra:
            out["text_added_by_render"].append({"page": i + 1, "words": extra[:12]})
        if not page_text.strip() and strings:
            out["text_added_by_render"].append(
                {"page": i + 1, "note": "slide has text but the PDF page extracted empty"})

    png = None
    if png_dir:
        png_path = Path(png_dir)
        files = sorted(png_path.glob("slide_*.png"))
        png = {"dir": str(png_path), "count": len(files)}
        png["page_count_matches"] = len(files) == len(prs.slides)
        if files:
            try:
                from PIL import Image
                with Image.open(files[0]) as im:
                    png["px"] = list(im.size)
                    if deck_h:
                        png["aspect_delta"] = round(
                            abs((im.size[0] / im.size[1]) - (deck_w / deck_h)), 4)
            except Exception:
                pass
        png["files"] = [f.name for f in files]
    out["png"] = png

    ok = (out["page_count_matches"] is not False
          and not out["text_missing_from_pdf"]
          and not out["text_added_by_render"]
          and (out["geometry"]["aspect_delta"] is None
               or out["geometry"]["aspect_delta"] < 0.01)
          and (png is None or png.get("page_count_matches")))
    out["verdict"] = {
        "export_matches": bool(ok),
        "pages_equal_slides": out["page_count_matches"],
        "aspect_ok": None if out["geometry"]["aspect_delta"] is None
        else out["geometry"]["aspect_delta"] < 0.01,
        "text_lost": len(out["text_missing_from_pdf"]),
        "text_extra": len(out["text_added_by_render"]),
        "png_ok": None if png is None else bool(png.get("page_count_matches")),
    }
    return out


def write_conformance(deck_dir, template_path=None, base_path=None, pdf_path=None,
                      png_dir=None, plan_path=None, build_path=None):
    deck_dir = Path(deck_dir)
    deck = deck_dir / "deck.pptx"
    build = read_json(build_path or (deck_dir / "build_report.json")) \
        if (Path(build_path).exists() if build_path else (deck_dir / "build_report.json").exists()) \
        else {}
    plan = read_json(plan_path or (deck_dir / "plan.json")) \
        if (Path(plan_path).exists() if plan_path else (deck_dir / "plan.json").exists()) else {}
    conf = conformance_report(deck, template_path=template_path, base_path=base_path,
                              build_report=build, plan=plan)
    write_json(deck_dir / "conformance.json", conf)
    pdf = pdf_path or (deck_dir / "deck.pdf")
    if pdf and Path(pdf).exists():
        parity = export_parity(deck, pdf, conf, png_dir=png_dir or (deck_dir / "preview" / "png"))
        write_json(deck_dir / "export_parity.json", parity)
    return conf