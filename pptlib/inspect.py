"""Inspect PPTX templates, layouts, slides and fonts without changing the file."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree

from .util import file_record, find_executable, norm_space, run_cmd, sha256_bytes

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
BODY_TYPES = {"BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY"}
PICTURE_TYPES = {"PICTURE"}
CONTENT_TYPES = {"BODY", "OBJECT", "PICTURE", "CHART", "TABLE", "VERTICAL_BODY"}


def type_name(ph) -> str:
    t = ph.placeholder_format.type
    return getattr(t, "name", str(t).split()[0])


def inches(n) -> float:
    return round(float(n) / 914400.0, 3)


def emu(n) -> int:
    try:
        return int(n)
    except Exception:
        return 0


def ph_record(ph, with_text=False) -> dict:
    d = {
        "idx": ph.placeholder_format.idx,
        "type": type_name(ph),
        "name": ph.name,
        "left": emu(ph.left),
        "top": emu(ph.top),
        "width": emu(ph.width),
        "height": emu(ph.height),
        "left_in": inches(ph.left),
        "top_in": inches(ph.top),
        "width_in": inches(ph.width),
        "height_in": inches(ph.height),
    }
    if with_text:
        d["text_preview"] = norm_space(ph.text_frame.text)[:160] if ph.has_text_frame else ""
    return d


def _style_level_sizes(style_el, kind="body"):
    out = {}
    if style_el is None:
        return out
    for level in range(1, 10):
        lvl = style_el.find("a:lvl%dpPr" % level, NS)
        if lvl is None:
            continue
        defr = lvl.find("a:defRPr", NS)
        if defr is None:
            continue
        sz = defr.get("sz")
        if sz:
            try:
                out[level] = float(sz) / 100.0
            except Exception:
                pass
    return out


def _lst_style_sizes(lst_style):
    return _style_level_sizes(lst_style, "body")


def _master_style_element(master, category):
    root = master._element
    tx = root.find("p:txStyles", NS)
    if tx is None:
        return None
    tag = {"title": "p:titleStyle", "body": "p:bodyStyle", "other": "p:otherStyle"}.get(category)
    if not tag:
        return None
    return tx.find(tag, NS)


def master_level_sizes(master, category="body"):
    return _style_level_sizes(_master_style_element(master, category), category)


def _auto_scale(ph) -> float:
    """Return the stored normAutofit fontScale for a placeholder, if present."""
    try:
        bodyPr = ph._element.txBody.find("a:bodyPr", NS)
    except Exception:
        return 1.0
    if bodyPr is None:
        return 1.0
    autofit = bodyPr.find("a:normAutofit", NS)
    if autofit is None:
        return 1.0
    fs = autofit.get("fontScale")
    try:
        return max(0.1, min(1.0, float(fs) / 100000.0))
    except Exception:
        return 1.0


def resolve_level_sizes(ph, slide=None):
    """Resolve placeholder font sizes from slide -> layout -> master styles.

    Returns ``{"levels": {1: pt,...}, "source": str, "scale": float}``.
    The slide/layout list styles override the master text styles.
    """
    t = type_name(ph)
    category = "title" if t in TITLE_TYPES else ("body" if t in BODY_TYPES else "other")
    layout = None
    master = None
    if slide is not None:
        layout = slide.slide_layout
        master = layout.slide_master
    elif getattr(ph, "_slide", None) is not None:
        layout = ph._slide.slide_layout
        master = layout.slide_master
    levels = {}
    source = "fallback"
    if master is not None:
        levels = master_level_sizes(master, category)
        source = "master." + category + "Style"
    # Layout placeholder overrides.
    if layout is not None:
        for lph in layout.placeholders:
            if lph.placeholder_format.idx == ph.placeholder_format.idx:
                lst = lph._element.txBody.find("a:lstStyle", NS)
                levels.update(_lst_style_sizes(lst))
                if _lst_style_sizes(lst):
                    source = "layout.lstStyle"
                break
    # Slide placeholder overrides.
    try:
        lst = ph._element.txBody.find("a:lstStyle", NS)
        own = _lst_style_sizes(lst)
        if own:
            levels.update(own)
            source = "slide.lstStyle"
    except Exception:
        pass
    scale = _auto_scale(ph)
    if scale != 1.0:
        levels = {k: v * scale for k, v in levels.items()}
    # Reasonable fallbacks when a template omits explicit sizes.
    fallback = 32.0 if category == "title" else 18.0
    if not levels:
        levels = {i: fallback for i in range(1, 10)}
    for i in range(1, 10):
        levels.setdefault(i, levels.get(1, fallback))
    return {"levels": levels, "source": source, "category": category, "scale": scale}


def body_base_sizes(master):
    """Sizes used for new text boxes: master body style, else conservative defaults."""
    levels = master_level_sizes(master, "body")
    if not levels:
        levels = {i: 20.0 for i in range(1, 10)}
    for i in range(1, 10):
        levels.setdefault(i, levels.get(1, 20.0))
    return levels


def title_base_size(master):
    levels = master_level_sizes(master, "title")
    return levels.get(1, 32.0)


def layout_record(layout, index=None, with_text=False) -> dict:
    rec = {
        "name": layout.name,
        "placeholders": [ph_record(ph, with_text=with_text) for ph in layout.placeholders],
    }
    if index is not None:
        rec["index"] = index
    return rec


def layout_index_record(layout, index, with_text=False) -> dict:
    return layout_record(layout, index=index, with_text=with_text)


def theme_font_scheme(path):
    """Return the actual major/minor Latin and East-Asian theme typefaces."""
    out = {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None}
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if not re.match(r"ppt/theme/theme\d+\.xml$", name):
                    continue
                root = etree.fromstring(zf.read(name))
                for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
                    font = root.find(".//a:%s" % tag, NS)
                    if font is None:
                        continue
                    latin = font.find("a:latin", NS)
                    ea = font.find("a:ea", NS)
                    if latin is not None and latin.get("typeface"):
                        out[key + "_latin"] = latin.get("typeface")
                    if ea is not None and ea.get("typeface"):
                        out[key + "_ea"] = ea.get("typeface")
                break
    except Exception:
        pass
    return out


def theme_colors(path):
    """Return a list of hex RGB strings for accent colours, then dk/lt, in theme order."""
    order = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
             "dk1", "lt1", "dk2", "lt2", "hlink", "folHlink"]
    found = {}
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if not re.match(r"ppt/theme/theme\d+\.xml$", name):
                    continue
                root = etree.fromstring(zf.read(name))
                scheme = root.find(".//a:clrScheme", NS)
                if scheme is None:
                    continue
                for child in scheme:
                    key = child.tag.split("}")[-1]
                    color = None
                    for sub in child:
                        if sub.tag.endswith("}srgbClr") and sub.get("val"):
                            color = sub.get("val")
                        elif sub.tag.endswith("}sysClr") and sub.get("lastClr"):
                            color = sub.get("lastClr")
                    if color:
                        found[key] = color.upper()
                break
    except Exception:
        pass
    out = [found[k] for k in order if k in found]
    # Include any remaining colours not in the standard order.
    for k, v in found.items():
        if v not in out:
            out.append(v)
    return out


def theme_info(path):
    try:
        with zipfile.ZipFile(path) as zf:
            names = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
            blobs = [zf.read(n) for n in names]
            font_names = set()
            color_names = set()
            for blob in blobs:
                try:
                    root = etree.fromstring(blob)
                except Exception:
                    continue
                for el in root.iter():
                    tf = el.get("typeface")
                    if tf:
                        font_names.add(tf)
                    scheme = el.get("val")
                    if el.tag.endswith("}clrScheme") or el.tag.endswith("}srgbClr"):
                        if scheme:
                            color_names.add(scheme)
            return {
                "paths": names,
                "sha256": sha256_bytes(b"".join(blobs)),
                "fonts": sorted(font_names),
                "colors": sorted(color_names),
            }
    except Exception as exc:
        return {"error": str(exc)}


def collect_fonts_from_deck(path):
    # Theme fonts (including major/minor latin and east-asian).
    theme_fonts = set()
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if not re.match(r"ppt/theme/theme\d+\.xml$", name):
                    continue
                try:
                    root = etree.fromstring(zf.read(name))
                except Exception:
                    continue
                for parent_tag in ("majorFont", "minorFont"):
                    for parent in root.iter("{%s}%s" % (NS["a"], parent_tag)):
                        for child_tag in ("latin", "ea", "cs"):
                            child = parent.find("a:" + child_tag, NS)
                            if child is not None and child.get("typeface"):
                                theme_fonts.add(child.get("typeface"))
    except Exception:
        pass
    # Explicit run fonts used in slides/layouts/masters.
    used = set(theme_fonts)
    try:
        from pptx import Presentation
        prs = Presentation(str(path))
        for slide in prs.slides:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            if run.font.name:
                                used.add(run.font.name)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for para in cell.text_frame.paragraphs:
                                for run in para.runs:
                                    if run.font.name:
                                        used.add(run.font.name)
    except Exception:
        pass
    used = sorted(f for f in used if f and not f.startswith("+"))
    return used, theme_fonts


def available_fonts():
    """Return (set_of_families, method) or (None, 'unknown')."""
    fc = find_executable(["fc-list", "fc-list.exe"])
    if fc:
        res = run_cmd([fc, ":", "family"], timeout=30)
        if res["ok"]:
            fams = set()
            for line in res["stdout"].splitlines():
                for part in line.split(","):
                    p = part.strip().strip('"')
                    if p:
                        fams.add(p.lower())
            return fams, "fc-list"
    if __import__("os").name == "nt":
        try:
            import winreg
            fams = set()
            for root_key in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                try:
                    key = winreg.OpenKey(root_key, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
                except OSError:
                    continue
                i = 0
                while True:
                    try:
                        name, value, _ = winreg.EnumValue(key, i)
                    except OSError:
                        break
                    i += 1
                    name = re.sub(r"\s*\((TrueType|OpenType|All res|PostScript)\)\s*$", "", name)
                    fams.add(name.lower())
            if fams:
                return fams, "windows-registry"
        except Exception:
            pass
    return None, "unknown"


def embedded_fonts(path):
    try:
        with zipfile.ZipFile(path) as zf:
            if not any(n.startswith("ppt/fonts/") for n in zf.namelist()):
                return []
            root = etree.fromstring(zf.read("ppt/presentation.xml"))
            names = []
            for el in root.iter("{%s}embeddedFont" % NS["p"]):
                for child in el:
                    if child.tag.endswith("}font") and child.get("typeface"):
                        names.append(child.get("typeface"))
            return sorted(set(names))
    except Exception:
        return []


def font_report(path):
    used, theme_fonts = collect_fonts_from_deck(path)
    available, method = available_fonts()
    embedded = embedded_fonts(path)
    if available is None:
        missing = []
        unknown = True
    else:
        avail = set(available) | {f.lower() for f in embedded}
        missing = sorted(f for f in used if f.lower() not in avail)
        unknown = False
    return {
        "path": str(path),
        "used": used,
        "theme_fonts": sorted(theme_fonts),
        "available_method": method,
        "availability_unknown": unknown,
        "missing": missing,
        "embedded": embedded,
    }


def slide_record(slide, index, include_shapes=False, include_text=False):
    title = ""
    try:
        if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
            title = slide.shapes.title.text_frame.text
    except Exception:
        title = ""
    pics = 0
    tables = 0
    charts = 0
    text_chars = 0
    shapes = []
    for sh in slide.shapes:
        try:
            if sh.shape_type is not None and "PICTURE" in str(sh.shape_type).upper():
                pics += 1
        except Exception:
            pass
        if getattr(sh, "has_table", False):
            tables += 1
        if getattr(sh, "has_chart", False):
            charts += 1
        if getattr(sh, "has_text_frame", False):
            text_chars += len(sh.text_frame.text or "")
        if include_shapes:
            rec = {
                "shape_id": getattr(sh, "shape_id", None),
                "name": sh.name,
                "shape_type": str(sh.shape_type),
                "is_placeholder": bool(getattr(sh, "is_placeholder", False)),
                "placeholder_type": type_name(sh) if getattr(sh, "is_placeholder", False) else None,
                "left": emu(sh.left),
                "top": emu(sh.top),
                "width": emu(sh.width),
                "height": emu(sh.height),
                "has_text": bool(getattr(sh, "has_text_frame", False)),
                "text_preview": norm_space(sh.text_frame.text)[:200] if getattr(sh, "has_text_frame", False) else "",
            }
            if getattr(sh, "is_placeholder", False):
                rec["placeholder_idx"] = sh.placeholder_format.idx
            shapes.append(rec)
    notes = ""
    try:
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        notes = ""
    rec = {
        "index": index,
        "slide_id": getattr(slide, "slide_id", None),
        "layout": slide.slide_layout.name,
        "title": title,
        "pictures": pics,
        "tables": tables,
        "charts": charts,
        "text_chars": text_chars,
        "notes_chars": len(notes),
        "notes_preview": norm_space(notes)[:200],
    }
    if include_text:
        rec["text"] = norm_space("\n".join(
            sh.text_frame.text for sh in slide.shapes if getattr(sh, "has_text_frame", False)
        ))
        rec["notes"] = notes
    if include_shapes:
        rec["shapes"] = shapes
    return rec


def inspect_deck(path, with_shapes=False, with_text=False, with_layouts=True):
    from pptx import Presentation
    p = Path(path)
    prs = Presentation(str(p))
    data = file_record(p)
    data.update({
        "slide_size_emu": {"width": int(prs.slide_width), "height": int(prs.slide_height)},
        "slide_size_in": {"width": inches(prs.slide_width), "height": inches(prs.slide_height)},
        "slide_count": len(prs.slides),
        "layout_count": len(prs.slide_layouts),
        "masters": [
            {
                "name": master.name if hasattr(master, "name") else "",
                "layout_count": len(master.slide_layouts),
                "title_base_size": title_base_size(master),
                "body_base_sizes": {str(k): v for k, v in body_base_sizes(master).items()},
            }
            for master in prs.slide_masters
        ],
        "theme": theme_info(p),
        "theme_fonts": theme_font_scheme(p),
        "theme_colors": theme_colors(p),
    })
    if with_layouts:
        data["layouts"] = [layout_record(layout, index=i) for i, layout in enumerate(prs.slide_layouts)]
    data["slides"] = [slide_record(slide, i + 1, include_shapes=with_shapes, include_text=with_text)
                      for i, slide in enumerate(prs.slides)]
    data["fonts"] = font_report(p)
    return data
