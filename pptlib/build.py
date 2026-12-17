"""Build or edit an editable PPTX from a declarative slide plan."""
from __future__ import annotations

import csv
import json
import math
import shutil
from pathlib import Path

from lxml import etree
from pptx import Presentation
try:
    from pptx.chart.data import CategoryChartData, XyChartData
except ImportError:  # older python-pptx
    from pptx.chart.data import CategoryChartData, XYChartData as XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from . import paper as paper_mod
from .evidence import (build_evidence_entry, build_evidence_map, collect_sources,
                       format_source, slide_sources)
from .inspect import (body_base_sizes, resolve_level_sizes, theme_colors,
                      theme_font_scheme, title_base_size, type_name)
from .util import (as_list, ensure_empty_dir, estimate_lines, file_record, norm_space,
                   now_iso, read_json, sha256_file, write_json, write_text)

EMU_IN = 914400
EMU_PT = 12700
TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
BODY_LIKE = {"BODY", "OBJECT", "VERTICAL_BODY"}
CONTENT_TYPES = {"BODY", "OBJECT", "PICTURE", "CHART", "TABLE", "VERTICAL_BODY"}
SKIP_PH_TYPES = {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}
PICTURE_TYPES = {"PICTURE"}


# ---------------------------------------------------------------------------
# Path / conversion helpers
# ---------------------------------------------------------------------------

def _int_inches(v):
    return int(round(float(v) * EMU_IN))


def _pt_from_emu(v):
    return float(v or 0) / EMU_PT


def _emu_pt(v):
    return float(v or 0) / EMU_PT


def resolve_path(value, bases):
    if value is None or value == "":
        return None
    p = Path(str(value))
    if p.is_absolute():
        return p if p.exists() else p
    candidates = []
    for base in bases:
        if base is None:
            continue
        q = Path(base) / p
        candidates.append(q)
        if q.exists():
            return q
    if p.exists():
        return p
    return candidates[0] if candidates else p


def _normalize_name(s):
    return "".join(ch for ch in str(s or "").lower() if ch.isalnum())


def find_layout(prs, value):
    if value is None:
        return None
    if isinstance(value, int) or (isinstance(value, str) and value.strip().isdigit()):
        try:
            idx = int(value)
            if 0 <= idx < len(prs.slide_layouts):
                return prs.slide_layouts[idx]
        except Exception:
            pass
        return None
    needle = _normalize_name(value)
    if not needle:
        return None
    for layout in prs.slide_layouts:
        if _normalize_name(layout.name) == needle:
            return layout
    for layout in prs.slide_layouts:
        name = _normalize_name(layout.name)
        if needle and (needle in name or name in needle):
            return layout
    # Token overlap fallback.
    for layout in prs.slide_layouts:
        name = _normalize_name(layout.name)
        if any(tok and tok in name for tok in needle.split()):
            return layout
    return None


def get_title_placeholder(slide):
    try:
        t = slide.shapes.title
        if t is not None:
            return t
    except Exception:
        pass
    for ph in slide.placeholders:
        if type_name(ph) in TITLE_TYPES:
            return ph
    return None


def subtitle_placeholder(slide):
    for ph in slide.placeholders:
        if type_name(ph) == "SUBTITLE":
            return ph
    return None


def content_placeholders(slide):
    out = []
    for ph in slide.placeholders:
        t = type_name(ph)
        if t in CONTENT_TYPES:
            out.append(ph)
    out.sort(key=lambda ph: ((ph.top or 0), (ph.left or 0)))
    return out


def has_picture_placeholder(slide):
    return any(type_name(ph) in PICTURE_TYPES for ph in slide.placeholders)


def _shape_area(sh):
    try:
        return float(sh.width or 0) * float(sh.height or 0)
    except Exception:
        return 0.0


def _remove_shape(shape):
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def remove_all_slides(prs):
    sldIdLst = prs.slides._sldIdLst
    for el in list(sldIdLst):
        rId = el.get(qn("r:id"))
        sldIdLst.remove(el)
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass


def finalize_slide_order(prs, desired):
    sldIdLst = prs.slides._sldIdLst
    mapping = {}
    for el in sldIdLst:
        try:
            mapping[int(el.get("id"))] = el
        except Exception:
            continue
    desired_ids = [s.slide_id for s in desired]
    for el in list(sldIdLst):
        try:
            sid = int(el.get("id"))
        except Exception:
            continue
        if sid not in desired_ids:
            rId = el.get(qn("r:id"))
            sldIdLst.remove(el)
            if rId:
                try:
                    prs.part.drop_rel(rId)
                except Exception:
                    pass
    for s in desired:
        el = mapping.get(s.slide_id)
        if el is None:
            continue
        sldIdLst.remove(el)
        sldIdLst.append(el)


# ---------------------------------------------------------------------------
# Text / bullets / fitting
# ---------------------------------------------------------------------------

def _insert_bullet_node(pPr, node):
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip"):
        for old in pPr.findall(qn(tag)):
            pPr.remove(old)
    anchor = None
    for tag in ("a:tabLst", "a:defRPr", "a:extLst"):
        cand = pPr.find(qn(tag))
        if cand is not None:
            anchor = cand
            break
    if anchor is not None:
        anchor.addprevious(node)
    else:
        pPr.append(node)


def _set_no_bullet(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    node = etree.SubElement(pPr, qn("a:buNone"))
    _insert_bullet_node(pPr, node)


def _set_bullet(paragraph, level):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(0.28 * (level + 1)))))
    pPr.set("indent", str(int(-Inches(0.22))))
    node = etree.Element(qn("a:buChar"))
    node.set("char", "•" if level == 0 else ("–" if level == 1 else "·"))
    _insert_bullet_node(pPr, node)


def _set_run_fonts(run, latin=None, ea=None):
    if latin:
        run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", ea or latin), ("a:cs", latin or ea)):
        if not face:
            continue
        node = rPr.find(qn(tag))
        if node is None:
            node = etree.Element(qn(tag))
            rPr.append(node)
        node.set("typeface", face)


def _normalize_items(content, role):
    if content is None:
        return []
    if isinstance(content, str):
        content = [content]
    elif isinstance(content, dict):
        content = [content]
    if not isinstance(content, list):
        content = [content]
    items = []
    for raw in content:
        if isinstance(raw, str):
            item = {"text": raw, "level": 0}
        elif isinstance(raw, dict):
            item = dict(raw)
            item.setdefault("text", "")
            try:
                item["level"] = int(item.get("level", 0) or 0)
            except Exception:
                item["level"] = 0
        else:
            item = {"text": str(raw), "level": 0}
        if role in {"title", "subtitle", "caption", "footer", "blocktitle", "label"}:
            item["no_bullet"] = True
        if item.get("no_bullet"):
            item["no_bullet"] = True
        items.append(item)
    return items


def _item_text(item):
    if item.get("segments"):
        return "".join(str(s.get("text", "")) if isinstance(s, dict) else str(s)
                       for s in item["segments"])
    return str(item.get("text", ""))


def _role_base_levels(role, master):
    if role == "title":
        sz = title_base_size(master)
        return {i: sz for i in range(1, 10)}
    if role == "caption":
        return {i: 10.0 for i in range(1, 10)}
    if role == "footer":
        return {i: 8.0 for i in range(1, 10)}
    if role == "subtitle":
        levels = body_base_sizes(master)
        return {k: max(10.0, v * 0.62) for k, v in levels.items()}
    return body_base_sizes(master)


def _role_min_size(role):
    return {"title": 16.0, "subtitle": 10.0, "caption": 8.0, "footer": 6.0,
            "blocktitle": 8.0, "label": 8.0}.get(role, 8.0)


def _base_sizes_for(shape, slide, role):
    if getattr(shape, "is_placeholder", False):
        try:
            info = resolve_level_sizes(shape, slide)
            return info["levels"], info.get("source", "placeholder")
        except Exception:
            pass
    return _role_base_levels(role, slide.slide_layout.slide_master), "master"


def _measure(items, sizes, width_pt, height_pt, margins, role):
    ml, mr, mt, mb = margins
    avail_w = max(20.0, width_pt - ml - mr)
    available = max(10.0, height_pt)
    total = 0.0
    for item, size in zip(items, sizes):
        text = _item_text(item)
        level = int(item.get("level", 0) or 0)
        indent = 0.0
        if role not in {"title", "subtitle", "caption", "footer"}:
            indent = 0.20 * 72.0 * (level + 1)
        w = max(15.0, avail_w - indent)
        lines = estimate_lines(text, w, size)
        total += lines * size * 1.20
        total += 4.0
    total += mt + mb
    return total, available


def _margins_pt(tf):
    def val(v, default):
        try:
            return max(0.0, float(v) / EMU_PT)
        except Exception:
            return default
    return (val(tf.margin_left, 7.2), val(tf.margin_right, 7.2),
            val(tf.margin_top, 3.6), val(tf.margin_bottom, 3.6))


def _fit_run_sizes(shape, items, base_levels, role, base_sizes=None, min_size=None):
    tf = shape.text_frame
    width_pt = _pt_from_emu(shape.width)
    height_pt = _pt_from_emu(shape.height)
    margins = _margins_pt(tf)
    if base_sizes is None:
        base_sizes = []
        for item in items:
            if item.get("size"):
                try:
                    base_sizes.append(float(item["size"]))
                    continue
                except Exception:
                    pass
            lvl = int(item.get("level", 0) or 0) + 1
            base_sizes.append(float(base_levels.get(lvl, base_levels.get(1, 18.0))))
    lo = float(min_size if min_size is not None else _role_min_size(role))
    chosen = 0.4
    final_sizes = [max(min(lo, b), b * 0.4) for b in base_sizes]
    estimated = None
    for step in range(0, 26):
        scale = 1.0 - step * 0.03
        sizes = [max(min(lo, b), b * scale) for b in base_sizes]
        est, avail = _measure(items, sizes, width_pt, height_pt, margins, role)
        estimated = (est, avail)
        if est <= avail * 0.99:
            chosen = scale
            final_sizes = sizes
            break
    else:
        chosen = 0.25
        final_sizes = [max(min(lo, b), b * chosen) for b in base_sizes]
        est, avail = _measure(items, final_sizes, width_pt, height_pt, margins, role)
        estimated = (est, avail)
    for para, size in zip(tf.paragraphs, final_sizes):
        for run in para.runs:
            run.font.size = Pt(size)
    overflow = bool(estimated and estimated[0] > estimated[1] * 1.02)
    return {
        "role": role,
        "box_pt": [round(width_pt, 1), round(height_pt, 1)],
        "estimated_height_pt": round(estimated[0], 1) if estimated else None,
        "available_height_pt": round(estimated[1], 1) if estimated else None,
        "font_scale": round(chosen, 3),
        "final_sizes_pt": [round(s, 1) for s in final_sizes],
        "overflow": overflow,
    }


def apply_text(shape, content, role, slide, ctx, base_levels=None, explicit_bullets=False,
               set_fonts=False, font_pair=None, min_size=None, fit=True):
    items = _normalize_items(content, role)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    if not getattr(shape, "is_placeholder", False):
        tf.margin_left = Inches(0.03)
        tf.margin_right = Inches(0.03)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        try:
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.vertical_anchor = MSO_ANCHOR.TOP
        except Exception:
            pass
    if base_levels is None:
        base_levels, _src = _base_sizes_for(shape, slide, role)
    if not items:
        return {"role": role, "items": 0, "overflow": False}
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = int(item.get("level", 0) or 0)
        if item.get("no_bullet"):
            _set_no_bullet(p)
        elif explicit_bullets:
            _set_bullet(p, p.level)
        segments = item.get("segments")
        if not segments:
            text = str(item.get("text", "")).replace("\r", " ").replace("\n", " ")
            segments = [{"text": text}]
        for seg in segments:
            seg = seg if isinstance(seg, dict) else {"text": str(seg)}
            text = str(seg.get("text", "")).replace("\r", " ").replace("\n", " ")
            run = p.add_run()
            run.text = text
            if seg.get("bold") or item.get("bold"):
                run.font.bold = True
            if seg.get("italic") or item.get("italic"):
                run.font.italic = True
            color = seg.get("color") or item.get("color")
            if color:
                try:
                    run.font.color.rgb = RGBColor.from_string(str(color).lstrip("#"))
                except Exception:
                    pass
            if set_fonts:
                try:
                    run.font.color.theme_color = MSO_THEME_COLOR.TEXT_1
                except Exception:
                    pass
                if font_pair:
                    _set_run_fonts(run, font_pair[0], font_pair[1])
    fit_info = None
    if fit:
        try:
            fit_info = _fit_run_sizes(shape, items, base_levels, role, min_size=min_size)
        except Exception as exc:
            ctx["warnings"].append(f"text fitting failed on {shape.name}: {exc}")
    return {"role": role, "items": len(items), "fit": fit_info}


def _font_pair(ctx, role="body"):
    tf = ctx.get("theme_fonts") or {}
    if role == "title":
        return (tf.get("major_latin"), tf.get("major_ea"))
    return (tf.get("minor_latin"), tf.get("minor_ea"))


def add_textbox(slide, box, content, role, ctx, explicit_bullets=False, name=None,
                min_size=None, bold=False):
    x, y, w, h = [int(round(float(v))) for v in box]
    if w <= 0 or h <= 0:
        ctx["warnings"].append(f"skipped empty text box {name}: {box}")
        return None
    shape = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    if name:
        shape.name = name
    try:
        shape.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass
    items = content
    if isinstance(items, list):
        items = [dict(it, bold=True) if isinstance(it, dict) and bold else it for it in items]
    elif bold:
        items = [{"text": str(items), "bold": True}]
    res = apply_text(shape, items, role, slide, ctx,
                     explicit_bullets=explicit_bullets, set_fonts=True,
                     font_pair=_font_pair(ctx, "title" if role == "title" else "body"),
                     min_size=min_size)
    ctx["fit_records"].append({
        "slide": getattr(slide, "slide_id", None),
        "shape": shape.name,
        "role": role,
        "fit": res.get("fit") if isinstance(res, dict) else None,
    })
    return shape


def add_caption(slide, region, text, ctx, name="Caption"):
    if not text:
        return None
    # Callers pass the exact caption sub-rectangle.  Do not shrink it again.
    return add_textbox(slide, tuple(int(round(float(v))) for v in region), text, "caption",
                       ctx, explicit_bullets=False, name=name, min_size=8)


# ---------------------------------------------------------------------------
# Visuals: images, tables, charts
# ---------------------------------------------------------------------------

def _safe_remove_content_placeholder(ph):
    try:
        _remove_shape(ph)
    except Exception:
        pass


def _materialize_image(spec, ctx):
    """Resolve/copy/render an image spec; return (path, record)."""
    spec = dict(spec) if isinstance(spec, dict) else {"path": str(spec)}
    out_dir = ctx["out_dir"]
    figure_dir = out_dir / "figures"
    asset_dir = out_dir / "assets"
    figure_dir.mkdir(parents=True, exist_ok=True)
    asset_dir.mkdir(parents=True, exist_ok=True)
    # PDF page crop / render.
    pdf = spec.get("pdf") or (spec.get("path") if str(spec.get("path", "")).lower().endswith(".pdf") else None)
    page = spec.get("page") or spec.get("pdf_page")
    if pdf and page:
        pdf_path = resolve_path(pdf, ctx["bases"])
        page = int(page)
        bbox = spec.get("bbox")
        bbox_points = spec.get("bbox_points")
        if bbox and isinstance(bbox, str):
            bbox = [float(v) for v in bbox.split(",")]
        if bbox_points and isinstance(bbox_points, str):
            bbox_points = [float(v) for v in bbox_points.split(",")]
        digest = sha256_file(pdf_path)[:10] if pdf_path and Path(pdf_path).exists() else "pdf"
        name = spec.get("out_name") or f"{digest}_p{page}.png"
        target = figure_dir / name
        info = paper_mod.render_page(pdf_path, page, target, dpi=int(spec.get("dpi", 180)),
                                    bbox=bbox, bbox_points=bbox_points)
        rec = {"source": str(pdf_path), "render": info, "target": str(target),
               "sha256": sha256_file(target), "page": page, "bbox": bbox,
               "bbox_points": bbox_points}
        return target, rec
    path = spec.get("path") or spec.get("file") or spec.get("image")
    if not path:
        raise ValueError("visual has no path/pdf/page")
    src = resolve_path(path, ctx["bases"])
    if not src.exists():
        raise FileNotFoundError(f"visual file not found: {src}")
    current = src
    # Optional crop of an already-extracted image.
    if spec.get("crop"):
        crop = spec["crop"]
        if isinstance(crop, str):
            crop = [float(v) for v in crop.split(",")]
        target = figure_dir / (spec.get("out_name") or (src.stem + "_crop.png"))
        paper_mod.crop_image(current, target, crop)
        current = target
    # Copy external assets into the result package so the output is self-contained.
    try:
        current.resolve().relative_to(out_dir.resolve())
        target = current
    except Exception:
        target = asset_dir / (sha256_file(current)[:10] + "_" + current.name)
        if not target.exists():
            shutil.copyfile(current, target)
        current = target
    rec = {"source": str(src), "target": str(current), "sha256": sha256_file(current)}
    try:
        from .paper import image_info
        rec.update(image_info(current))
    except Exception:
        pass
    return current, rec


def add_picture_fitted(slide, spec, region, ctx, name=None):
    path, rec = _materialize_image(spec, ctx)
    ctx["image_records"].append(rec)
    x, y, w, h = [int(round(float(v))) for v in region]
    if w <= 0 or h <= 0:
        raise ValueError("empty image region")
    from PIL import Image
    with Image.open(str(path)) as im:
        iw, ih = im.size
    scale = min(w / iw, h / ih)
    nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
    left = x + (w - nw) // 2
    top = y + (h - nh) // 2
    pic = slide.shapes.add_picture(str(path), Emu(left), Emu(top), Emu(nw), Emu(nh))
    alt = spec.get("alt") or spec.get("caption") or spec.get("source_label") or name or "Figure"
    try:
        pic._element.nvPicPr.cNvPr.set("descr", str(alt))
        pic._element.nvPicPr.cNvPr.set("name", name or Path(path).stem)
    except Exception:
        pass
    # Low-resolution warning: displayed DPI below ~90.
    try:
        dpi = iw / (nw / EMU_IN) if nw else 0
        if dpi and dpi < 90:
            ctx["warnings"].append(
                f"image {Path(path).name} is displayed at ~{dpi:.0f} DPI; consider a higher-resolution crop")
    except Exception:
        pass
    return pic, rec


def _record_data(ctx, slide, kind, source_path, payload):
    """Persist the exact table/chart data used so numbers are independently traceable."""
    out_dir = ctx["out_dir"]
    data_dir = out_dir / "assets" / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    src = Path(source_path) if source_path else None
    if src and src.exists():
        target = data_dir / (sha256_file(src)[:10] + "_" + src.name)
        if not target.exists():
            shutil.copyfile(src, target)
    else:
        target = data_dir / ("%s_slide_%s.json" % (kind, getattr(slide, "slide_id", "x")))
        write_json(target, payload)
    rec = {
        "slide_id": getattr(slide, "slide_id", None),
        "kind": kind,
        "source_path": str(src) if src else None,
        "target": str(target),
        "sha256": sha256_file(target),
    }
    ctx.setdefault("data_records", []).append(rec)
    return rec


def _load_table_data(spec, ctx):
    columns = spec.get("columns") or spec.get("header") or []
    rows = spec.get("rows") or spec.get("data") or []
    data_path = None
    if spec.get("data_path"):
        p = resolve_path(spec["data_path"], ctx["bases"])
        data_path = p
        text = p.read_text(encoding="utf-8-sig", errors="replace")
        delimiter = "\t" if p.suffix.lower() in (".tsv", ".tab") else ","
        data = list(csv.reader(text.splitlines(), delimiter=delimiter))
        if not data:
            return [], [], data_path
        if spec.get("header", True):
            columns = data[0]
            rows = data[1:]
        else:
            rows = data
            columns = columns or [f"c{i+1}" for i in range(len(data[0]))]
    if rows and isinstance(rows[0], dict):
        if not columns:
            columns = list(rows[0].keys())
        rows = [[r.get(c, "") for c in columns] for r in rows]
    elif rows and not isinstance(rows[0], (list, tuple)):
        rows = [[r] for r in rows]
    if not columns and rows:
        columns = [f"c{i+1}" for i in range(len(rows[0]))]
    if not columns:
        return [], [], data_path
    clean = []
    for row in rows:
        row = list(row)
        if len(row) < len(columns):
            row += [""] * (len(columns) - len(row))
        clean.append(row[:len(columns)])
    return columns, clean, data_path


def _contrast_text(hex_rgb):
    try:
        r = int(hex_rgb[0:2], 16)
        g = int(hex_rgb[2:4], 16)
        b = int(hex_rgb[4:6], 16)
        lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
        return "FFFFFF" if lum < 150 else "111111"
    except Exception:
        return "FFFFFF"


def add_table_block(slide, spec, region, ctx, name="Data table"):
    columns, rows, data_path = _load_table_data(spec, ctx)
    if not columns or not rows:
        raise ValueError("table has no rows/columns")
    _record_data(ctx, slide, "table", data_path,
                 {"columns": columns, "rows": rows})
    x, y, w, h = [int(round(float(v))) for v in region]
    caption = spec.get("caption") or ""
    gap = _int_inches(0.04)
    cap_h = _int_inches(0.34) if caption else 0
    max_table_h = h - (cap_h + gap if caption else 0)
    if max_table_h < _int_inches(0.6):
        raise ValueError("table region is too small")
    nrows, ncols = len(rows) + 1, len(columns)
    table_shape = slide.shapes.add_table(nrows, ncols, Emu(x), Emu(y), Emu(w), Emu(max_table_h))
    table = table_shape.table
    try:
        table.first_row = True
        table.horz_banding = True
        table.vert_banding = False
    except Exception:
        pass
    # Column widths.
    widths = spec.get("col_widths") or spec.get("column_widths")
    if isinstance(widths, list) and len(widths) == ncols:
        total = sum(float(v) for v in widths) or 1.0
        for i, v in enumerate(widths):
            table.columns[i].width = Emu(max(1, int(w * float(v) / total)))
    # Font size.
    font_size = spec.get("font_size")
    if not font_size:
        if nrows <= 4 and ncols <= 5:
            font_size = 16
        elif nrows <= 6 and ncols <= 5:
            font_size = 14
        elif nrows <= 10:
            font_size = 11
        else:
            font_size = 9
        if any(len(str(cell)) > 45 for row in rows for cell in row):
            font_size = min(font_size, 10)
    font_size = float(font_size)
    theme_cols = ctx.get("theme_colors") or []
    header_bg = None
    header_fg = "FFFFFF"
    if len(theme_cols) >= 1:
        header_bg = theme_cols[0]
        header_fg = _contrast_text(header_bg)
    minor = (ctx.get("theme_fonts") or {}).get("minor_latin")
    def style_cell(cell, text, header=False):
        cell.margin_left = Inches(0.04)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        try:
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        except Exception:
            pass
        cell.text_frame.word_wrap = True
        tf = cell.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = str(text)
        run.font.size = Pt(font_size)
        if header:
            run.font.bold = True
        if minor:
            _set_run_fonts(run, minor, (ctx.get("theme_fonts") or {}).get("minor_ea"))
        if header and header_bg:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(header_bg)
            run.font.color.rgb = RGBColor.from_string(header_fg)
    for j, col in enumerate(columns):
        style_cell(table.cell(0, j), col, header=True)
    for i, row in enumerate(rows, 1):
        for j, val in enumerate(row):
            style_cell(table.cell(i, j), val, header=False)
    # Content-sized rows rather than stretching a 3-row table over the whole slide.
    data_row_h = max(_int_inches(0.38), int(font_size * 1.7 * EMU_PT))
    header_row_h = max(_int_inches(0.42), int(font_size * 1.9 * EMU_PT))
    heights = [header_row_h] + [data_row_h] * (nrows - 1)
    total_h = sum(heights)
    if total_h > max_table_h:
        scale = max_table_h / float(total_h)
        heights = [max(1, int(v * scale)) for v in heights]
        total_h = sum(heights)
    group_h = total_h + (gap + cap_h if caption else 0)
    start_y = y + max(0, int((h - group_h) / 2))
    table_shape.top = Emu(int(start_y))
    table_shape.height = Emu(int(total_h))
    for i, rh in enumerate(heights):
        try:
            table.rows[i].height = Emu(int(rh))
        except Exception:
            pass
    table_shape.name = name
    if caption:
        add_caption(slide, (x, start_y + total_h + gap, w, cap_h), caption, ctx)
    return table_shape


def _chart_type(kind):
    k = str(kind or "column").lower().strip().replace("-", "_")
    mapping = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "line_smooth": XL_CHART_TYPE.LINE,
        "pie": XL_CHART_TYPE.PIE,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
        "area": XL_CHART_TYPE.AREA,
        "scatter": XL_CHART_TYPE.XY_SCATTER,
        "xy": XL_CHART_TYPE.XY_SCATTER,
    }
    if k not in mapping:
        raise ValueError(f"unsupported chart type: {kind}")
    return mapping[k], k


def _load_chart_data(spec, ctx):
    categories = spec.get("categories") or []
    series = spec.get("series") or []
    data_path = None
    if spec.get("data_path"):
        p = resolve_path(spec["data_path"], ctx["bases"])
        data_path = p
        text = p.read_text(encoding="utf-8-sig", errors="replace")
        delimiter = "\t" if p.suffix.lower() in (".tsv", ".tab") else ","
        data = list(csv.reader(text.splitlines(), delimiter=delimiter))
        if not data:
            raise ValueError("chart data file is empty")
        header = data[0]
        cat_col = spec.get("category_column")
        if isinstance(cat_col, str):
            cat_col = header.index(cat_col) if cat_col in header else int(cat_col)
        if cat_col is None:
            cat_col = 0
        categories = [row[cat_col] for row in data[1:]]
        value_cols = spec.get("value_columns") or spec.get("series_columns")
        if value_cols is None:
            value_cols = [h for i, h in enumerate(header) if i != cat_col]
        if isinstance(value_cols, str):
            value_cols = [value_cols]
        series = []
        for name in value_cols:
            idx = header.index(name) if name in header else int(name)
            series.append({"name": str(header[idx]), "values": [row[idx] for row in data[1:]]})
    if isinstance(series, dict):
        series = [series]
    norm = []
    for s in series:
        if isinstance(s, dict):
            name = s.get("name") or s.get("label") or "series"
            values = s.get("values") or s.get("y") or []
            x = s.get("x")
            norm.append({"name": str(name), "values": values, "x": x})
        elif isinstance(s, (list, tuple)):
            norm.append({"name": "series", "values": list(s), "x": spec.get("x")})
    if not norm:
        raise ValueError("chart has no series")
    return categories, norm, data_path


def add_chart_block(slide, spec, region, ctx, name="Chart"):
    kind = spec.get("type") or spec.get("chart_type") or "column"
    chart_type, kind_norm = _chart_type(kind)
    categories, series, data_path = _load_chart_data(spec, ctx)
    _record_data(ctx, slide, "chart", data_path,
                 {"categories": categories,
                  "series": [{"name": s.get("name"), "values": s.get("values"),
                              "x": s.get("x")} for s in series]})
    x, y, w, h = [int(round(float(v))) for v in region]
    caption = spec.get("caption") or ""
    if caption:
        cap_h = min(_int_inches(0.34), int(h * 0.22))
        chart_h = h - cap_h - _int_inches(0.04)
    else:
        cap_h = 0
        chart_h = h
    if chart_h < _int_inches(0.8):
        raise ValueError("chart region is too small")
    if kind_norm in ("scatter", "xy"):
        cd = XyChartData()
        for s in series:
            xs = s.get("x") or spec.get("x") or []
            ys = s.get("values") or []
            if not xs:
                xs = list(range(1, len(ys) + 1))
            cd.add_series(s["name"], [float(v) for v in xs], [float(v) for v in ys])
    else:
        cd = CategoryChartData()
        cd.categories = categories or [str(i + 1) for i in range(max(len(s["values"]) for s in series))]
        for s in series:
            cd.add_series(s["name"], [float(v) for v in s["values"]])
    chart_shape = slide.shapes.add_chart(chart_type, Emu(x), Emu(y), Emu(w), Emu(chart_h), cd)
    chart = chart_shape.chart
    if spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(spec["title"])
    else:
        chart.has_title = False
    try:
        chart.font.size = Pt(float(spec.get("font_size", 10)))
        minor = (ctx.get("theme_fonts") or {}).get("minor_latin")
        if minor:
            chart.font.name = minor
    except Exception:
        pass
    if spec.get("legend") is not None:
        chart.has_legend = bool(spec.get("legend"))
    else:
        chart.has_legend = len(series) > 1
    if chart.has_legend:
        try:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        except Exception:
            pass
    # Axis titles.
    try:
        if kind_norm not in ("pie", "doughnut"):
            if spec.get("x_title"):
                chart.category_axis.has_title = True
                chart.category_axis.axis_title.text_frame.text = str(spec["x_title"])
            if spec.get("y_title"):
                chart.value_axis.has_title = True
                chart.value_axis.axis_title.text_frame.text = str(spec["y_title"])
    except Exception:
        pass
    # Theme colours.
    theme_cols = ctx.get("theme_colors") or []
    colors = theme_cols[:max(3, len(series))] if theme_cols else []
    try:
        plot = chart.plots[0]
        for i, s in enumerate(plot.series):
            if not colors:
                break
            color = colors[i % len(colors)]
            if kind_norm in ("line", "line_smooth", "scatter", "xy"):
                s.format.line.color.rgb = RGBColor.from_string(color)
            elif kind_norm in ("pie", "doughnut"):
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = RGBColor.from_string(color)
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = RGBColor.from_string(color)
        if spec.get("data_labels"):
            plot.has_data_labels = True
            try:
                plot.data_labels.font.size = Pt(9)
            except Exception:
                pass
    except Exception:
        pass
    chart_shape.name = name
    if caption:
        add_caption(slide, (x, y + chart_h + _int_inches(0.02), w, h - chart_h),
                    caption, ctx)
    return chart_shape


# ---------------------------------------------------------------------------
# Layout selection, footer, content composition
# ---------------------------------------------------------------------------

def _content_count(layout):
    return sum(1 for ph in layout.placeholders if type_name(ph) in CONTENT_TYPES)


def _layout_score(layout, role, blocks, plan_slide):
    name = str(layout.name or "").lower()
    norm = _normalize_name(layout.name)
    n_content = _content_count(layout)
    has_pic = any(type_name(ph) in PICTURE_TYPES for ph in layout.placeholders)
    has_title = any(type_name(ph) in TITLE_TYPES for ph in layout.placeholders)
    has_subtitle = any(type_name(ph) == "SUBTITLE" for ph in layout.placeholders)
    needed = len(blocks)
    score = 0
    if role in {"title", "cover"}:
        if has_subtitle:
            score += 8
        if "title" in name and ("slide" in name or "cover" in name):
            score += 10
        if "title only" in name:
            score += 2
        if n_content >= 1:
            score -= 2
        if "section" in name:
            score -= 4
    elif role in {"section", "divider"}:
        if "section" in name or "divider" in name:
            score += 12
        if n_content == 1:
            score += 3
        if has_subtitle:
            score += 2
    elif needed == 0:
        if "title only" in name or "blank" in name:
            score += 8
        if n_content == 0:
            score += 4
        if has_title:
            score += 1
    else:
        if n_content == needed:
            score += 4
        elif n_content > needed:
            score += max(1, 4 - 2 * (n_content - needed))
        else:
            score -= 5 * (needed - n_content)
        if needed >= 2 and ("two" in name or "2" in name):
            score += 5
        elif needed >= 2 and "comparison" in name:
            score += 2
        if needed == 1 and "title and content" in name:
            score += 4
        if any(b.get("kind") == "image" for b in blocks) and has_pic:
            score += 4
        if any(b.get("kind") == "image" for b in blocks) and ("picture" in name or "image" in name):
            score += 3
        # A picture-with-caption layout is a good fit for a single captioned image.
        if needed == 1 and any(b.get("kind") == "image" and b.get("caption") for b in blocks) \
                and has_pic and any(type_name(ph) == "BODY" for ph in layout.placeholders):
            score += 6
        if "blank" in name:
            score -= 5
        if "title only" in name:
            score -= 2
        if "vertical" in name:
            score -= 8
        if "comparison" in name and needed != 2:
            score -= 5
        if "content with caption" in name:
            score -= 1
    if has_title:
        score += 1
    if "vertical" in name:
        score -= 5
    return score


def choose_layout(prs, slide_plan, blocks, role):
    requested = slide_plan.get("layout")
    if requested is not None:
        layout = find_layout(prs, requested)
        if layout is not None:
            return layout, None
        warning = f"requested layout not found: {requested!r}"
    else:
        warning = None
    scored = []
    for layout in prs.slide_layouts:
        scored.append((_layout_score(layout, role, blocks, slide_plan), layout))
    scored.sort(key=lambda x: (-x[0], str(x[1].name)))
    if scored:
        return scored[0][1], warning
    return prs.slide_layouts[0], warning


def _resolve_slide_ref(ref, base_slides, states=None):
    """Resolve a base index, internal slide id or plan slide id to a slide object."""
    if ref is None:
        return None
    sref = str(ref)
    if sref.isdigit():
        idx = int(sref)
        if 1 <= idx <= len(base_slides):
            return base_slides[idx - 1]
    for s in base_slides:
        if str(getattr(s, "slide_id", "")) == sref:
            return s
    if states:
        for st in states.values():
            if str(st.get("slide_ref")) == sref:
                return st.get("slide")
    return None


def _normalize_zip_mtimes(path, fixed_dt=None):
    """Rewrite a zip so every member has the same fixed timestamp.

    python-pptx saves each part with the current wall-clock time, so two builds
    of identical content get different bytes. Pinning every member's date makes
    the file content-addressable: same plan + same inputs -> same sha256. This is
    what lets a reviewer verify a rerun produced the same deck instead of trusting
    a claim of stability.
    """
    import datetime as _dt
    import zipfile as _zip
    import os as _os
    path = Path(path)
    if fixed_dt is None:
        fixed_dt = _dt.datetime(2020, 1, 1, 0, 0, 0)
    if fixed_dt.year < 1980:
        fixed_dt = _dt.datetime(1980, 1, 1, 0, 0, 0)
    with _zip.ZipFile(path) as zf:
        names = zf.namelist()
        blobs = [(n, zf.read(n)) for n in names]
    tmp = path.with_suffix(path.suffix + ".ztmp")
    with _zip.ZipFile(tmp, "w", _zip.ZIP_DEFLATED) as zout:
        for name, blob in blobs:
            info = _zip.ZipInfo(name, date_time=fixed_dt.timetuple()[:6])
            info.compress_type = _zip.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zout.writestr(info, blob)
    _os.replace(tmp, path)
    return path


def _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc, prs=None):
    """Always leave a machine-readable failed result and any partially built deck."""
    out_dir = Path(out_dir)
    saved = False
    if prs is not None:
        try:
            prs.save(str(out_dir / "deck.pptx"))
            saved = True
        except Exception:
            pass
    message = f"{type(exc).__name__}: {exc}"
    errs = list(ctx.get("errors") or [])
    if message not in errs:
        errs.append(message)
    try:
        write_json(out_dir / "build_report.json", {
            "schema_version": "slide-build/1.0", "status": "failed", "case_id": case_id,
            "mode": mode, "plan": str(plan_path), "warnings": ctx.get("warnings") or [],
            "errors": errs, "generated_at": now_iso(),
        })
        write_json(out_dir / "result.json", {
            "schema_version": "slide-result/1.0", "case_id": case_id,
            "status": "failed", "mode": mode, "generated_at": now_iso(),
            "presentation": {"path": str(out_dir / "deck.pptx"), "partial": True} if saved else None,
            "errors": errs, "warnings": ctx.get("warnings") or [],
        })
    except Exception:
        pass


def _normalize_block(block):
    if block is None:
        return None
    if not isinstance(block, dict):
        return {"bullets": [str(block)]}
    b = dict(block)
    if "content" in b and "bullets" not in b:
        b["bullets"] = b["content"]
    if isinstance(b.get("bullets"), str):
        b["bullets"] = [b["bullets"]]
    if isinstance(b.get("bullets"), dict):
        b["bullets"] = [b["bullets"]]
    if "figure" in b and "visual" not in b:
        b["visual"] = b["figure"]
    if "image" in b and "visual" not in b:
        b["visual"] = b["image"]
    for key in ("visual",):
        if isinstance(b.get(key), str):
            b[key] = {"path": b[key]}
    return b


def _block_kind(block):
    if not block:
        return "empty"
    if block.get("visual"):
        return "image"
    if block.get("table"):
        return "table"
    if block.get("chart"):
        return "chart"
    if block.get("bullets"):
        return "bullets"
    return "empty"


def _slide_blocks(plan_slide):
    blocks = []
    if plan_slide.get("left") or plan_slide.get("right"):
        for side in ("left", "right"):
            b = _normalize_block(plan_slide.get(side))
            if b:
                b["_side"] = side
                blocks.append(b)
        # Top-level bullets/visual are not silently dropped; they become extra blocks.
        top_bullets = plan_slide.get("bullets")
        if top_bullets:
            b = {"bullets": top_bullets}
            if plan_slide.get("bullets_title"):
                b["title"] = plan_slide.get("bullets_title")
            blocks.append(b)
        if plan_slide.get("visual") or plan_slide.get("table") or plan_slide.get("chart"):
            b = {k: plan_slide.get(k) for k in ("visual", "table", "chart") if plan_slide.get(k)}
            if plan_slide.get("visual_caption"):
                b["caption"] = plan_slide.get("visual_caption")
            blocks.append(b)
    else:
        if plan_slide.get("bullets"):
            blocks.append({"bullets": plan_slide.get("bullets")})
        if plan_slide.get("visual") or plan_slide.get("table") or plan_slide.get("chart"):
            b = {k: plan_slide.get(k) for k in ("visual", "table", "chart") if plan_slide.get(k)}
            if plan_slide.get("visual_caption"):
                b["caption"] = plan_slide.get("visual_caption")
            blocks.append(b)
    # Keep only the first content type per block (documented limitation).
    for b in blocks:
        kinds = [k for k in ("visual", "table", "chart", "bullets") if b.get(k)]
        if len(kinds) > 1:
            # Prefer visual/table/chart over bullets within a column; drop later fields.
            for k in kinds[1:]:
                if k != kinds[0]:
                    b.pop(k, None)
        if b.get("visual") and isinstance(b["visual"], str):
            b["visual"] = {"path": b["visual"]}
    return [b for b in blocks if _block_kind(b) != "empty"]


def _title_bottom(slide):
    title = get_title_placeholder(slide)
    if title is not None:
        try:
            return int(title.top or 0) + int(title.height or 0)
        except Exception:
            pass
    return 0


def content_region(slide, plan_slide, ctx, footer_top=None):
    sw = int(slide.part.package.presentation_part.presentation.slide_width)
    sh = int(slide.part.package.presentation_part.presentation.slide_height)
    left = _int_inches(0.5)
    right = _int_inches(0.5)
    top = max(_title_bottom(slide) + _int_inches(0.08), _int_inches(0.35))
    bottom = sh - _int_inches(0.35)
    if footer_top is not None:
        bottom = min(bottom, int(footer_top) - _int_inches(0.06))
    if plan_slide.get("content_top_in") is not None:
        top = max(top, _int_inches(plan_slide["content_top_in"]))
    if plan_slide.get("content_bottom_in") is not None:
        bottom = min(bottom, _int_inches(plan_slide["content_bottom_in"]))
    return (left, top, sw - left - right, max(_int_inches(0.6), bottom - top))


def _footer_band(slide):
    for ph in slide.slide_layout.placeholders:
        if type_name(ph) == "FOOTER":
            return {
                "left": int(ph.left or _int_inches(0.45)),
                "top": int(ph.top or 0),
                "width": int(ph.width or 0),
                "height": int(ph.height or _int_inches(0.3)),
            }
    sw = int(slide.part.package.presentation_part.presentation.slide_width)
    sh = int(slide.part.package.presentation_part.presentation.slide_height)
    return {"left": _int_inches(0.45), "top": sh - _int_inches(0.42),
            "width": sw - _int_inches(0.9), "height": _int_inches(0.3)}


def footer_text_for(plan_slide, ctx, slide_number, total):
    if plan_slide.get("footer"):
        return str(plan_slide["footer"])
    show = plan_slide.get("show_source_footer")
    if show is None:
        show = ctx.get("constraints", {}).get("show_source_footer", True)
    if not show:
        return ""
    srcs = slide_sources(plan_slide)
    labels = []
    for s in srcs:
        f = format_source(s)
        if f and f not in labels:
            labels.append(f)
    text = ""
    if labels:
        text = ("Source: " if len(labels) == 1 else "Sources: ") + "; ".join(labels)
    if plan_slide.get("show_slide_number") or (show and not text and ctx.get("constraints", {}).get("show_slide_number")):
        text = (text + "  |  " if text else "") + f"{slide_number}/{total}"
    if len(text) > 230:
        text = text[:227].rstrip() + "…"
    return text


def prepare_footer(slide, plan_slide, ctx, footer_text, adjust):
    if not footer_text:
        return None
    band = _footer_band(slide)
    top = band["top"]
    # Make room by shrinking content placeholders in build mode.
    if adjust:
        for ph in content_placeholders(slide):
            try:
                bottom = int(ph.top or 0) + int(ph.height or 0)
                if bottom > top - _int_inches(0.03):
                    new_h = top - _int_inches(0.03) - int(ph.top or 0)
                    if new_h < _int_inches(0.35):
                        _remove_shape(ph)
                    else:
                        ph.height = Emu(int(new_h))
            except Exception:
                pass
    return band


def draw_footer(slide, ctx, footer_text, band):
    if not footer_text:
        return None
    if band is None:
        band = _footer_band(slide)
    left = band["left"]
    top = band["top"]
    width = band["width"] or (_int_inches(8))
    height = band["height"] or _int_inches(0.3)
    sw = int(slide.part.package.presentation_part.presentation.slide_width)
    if width < _int_inches(3):
        width = int(sw * 0.7)
    # In edit mode, don't cover existing content.
    box = (left, top, width, height)
    obstructed = False
    for sh in slide.shapes:
        try:
            if getattr(sh, "is_placeholder", False) and type_name(sh) in SKIP_PH_TYPES:
                continue
            if sh.name == "Source footer":
                continue
            if int(sh.left or 0) < left + width and int(sh.left or 0) + int(sh.width or 0) > left and \
               int(sh.top or 0) < top + height and int(sh.top or 0) + int(sh.height or 0) > top:
                has_content = bool(getattr(sh, "has_text_frame", False) and norm_space(sh.text_frame.text))
                has_obj = bool(getattr(sh, "has_chart", False) or getattr(sh, "has_table", False) or
                               "PICTURE" in str(getattr(sh, "shape_type", "")).upper())
                if has_content or has_obj:
                    obstructed = True
                    break
        except Exception:
            continue
    if obstructed:
        ctx["warnings"].append("source footer skipped on an edited slide to avoid covering existing content")
        return None
    shape = add_textbox(slide, box, footer_text, "footer", ctx,
                         explicit_bullets=False, name="Source footer", min_size=6)
    return shape


# ---------------------------------------------------------------------------
# Slide filling
# ---------------------------------------------------------------------------

def _normalize_plan_slide(raw, index):
    if isinstance(raw, str):
        raw = {"title": raw}
    if not isinstance(raw, dict):
        raw = {"title": str(raw)}
    s = dict(raw)
    if "speaker_notes" in s and "notes" not in s:
        s["notes"] = s["speaker_notes"]
    if "notes" in s and not isinstance(s["notes"], str):
        s["notes"] = str(s["notes"])
    if "text" in s and "bullets" not in s:
        s["bullets"] = s["text"]
    if isinstance(s.get("bullets"), str):
        s["bullets"] = [x for x in s["bullets"].splitlines() if x.strip()] or [s["bullets"]]
    if "content" in s and "bullets" not in s:
        s["bullets"] = s["content"]
    if "figure" in s and "visual" not in s:
        s["visual"] = s["figure"]
    if "image" in s and "visual" not in s:
        s["visual"] = s["image"]
    if isinstance(s.get("visual"), str):
        s["visual"] = {"path": s["visual"]}
    if "claim" in s and "claims" not in s:
        s["claims"] = [{"claim": s.pop("claim"), "source": s.get("source")}]
    if "sources" in s and "source" not in s:
        s["source"] = s["sources"]
    if s.get("role") is None:
        if index == 1 and not s.get("bullets") and not s.get("visual") and not s.get("table") and not s.get("chart"):
            s["role"] = "title"
        else:
            s["role"] = "content"
    return s


def _fill_title_subtitle(slide, plan_slide, ctx, role, adjust):
    title_text = plan_slide.get("title")
    tph = get_title_placeholder(slide)
    used = set()
    if title_text is not None and tph is not None:
        used.add(tph.placeholder_format.idx)
        res = apply_text(tph, title_text, "title", slide, ctx)
        ctx["fit_records"].append({"slide": slide.slide_id, "shape": tph.name,
                                   "role": "title", "fit": res.get("fit")})
    elif title_text is not None and tph is None:
        region = (Inches(0.5), Inches(0.25), slide.part.package.presentation_part.presentation.slide_width - Inches(1.0),
                  Inches(0.9))
        add_textbox(slide, (int(region[0]), int(region[1]), int(region[2]), int(region[3])),
                    title_text, "title", ctx, name="Title (composed)")
        ctx["warnings"].append("slide has no title placeholder; a title text box was composed")
    subtitle_text = plan_slide.get("subtitle")
    sph = subtitle_placeholder(slide)
    if subtitle_text is not None:
        if sph is not None:
            used.add(sph.placeholder_format.idx)
            res = apply_text(sph, subtitle_text, "subtitle", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": sph.name,
                                       "role": "subtitle", "fit": res.get("fit")})
        else:
            # A section layout often uses a BODY placeholder as the subtitle.
            body_ph = None
            for ph in slide.placeholders:
                if type_name(ph) == "BODY":
                    body_ph = ph
                    break
            if body_ph is not None and role in {"title", "cover", "section", "divider"}:
                used.add(body_ph.placeholder_format.idx)
                res = apply_text(body_ph, subtitle_text, "subtitle", slide, ctx)
                ctx["fit_records"].append({"slide": slide.slide_id, "shape": body_ph.name,
                                           "role": "subtitle", "fit": res.get("fit")})
            elif adjust:
                t = get_title_placeholder(slide)
                top = int(t.top or 0) + int(t.height or 0) if t is not None else _int_inches(0.35)
                sw = int(slide.part.package.presentation_part.presentation.slide_width)
                box = (_int_inches(0.5), top, sw - _int_inches(1.0), _int_inches(0.5))
                add_textbox(slide, box, subtitle_text, "subtitle", ctx, name="Subtitle (composed)")
                ctx["warnings"].append("slide has no subtitle placeholder; a subtitle text box was composed")
    return used


def _fill_block(shape, block, slide, ctx, region):
    """Fill one content block at the given shape/region."""
    kind = _block_kind(block)
    if kind == "bullets":
        items = []
        if block.get("title"):
            items.append({"text": str(block["title"]), "level": 0, "bold": True, "no_bullet": True})
        for b in block.get("bullets") or []:
            items.append(b)
        if shape is not None and getattr(shape, "has_text_frame", False):
            res = apply_text(shape, items, "body", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": shape.name,
                                       "role": "body", "fit": res.get("fit")})
        else:
            add_textbox(slide, region, items, "body", ctx, explicit_bullets=True,
                        name="Bullets (composed)")
        return
    # Remove any placeholder used as the target.
    if shape is not None and getattr(shape, "is_placeholder", False):
        _remove_shape(shape)
    x, y, w, h = [int(round(float(v))) for v in region]
    if kind == "image":
        spec = dict(block.get("visual") or {})
        caption = block.get("caption") or spec.get("caption") or ""
        img_region = (x, y, w, h)
        if caption:
            cap_h = min(_int_inches(0.34), int(h * 0.25))
            img_region = (x, y, w, h - cap_h - _int_inches(0.03))
        try:
            add_picture_fitted(slide, spec, img_region, ctx, name=spec.get("name") or "Figure")
        except Exception as exc:
            ctx["errors"].append(f"image failed: {exc}")
            add_textbox(slide, img_region, f"Figure unavailable: {exc}", "caption", ctx,
                        name="Missing figure notice")
        if caption:
            add_caption(slide, (x, y + h - cap_h, w, cap_h), caption, ctx)
        return
    if kind == "table":
        try:
            add_table_block(slide, block.get("table") or {}, region, ctx)
        except Exception as exc:
            ctx["errors"].append(f"table failed: {exc}")
            add_textbox(slide, region, f"Table unavailable: {exc}", "caption", ctx,
                        name="Missing table notice")
        return
    if kind == "chart":
        try:
            add_chart_block(slide, block.get("chart") or {}, region, ctx)
        except Exception as exc:
            ctx["errors"].append(f"chart failed: {exc}")
            add_textbox(slide, region, f"Chart unavailable: {exc}", "caption", ctx,
                        name="Missing chart notice")
        return


def _block_region_from_ph(ph):
    return (int(ph.left or 0), int(ph.top or 0), int(ph.width or 0), int(ph.height or 0))


def _fill_new_slide(slide, plan_slide, ctx, slide_number, total):
    role = plan_slide.get("role", "content")
    blocks = _slide_blocks(plan_slide)
    footer_text = footer_text_for(plan_slide, ctx, slide_number, total)
    # Title/subtitle first, then reserve footer so content can be shrunk.
    used_idx = _fill_title_subtitle(slide, plan_slide, ctx, role, adjust=True)
    # Remove empty title/subtitle placeholders in build mode so no prompt text remains.
    if plan_slide.get("title") is None:
        tp = get_title_placeholder(slide)
        if tp is not None:
            _remove_shape(tp)
    if plan_slide.get("subtitle") is None:
        sp = subtitle_placeholder(slide)
        if sp is not None:
            _remove_shape(sp)
    footer_band = prepare_footer(slide, plan_slide, ctx, footer_text, adjust=True)
    content_phs = [ph for ph in content_placeholders(slide)
                   if ph.placeholder_format.idx not in used_idx]
    # Single visual with an explicit caption on Picture-with-Caption-like layouts.
    if len(blocks) == 1 and _block_kind(blocks[0]) == "image" and \
            any(type_name(ph) in PICTURE_TYPES for ph in content_phs):
        pic_ph = next(ph for ph in content_phs if type_name(ph) in PICTURE_TYPES)
        body_phs = [ph for ph in content_phs if type_name(ph) in BODY_LIKE]
        cap_text = blocks[0].get("caption") or blocks[0].get("visual", {}).get("caption")
        if body_phs and cap_text:
            used = {pic_ph.placeholder_format.idx}
            caption_ph = body_phs[0]
            used.add(caption_ph.placeholder_format.idx)
            img_block = {"visual": dict(blocks[0]["visual"])}
            img_block["visual"].pop("caption", None)
            img_block["caption"] = ""
            _fill_block(pic_ph, img_block, slide, ctx, _block_region_from_ph(pic_ph))
            res = apply_text(caption_ph, cap_text, "caption", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": caption_ph.name,
                                       "role": "caption", "fit": res.get("fit")})
            for ph in content_phs:
                if ph.placeholder_format.idx not in used:
                    _remove_shape(ph)
            draw_footer(slide, ctx, footer_text, footer_band)
            return
    # A single content block uses one placeholder expanded to the full content area.
    if len(blocks) == 1 and content_phs:
        block = blocks[0]
        kind = _block_kind(block)
        if kind == "bullets":
            candidates = [ph for ph in content_phs if getattr(ph, "has_text_frame", False)]
        elif kind == "image":
            candidates = [ph for ph in content_phs if type_name(ph) in PICTURE_TYPES] or content_phs
        else:
            candidates = [ph for ph in content_phs if type_name(ph) in BODY_LIKE] or content_phs
        target = max(candidates or content_phs, key=_shape_area)
        region = content_region(slide, plan_slide, ctx, footer_band["top"] if footer_band else None)
        try:
            target.left, target.top, target.width, target.height = [Emu(int(v)) for v in region]
        except Exception:
            pass
        _fill_block(target, block, slide, ctx, region)
        for ph in content_phs:
            if ph is not target:
                _remove_shape(ph)
        draw_footer(slide, ctx, footer_text, footer_band)
        return
    # Two blocks with two placeholders, including comparison layouts.
    if len(blocks) == 2 and len(content_phs) >= 2:
        # Group by x into columns when a template has header+content columns.
        xs = sorted(set(int(ph.left or 0) for ph in content_phs))
        columns = []
        if len(xs) >= 2:
            for x in xs:
                col = sorted([ph for ph in content_phs if abs(int(ph.left or 0) - x) < _int_inches(0.2)],
                             key=lambda ph: int(ph.top or 0))
                if col:
                    columns.append(col)
        if len(columns) == 2 and all(len(c) >= 1 for c in columns):
            pair = columns
        else:
            leftmost = content_phs[:2]
            pair = [leftmost[:1], leftmost[1:2]]
        for col, block in zip(pair, blocks):
            header = col[0] if len(col) >= 2 else None
            content = col[-1] if len(col) >= 2 else col[0]
            if header is not None and header is content:
                header = None
            if header is not None:
                btitle = block.get("title")
                if btitle:
                    res = apply_text(header, btitle, "blocktitle", slide, ctx)
                    ctx["fit_records"].append({"slide": slide.slide_id, "shape": header.name,
                                               "role": "blocktitle", "fit": res.get("fit")})
                else:
                    _remove_shape(header)
            if _block_kind(block) in ("bullets", "empty") and block.get("title") and header is not None:
                block = dict(block)
                block.pop("title", None)
            _fill_block(content, block, slide, ctx, _block_region_from_ph(content))
        used_now = set()
        for col in pair:
            for ph in col:
                used_now.add(ph.placeholder_format.idx)
        for ph in content_phs:
            if ph.placeholder_format.idx not in used_now:
                _remove_shape(ph)
        draw_footer(slide, ctx, footer_text, footer_band)
        return
    # Fallback: compose a grid in the full content region and remove placeholders.
    region = content_region(slide, plan_slide, ctx, footer_band["top"] if footer_band else None)
    for ph in content_phs:
        _remove_shape(ph)
    if not blocks:
        draw_footer(slide, ctx, footer_text, footer_band)
        return
    cols = 2 if len(blocks) > 1 else 1
    rows = int(math.ceil(len(blocks) / cols))
    gap = _int_inches(0.18)
    x0, y0, w, h = region
    cw = int((w - gap * (cols - 1)) / cols)
    ch = int((h - gap * (rows - 1)) / rows)
    for i, block in enumerate(blocks):
        r, c = divmod(i, cols)
        x = x0 + c * (cw + gap)
        y = y0 + r * (ch + gap)
        _fill_block(None, block, slide, ctx, (x, y, cw, ch))
    draw_footer(slide, ctx, footer_text, footer_band)


# ---------------------------------------------------------------------------
# Edit mode helpers
# ---------------------------------------------------------------------------

def _find_shape_by_id(slide, shape_id):
    if shape_id is None:
        return None
    for sh in slide.shapes:
        if getattr(sh, "shape_id", None) == int(shape_id):
            return sh
    return None


def _unique_target(candidates, kind):
    if len(candidates) != 1:
        raise ValueError(f"{kind} edit target ambiguous or absent ({len(candidates)} candidates); specify explicit shape ID")
    return candidates[0]


def _explicit_target(slide, item, key):
    if key not in item:
        return None
    target = _find_shape_by_id(slide, item[key])
    if target is None:
        raise ValueError(f"{key} does not identify an existing shape")
    return target


def _find_body_shape(slide, item):
    target = _explicit_target(slide, item, "body_shape_id")
    if target is not None:
        if not getattr(target, "has_text_frame", False):
            raise ValueError("body_shape_id must identify a text shape")
        return target
    candidates = [ph for ph in content_placeholders(slide) if getattr(ph, "has_text_frame", False)]
    if candidates:
        return _unique_target(candidates, "body")
    title = get_title_placeholder(slide)
    return _unique_target([sh for sh in slide.shapes if sh is not title
                           and getattr(sh, "has_text_frame", False)
                           and norm_space(sh.text_frame.text)], "body")


def _visual_edit_target(slide, item):
    explicit = _explicit_target(slide, item, "visual_shape_id")
    if explicit is not None:
        return explicit
    candidates = [sh for sh in slide.shapes
                  if "PICTURE" in str(getattr(sh, "shape_type", "")).upper()
                  or getattr(sh, "has_chart", False) or getattr(sh, "has_table", False)]
    if not candidates:
        candidates = [ph for ph in content_placeholders(slide) if type_name(ph) in PICTURE_TYPES]
    return _unique_target(candidates, "visual")


def _apply_edit(slide, item, ctx, base_index=None):
    role = item.get("role") or "content"
    used_title = False
    if "title" in item:
        tph = _explicit_target(slide, item, "title_shape_id") if "title_shape_id" in item else get_title_placeholder(slide)
        if tph is not None and not getattr(tph, "has_text_frame", False):
            raise ValueError("title_shape_id must identify a text shape")
        if tph is not None:
            res = apply_text(tph, item["title"], "title", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": tph.name,
                                       "role": "title", "fit": res.get("fit")})
        elif ctx.get("mode") == "edit":
            raise ValueError("title target absent; specify title_shape_id for an existing text shape")
    if "subtitle" in item:
        sph = subtitle_placeholder(slide)
        if sph is not None:
            res = apply_text(sph, item["subtitle"], "subtitle", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": sph.name,
                                       "role": "subtitle", "fit": res.get("fit")})
        else:
            ctx["warnings"].append("edited slide has no subtitle placeholder; subtitle skipped")
    if "bullets" in item:
        shape = _find_body_shape(slide, item)
        items = []
        if item.get("bullets_title"):
            items.append({"text": str(item["bullets_title"]), "level": 0, "bold": True, "no_bullet": True})
        for b in item.get("bullets") or []:
            items.append(b)
        if shape is not None and getattr(shape, "has_text_frame", False):
            res = apply_text(shape, items, "body", slide, ctx)
            ctx["fit_records"].append({"slide": slide.slide_id, "shape": shape.name,
                                       "role": "body", "fit": res.get("fit")})
        else:
            region = content_region(slide, item, ctx)
            add_textbox(slide, region, items, "body", ctx, explicit_bullets=True,
                        name="Bullets (edited)")
    if item.get("remove_visual"):
        target = _visual_edit_target(slide, item)
        if target is not None:
            _remove_shape(target)
        else:
            ctx["warnings"].append("remove_visual requested but no picture was found")
    if item.get("visual") or item.get("table") or item.get("chart"):
        target = _visual_edit_target(slide, item)
        if target is None:
            region = content_region(slide, item, ctx)
        else:
            region = _block_region_from_ph(target) if getattr(target, "is_placeholder", False) else (
                int(target.left or 0), int(target.top or 0), int(target.width or 0), int(target.height or 0))
        if item.get("visual"):
            block = {"visual": item["visual"], "caption": item.get("visual_caption") or item.get("caption") or ""}
        elif item.get("table"):
            block = {"table": item["table"]}
        else:
            block = {"chart": item["chart"]}
        _fill_block(target, block, slide, ctx, region)
    if "notes" in item:
        set_notes(slide, item["notes"])
    elif "notes_append" in item:
        append_notes(slide, item["notes_append"])
    elif "speaker_notes" in item:
        set_notes(slide, item["speaker_notes"])
    return used_title


def set_notes(slide, notes):
    try:
        slide.notes_slide.notes_text_frame.text = str(notes or "")
    except Exception:
        pass


def append_notes(slide, notes):
    try:
        current = slide.notes_slide.notes_text_frame.text or ""
        slide.notes_slide.notes_text_frame.text = (current + "\n" + str(notes)).strip()
    except Exception:
        pass


def _slide_title(slide):
    t = get_title_placeholder(slide)
    if t is not None:
        try:
            return t.text_frame.text
        except Exception:
            pass
    return ""


def _slide_notes(slide):
    try:
        if slide.has_notes_slide:
            return slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        pass
    return ""


def _record_for_new(slide, plan_slide, ctx, slide_number, total, action="new", base_index=None):
    role = plan_slide.get("role") or "content"
    _fill_new_slide(slide, plan_slide, ctx, slide_number, total)
    if plan_slide.get("notes") is not None:
        set_notes(slide, plan_slide.get("notes"))
    return {
        "plan": plan_slide, "slide": slide, "action": action, "base_index": base_index,
        "slide_ref": plan_slide.get("id") or plan_slide.get("slide_id") or f"new_{slide.slide_id}",
        "role": role,
    }


# ---------------------------------------------------------------------------
# Main build entry
# ---------------------------------------------------------------------------

def build_deck(plan_path, out_dir, template=None, base=None, case_path=None,
               input_dir=None, label=None, note=None, overwrite=False):
    plan_path = Path(plan_path).resolve()
    plan = read_json(plan_path)
    if not isinstance(plan, dict):
        raise ValueError("plan must be a JSON object")
    plan_dir = plan_path.parent
    bases = [plan_dir, Path(input_dir).resolve() if input_dir else plan_dir, Path.cwd()]
    out_dir = Path(out_dir).resolve()
    if out_dir.exists() and any(out_dir.iterdir()) and not overwrite:
        raise RuntimeError(f"output directory is not empty: {out_dir}")
    out_dir.mkdir(parents=True, exist_ok=True)
    case = {}
    if case_path and Path(case_path).exists():
        try:
            case = read_json(case_path)
        except Exception:
            case = {}
    case_id = plan.get("case_id") or (case.get("case_id") if isinstance(case, dict) else None) or "case"
    mode = plan.get("mode") or ("edit" if (plan.get("base_deck") or plan.get("operations")) else "build")
    constraints = plan.get("constraints") or {}
    ctx = {
        "plan_path": plan_path, "plan_dir": plan_dir, "out_dir": out_dir, "bases": bases,
        "case": case, "case_id": case_id, "mode": mode, "constraints": constraints,
        "warnings": [], "errors": [], "image_records": [], "fit_records": [],
        "data_records": [], "base_data_records": [],
        "layout_fallbacks": [], "theme_fonts": {}, "theme_colors": [],
        "template_path": None, "base_path": None,
    }
    # Source records.
    paper_path = plan.get("paper") or (plan.get("input") or {}).get("paper")
    paper_path = resolve_path(paper_path, bases) if paper_path else None
    template_path = template or plan.get("template") or (plan.get("input") or {}).get("template")
    template_path = resolve_path(template_path, bases) if template_path else None
    base_path = base or plan.get("base_deck") or (plan.get("input") or {}).get("starting_deck")
    base_path = resolve_path(base_path, bases) if base_path else None
    source_records = {}
    if paper_path and paper_path.exists():
        source_records["paper"] = file_record(paper_path)
    if template_path and template_path.exists():
        source_records["template"] = file_record(template_path)
    if base_path and base_path.exists():
        source_records["starting_deck"] = file_record(base_path)
    ctx["source_records"] = source_records
    # Copy a paper extraction (if the agent prepared one) into the deck directory so
    # quote/numeric audits can use it without guessing where the work files live.
    paper_extract_path = None
    extract_candidates = [plan.get("paper_json"), plan.get("paper_extract")]
    inp = plan.get("input") if isinstance(plan.get("input"), dict) else {}
    extract_candidates += [inp.get("paper_json"), inp.get("paper_extract"),
                           plan_dir / "paper.json", plan_dir / "paper_extract.json"]
    if input_dir:
        extract_candidates += [Path(input_dir) / "paper.json", Path(input_dir) / "paper_extract.json"]
    for cand in extract_candidates:
        if not cand:
            continue
        cp = Path(cand)
        if not cp.is_absolute():
            cp = resolve_path(cand, bases)
        if cp and cp.exists() and cp.suffix.lower() == ".json":
            paper_extract_path = cp
            break
    if paper_extract_path:
        try:
            shutil.copyfile(paper_extract_path, out_dir / "paper.json")
            source_records["paper_extract"] = file_record(out_dir / "paper.json")
        except Exception:
            pass
    ctx["paper_path"] = str(paper_path) if paper_path else None
    ctx["template_path"] = str(template_path) if template_path else None
    ctx["base_path"] = str(base_path) if base_path else None
    # Presentation.
    if mode == "build":
        if template_path and template_path.exists():
            try:
                prs = Presentation(str(template_path))
                remove_all_slides(prs)
                theme_source = str(template_path)
            except Exception as exc:
                ctx["errors"].append(f"template load failed: {type(exc).__name__}: {exc}")
                _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc)
                raise
        else:
            try:
                prs = Presentation()
                ctx["warnings"].append("no template was found; built-in default presentation theme used")
                ctx["template_used"] = False
                # Save a temporary copy so theme information can be read consistently.
                tmp = out_dir / "_builtin_theme.pptx"
                prs.save(str(tmp))
                theme_source = str(tmp)
            except Exception as exc:
                ctx["errors"].append(f"built-in presentation failed: {type(exc).__name__}: {exc}")
                _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc)
                raise
        ctx["template_used"] = bool(template_path and template_path.exists())
    else:
        if not base_path or not base_path.exists():
            exc = RuntimeError("edit mode requires an existing starting deck")
            ctx["errors"].append(str(exc))
            _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc)
            raise exc
        try:
            prs = Presentation(str(base_path))
        except Exception as exc:
            ctx["errors"].append(f"starting deck load failed: {type(exc).__name__}: {exc}")
            _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc)
            raise
        theme_source = str(base_path)
        ctx["template_used"] = True
        # Carry forward table/chart data records from the starting deck's build report.
        base_data = []
        base_report = base_path.parent / "build_report.json"
        if base_report.exists():
            try:
                br = read_json(base_report)
                data_dir = out_dir / "assets" / "data"
                data_dir.mkdir(parents=True, exist_ok=True)
                for rec in br.get("data_records") or []:
                    if not isinstance(rec, dict):
                        continue
                    target = Path(rec.get("target", ""))
                    if target.exists():
                        dst = data_dir / target.name
                        if not dst.exists():
                            shutil.copyfile(target, dst)
                        newrec = dict(rec)
                        newrec["target"] = str(dst)
                        newrec["sha256"] = sha256_file(dst)
                        base_data.append(newrec)
            except Exception:
                pass
        ctx["base_data_records"] = base_data
    ctx["theme_fonts"] = theme_font_scheme(theme_source)
    ctx["theme_colors"] = theme_colors(theme_source)
    ctx["prs"] = prs
    # Remove the temporary theme copy before final save.
    temp_theme_file = out_dir / "_builtin_theme.pptx"

    states = {}
    final_slides = []
    try:
        if mode == "build":
            slides_plan = plan.get("slides") or []
            if not isinstance(slides_plan, list):
                raise ValueError("slides must be a list")
            for idx, raw in enumerate(slides_plan, 1):
                sp = _normalize_plan_slide(raw, idx)
                blocks = _slide_blocks(sp)
                layout, warn = choose_layout(prs, sp, blocks, sp.get("role", "content"))
                if warn:
                    ctx["warnings"].append(f"slide {idx}: {warn}")
                    ctx["layout_fallbacks"].append({"slide": idx, "requested": sp.get("layout"),
                                                    "used": layout.name})
                slide = prs.slides.add_slide(layout)
                slide_ref = sp.get("id") or sp.get("slide_id") or f"S{idx}"
                _fill_new_slide(slide, sp, ctx, idx, len(slides_plan))
                if sp.get("notes") is not None:
                    set_notes(slide, sp.get("notes"))
                states[slide.slide_id] = {"plan": sp, "slide": slide, "action": "new",
                                          "base_index": None, "slide_ref": slide_ref,
                                          "role": sp.get("role", "content")}
                final_slides.append(slide)
        else:
            base_slides = list(prs.slides)
            # Operations mode keeps unlisted slides unless told otherwise.
            if isinstance(plan.get("operations"), list):
                current = list(base_slides)
                keep_unlisted = plan.get("keep_unlisted", True)
                mentioned_base = set()
                for op in plan["operations"]:
                    if not isinstance(op, dict):
                        continue
                    action = str(op.get("action") or "edit").lower()
                    bi = op.get("base_index") or op.get("base_slide") or op.get("slide_index")
                    target = None
                    if bi is not None:
                        try:
                            target = base_slides[int(bi) - 1]
                            mentioned_base.add(target.slide_id)
                        except Exception:
                            ctx["warnings"].append(f"operation references invalid base_index {bi}")
                    if action in ("keep", "keep_slide"):
                        if target is not None:
                            st = states.setdefault(target.slide_id, {
                                "plan": _normalize_plan_slide(op, int(bi)), "slide": target,
                                "action": "keep", "base_index": int(bi),
                                "slide_ref": op.get("id") or f"base_{bi}",
                                "role": op.get("role") or "content"})
                            st["plan"] = _normalize_plan_slide(op, int(bi))
                        continue
                    if action in ("delete", "remove"):
                        if target is not None and target in current:
                            current.remove(target)
                        continue
                    if action in ("move", "reorder"):
                        if target is not None and target in current:
                            current.remove(target)
                            pos = op.get("to_index") or op.get("position") or op.get("new_index")
                            if pos is None:
                                current.append(target)
                            else:
                                pos = max(1, min(len(current) + 1, int(pos)))
                                current.insert(pos - 1, target)
                        continue
                    if action in ("new", "insert", "add"):
                        sp = _normalize_plan_slide(op, 0)
                        blocks = _slide_blocks(sp)
                        layout, warn = choose_layout(prs, sp, blocks, sp.get("role", "content"))
                        if warn:
                            ctx["warnings"].append(f"new slide: {warn}")
                            ctx["layout_fallbacks"].append({"slide": "new", "requested": sp.get("layout"),
                                                            "used": layout.name})
                        slide = prs.slides.add_slide(layout)
                        slide_ref = sp.get("id") or sp.get("slide_id") or f"new_{slide.slide_id}"
                        _fill_new_slide(slide, sp, ctx, len(current) + 1, len(current) + 1)
                        if sp.get("notes") is not None:
                            set_notes(slide, sp.get("notes"))
                        states[slide.slide_id] = {"plan": sp, "slide": slide, "action": "new",
                                                  "base_index": None, "slide_ref": slide_ref,
                                                  "role": sp.get("role", "content")}
                        if op.get("insert_after") is not None:
                            ref = op.get("insert_after")
                            ref_slide = _resolve_slide_ref(ref, base_slides, states)
                            pos = None
                            for i, s in enumerate(current):
                                if s is target or (ref_slide is not None and s is ref_slide):
                                    pos = i + 1
                                    break
                            if pos is None:
                                current.append(slide)
                            else:
                                current.insert(pos, slide)
                        elif op.get("insert_before") is not None:
                            ref = op.get("insert_before")
                            ref_slide = _resolve_slide_ref(ref, base_slides, states)
                            pos = None
                            for i, s in enumerate(current):
                                if s is target or (ref_slide is not None and s is ref_slide):
                                    pos = i
                                    break
                            if pos is None:
                                current.append(slide)
                            else:
                                current.insert(pos, slide)
                        elif op.get("position") is not None:
                            pos = max(1, min(len(current) + 1, int(op["position"])))
                            current.insert(pos - 1, slide)
                        else:
                            current.append(slide)
                        continue
                    if action in ("replace", "edit", "update", "rewrite"):
                        if target is None:
                            ctx["warnings"].append(f"operation {action} has no target")
                            continue
                        if action == "replace":
                            sp = _normalize_plan_slide(op, 0)
                            blocks = _slide_blocks(sp)
                            layout, warn = choose_layout(prs, sp, blocks, sp.get("role", "content"))
                            if warn:
                                ctx["warnings"].append(f"replacement slide: {warn}")
                            new_sl = prs.slides.add_slide(layout)
                            slide_ref = sp.get("id") or op.get("id") or f"new_{new_sl.slide_id}"
                            _fill_new_slide(new_sl, sp, ctx, len(current) + 1, len(current) + 1)
                            if sp.get("notes") is not None:
                                set_notes(new_sl, sp.get("notes"))
                            states[new_sl.slide_id] = {"plan": sp, "slide": new_sl,
                                                       "action": "new", "base_index": None,
                                                       "slide_ref": slide_ref,
                                                       "role": sp.get("role", "content")}
                            if target in current:
                                idx2 = current.index(target)
                                current[idx2] = new_sl
                            else:
                                current.append(new_sl)
                            continue
                        sp = _normalize_plan_slide(op, int(bi) if bi is not None else 0)
                        _apply_edit(target, sp, ctx, base_index=bi)
                        states.setdefault(target.slide_id, {
                            "plan": sp, "slide": target, "action": "edit",
                            "base_index": int(bi) if bi is not None else None,
                            "slide_ref": op.get("id") or f"base_{bi}",
                            "role": op.get("role") or "content"})
                        states[target.slide_id]["plan"] = sp
                        states[target.slide_id]["action"] = "edit"
                        continue
                    ctx["warnings"].append(f"unknown edit action: {action}")
                if not keep_unlisted:
                    base_ids = {s.slide_id for s in base_slides}
                    current = [s for s in current
                               if s.slide_id not in base_ids or s.slide_id in mentioned_base]
                final_slides = current
            else:
                # Final-order mode: the listed slides define the final deck order.
                keep_unlisted = plan.get("keep_unlisted", False)
                for i, raw in enumerate(plan.get("slides") or [], 1):
                    if not isinstance(raw, dict):
                        raw = {"title": str(raw)}
                    op = dict(raw)
                    bi = op.get("base_index") or op.get("base_slide") or op.get("slide_index")
                    action = str(op.get("action") or ("new" if bi is None else "edit")).lower()
                    if action in ("delete", "remove"):
                        continue
                    if bi is not None and action not in ("new", "insert", "add"):
                        try:
                            target = base_slides[int(bi) - 1]
                        except Exception:
                            ctx["warnings"].append(f"slide {i}: invalid base_index {bi}")
                            continue
                        if action != "keep":
                            sp = _normalize_plan_slide(op, i)
                            _apply_edit(target, sp, ctx, base_index=bi)
                            states[target.slide_id] = {
                                "plan": sp, "slide": target, "action": "edit",
                                "base_index": int(bi), "slide_ref": op.get("id") or f"base_{bi}",
                                "role": op.get("role") or "content"}
                        else:
                            states[target.slide_id] = {
                                "plan": _normalize_plan_slide(op, i), "slide": target,
                                "action": "keep", "base_index": int(bi),
                                "slide_ref": op.get("id") or f"base_{bi}",
                                "role": op.get("role") or "content"}
                        final_slides.append(target)
                    else:
                        sp = _normalize_plan_slide(op, i)
                        blocks = _slide_blocks(sp)
                        layout, warn = choose_layout(prs, sp, blocks, sp.get("role", "content"))
                        if warn:
                            ctx["warnings"].append(f"slide {i}: {warn}")
                        slide = prs.slides.add_slide(layout)
                        slide_ref = sp.get("id") or sp.get("slide_id") or f"S{i}"
                        _fill_new_slide(slide, sp, ctx, i, len(plan.get("slides") or []))
                        if sp.get("notes") is not None:
                            set_notes(slide, sp.get("notes"))
                        states[slide.slide_id] = {"plan": sp, "slide": slide, "action": "new",
                                                  "base_index": None, "slide_ref": slide_ref,
                                                  "role": sp.get("role", "content")}
                        final_slides.append(slide)
                listed_ids = {s.slide_id for s in final_slides}
                if keep_unlisted:
                    for s in base_slides:
                        if s.slide_id not in states and s.slide_id not in listed_ids:
                            final_slides.append(s)
                            states[s.slide_id] = {"plan": {}, "slide": s, "action": "keep",
                                                  "base_index": None, "slide_ref": f"base_{s.slide_id}",
                                                  "role": "content"}
                # Slides not in final list are dropped by finalize_slide_order.
            # Ensure every final slide has a state and a base_index where possible.
            for s in final_slides:
                if s.slide_id not in states:
                    st = {"plan": {}, "slide": s, "action": "keep", "base_index": None,
                          "slide_ref": f"base_{s.slide_id}", "role": "content"}
                    for bi, bs in enumerate(base_slides, 1):
                        if bs is s:
                            st["base_index"] = bi
                            break
                    states[s.slide_id] = st
            finalize_slide_order(prs, final_slides)
    except Exception as exc:
        ctx["errors"].append(f"{type(exc).__name__}: {exc}")
        try:
            _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc, prs=prs)
        except Exception:
            pass
        raise
    # Save the deck first.
    deck_path = out_dir / "deck.pptx"
    try:
        # Set metadata.
        cp = prs.core_properties
        cp.title = str(plan.get("title") or constraints.get("title") or case_id)
        cp.subject = str(case_id)
        cp.author = str(plan.get("author") or constraints.get("author") or "SlideLedger")
        cp.comments = "Generated by SlideLedger from a declarative slide plan with per-slide evidence."
        cp.keywords = "academic presentation, evidence mapping, reproducible"
        # Pin timestamp metadata so the same plan and inputs produce a byte-stable
        # package. Without this, python-pptx stamps creation time into the core
        # properties and the zip member mtimes, so a rerun yields a different
        # sha256 even when nothing changed — which reads as "unstable".
        try:
            import datetime as _dt
            fixed = _dt.datetime(2020, 1, 1, 0, 0, 0)
            cp.created = fixed
            cp.modified = fixed
            cp.last_modified_by = str(plan.get("author") or "SlideLedger")
            cp.revision = 1
        except Exception:
            pass
        prs.save(str(deck_path))
        try:
            _normalize_zip_mtimes(deck_path)
        except Exception:
            pass
    except Exception as exc:
        ctx["errors"].append(f"failed to save deck: {exc}")
        _write_failure_artifacts(out_dir, plan_path, case_id, mode, ctx, exc)
        raise
    # Remove temporary built-in theme file.
    try:
        if temp_theme_file.exists():
            temp_theme_file.unlink()
    except Exception:
        pass
    # Metadata for final slides and evidence map.
    total = len(final_slides)
    entries = []
    for i, slide in enumerate(final_slides, 1):
        st = states.get(slide.slide_id, {})
        sp = st.get("plan") or {}
        role = sp.get("role") or st.get("role") or "content"
        title = sp.get("title") if sp.get("title") is not None else _slide_title(slide)
        notes = sp.get("notes") if sp.get("notes") is not None else _slide_notes(slide)
        sp_for_evidence = sp
        if sp_for_evidence.get("title") is None:
            sp_for_evidence = dict(sp_for_evidence)
            sp_for_evidence["title"] = title
        entry = build_evidence_entry(sp_for_evidence, i, st.get("slide_ref") or f"S{i}", role, title,
                                     slide.slide_layout.name, action=st.get("action", "new"),
                                     base_index=st.get("base_index"), notes=notes)
        recs = [r for r in (ctx.get("data_records") or [])
                if r.get("slide_id") == slide.slide_id]
        if not recs:
            recs = [r for r in (ctx.get("base_data_records") or [])
                    if r.get("slide_id") == slide.slide_id]
        if recs:
            entry["data"] = recs
        entries.append(entry)
    data_records_all = list(ctx.get("data_records") or [])
    new_slide_ids = {r.get("slide_id") for r in data_records_all}
    for rec in ctx.get("base_data_records") or []:
        if rec.get("slide_id") not in new_slide_ids:
            data_records_all.append(rec)
    evidence = build_evidence_map(entries, case_id, sources=source_records,
                                  paper=None)
    write_json(out_dir / "evidence_map.json", evidence)
    # Save a copy of the plan for reproducibility.
    try:
        shutil.copyfile(plan_path, out_dir / "plan.json")
    except Exception:
        write_json(out_dir / "plan.json", plan)
    # Build report.
    version = plan.get("version") if isinstance(plan.get("version"), dict) else {}
    label_value = label or version.get("label") or plan.get("label") or "v1"
    note_value = note or version.get("note") or plan.get("note") or ""
    build_report = {
        "schema_version": "slide-build/1.0",
        "status": "partial" if ctx["errors"] else "built",
        "case_id": case_id,
        "mode": mode,
        "plan": file_record(plan_path),
        "template": source_records.get("template"),
        "starting_deck": source_records.get("starting_deck"),
        "paper": source_records.get("paper"),
        "template_used": bool(ctx.get("template_used", True)),
        "slide_count": total,
        "slides": [
            {"slide_number": e["slide_number"], "slide_id": e["slide_id"], "role": e["role"],
             "title": e["title"], "layout": e["layout"], "action": e["action"],
             "base_index": e["base_index"], "evidence_status": e["status"]}
            for e in entries
        ],
        "warnings": ctx["warnings"],
        "errors": ctx["errors"],
        "layout_fallbacks": ctx["layout_fallbacks"],
        "image_records": ctx["image_records"],
        "data_records": data_records_all,
        "fit_records": ctx["fit_records"],
        "python": __import__("sys").version.split()[0],
        "generated_at": __import__("datetime").datetime.now(
            __import__("datetime").timezone.utc).replace(microsecond=0).isoformat(),
    }
    write_json(out_dir / "build_report.json", build_report)
    version_record = {
        "schema_version": "slide-version/1.0",
        "label": str(label_value),
        "note": str(note_value),
        "mode": mode,
        "case_id": case_id,
        "generated_at": build_report["generated_at"],
        "plan_sha256": build_report["plan"]["sha256"],
        "deck_sha256": sha256_file(deck_path),
        "slide_count": total,
        "parent_template": source_records.get("template", {}).get("sha256") if source_records.get("template") else None,
        "parent_deck": source_records.get("starting_deck", {}).get("sha256") if source_records.get("starting_deck") else None,
        "warnings": len(ctx["warnings"]),
        "errors": len(ctx["errors"]),
    }
    write_json(out_dir / "version.json", version_record)
    result = {
        "schema_version": "slide-result/1.0",
        "case_id": case_id,
        "status": "partial",
        "task": "academic presentation generation and editing",
        "mode": mode,
        "generated_at": build_report["generated_at"],
        "presentation": {
            "path": str(deck_path), "file": "deck.pptx",
            "slide_count": total, "sha256": sha256_file(deck_path),
            "bytes": deck_path.stat().st_size,
        },
        "preview": {"status": "pending"},
        "slides": [
            {"slide_number": e["slide_number"], "slide_id": e["slide_id"], "role": e["role"],
             "title": e["title"], "layout": e["layout"], "action": e["action"],
             "base_index": e.get("base_index"),
             "claims": e.get("claims") or [], "visuals": e.get("visuals") or [],
             "sources": e.get("source_labels") or [], "notes": e.get("notes") or "",
             "notes_words": e.get("notes_words", 0), "evidence_status": e["status"]}
            for e in entries
        ],
        "evidence_map": "evidence_map.json",
        "sources": source_records,
        "data_files": data_records_all,
        "constraints": constraints,
        "quality": {"build_errors": len(ctx["errors"]), "build_warnings": len(ctx["warnings"])},
        "warnings": ctx["warnings"],
        "errors": ctx["errors"],
        "uncertainties": list(plan.get("uncertainties") or []),
        "limitations": list(plan.get("limitations") or []),
        "changes": list(plan.get("changes") or []),
        "version": version_record,
        "artifacts": {
            "deck": "deck.pptx", "plan": "plan.json", "evidence_map": "evidence_map.json",
            "build_report": "build_report.json", "version": "version.json",
            "data": "assets/data",
        },
    }
    write_json(out_dir / "result.json", result)
    # Optional diff against the starting deck.
    if mode == "edit" and base_path and base_path.exists():
        try:
            from .versioning import diff_decks
            diff_decks(base_path, deck_path, out_dir / "diff_from_base.json",
                       out_dir / "diff_from_base.md")
        except Exception as exc:
            ctx["warnings"].append(f"diff from starting deck failed: {exc}")
    return {
        "out_dir": str(out_dir), "deck": str(deck_path), "slide_count": total,
        "warnings": ctx["warnings"], "errors": ctx["errors"],
        "evidence_summary": evidence["summary"],
    }
