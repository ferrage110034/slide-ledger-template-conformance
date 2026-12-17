"""Extract paper text/pages and render/crop figures for slide evidence."""
from __future__ import annotations

import html
import re
import shutil
import tempfile
from pathlib import Path

from .util import (file_record, find_executable, norm_space, parse_page_ranges,
                   read_text, run_cmd, sha256_file, write_json, write_text)


def split_pages(text):
    """Split externally produced page text into pages, preserving page numbers."""
    if not text:
        return []
    if "\f" in text:
        return [p for p in text.split("\f")]
    markers = list(re.finditer(r"(?m)^\s*---+\s*page\s+(\d+)\s*---+\s*$", text, re.I))
    if markers:
        pages = []
        prev = 0
        for m in markers:
            if m.start() > prev:
                chunk = text[prev:m.start()]
                if chunk.strip():
                    pages.append(chunk)
            prev = m.end()
        if text[prev:].strip():
            pages.append(text[prev:])
        return pages
    return [text]


def _sections_from_markdown(text):
    sections = []
    current = {"title": None, "level": 0, "text": []}
    for line in text.splitlines():
        m = re.match(r"^(#{1,6})\s+(.+?)\s*$", line)
        if m:
            if current["text"] or current["title"]:
                sections.append({**current, "text": "\n".join(current["text"]).strip()})
            current = {"title": m.group(2), "level": len(m.group(1)), "text": []}
        else:
            current["text"].append(line)
    if current["text"] or current["title"]:
        sections.append({**current, "text": "\n".join(current["text"]).strip()})
    return [s for s in sections if s["text"] or s["title"]]


def _extract_with_pymupdf(path):
    import fitz  # type: ignore
    doc = fitz.open(str(path))
    if getattr(doc, "needs_pass", False):
        if not doc.authenticate(""):
            raise RuntimeError("PDF is encrypted and needs a password")
    pages = [page.get_text("text") for page in doc]
    doc.close()
    return pages, "pymupdf"


def _extract_with_pypdf(path, module_name):
    mod = __import__(module_name)
    reader = mod.PdfReader(str(path))
    if getattr(reader, "is_encrypted", False):
        try:
            reader.decrypt("")
        except Exception as exc:
            raise RuntimeError(f"PDF is encrypted and needs a password: {exc}")
    pages = []
    for page in reader.pages:
        try:
            pages.append(page.extract_text() or "")
        except Exception:
            pages.append("")
    return pages, module_name


def _extract_pdf_text_command(path):
    exe = find_executable(["pdftotext"])
    if exe:
        res = run_cmd([exe, "-layout", str(path), "-"], timeout=300)
        if res["ok"] and res["stdout"].strip():
            return [p for p in res["stdout"].split("\f")], "pdftotext"
    exe = find_executable(["mutool"])
    if exe:
        res = run_cmd([exe, "draw", "-F", "txt", "-o", "-", str(path)], timeout=300)
        if res["ok"] and res["stdout"].strip():
            return split_pages(res["stdout"]), "mutool"
    return None, None


def _extract_with_builtin(path):
    """Last-resort parser: works with no third-party PDF library installed."""
    from .pdftext import extract_text
    pages, report = extract_text(path)
    if not any(p.strip() for p in pages):
        raise RuntimeError(
            "builtin parser read the PDF but found no decodable text "
            f"({report.get('confidence')}); pages needing manual check: "
            f"{report.get('pages_needing_manual_check')}. Use the harness "
            "pdf-text-tool / ocr-tool and pass the text with --text.")
    return pages, "builtin"


def extract_pages(path, text_override=None):
    """Return (pages, extractor_name, notes)."""
    if text_override:
        text = read_text(text_override)
        if Path(text_override).suffix.lower() in {".md", ".markdown"}:
            return split_pages(text), "provided:" + Path(text_override).suffix, "provided text"
        return split_pages(text), "provided:" + Path(text_override).suffix, "provided text"
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(str(p))
    ext = p.suffix.lower()
    if ext == ".pdf":
        failures = []
        try:
            pages, name = _extract_with_pymupdf(p)
            if any(x.strip() for x in pages):
                return pages, name, ""
            failures.append("pymupdf returned no text")
        except ImportError:
            pass
        except Exception as exc:
            failures.append(f"pymupdf: {exc}")
        for mod in ("pypdf", "PyPDF2"):
            try:
                pages, name = _extract_with_pypdf(p, mod)
                if any(x.strip() for x in pages):
                    return pages, name, ""
                failures.append(f"{mod} returned no text")
            except ImportError:
                pass
            except Exception as exc:
                failures.append(f"{mod}: {exc}")
        pages, name = _extract_pdf_text_command(p)
        if pages is not None:
            return pages, name, ""
        try:
            pages, name = _extract_with_builtin(p)
            return pages, name, "third-party PDF tools unavailable; used the builtin parser"
        except Exception as exc:
            failures.append(f"builtin: {exc}")
        detail = "; ".join(failures[:4])
        raise RuntimeError(
            "No PDF text extractor produced text (tried PyMuPDF, pypdf, PyPDF2, pdftotext, mutool). "
            + (f"Details: {detail}. " if detail else "")
            + "Use the harness pdf-text-tool / ocr-tool and pass the resulting text with --text.")
    if ext in {".txt", ".md", ".markdown", ".rst"}:
        return split_pages(read_text(p)), "text", ""
    if ext == ".docx":
        try:
            from docx import Document
            doc = Document(str(p))
        except ImportError as exc:
            raise RuntimeError("python-docx is required for DOCX input") from exc
        pages = []
        chunk = []
        for para in doc.paragraphs:
            chunk.append(para.text)
        for table in doc.tables:
            chunk.append("")
            for row in table.rows:
                chunk.append(" | ".join(cell.text for cell in row.cells))
        text = "\n".join(chunk)
        return [text], "python-docx", ""
    if ext == ".pptx":
        try:
            from pptx import Presentation
            prs = Presentation(str(p))
        except ImportError as exc:
            raise RuntimeError("python-pptx is required for PPTX input") from exc
        pages = []
        for slide in prs.slides:
            texts = []
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    texts.append(shape.text_frame.text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        texts.append(" | ".join(cell.text for cell in row.cells))
            pages.append("\n".join(t for t in texts if t.strip()))
        return pages, "python-pptx", ""
    if ext in {".html", ".htm"}:
        text = read_text(p)
        text = re.sub(r"(?is)<(script|style).*?</\1>", " ", text)
        text = re.sub(r"(?s)<[^>]+>", " ", text)
        text = html.unescape(text)
        return split_pages(text), "html", ""
    raise RuntimeError(f"unsupported paper type: {ext}")


def build_sections(pages, source_path=None):
    ext = Path(source_path).suffix.lower() if source_path else ""
    if ext in {".md", ".markdown"}:
        return _sections_from_markdown("\n".join(pages))
    sections = []
    for i, text in enumerate(pages, 1):
        sections.append({"title": f"Page {i}", "level": 0, "page": i, "text": text.strip()})
    return sections


def extract_paper(path, out_json, text_override=None):
    pages, extractor, notes = extract_pages(path, text_override=text_override)
    pages = [p or "" for p in pages]
    record = {
        "schema_version": "paper-extract/1.0",
        "source": file_record(path) if Path(path).exists() else {"path": str(path)},
        "extractor": extractor,
        "notes": notes,
        "page_count": len(pages),
        "pages": [{"page": i + 1, "text": t, "chars": len(t)} for i, t in enumerate(pages)],
        "sections": build_sections(pages, text_override or path),
    }
    write_json(out_json, record)
    # Also write a plain-text form with form-feed page separators for other tools.
    write_text(Path(out_json).with_suffix(".txt"), "\f".join(pages))
    return record


def pdf_page_count(path):
    p = Path(path)
    exe = find_executable(["pdfinfo"])
    if exe:
        res = run_cmd([exe, str(p)], timeout=60)
        if res["ok"]:
            m = re.search(r"(?m)^Pages:\s+(\d+)", res["stdout"])
            if m:
                return int(m.group(1))
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(p))
        n = doc.page_count
        doc.close()
        return n
    except Exception:
        pass
    for mod in ("pypdf", "PyPDF2"):
        try:
            reader = __import__(mod).PdfReader(str(p))
            return len(reader.pages)
        except Exception:
            pass
    try:
        data = p.read_bytes()
        n = len(re.findall(rb"/Type\s*/Page\b", data))
        if n:
            return n
    except Exception:
        pass
    return None


def _page_image_size_pdf(path, page):
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(path))
        rect = doc[page - 1].rect
        doc.close()
        return rect.width, rect.height
    except Exception:
        pass
    exe = find_executable(["pdfinfo"])
    if exe:
        res = run_cmd([exe, "-f", str(page), "-l", str(page), str(path)], timeout=60)
        if res["ok"]:
            m = re.search(r"Page size:\s+([\d.]+)\s+x\s+([\d.]+)", res["stdout"])
            if m:
                return float(m.group(1)), float(m.group(2))
    return None, None


def pdf_page_size_points(path):
    """Return [(width_pt, height_pt), ...] for every page, or [] if unknown."""
    p = Path(path)
    sizes = []
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(p))
        for page in doc:
            sizes.append((round(page.rect.width, 2), round(page.rect.height, 2)))
        doc.close()
        return sizes
    except Exception:
        pass
    try:
        import pypdf  # type: ignore
        reader = pypdf.PdfReader(str(p))
        for page in reader.pages:
            box = page.mediabox
            sizes.append((round(float(box.width), 2), round(float(box.height), 2)))
        return sizes
    except Exception:
        pass
    exe = find_executable(["pdfinfo"])
    if exe:
        res = run_cmd([exe, str(p)], timeout=60)
        if res["ok"]:
            m = re.findall(r"Page\s+\d+\s+size:\s+([\d.]+)\s+x\s+([\d.]+)", res["stdout"])
            for w, h in m:
                sizes.append((round(float(w), 2), round(float(h), 2)))
    return sizes


def crop_image(src, out, bbox):
    """Crop an image by fractional box [x0,y0,x1,y1] in 0..1."""
    from PIL import Image
    im = Image.open(str(src)).convert("RGB")
    w, h = im.size
    x0, y0, x1, y1 = [float(v) for v in bbox]
    x0, x1 = sorted((max(0.0, min(1.0, x0)), max(0.0, min(1.0, x1))))
    y0, y1 = sorted((max(0.0, min(1.0, y0)), max(0.0, min(1.0, y1))))
    if x1 - x0 < 0.001 or y1 - y0 < 0.001:
        raise ValueError("crop box is empty")
    box = (int(round(x0 * w)), int(round(y0 * h)), int(round(x1 * w)), int(round(y1 * h)))
    im.crop(box).save(str(out))
    return {"path": str(out), "width": im.size[0], "height": im.size[1],
            "crop_px": box, "source": str(src)}


def render_page(pdf_path, page, out_path, dpi=150, bbox=None, bbox_points=None):
    """Render one PDF page (or crop an image) to a PNG.

    ``bbox`` is fractional [x0,y0,x1,y1]; ``bbox_points`` is in PDF points.
    """
    src = Path(pdf_path)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    if src.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff", ".bmp"}:
        if bbox:
            return crop_image(src, out, bbox)
        shutil.copyfile(src, out)
        return {"path": str(out), "source": str(src), "renderer": "image-copy"}
    if src.suffix.lower() != ".pdf":
        raise ValueError("render_page expects a PDF or image")
    page = int(page)
    # PyMuPDF has the cleanest bbox handling.
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(src))
        if page < 1 or page > doc.page_count:
            raise ValueError(f"page {page} outside 1..{doc.page_count}")
        p = doc[page - 1]
        clip = None
        if bbox_points:
            clip = fitz.Rect(*[float(v) for v in bbox_points])
        elif bbox:
            r = p.rect
            x0, y0, x1, y1 = [float(v) for v in bbox]
            clip = fitz.Rect(r.x0 + x0 * r.width, r.y0 + y0 * r.height,
                             r.x0 + x1 * r.width, r.y0 + y1 * r.height)
        pix = p.get_pixmap(dpi=int(dpi), clip=clip, alpha=False)
        pix.save(str(out))
        doc.close()
        return {"path": str(out), "page": page, "dpi": dpi, "renderer": "pymupdf",
                "bbox": bbox, "bbox_points": bbox_points}
    except ImportError:
        pass
    # poppler
    exe = find_executable(["pdftoppm"])
    if exe:
        tmp = Path(tempfile.mkdtemp(prefix="slide-pdf-"))
        base = tmp / "page"
        res = run_cmd([exe, "-f", str(page), "-l", str(page), "-png", "-r", str(dpi),
                       str(src), str(base)], timeout=300)
        if not res["ok"]:
            shutil.rmtree(tmp, ignore_errors=True)
            raise RuntimeError("pdftoppm failed: " + res["stderr"][:500])
        produced = sorted(tmp.glob("page-*.png"))
        if not produced:
            shutil.rmtree(tmp, ignore_errors=True)
            raise RuntimeError("pdftoppm produced no image")
        shutil.copyfile(produced[-1], out)
        shutil.rmtree(tmp, ignore_errors=True)
        if bbox:
            # The rendered image is the whole page; crop by fraction.
            crop_image(out, out, bbox)
        return {"path": str(out), "page": page, "dpi": dpi, "renderer": "pdftoppm",
                "bbox": bbox, "bbox_points": None}
    exe = find_executable(["mutool"])
    if exe:
        res = run_cmd([exe, "draw", "-o", str(out), "-r", str(dpi), str(src), str(page)], timeout=300)
        if not res["ok"]:
            raise RuntimeError("mutool failed: " + res["stderr"][:500])
        if bbox:
            crop_image(out, out, bbox)
        return {"path": str(out), "page": page, "dpi": dpi, "renderer": "mutool",
                "bbox": bbox, "bbox_points": None}
    raise RuntimeError(
        "No PDF page renderer is available (tried PyMuPDF, pdftoppm, mutool). "
        "Use the harness pdf-render-tool to make page PNGs, then pass a PNG path to "
        "`python pptforge.py paper page IMAGE --out ... --bbox ...`.")


def render_pages(pdf_path, out_dir, pages=None, dpi=120):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    page_nums = parse_page_ranges(pages) if pages else None
    if not page_nums:
        n = pdf_page_count(pdf_path) or 1
        page_nums = list(range(1, n + 1))
    results = []
    for p in page_nums:
        out = out_dir / ("page_%03d.png" % p)
        try:
            results.append(render_page(pdf_path, p, out, dpi=dpi))
        except Exception as exc:
            results.append({"page": p, "error": str(exc)})
    return results


def image_info(path):
    from PIL import Image
    p = Path(path)
    with Image.open(str(p)) as im:
        w, h = im.size
        fmt = im.format
    rec = file_record(p)
    rec.update({"width": w, "height": h, "format": fmt})
    return rec


def extract_paper_and_write(path, out_json, text_override=None):
    rec = extract_paper(path, out_json, text_override=text_override)
    return rec
