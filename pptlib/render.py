"""Render PPTX to PDF/PNG and build inspection previews."""
from __future__ import annotations

import os
import re
import shutil
import tempfile
from pathlib import Path

from .paper import pdf_page_count
from .util import (file_record, find_executable, now_iso, read_json, run_cmd, sha256_file,
                   write_json, write_text)


def _find_soffice():
    return find_executable(
        ["soffice", "libreoffice", "soffice.bin"],
        extra_paths=[
            r"C:\Program Files\LibreOffice\program",
            r"C:\Program Files (x86)\LibreOffice\program",
            "/usr/bin", "/usr/local/bin", "/opt/libreoffice/program",
            "/Applications/LibreOffice.app/Contents/MacOS",
        ],
    )


def _find_powershell():
    return find_executable(["powershell.exe", "powershell", "pwsh"],
                           extra_paths=[r"C:\Windows\System32\WindowsPowerShell\v1.0"])


def _normalize_pdf_metadata(pdf_path):
    """Blank the volatile trailer fields an Office render stamps on every PDF.

    PowerPoint writes the wall-clock time into /CreationDate and /ModDate and a
    random /ID pair on each export. Those differ run to run even when every page
    is byte-identical, which makes an otherwise-reproducible export look unstable.
    Pinning them lets a reviewer verify that a rerun produced the same document.
    Page content is untouched.
    """
    p = Path(pdf_path)
    data = p.read_bytes()
    fixed = b"D:20200101000000+00'00'"
    new = re.sub(rb"/CreationDate\s*\([^)]*\)", b"/CreationDate(" + fixed + b")", data)
    new = re.sub(rb"/ModDate\s*\([^)]*\)", b"/ModDate(" + fixed + b")", new)
    # /ID [<hex> <hex>] -> a constant pair derived from the fixed date.
    new = re.sub(rb"/ID\s*\[[^\]]*\]",
                 b"/ID[<00000000000000000000000020200101><00000000000000000000000020200101>]", new)
    # XMP metadata packet: CreateDate / ModifyDate / DocumentID / InstanceID.
    new = re.sub(rb"<xmp:CreateDate>[^<]*</xmp:CreateDate>",
                 b"<xmp:CreateDate>2020-01-01T00:00:00Z</xmp:CreateDate>", new)
    new = re.sub(rb"<xmp:ModifyDate>[^<]*</xmp:ModifyDate>",
                 b"<xmp:ModifyDate>2020-01-01T00:00:00Z</xmp:ModifyDate>", new)
    new = re.sub(rb"<xmpMM:DocumentID>[^<]*</xmpMM:DocumentID>",
                 b"<xmpMM:DocumentID>uuid:00000000-0000-0000-0000-000000000000</xmpMM:DocumentID>", new)
    new = re.sub(rb"<xmpMM:InstanceID>[^<]*</xmpMM:InstanceID>",
                 b"<xmpMM:InstanceID>uuid:00000000-0000-0000-0000-000000000000</xmpMM:InstanceID>", new)
    if new != data:
        try:
            p.write_bytes(new)
        except Exception:
            pass
    return p


def _convert_with_soffice(pptx, out_pdf, dpi=110):
    exe = _find_soffice()
    if not exe:
        return None
    tmp_out = Path(tempfile.mkdtemp(prefix="slide-lo-"))
    tmp_profile = Path(tempfile.mkdtemp(prefix="slide-lo-profile-"))
    try:
        cmd = [exe, "--headless", "--norestore", "--nologo", "--nodefault",
               "-env:UserInstallation=file://" + str(tmp_profile).replace("\\", "/"),
               "--convert-to", "pdf", "--outdir", str(tmp_out), str(pptx)]
        res = run_cmd(cmd, timeout=300)
        produced = sorted(tmp_out.glob("*.pdf"))
        if not res["ok"] or not produced:
            return {"ok": False, "renderer": "libreoffice", "error": (res["stderr"] or res["stdout"])[:1000],
                    "cmd": res["cmd"]}
        shutil.copyfile(produced[0], out_pdf)
        return {"ok": True, "renderer": "libreoffice", "cmd": res["cmd"],
                "stdout": res["stdout"][:500], "pdf": str(out_pdf)}
    finally:
        shutil.rmtree(tmp_out, ignore_errors=True)
        shutil.rmtree(tmp_profile, ignore_errors=True)


def _ps_quote(s):
    return str(s).replace("'", "''")


def _normalize_powerpoint_pngs(png_dir):
    png_dir = Path(png_dir)
    files = [p for p in png_dir.iterdir() if p.suffix.lower() == ".png"]
    def key(p):
        m = re.search(r"(\d+)(?!.*\d)", p.stem)
        return (int(m.group(1)) if m else 0, p.name)
    files.sort(key=key)
    out = []
    for i, p in enumerate(files, 1):
        target = png_dir / ("slide_%02d.png" % i)
        if p != target:
            try:
                if target.exists():
                    target.unlink()
                p.replace(target)
            except Exception:
                pass
        out.append(str(target))
    return out


def _convert_with_powerpoint(pptx, out_pdf, png_dir=None, width=1600, height=900):
    ps = _find_powershell()
    if not ps or os.name != "nt":
        return None
    tmp_root = Path(tempfile.mkdtemp(prefix="slide-ppt-"))
    script = tmp_root / "render.ps1"
    tmp_in = tmp_root / "input.pptx"
    tmp_pdf = tmp_root / "out.pdf"
    tmp_png = tmp_root / "png"
    try:
        shutil.copyfile(pptx, tmp_in)
    except Exception as exc:
        shutil.rmtree(tmp_root, ignore_errors=True)
        return {"ok": False, "renderer": "powerpoint-com", "error": f"cannot stage deck: {exc}",
                "cmd": [], "stdout": "", "png_files": []}
    ps_text = f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName Microsoft.Office.Interop.PowerPoint
$pptx = '{_ps_quote(str(tmp_in))}'
$pdf = '{_ps_quote(str(tmp_pdf))}'
$pngdir = '{_ps_quote(str(tmp_png))}'
$app = $null
$pres = $null
try {{
  $app = New-Object -ComObject PowerPoint.Application
  # PowerPoint refuses to hide its main window; open it and close it in finally.
  $app.Visible = -1
  $pres = $app.Presentations.Open($pptx, -1, 0, 0)
  if (Test-Path $pdf) {{ Remove-Item -Force $pdf }}
  $pres.SaveAs($pdf, [Microsoft.Office.Interop.PowerPoint.PpSaveAsFileType]::ppSaveAsPDF)
  if ($pngdir -ne '') {{
    if (-not (Test-Path $pngdir)) {{ New-Item -ItemType Directory -Force -Path $pngdir | Out-Null }}
    Get-ChildItem -Path $pngdir -Filter *.PNG -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    $pres.Export($pngdir, 'PNG', {int(width)}, {int(height)})
  }}
}}
finally {{
  if ($pres -ne $null) {{ try {{ $pres.Close() }} catch {{}} }}
  if ($app -ne $null) {{ try {{ $app.Quit() }} catch {{}} }}
  if ($pres -ne $null) {{ try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null }} catch {{}} }}
  if ($app -ne $null) {{ try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }} catch {{}} }}
}}
"""
    script.write_text(ps_text, encoding="utf-8-sig")
    try:
        res = run_cmd([ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)],
                      timeout=300)
        ok = res["ok"] and tmp_pdf.exists()
        png_files = []
        if ok and png_dir:
            normalized = _normalize_powerpoint_pngs(tmp_png)
            actual_dir = Path(png_dir)
            actual_dir.mkdir(parents=True, exist_ok=True)
            for f in normalized:
                src = Path(f)
                if src.exists():
                    target = actual_dir / src.name
                    shutil.copyfile(src, target)
                    png_files.append(str(target))
        if ok:
            Path(out_pdf).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(tmp_pdf, out_pdf)
        return {"ok": ok, "renderer": "powerpoint-com", "cmd": res["cmd"],
                "error": None if ok else (res["stderr"] or res["stdout"])[:2000],
                "stdout": res["stdout"][:500], "png_files": png_files}
    finally:
        shutil.rmtree(tmp_root, ignore_errors=True)


def convert_pdf_to_png(pdf_path, out_dir, dpi=110):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = Path(pdf_path)
    # PyMuPDF
    try:
        import fitz  # type: ignore
    except ImportError:
        fitz = None
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            files = []
            for i, page in enumerate(doc, 1):
                pix = page.get_pixmap(dpi=int(dpi), alpha=False)
                target = out_dir / ("slide_%02d.png" % i)
                pix.save(str(target))
                files.append(str(target))
            n = doc.page_count
            doc.close()
            return {"ok": True, "renderer": "pymupdf", "files": files, "page_count": n}
        except Exception as exc:
            pass
    # poppler
    exe = find_executable(["pdftoppm"])
    if exe:
        tmp = Path(tempfile.mkdtemp(prefix="slide-png-"))
        try:
            base = tmp / "p"
            res = run_cmd([exe, "-png", "-r", str(dpi), str(pdf_path), str(base)], timeout=300)
            produced = sorted(tmp.glob("p-*.png"))
            if res["ok"] and produced:
                files = []
                for i, src in enumerate(produced, 1):
                    target = out_dir / ("slide_%02d.png" % i)
                    shutil.copyfile(src, target)
                    files.append(str(target))
                return {"ok": True, "renderer": "pdftoppm", "files": files,
                        "page_count": len(files), "cmd": res["cmd"]}
            return {"ok": False, "renderer": "pdftoppm",
                    "error": (res["stderr"] or res["stdout"])[:500]}
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    # mutool
    exe = find_executable(["mutool"])
    if exe:
        n = pdf_page_count(pdf_path) or 0
        files = []
        for i in range(1, n + 1):
            target = out_dir / ("slide_%02d.png" % i)
            res = run_cmd([exe, "draw", "-o", str(target), "-r", str(dpi), str(pdf_path), str(i)],
                          timeout=120)
            if res["ok"] and target.exists():
                files.append(str(target))
        if files:
            return {"ok": True, "renderer": "mutool", "files": files, "page_count": len(files)}
    return {"ok": False, "renderer": None,
            "error": "no PDF-to-PNG converter (PyMuPDF, pdftoppm, mutool) was available"}


def _pdf_fonts(pdf_path):
    exe = find_executable(["pdffonts"])
    if exe:
        res = run_cmd([exe, str(pdf_path)], timeout=60)
        if res["ok"]:
            rows = []
            for line in res["stdout"].splitlines()[2:]:
                parts = line.split()
                if len(parts) >= 8:
                    rows.append({"raw": line.strip(), "name": parts[0],
                                 "embedded": parts[-5]})
            if rows:
                return rows
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(pdf_path))
        fonts = {}
        for page in doc:
            for f in page.get_fonts(full=True):
                # (xref, ext, type, basefont, name, encoding)
                name = f[3] if len(f) > 3 else str(f)
                fonts[name] = {"name": name, "type": f[2] if len(f) > 2 else None,
                               "ext": f[1] if len(f) > 1 else None}
        doc.close()
        return list(fonts.values())
    except Exception:
        return []


def _contact_sheet(png_files, out_path, cols=4, thumb_w=420):
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return None
    if not png_files:
        return None
    images = []
    for f in png_files:
        try:
            images.append((Path(f).name, Image.open(f).convert("RGB")))
        except Exception:
            continue
    if not images:
        return None
    thumbs = []
    for name, im in images:
        w, h = im.size
        scale = thumb_w / max(1, w)
        im2 = im.resize((thumb_w, max(1, int(h * scale))), Image.LANCZOS)
        thumbs.append((name, im2))
    rows = (len(thumbs) + cols - 1) // cols
    cell_h = max(t[1].size[1] for t in thumbs) + 24
    gap = 10
    W = cols * thumb_w + (cols + 1) * gap
    H = rows * cell_h + (rows + 1) * gap
    sheet = Image.new("RGB", (W, H), (245, 245, 245))
    draw = ImageDraw.Draw(sheet)
    for i, (name, im) in enumerate(thumbs):
        r, c = divmod(i, cols)
        x = gap + c * (thumb_w + gap)
        y = gap + r * (cell_h + gap)
        draw.text((x, y), f"Slide {i+1}", fill=(20, 20, 20))
        sheet.paste(im, (x, y + 20))
    sheet.save(str(out_path))
    return str(out_path)


def _stage_png_directory(src_dir, out_dir):
    src_dir = Path(src_dir)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    same = src_dir.resolve() == out_dir.resolve()
    if not same:
        for old in out_dir.glob("slide_*.png"):
            old.unlink()
    files = [p for p in src_dir.iterdir() if p.suffix.lower() == ".png"]
    def key(p):
        m = re.search(r"(\d+)(?!.*\d)", p.stem)
        return (int(m.group(1)) if m else 0, p.name)
    files.sort(key=key)
    staged = []
    if same:
        for i, p in enumerate(files, 1):
            target = out_dir / ("slide_%02d.png" % i)
            if p != target:
                shutil.copyfile(p, target)
            staged.append(str(target))
        return staged
    for i, p in enumerate(files, 1):
        target = out_dir / ("slide_%02d.png" % i)
        shutil.copyfile(p, target)
        staged.append(str(target))
    return staged


def _preview_html(png_files, out_path):
    lines = ["<!doctype html><html><head><meta charset='utf-8'>",
             "<title>Slide preview</title>",
             "<style>body{font-family:system-ui,sans-serif;background:#eee;margin:20px}</style></head><body>",
             "<h1>Slide preview</h1>"]
    for i, f in enumerate(png_files, 1):
        try:
            rel = os.path.relpath(str(f), str(Path(out_path).parent)).replace("\\", "/")
        except Exception:
            rel = Path(f).name
        lines.append(f"<h2>Slide {i}</h2><img src='{rel}' style='max-width:100%;border:1px solid #999'>")
    lines.append("</body></html>")
    write_text(out_path, "\n".join(lines) + "\n")
    return str(out_path)


def render_deck(pptx_path, out_dir=None, dpi=110, existing_pdf=None, to_png=True,
                renderer="auto", force=False, existing_png_dir=None):
    pptx_path = Path(pptx_path).resolve()
    out_dir = Path(out_dir).resolve() if out_dir else pptx_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / "deck.pdf"
    png_dir = out_dir / "preview" / "png"
    if to_png and not existing_png_dir:
        # Avoid stale page images if a newer render has fewer slides.
        try:
            if png_dir.exists():
                for old in png_dir.glob("slide_*.png"):
                    old.unlink()
        except Exception:
            pass
    manifest = {
        "schema_version": "slide-render/1.0",
        "status": "running",
        "input": file_record(pptx_path),
        "renderer": None,
        "commands": [],
        "pdf": None,
        "png": None,
        "page_count": None,
        "slide_count": None,
        "page_count_matches": None,
        "pdf_fonts": [],
        "warnings": [],
        "errors": [],
        "generated_at": now_iso(),
    }
    result_path = out_dir / "result.json"
    try:
        from pptx import Presentation
        manifest["slide_count"] = len(Presentation(str(pptx_path)).slides)
    except Exception as exc:
        manifest["errors"].append(f"cannot open pptx: {exc}")
    # Obtain a PDF.
    precomputed_png = None
    if existing_png_dir and to_png:
        precomputed_png = _stage_png_directory(existing_png_dir, png_dir)
    if existing_pdf:
        src = Path(existing_pdf).resolve()
        if not src.exists():
            manifest["errors"].append(f"existing PDF not found: {src}")
        else:
            if src != pdf_path:
                shutil.copyfile(src, pdf_path)
            manifest["renderer"] = "provided-pdf"
            manifest["pdf"] = file_record(pdf_path)
            manifest["commands"].append({"provided_pdf": str(src)})
    elif renderer == "powerpoint" or renderer == "auto":
        # Prefer LibreOffice when it is available; otherwise try PowerPoint.
        if renderer == "auto":
            res = _convert_with_soffice(pptx_path, pdf_path, dpi=dpi)
            if res and res.get("ok"):
                manifest["renderer"] = "libreoffice"
                manifest["pdf"] = file_record(pdf_path)
                manifest["commands"].append({"cmd": res.get("cmd"), "stdout": res.get("stdout")})
            else:
                if res:
                    manifest["warnings"].append("LibreOffice render failed; trying PowerPoint COM")
                    manifest["commands"].append({"cmd": res.get("cmd"), "error": res.get("error")})
                res2 = _convert_with_powerpoint(pptx_path, pdf_path,
                                                png_dir=png_dir if (to_png and not precomputed_png) else None)
                if res2 and res2.get("ok"):
                    manifest["renderer"] = "powerpoint-com"
                    manifest["pdf"] = file_record(pdf_path)
                    manifest["commands"].append({"cmd": res2.get("cmd"), "stdout": res2.get("stdout")})
                    if res2.get("png_files"):
                        precomputed_png = res2["png_files"]
                else:
                    if res2:
                        manifest["errors"].append(res2.get("error") or "PowerPoint COM render failed")
        else:
            res = _convert_with_powerpoint(pptx_path, pdf_path,
                                           png_dir=png_dir if (to_png and not precomputed_png) else None)
            if res and res.get("ok"):
                manifest["renderer"] = "powerpoint-com"
                manifest["pdf"] = file_record(pdf_path)
                manifest["commands"].append({"cmd": res.get("cmd"), "stdout": res.get("stdout")})
                if res.get("png_files"):
                    precomputed_png = res["png_files"]
            elif res:
                manifest["errors"].append(res.get("error") or "PowerPoint COM render failed")
    elif renderer == "soffice" or renderer == "libreoffice":
        res = _convert_with_soffice(pptx_path, pdf_path, dpi=dpi)
        if res and res.get("ok"):
            manifest["renderer"] = "libreoffice"
            manifest["pdf"] = file_record(pdf_path)
            manifest["commands"].append({"cmd": res.get("cmd"), "stdout": res.get("stdout")})
        elif res:
            manifest["errors"].append(res.get("error") or "LibreOffice render failed")
    else:
        manifest["errors"].append(f"unknown renderer: {renderer}")
    # PDF page count and fonts (after normalising volatile trailer metadata).
    if pdf_path.exists():
        try:
            _normalize_pdf_metadata(pdf_path)
        except Exception:
            pass
        # Re-record the PDF hash AFTER normalisation, otherwise the manifest would
        # advertise a hash of the pre-normalised bytes and a rerun would look
        # different even though the exported document is identical.
        manifest["pdf"] = file_record(pdf_path)
        manifest["page_count"] = pdf_page_count(pdf_path)
        if manifest["slide_count"] is not None:
            manifest["page_count_matches"] = (manifest["page_count"] == manifest["slide_count"])
            if not manifest["page_count_matches"]:
                manifest["warnings"].append(
                    f"PDF page count {manifest['page_count']} != slide count {manifest['slide_count']}")
        manifest["pdf_fonts"] = _pdf_fonts(pdf_path)
    # PNG previews.
    png_result = None
    if to_png and precomputed_png:
        files = [str(f) for f in precomputed_png if Path(f).exists()]
        if files:
            manifest["png"] = {
                "dir": str(png_dir), "count": len(files),
                "files": [{"path": f, "sha256": sha256_file(f)} for f in files],
                "renderer": "powerpoint-com",
            }
    if pdf_path.exists() and to_png and not manifest.get("png"):
        png_result = convert_pdf_to_png(pdf_path, png_dir, dpi=dpi)
        if png_result.get("ok"):
            manifest["png"] = {
                "dir": str(png_dir), "count": len(png_result.get("files") or []),
                "files": [{"path": str(f), "sha256": sha256_file(f)} for f in png_result.get("files") or []],
                "renderer": png_result.get("renderer"),
            }
            manifest["commands"].append({"pdf_to_png": png_result.get("renderer"),
                                         "files": len(png_result.get("files") or [])})
        else:
            # On Windows, PowerPoint can export slide images directly.
            if os.name == "nt" and _find_powershell():
                tmp_pdf = out_dir / "_preview_only.pdf"
                res3 = _convert_with_powerpoint(pptx_path, tmp_pdf, png_dir=png_dir)
                try:
                    if tmp_pdf.exists():
                        tmp_pdf.unlink()
                except Exception:
                    pass
                if res3 and res3.get("ok") and res3.get("png_files"):
                    manifest["png"] = {
                        "dir": str(png_dir), "count": len(res3["png_files"]),
                        "files": [{"path": f, "sha256": sha256_file(f)} for f in res3["png_files"]],
                        "renderer": "powerpoint-com",
                    }
                    manifest["warnings"].append(
                        "PDF-to-PNG converter was unavailable; slide PNGs were exported directly by PowerPoint")
                else:
                    manifest["warnings"].append("PDF-to-PNG conversion unavailable: " + str(png_result.get("error")))
            else:
                manifest["warnings"].append("PDF-to-PNG conversion unavailable: " + str(png_result.get("error")))
    # Contact sheet / HTML preview.
    if manifest.get("png") and manifest["png"].get("files"):
        files = [x["path"] for x in manifest["png"]["files"]]
        cs = _contact_sheet(files, out_dir / "preview" / "contact_sheet.png")
        if cs:
            manifest["contact_sheet"] = cs
        _preview_html(files, out_dir / "preview" / "preview.html")
    # Status.
    if manifest["pdf"] and not manifest["errors"]:
        manifest["status"] = "success"
    elif manifest["pdf"]:
        manifest["status"] = "partial"
    else:
        manifest["status"] = "failed"
    write_json(out_dir / "render_manifest.json", manifest)
    # Update the deck result.
    if result_path.exists():
        try:
            result = read_json(result_path)
            preview = {
                "status": manifest["status"],
                "pdf": manifest.get("pdf", {}).get("path") if manifest.get("pdf") else None,
                "pdf_file": "deck.pdf" if pdf_path.exists() else None,
                "page_count": manifest.get("page_count"),
                "slide_count": manifest.get("slide_count"),
                "page_count_matches": manifest.get("page_count_matches"),
                "png_dir": "preview/png" if manifest.get("png") else None,
                "contact_sheet": "preview/contact_sheet.png" if manifest.get("contact_sheet") else None,
                "renderer": manifest.get("renderer"),
                "pdf_fonts": manifest.get("pdf_fonts"),
                "warnings": manifest.get("warnings"),
                "errors": manifest.get("errors"),
                "generated_at": manifest["generated_at"],
            }
            result["preview"] = preview
            result.setdefault("quality", {})
            result["quality"]["render_status"] = manifest["status"]
            result["quality"]["render_page_count_matches"] = manifest.get("page_count_matches")
            if manifest.get("errors"):
                result.setdefault("errors", [])
                for e in manifest["errors"]:
                    if e not in result["errors"]:
                        result["errors"].append(e)
            result["artifacts"] = dict(result.get("artifacts") or {})
            result["artifacts"]["render_manifest"] = "render_manifest.json"
            if pdf_path.exists():
                result["artifacts"]["preview_pdf"] = "deck.pdf"
            if manifest.get("png"):
                result["artifacts"]["preview_png"] = "preview/png"
            write_json(result_path, result)
        except Exception as exc:
            manifest["warnings"].append(f"could not update result.json: {exc}")
            write_json(out_dir / "render_manifest.json", manifest)
    return manifest
