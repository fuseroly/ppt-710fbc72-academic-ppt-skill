#!/usr/bin/env python3
"""Export a PPTX to a real PDF, render page PNGs, and audit render fidelity."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
from datetime import datetime, timezone
from pathlib import Path


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_json(data):
    payload = json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def load_json(path):
    with open(path, "r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def dump_json(path, data):
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def compact(value) -> str:
    text = unicodedata.normalize("NFKC", "" if value is None else str(value))
    text = text.replace("\u00ad", "").replace("\u2011", "-")
    return re.sub(r"\s+", "", text).casefold()


def import_pdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        try:
            import fitz
            return fitz
        except ImportError as exc:
            raise RuntimeError("PyMuPDF is required for PDF inspection and PNG rendering.") from exc


def find_libreoffice(explicit=None):
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    for env_name in ("LIBREOFFICE_BIN", "SOFFICE_BIN", "OFFICE_RENDERER_BIN", "SOFFICE_PATH"):
        value = os.environ.get(env_name)
        if value:
            candidates.append(Path(value))
    for name in ("soffice", "libreoffice"):
        resolved = shutil.which(name)
        if resolved:
            candidates.append(Path(resolved))
    if platform.system() == "Windows":
        candidates.extend([
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ])
    elif platform.system() == "Darwin":
        candidates.extend([Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"), Path("/opt/homebrew/bin/soffice")])
    else:
        candidates.extend([
            Path("/usr/bin/soffice"), Path("/usr/bin/libreoffice"), Path("/usr/lib/libreoffice/program/soffice"),
            Path("/usr/local/bin/soffice"), Path("/opt/libreoffice/program/soffice"), Path("/snap/bin/libreoffice"),
        ])
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def export_libreoffice(pptx: Path, pdf: Path, executable: Path, timeout: int) -> dict:
    try:
        version_run = subprocess.run([str(executable), "--version"], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace", timeout=15)
        version = version_run.stdout.strip()
    except Exception as exc:
        version = f"unavailable: {exc}"
    with tempfile.TemporaryDirectory(prefix="ppt-render-") as temp_name:
        temp = Path(temp_name)
        export_dir = temp / "export"
        profile = temp / "profile"
        export_dir.mkdir()
        profile.mkdir()
        command = [
            str(executable),
            "--headless",
            "--nologo",
            "--nolockcheck",
            "--nodefault",
            "--nofirststartwizard",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to",
            "pdf:impress_pdf_Export",
            "--outdir",
            str(export_dir),
            str(pptx),
        ]
        started = time.monotonic()
        try:
            completed = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", timeout=timeout)
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(f"LibreOffice export exceeded {timeout} seconds") from exc
        generated = export_dir / f"{pptx.stem}.pdf"
        if completed.returncode != 0 or not generated.is_file() or generated.stat().st_size == 0:
            raise RuntimeError(json.dumps({
                "message": "LibreOffice did not produce a nonempty PDF",
                "returncode": completed.returncode,
                "stdout": completed.stdout[-4000:],
                "stderr": completed.stderr[-4000:],
            }, ensure_ascii=False))
        pdf.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(generated, pdf)
        return {
            "engine": "libreoffice",
            "executable": str(executable),
            "version": version,
            "command": command,
            "returncode": completed.returncode,
            "stdout": completed.stdout[-4000:],
            "stderr": completed.stderr[-4000:],
            "elapsed_seconds": round(time.monotonic() - started, 3),
        }


def export_powerpoint(pptx: Path, pdf: Path, timeout: int) -> dict:
    if platform.system() != "Windows":
        raise RuntimeError("PowerPoint COM export is available only on Windows")
    try:
        try:
            import pywin32_bootstrap  # Needed by pip --target installs whose .pth was not processed.
        except ImportError:
            pass
        import pythoncom
        import win32com.client
    except ImportError as exc:
        # Fall back to Windows PowerShell COM if pywin32 is not installed.
        shell = shutil.which("powershell") or shutil.which("pwsh")
        if shell:
            script = pdf.parent / f".ppt-export-{os.getpid()}.ps1"
            pdf.parent.mkdir(parents=True, exist_ok=True)
            quoted_pptx = str(pptx).replace("'", "''")
            quoted_pdf = str(pdf).replace("'", "''")
            script.write_text(
                "$ErrorActionPreference = 'Stop'\n"
                "$app = New-Object -ComObject PowerPoint.Application\n"
                "try {\n"
                f"  $pres = $app.Presentations.Open('{quoted_pptx}', $true, $false, $true)\n"
                f"  $pres.SaveAs('{quoted_pdf}', 32)\n"
                "  $pres.Close()\n"
                "} finally { $app.Quit() }\n",
                encoding="utf-8",
            )
            started_at = time.monotonic()
            try:
                completed = subprocess.run([shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", timeout=timeout)
            finally:
                try:
                    script.unlink()
                except Exception:
                    pass
            if completed.returncode == 0 and pdf.is_file() and pdf.stat().st_size > 0:
                return {"engine": "powerpoint-powershell", "executable": shell, "version": "COM", "elapsed_seconds": round(time.monotonic() - started_at, 3)}
            raise RuntimeError(f"PowerShell PowerPoint export failed: {completed.stderr[-600:]}")
        raise RuntimeError("PowerPoint fallback requires pywin32 on Windows; use LibreOffice otherwise") from exc
    started = time.monotonic()
    app = None
    presentation = None
    version = None
    pythoncom.CoInitialize()
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        version = str(app.Version)
        # Some headless Windows sessions reject WithWindow=False; a real
        # PowerPoint window still opens and exports correctly when requested.
        try:
            presentation = app.Presentations.Open(str(pptx), ReadOnly=True, WithWindow=True)
        except Exception:
            presentation = app.Presentations.Open(str(pptx), ReadOnly=True, WithWindow=False)
        pdf.parent.mkdir(parents=True, exist_ok=True)
        presentation.SaveAs(str(pdf), 32)  # ppSaveAsPDF
        presentation.Close()
        presentation = None
        if not pdf.is_file() or pdf.stat().st_size == 0:
            raise RuntimeError("PowerPoint returned without producing a nonempty PDF")
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()
    return {
        "engine": "powerpoint-com",
        "executable": "Microsoft PowerPoint",
        "version": version,
        "elapsed_seconds": round(time.monotonic() - started, 3),
        "timeout_not_enforced_by_com": True,
        "requested_timeout_seconds": timeout,
    }


def export_pdf(pptx: Path, pdf: Path, engine: str, soffice, timeout: int) -> dict:
    executable = find_libreoffice(soffice)
    if engine in {"auto", "libreoffice"} and executable:
        return export_libreoffice(pptx, pdf, executable, timeout)
    if engine == "libreoffice":
        raise RuntimeError("LibreOffice/soffice was not found; inspect environment/resources.yaml or install the documented renderer")
    if engine in {"auto", "powerpoint"} and platform.system() == "Windows":
        return export_powerpoint(pptx, pdf, timeout)
    if engine == "powerpoint":
        raise RuntimeError("PowerPoint rendering requested on a non-Windows host")
    raise RuntimeError("No real Office renderer found. Save the editable PPTX and report PDF/PNG as unavailable; never create placeholder previews.")


def planned_text_chunks(slide: dict) -> list[str]:
    chunks = [slide.get("title", ""), slide.get("claim", ""), slide.get("subtitle", "")]
    for item in slide.get("body") or []:
        chunks.append(item if isinstance(item, str) else item.get("text", ""))
    for table in slide.get("tables") or []:
        for row in table.get("data") or []:
            chunks.extend(str(value) for value in row)
    for image in slide.get("images") or []:
        chunks.append(image.get("caption", ""))
    return [str(chunk) for chunk in chunks if compact(chunk)]


def planned_numeric_tokens(slide: dict) -> list[str]:
    tokens = []
    for chunk in planned_text_chunks(slide):
        for token in re.findall(r"(?<![\w.])[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?%?", unicodedata.normalize("NFKC", str(chunk))):
            if token not in tokens:
                tokens.append(token)
    return tokens


def create_contact_sheet(page_paths: list[Path], target: Path) -> None:
    from PIL import Image, ImageDraw
    if not page_paths:
        return
    columns = 2 if len(page_paths) > 1 else 1
    thumb_w, thumb_h = 640, 360
    label_h, margin = 30, 16
    rows = (len(page_paths) + columns - 1) // columns
    sheet = Image.new("RGB", (columns * (thumb_w + margin) + margin, rows * (thumb_h + label_h + margin) + margin), "#e8eaed")
    draw = ImageDraw.Draw(sheet)
    for index, path in enumerate(page_paths):
        with Image.open(path) as source:
            image = source.convert("RGB")
            image.thumbnail((thumb_w, thumb_h))
            col, row = index % columns, index // columns
            x = margin + col * (thumb_w + margin)
            y = margin + row * (thumb_h + label_h + margin)
            frame = Image.new("RGB", (thumb_w, thumb_h), "white")
            frame.paste(image, ((thumb_w - image.width) // 2, (thumb_h - image.height) // 2))
            sheet.paste(frame, (x, y))
            draw.text((x + 6, y + thumb_h + 6), f"Slide {index + 1}", fill="black")
    target.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(target, format="PNG")


def audit_pdf_pymupdf(pdf: Path, pptx: Path, plan: dict, rendered_dir: Path) -> dict:
    pdf_module = import_pdf()
    from pptx import Presentation
    prs = Presentation(str(pptx))
    document = pdf_module.open(str(pdf))
    rendered_dir.mkdir(parents=True, exist_ok=True)
    errors = []
    warnings = []
    pages = []
    page_paths = []
    all_fonts = set()
    slides = plan.get("slides", [])
    if len(document) != len(prs.slides):
        errors.append({"code": "render.page_count", "message": f"PDF has {len(document)} pages but PPTX has {len(prs.slides)} slides"})
    if len(document) != len(slides):
        errors.append({"code": "render.plan_page_count", "message": f"PDF has {len(document)} pages but plan has {len(slides)} slides"})
    for index, page in enumerate(document):
        number = index + 1
        page_path = rendered_dir / f"slide-{number:02d}.png"
        pixmap = page.get_pixmap(dpi=144, alpha=False)
        pixmap.save(str(page_path))
        page_paths.append(page_path)
        text = page.get_text("text")
        page_compact = compact(text)
        images = len(page.get_images(full=True))
        drawings = len(page.get_drawings())
        fonts = sorted({str(font[3]) for font in page.get_fonts(full=True) if len(font) > 3})
        all_fonts.update(fonts)
        spec = slides[index] if index < len(slides) else {}
        slide_id = spec.get("id", f"S{number:02d}")
        title = spec.get("title", "")
        if title and compact(title) not in page_compact:
            errors.append({"code": "render.missing_title", "slide": slide_id, "message": f"Planned title is not extractable from rendered PDF page {number}"})
        missing_text = [chunk for chunk in planned_text_chunks(spec) if compact(chunk) != compact(title) and compact(chunk) not in page_compact]
        for chunk in missing_text:
            errors.append({"code": "render.missing_text", "slide": slide_id, "message": f"Planned visible text is not extractable from PDF page {number}: {chunk[:160]}"})
        if not page_compact and images == 0 and drawings == 0:
            errors.append({"code": "render.empty_page", "slide": slide_id, "message": f"Rendered page {number} has no extractable text, images or vector drawings"})
        missing_numbers = [token for token in planned_numeric_tokens(spec) if compact(token) not in page_compact]
        if missing_numbers:
            warnings.append({"code": "render.numeric_tokens_not_extracted", "slide": slide_id, "message": f"Numeric tokens not found verbatim in PDF text: {missing_numbers}; inspect glyphs and line breaks in slide-{number:02d}.png"})
        out_of_bounds = []
        text_dict = page.get_text("dict")
        for block in text_dict.get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    x0, y0, x1, y1 = span.get("bbox", (0, 0, 0, 0))
                    if x0 < -2 or y0 < -2 or x1 > page.rect.width + 2 or y1 > page.rect.height + 2:
                        out_of_bounds.append({"text": span.get("text", "")[:120], "bbox": [x0, y0, x1, y1]})
        if out_of_bounds:
            warnings.append({"code": "render.text_outside_page", "slide": slide_id, "message": f"{len(out_of_bounds)} text span(s) extend outside the PDF page", "spans": out_of_bounds[:10]})
        pages.append({
            "number": number,
            "slide_id": slide_id,
            "png": str(page_path),
            "pdf_page_size_pt": [page.rect.width, page.rect.height],
            "png_pixels": [pixmap.width, pixmap.height],
            "text_characters": len(text),
            "image_count": images,
            "vector_drawing_count": drawings,
            "fonts": fonts,
            "missing_numeric_tokens": missing_numbers,
            "missing_text_chunks": [chunk[:160] for chunk in missing_text],
            "out_of_bounds_text_spans": len(out_of_bounds),
        })
    document.close()
    create_contact_sheet(page_paths, rendered_dir / "contact_sheet.png")
    return {
        "status": "pass" if not errors else "fail",
        "errors": errors,
        "warnings": warnings,
        "pptx": str(pptx),
        "pdf": str(pdf),
        "pptx_sha256": sha256_file(pptx),
        "pdf_sha256": sha256_file(pdf),
        "plan_sha256": sha256_json(plan),
        "pptx_slides": len(prs.slides),
        "pdf_pages": len(pages),
        "pages": pages,
        "pdf_fonts": sorted(all_fonts),
        "contact_sheet": str(rendered_dir / "contact_sheet.png"),
        "checked_at": utc_now(),
        "limits": "Text extraction and bounds checks complement, but do not replace, visual review of the contact sheet and flagged full-size pages.",
    }


def _run_tool(command: list[str], timeout: int = 60) -> str:
    completed = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", timeout=timeout)
    if completed.returncode != 0:
        raise RuntimeError(f"{Path(command[0]).name} failed ({completed.returncode}): {completed.stderr[-500:]}")
    return completed.stdout


def audit_pdf_poppler(pdf: Path, pptx: Path, plan: dict, rendered_dir: Path) -> dict:
    """Poppler fallback for hosts without PyMuPDF (pdf-render-tool/pdf-text-tool)."""
    import tempfile
    from pptx import Presentation
    pdftoppm = shutil.which("pdftoppm")
    pdftotext = shutil.which("pdftotext")
    if not pdftoppm or not pdftotext:
        raise RuntimeError("PyMuPDF is unavailable and poppler (pdftoppm/pdftotext) was not found.")
    prs = Presentation(str(pptx))
    rendered_dir.mkdir(parents=True, exist_ok=True)
    errors, warnings, pages, page_paths = [], [], [], []
    slides = plan.get("slides", [])
    all_fonts = set()
    width_pt = height_pt = None
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        try:
            info = _run_tool([pdfinfo, str(pdf)])
            match = re.search(r"Page size:\s+([\d.]+)\s+x\s+([\d.]+)\s+pts", info)
            if match:
                width_pt, height_pt = float(match.group(1)), float(match.group(2))
        except Exception:
            pass
    temp_dir = rendered_dir.parent / f".poppler-{os.getpid()}-{int(time.time())}"
    shutil.rmtree(temp_dir, ignore_errors=True)
    temp_dir.mkdir(parents=True, exist_ok=True)
    temp_name = str(temp_dir)
    try:
        prefix = Path(temp_name) / "page"
        _run_tool([pdftoppm, "-png", "-r", "144", str(pdf), str(prefix)], timeout=180)
        generated = sorted(prefix.parent.glob("page-*.png"), key=lambda path: int(re.search(r"-(\d+)\.png$", path.name).group(1)))
        if not generated:
            raise RuntimeError("pdftoppm produced no page images.")
        pdf_pages = len(generated)
        if pdf_pages != len(prs.slides):
            errors.append({"code": "render.page_count", "message": f"PDF has {pdf_pages} pages but PPTX has {len(prs.slides)} slides"})
        if pdf_pages != len(slides):
            errors.append({"code": "render.plan_page_count", "message": f"PDF has {pdf_pages} pages but plan has {len(slides)} slides"})
        for index, source_png in enumerate(generated, 1):
            page_path = rendered_dir / f"slide-{index:02d}.png"
            shutil.copy2(source_png, page_path)
            page_paths.append(page_path)
            try:
                text = _run_tool([pdftotext, "-f", str(index), "-l", str(index), "-layout", str(pdf), "-"])
            except Exception:
                text = ""
            page_compact = compact(text)
            image_count = 0
            pdfimages = shutil.which("pdfimages")
            if pdfimages:
                try:
                    listing = _run_tool([pdfimages, "-list", "-f", str(index), "-l", str(index), str(pdf)])
                    image_count = max(0, len([line for line in listing.splitlines() if line.strip()]) - 2)
                except Exception:
                    image_count = 0
            fonts = []
            pdffonts = shutil.which("pdffonts")
            if pdffonts:
                try:
                    listing = _run_tool([pdffonts, "-f", str(index), "-l", str(index), str(pdf)])
                    for line in listing.splitlines()[2:]:
                        parts = line.split()
                        if parts:
                            fonts.append(parts[0])
                except Exception:
                    pass
            fonts = sorted(set(fonts))
            all_fonts.update(fonts)
            spec = slides[index - 1] if index - 1 < len(slides) else {}
            slide_id = spec.get("id", f"S{index:02d}")
            title = spec.get("title", "")
            if title and compact(title) not in page_compact:
                errors.append({"code": "render.missing_title", "slide": slide_id, "message": f"Planned title is not extractable from rendered PDF page {index}"})
            missing_text = [chunk for chunk in planned_text_chunks(spec) if compact(chunk) != compact(title) and compact(chunk) not in page_compact]
            for chunk in missing_text:
                errors.append({"code": "render.missing_text", "slide": slide_id, "message": f"Planned visible text is not extractable from PDF page {index}: {chunk[:160]}"})
            if not page_compact and image_count == 0:
                errors.append({"code": "render.empty_page", "slide": slide_id, "message": f"Rendered page {index} has no extractable text or images"})
            missing_numbers = [token for token in planned_numeric_tokens(spec) if compact(token) not in page_compact]
            if missing_numbers:
                warnings.append({"code": "render.numeric_tokens_not_extracted", "slide": slide_id, "message": f"Numeric tokens not found verbatim in PDF text: {missing_numbers}; inspect slide-{index:02d}.png"})
            try:
                from PIL import Image
                with Image.open(page_path) as image:
                    pixels = [image.width, image.height]
            except Exception:
                pixels = []
            pages.append({
                "number": index, "slide_id": slide_id, "png": str(page_path),
                "pdf_page_size_pt": [width_pt, height_pt] if width_pt and height_pt else [None, None],
                "png_pixels": pixels, "text_characters": len(text), "image_count": image_count,
                "vector_drawing_count": 0, "fonts": fonts, "missing_numeric_tokens": missing_numbers,
                "missing_text_chunks": [chunk[:160] for chunk in missing_text],
                "out_of_bounds_text_spans": 0,
            })
    finally:
        shutil.rmtree(temp_name, ignore_errors=True)
    try:
        create_contact_sheet(page_paths, rendered_dir / "contact_sheet.png")
    except Exception as exc:
        warnings.append({"code": "render.contact_sheet_failed", "message": f"Could not compose contact sheet: {exc}"})
    return {
        "status": "pass" if not errors else "fail", "errors": errors, "warnings": warnings,
        "pptx": str(pptx), "pdf": str(pdf), "pptx_sha256": sha256_file(pptx),
        "pdf_sha256": sha256_file(pdf), "plan_sha256": sha256_json(plan),
        "pptx_slides": len(prs.slides), "pdf_pages": pdf_pages, "pages": pages,
        "pdf_fonts": sorted(all_fonts), "contact_sheet": str(rendered_dir / "contact_sheet.png"),
        "checked_at": utc_now(), "render_backend": "poppler",
        "limits": "Text extraction and bounds checks complement, but do not replace, visual review of the contact sheet and flagged full-size pages.",
    }


def audit_pdf(pdf: Path, pptx: Path, plan: dict, rendered_dir: Path) -> dict:
    try:
        return audit_pdf_pymupdf(pdf, pptx, plan, rendered_dir)
    except RuntimeError as exc:
        if "PyMuPDF" not in str(exc):
            raise
        return audit_pdf_poppler(pdf, pptx, plan, rendered_dir)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--plan", required=True)
    parser.add_argument("--pdf", required=True)
    parser.add_argument("--rendered-dir", required=True)
    parser.add_argument("--report", required=True)
    parser.add_argument("--engine", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    parser.add_argument("--soffice", help="Explicit LibreOffice executable")
    parser.add_argument("--timeout", type=int, default=180)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()
    started = time.monotonic()
    pptx = Path(args.pptx).resolve()
    pdf = Path(args.pdf).resolve()
    report_path = Path(args.report).resolve()
    if not pptx.is_file():
        raise SystemExit(f"PPTX not found: {pptx}")
    provenance = {"requested_engine": args.engine, "platform": platform.platform(), "python": sys.version}
    try:
        provenance = {**provenance, **export_pdf(pptx, pdf, args.engine, args.soffice, args.timeout)}
        report = audit_pdf(pdf, pptx, load_json(args.plan), Path(args.rendered_dir).resolve())
    except Exception as exc:
        report = {
            "status": "fail",
            "errors": [{"code": "render.export_failed", "message": str(exc), "error_type": type(exc).__name__}],
            "warnings": [],
            "pptx": str(pptx),
            "pdf": str(pdf),
            "pages": [],
            "checked_at": utc_now(),
        }
    report["renderer"] = provenance
    report["elapsed_seconds"] = round(time.monotonic() - started, 3)
    dump_json(report_path, report)
    print(json.dumps({"status": report["status"], "errors": len(report["errors"]), "warnings": len(report["warnings"]), "pdf": str(pdf) if pdf.is_file() else None, "report": str(report_path)}, ensure_ascii=False))
    if report["errors"]:
        raise SystemExit(2 if args.strict else 1)


if __name__ == "__main__":
    main()
