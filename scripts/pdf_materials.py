#!/usr/bin/env python3
"""Extract page-addressable text and render/crop actual PDF source material."""
from __future__ import annotations

import argparse
import contextlib
import hashlib
import io
import json
import re
from datetime import datetime, timezone
from pathlib import Path


def import_pdf():
    try:
        module = __import__("pymupdf")
    except ImportError:
        try:
            module = __import__("fitz")
        except ImportError as exc:
            raise RuntimeError("PyMuPDF is required. Install the documented requirements or use the provided PDF tools.") from exc
    try:
        module.TOOLS.mupdf_display_errors(False)
        module.TOOLS.mupdf_display_warnings(False)
    except Exception:
        pass
    return module


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def dump_json(path, data):
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def parse_pages(specification: str, page_count: int) -> list[int]:
    pages = set()
    for part in specification.split(","):
        part = part.strip()
        if not part:
            continue
        match = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not match:
            raise ValueError(f"Invalid page range {part!r}; use 1,3-5")
        start = int(match.group(1))
        end = int(match.group(2) or start)
        if start < 1 or end < start or end > page_count:
            raise ValueError(f"Page range {part!r} outside 1..{page_count}")
        pages.update(range(start, end + 1))
    return sorted(pages)


def metadata(pdf: Path, document) -> dict:
    return {
        "path": str(pdf.resolve()),
        "sha256": sha256_file(pdf),
        "page_count": len(document),
        "metadata": document.metadata,
        "processed_at": datetime.now(timezone.utc).isoformat(),
    }


def command_extract(args):
    pdf_module = import_pdf()
    pdf = Path(args.pdf).resolve()
    outdir = Path(args.outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    document = pdf_module.open(str(pdf))
    pages = []
    text_parts = []
    for index, page in enumerate(document):
        text = page.get_text("text", sort=True)
        pages.append({"page": index + 1, "text": text, "characters": len(text), "images": len(page.get_images(full=True))})
        text_parts.append(f"\n===== PDF PAGE {index + 1} =====\n{text}")
    (outdir / "document.txt").write_text("".join(text_parts), encoding="utf-8", newline="\n")
    dump_json(outdir / "pages.json", pages)
    info = metadata(pdf, document)
    info["pages_without_text"] = [item["page"] for item in pages if not item["text"].strip()]
    info["outputs"] = {"text": str(outdir / "document.txt"), "pages_json": str(outdir / "pages.json")}
    # Extract actual source figures, tables and a title candidate. Missing
    # material is recorded honestly rather than invented.
    try:
        captions = find_captions(document)
        image_records = extract_embedded_images(document, outdir / "assets" / "embedded")
        tables = extract_tables(document)
        title = detect_pdf_title(document)
        materials = extract_pdf_materials(document, pdf, outdir, captions, image_records, tables, title)
        (outdir / "assets").mkdir(parents=True, exist_ok=True)
        dump_json(outdir / "materials.json", materials)
        info["materials"] = {
            "title": title.get("title", ""),
            "figure_count": len(materials["figures"]),
            "table_count": len(materials["tables"]),
            "embedded_image_count": len(image_records),
            "materials_json": str(outdir / "materials.json"),
        }
        if materials["figures"]:
            info["outputs"]["figures"] = [item["path"] for item in materials["figures"]]
        if materials["tables"]:
            info["outputs"]["tables_json"] = str(outdir / "materials.json")
    except Exception as exc:
        info["materials_warning"] = f"Supplemental PDF material extraction failed: {type(exc).__name__}: {exc}"
    if info["pages_without_text"] and not args.ocr_note:
        info["warning"] = "Some pages have no extractable text. Use the provided OCR tool on those actual page images and record OCR uncertainty; do not invent text."
    dump_json(outdir / "manifest.json", info)
    if args.render:
        render_document(document, list(range(1, len(document) + 1)), outdir / "pages", args.dpi)
    document.close()
    print(json.dumps({"pdf": str(pdf), "pages": len(pages), "pages_without_text": info["pages_without_text"], "outdir": str(outdir)}, ensure_ascii=False))


CAPTION_RE = re.compile(
    r"^\s*((?:Extended\s+Data\s+)?(?:Figure|Fig\.?)\s*(?:[A-Za-z]?\d+[A-Za-z]?|[A-Z])|"
    r"Table\s*(?:[A-Za-z]?\d+[A-Za-z]?|[A-Z])|图\s*[A-Za-z]?\d+[A-Za-z]?|表\s*[A-Za-z]?\d+[A-Za-z]?)\s*[.:：、\-]?\s*(.*)$",
    re.IGNORECASE,
)


def detect_pdf_title(document) -> dict:
    """Detect a title from the first page's largest text block, with metadata fallback."""
    metadata_title = str((document.metadata or {}).get("title") or "").strip()
    try:
        page = document[0]
        data = page.get_text("dict")
        candidates = []
        for block in data.get("blocks", []):
            if block.get("type") != 0:
                continue
            spans = []
            for line in block.get("lines", []):
                spans.extend(line.get("spans", []))
            text = " ".join(str(span.get("text", "")).strip() for span in spans if str(span.get("text", "")).strip())
            text = re.sub(r"\s+", " ", text).strip()
            if not text or len(text) < 5:
                continue
            size = max((float(span.get("size") or 0) for span in spans), default=0.0)
            y0 = min((float(span.get("bbox", [0, 0, 0, 0])[1]) for span in spans), default=0.0)
            if y0 <= float(page.rect.height) * 0.55:
                candidates.append({"text": text[:300], "size": round(size, 1), "y0": round(y0, 1)})
        candidates.sort(key=lambda item: (-item["size"], item["y0"]))
        best = candidates[0]["text"] if candidates else ""
        meaningful_metadata = metadata_title if len(metadata_title) >= 8 and metadata_title.casefold() not in {"untitled", "unknown"} else ""
        title = meaningful_metadata or best
        return {"title": title, "metadata_title": metadata_title, "largest_block": best, "candidates": candidates[:5]}
    except Exception as exc:
        return {"title": metadata_title, "metadata_title": metadata_title, "error": str(exc)}


def safe_filename(value: str, limit: int = 48) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "-", value).strip("-")
    return (cleaned or "item")[:limit]


def extract_embedded_images(document, outdir: Path) -> list[dict]:
    outdir.mkdir(parents=True, exist_ok=True)
    records = []
    seen = set()
    for page_index, page in enumerate(document, 1):
        for image_index, info in enumerate(page.get_images(full=True), 1):
            xref = int(info[0])
            width, height = int(info[2] or 0), int(info[3] or 0)
            if width < 90 or height < 70 or xref in seen:
                continue
            try:
                rects = [list(rect) for rect in page.get_image_rects(xref)]
            except Exception:
                rects = []
            if not rects:
                continue
            largest = max(rects, key=lambda rect: (rect[2] - rect[0]) * (rect[3] - rect[1]))
            if (largest[2] - largest[0]) * (largest[3] - largest[1]) < 2500:
                continue
            try:
                extracted = document.extract_image(xref)
                extension = str(extracted.get("ext") or "png").casefold()
                suffix = extension if extension in {"png", "jpg", "jpeg", "webp", "bmp"} else "png"
                target = outdir / f"p{page_index:03d}-img{image_index:02d}.{suffix}"
                if extension in {"png", "jpg", "jpeg", "webp", "bmp"}:
                    target.write_bytes(extracted["image"])
                else:
                    pixmap = pdf_module().Pixmap(document, xref)
                    pixmap.save(str(target))
                seen.add(xref)
                records.append({
                    "page": page_index,
                    "xref": xref,
                    "path": str(target),
                    "width_px": width,
                    "height_px": height,
                    "rect": [round(value, 2) for value in largest],
                })
            except Exception as exc:
                records.append({"page": page_index, "xref": xref, "error": str(exc)})
    return records


def pdf_module():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        import fitz
        return fitz


def find_captions(document) -> list[dict]:
    captions = []
    for page_index, page in enumerate(document, 1):
        blocks = page.get_text("blocks", sort=True)
        for block_index, block in enumerate(blocks):
            if len(block) < 5 or int(block[6] if len(block) > 6 else 0) != 0:
                continue
            raw = str(block[4] or "")
            lines = [re.sub(r"\s+", " ", line).strip() for line in raw.splitlines() if line.strip()]
            if not lines:
                continue
            match = CAPTION_RE.match(lines[0])
            if not match:
                continue
            after_label = lines[0][match.end(1):]
            stripped_after = after_label.lstrip()
            # "Figure 1 shows ..." / "图 1 给出了 ..." in body text is a
            # reference, not a caption.
            if stripped_after:
                if stripped_after[:1].islower() and not re.match(r"^\s*[.:：、\-]", after_label):
                    continue
                if re.match(
                    r"^(?:shows?|lists?|presents?|reports?|illustrates?|depicts?|compares?|summarizes?|provides?|"
                    r"给出|显示|表明|列出|展示|描述|说明|是|为|可|将|在|与|和|及)",
                    stripped_after,
                    re.IGNORECASE,
                ) and not re.match(r"^\s*[.:：、\-]", after_label):
                    continue
            label = re.sub(r"\s+", " ", match.group(1)).strip()
            caption = " ".join([match.group(2)] + lines[1:]).strip()
            if len(caption) < 45 and block_index + 1 < len(blocks):
                following = re.sub(r"\s+", " ", str(blocks[block_index + 1][4] or "")).strip()
                if following and not CAPTION_RE.match(following) and len(following) < 500:
                    caption = (caption + " " + following).strip()
            bbox = [round(float(value), 2) for value in block[:4]]
            kind = "table" if label.casefold().startswith(("table", "表")) else "figure"
            captions.append({
                "page": page_index, "label": label, "caption": caption[:600],
                "kind": kind, "bbox": bbox, "y0": bbox[1], "y1": bbox[3],
            })
    return captions


def crop_figure_region(document, page_number: int, caption: dict, target: Path, image_records: list[dict]) -> dict | None:
    page = document[page_number - 1]
    width, height = float(page.rect.width), float(page.rect.height)
    caption_top = float(caption["y0"])
    band_top = max(0.02 * height, caption_top - 0.72 * height)
    x_values, y_values = [], []
    # Embedded picture rectangles above the caption.
    for record in image_records:
        if int(record.get("page", 0)) != page_number or "rect" not in record:
            continue
        x0, y0, x1, y1 = record["rect"]
        if y1 <= caption_top + 10 and y1 >= band_top:
            x_values.extend([x0, x1])
            y_values.extend([y0, y1])
    # Vector drawings above the caption (charts, diagrams, axes, rules).
    try:
        drawings = page.get_drawings()
        for drawing in drawings:
            rect = drawing.get("rect")
            if rect is None:
                continue
            x0, y0, x1, y1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
            if y1 <= caption_top + 6 and y0 >= band_top and (x1 - x0) * (y1 - y0) > 80:
                x_values.extend([x0, x1])
                y_values.extend([y0, y1])
    except Exception:
        pass
    if x_values and y_values:
        x0, x1 = max(0.0, min(x_values) - 5), min(width, max(x_values) + 5)
        y0, y1 = max(0.0, min(y_values) - 5), min(caption_top - 2, max(y_values) + 5)
    else:
        x0, x1 = 0.06 * width, 0.94 * width
        y0, y1 = max(0.04 * height, caption_top - 0.46 * height), max(0.08 * height, caption_top - 3)
    if x1 - x0 < 60 or y1 - y0 < 50:
        return None
    if (x1 - x0) * (y1 - y0) < 0.035 * width * height:
        return None
    rect = pdf_module().Rect(x0, y0, x1, y1) & page.rect
    if rect.is_empty or rect.is_infinite:
        return None
    target.parent.mkdir(parents=True, exist_ok=True)
    page.get_pixmap(dpi=220, clip=rect, alpha=False).save(str(target))
    return {
        "path": str(target),
        "bbox_pdf_points": [round(rect.x0, 2), round(rect.y0, 2), round(rect.x1, 2), round(rect.y1, 2)],
        "method": "page-crop-vector-and-image-union",
    }


def extract_tables(document) -> list[dict]:
    records = []
    for page_index, page in enumerate(document, 1):
        if not hasattr(page, "find_tables"):
            continue
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                finder = page.find_tables()
            tables = list(getattr(finder, "tables", []) or [])
        except Exception:
            continue
        for table in tables:
            try:
                data = table.extract()
            except Exception:
                continue
            if not data:
                continue
            rows = []
            for row in data:
                cleaned = [re.sub(r"\s+", " ", str(value or "")).strip() for value in row]
                if any(cleaned):
                    rows.append(cleaned)
            if not rows:
                continue
            columns = max(len(row) for row in rows)
            if columns < 2 or columns > 9 or len(rows) < 2 or len(rows) > 24:
                continue
            rows = [row + [""] * (columns - len(row)) for row in rows]
            nonempty = sum(1 for row in rows for value in row if value)
            if nonempty < max(4, int(len(rows) * columns * 0.35)):
                continue
            bbox = [round(float(value), 2) for value in table.bbox]
            records.append({
                "page": page_index, "data": rows, "rows": len(rows), "columns": columns,
                "bbox_pdf_points": bbox, "bbox": bbox,
            })
    return records


def extract_pdf_materials(document, pdf: Path, outdir: Path, captions: list[dict], image_records: list[dict], tables: list[dict], title: dict) -> dict:
    assert outdir is not None
    material_dir = outdir / "assets"
    figures = []
    for index, caption in enumerate(captions, 1):
        if caption["kind"] != "figure":
            continue
        target = material_dir / f"figure-{index:02d}-p{caption['page']:03d}.png"
        crop = crop_figure_region(document, caption["page"], caption, target, image_records)
        # Prefer a large embedded image when page-crop is unavailable.
        if crop is None:
            candidates = [record for record in image_records if int(record.get("page", 0)) == caption["page"] and int(record.get("width_px", 0)) >= 120]
            candidates.sort(key=lambda record: (record.get("width_px", 0) * record.get("height_px", 0)), reverse=True)
            if candidates:
                crop = {"path": candidates[0]["path"], "method": "embedded-image-largest-on-page", "bbox_pdf_points": candidates[0].get("rect")}
        if crop is None:
            continue
        figures.append({
            **crop,
            "page": caption["page"],
            "label": caption["label"],
            "caption": caption["caption"],
            "source_locator": f"{pdf.name} p.{caption['page']}, {caption['label']}",
            "ordered_index": index,
        })
    # Tables: ensure each table has rows/columns in the normalized shape used by the builder.
    for table in tables:
        table.setdefault("rows", len(table["data"]))
        table.setdefault("columns", len(table["data"][0]) if table["data"] else 0)
        table["source_locator"] = f"{pdf.name} p.{table['page']}, table {table.get('label') or ''}".strip(" ,")
    # If no figure captions were found, still expose large page images as unattributed candidates.
    unattributed = [record for record in image_records if int(record.get("width_px", 0)) * int(record.get("height_px", 0)) >= 180000]
    return {
        "title": title,
        "figures": figures,
        "tables": tables,
        "embedded_images": image_records,
        "unattributed_large_images": unattributed,
        "captions": captions,
    }


def render_document(document, pages: list[int], outdir: Path, dpi: int) -> list[str]:
    outdir.mkdir(parents=True, exist_ok=True)
    outputs = []
    for number in pages:
        page = document[number - 1]
        target = outdir / f"page-{number:03d}.png"
        page.get_pixmap(dpi=dpi, alpha=False).save(str(target))
        outputs.append(str(target))
    return outputs


def command_render(args):
    pdf_module = import_pdf()
    pdf = Path(args.pdf).resolve()
    document = pdf_module.open(str(pdf))
    pages = parse_pages(args.pages, len(document)) if args.pages else list(range(1, len(document) + 1))
    outputs = render_document(document, pages, Path(args.outdir).resolve(), args.dpi)
    document.close()
    print(json.dumps({"pdf": str(pdf), "dpi": args.dpi, "pages": pages, "outputs": outputs}, ensure_ascii=False))


def command_crop(args):
    pdf_module = import_pdf()
    pdf = Path(args.pdf).resolve()
    document = pdf_module.open(str(pdf))
    if args.page < 1 or args.page > len(document):
        raise ValueError(f"Page {args.page} outside 1..{len(document)}")
    page = document[args.page - 1]
    rect = pdf_module.Rect(*args.rect)
    if rect.is_empty or rect.is_infinite:
        raise ValueError("Crop rectangle is empty or infinite")
    if not pdf_module.Rect(page.rect).contains(rect):
        raise ValueError(f"Crop rectangle {rect} is outside page bounds {page.rect}")
    target = Path(args.out).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    page.get_pixmap(dpi=args.dpi, clip=rect, alpha=False).save(str(target))
    record = {
        "source_pdf": str(pdf),
        "source_sha256": sha256_file(pdf),
        "page": args.page,
        "rect_pdf_points": list(args.rect),
        "dpi": args.dpi,
        "output": str(target),
        "output_sha256": sha256_file(target),
        "note": "This is a crop of the actual source PDF page; retain its figure/table locator in deck_plan.json.",
    }
    dump_json(str(target) + ".json", record)
    document.close()
    print(json.dumps(record, ensure_ascii=False))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    item = sub.add_parser("extract", help="Extract text with explicit PDF page markers")
    item.add_argument("--pdf", required=True)
    item.add_argument("--outdir", required=True)
    item.add_argument("--render", action="store_true", help="Also render every source page")
    item.add_argument("--dpi", type=int, default=160)
    item.add_argument("--ocr-note", action="store_true", help="Suppress only the warning; OCR is never claimed automatically")
    item.set_defaults(func=command_extract)
    item = sub.add_parser("render", help="Render selected source PDF pages")
    item.add_argument("--pdf", required=True)
    item.add_argument("--outdir", required=True)
    item.add_argument("--pages", help="1-based ranges such as 1,3-5; default all")
    item.add_argument("--dpi", type=int, default=180)
    item.set_defaults(func=command_render)
    item = sub.add_parser("crop", help="Crop an actual figure/table region using PDF-point coordinates")
    item.add_argument("--pdf", required=True)
    item.add_argument("--page", type=int, required=True)
    item.add_argument("--rect", type=float, nargs=4, required=True, metavar=("X0", "Y0", "X1", "Y1"))
    item.add_argument("--out", required=True)
    item.add_argument("--dpi", type=int, default=220)
    item.set_defaults(func=command_crop)
    args = parser.parse_args()
    try:
        args.func(args)
    except Exception as exc:
        print(json.dumps({"status": "error", "error_type": type(exc).__name__, "message": str(exc)}, ensure_ascii=False))
        raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
