#!/usr/bin/env python3
"""Extract page-addressable text and render/crop actual PDF source material."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
from datetime import datetime, timezone
from pathlib import Path


def import_pdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        try:
            import fitz
            return fitz
        except ImportError as exc:
            raise RuntimeError("PyMuPDF is required. Install the documented requirements or use the provided PDF tools.") from exc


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
    if info["pages_without_text"] and not args.ocr_note:
        info["warning"] = "Some pages have no extractable text. Use the provided OCR tool on those actual page images and record OCR uncertainty; do not invent text."
    dump_json(outdir / "manifest.json", info)
    if args.render:
        render_document(document, list(range(1, len(document) + 1)), outdir / "pages", args.dpi)
    document.close()
    print(json.dumps({"pdf": str(pdf), "pages": len(pages), "pages_without_text": info["pages_without_text"], "outdir": str(outdir)}, ensure_ascii=False))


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
