#!/usr/bin/env python3
"""Evidence-linked, template-native academic PPTX adaptation.

The scientific content is always supplied by the calling agent in deck_plan.json.
This tool handles deterministic OOXML/PPTX operations and audit records only.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import math
import os
import platform
import re
import sys
import time
import unicodedata
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET

EMU_PER_INCH = 914400
EMU_PER_POINT = 12700
TOOL_VERSION = "2.0.0"


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_json(data) -> str:
    payload = json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def load_json(path: str | Path):
    with open(path, "r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def dump_json(path: str | Path, data) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def norm_text(value) -> str:
    text = "" if value is None else str(value)
    return re.sub(r"\s+", " ", text).strip()


def compact_text(value) -> str:
    return re.sub(r"\s+", "", "" if value is None else str(value)).casefold()


def inches(value) -> float:
    return round(int(value) / EMU_PER_INCH, 4)


def rect_json(shape) -> dict:
    return {
        "x": inches(shape.left),
        "y": inches(shape.top),
        "w": inches(shape.width),
        "h": inches(shape.height),
    }


def require_pptx():
    try:
        import pptx
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
        from pptx.oxml.xmlchemy import OxmlElement
        from pptx.util import Pt
    except ImportError as exc:
        raise RuntimeError(
            "python-pptx is required. Install the documented requirements before building."
        ) from exc
    return pptx, Presentation, MSO_SHAPE_TYPE, PP_PLACEHOLDER, OxmlElement, Pt


def case_id_from(case: dict) -> str:
    for key in ("case_id", "id", "challenge_case_id", "instance_id"):
        if case.get(key) is not None:
            return str(case[key])
    return "unknown-case"


def walk_files(root: Path) -> list[Path]:
    if root.is_file():
        return [root]
    if not root.exists():
        return []
    return sorted((p for p in root.rglob("*") if p.is_file()), key=lambda p: str(p).casefold())


def scalar_constraints(value, prefix="") -> dict:
    """Expose constraint-like scalar fields without assuming a fixed case schema."""
    found = {}
    tokens = ("slide", "page", "count", "minute", "time", "audience", "template", "language", "output")
    if isinstance(value, dict):
        for key, item in value.items():
            path = f"{prefix}.{key}" if prefix else str(key)
            if isinstance(item, (dict, list)):
                found.update(scalar_constraints(item, path))
            elif any(token in str(key).casefold() for token in tokens):
                found[path] = item
    elif isinstance(value, list):
        for index, item in enumerate(value):
            if isinstance(item, (dict, list)):
                found.update(scalar_constraints(item, f"{prefix}[{index}]"))
    return found


def command_inspect_case(args) -> None:
    case_path = Path(args.case).resolve()
    case = load_json(case_path)
    input_root = Path(args.input_dir).resolve() if args.input_dir else case_path.parent
    records = []
    for path in walk_files(input_root):
        stat = path.stat()
        records.append({
            "path": str(path),
            "relative_path": str(path.relative_to(input_root)) if path != input_root else path.name,
            "suffix": path.suffix.casefold(),
            "bytes": stat.st_size,
            "sha256": sha256_file(path),
        })
    result = {
        "case_id": case_id_from(case),
        "case_path": str(case_path),
        "case_sha256": sha256_file(case_path),
        "case_keys": sorted(case.keys()),
        "output_contract": case.get("output_contract"),
        "constraint_scalars": scalar_constraints(case),
        "input_root": str(input_root),
        "files": records,
        "inspected_at": utc_now(),
    }
    dump_json(args.out, result)
    print(json.dumps({
        "case_id": result["case_id"],
        "file_count": len(records),
        "output_contract_present": "output_contract" in case,
        "out": str(args.out),
    }, ensure_ascii=False))


def theme_audit(base: Path) -> list[dict]:
    themes = []
    with zipfile.ZipFile(base) as archive:
        for name in sorted(n for n in archive.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n)):
            root = ET.fromstring(archive.read(name))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            fonts = {}
            for group in ("majorFont", "minorFont"):
                node = root.find(f".//a:{group}", ns)
                if node is not None:
                    fonts[group] = {
                        child.tag.split("}")[-1]: child.attrib.get("typeface", "")
                        for child in list(node)
                        if child.tag.split("}")[-1] in {"latin", "ea", "cs"}
                    }
            colors = {}
            for child in root.findall(".//a:clrScheme/*", ns):
                color_node = next(iter(list(child)), None)
                if color_node is not None:
                    colors[child.tag.split("}")[-1]] = (
                        color_node.attrib.get("val") or color_node.attrib.get("lastClr") or ""
                    )
            themes.append({"part": name, "fonts": fonts, "colors": colors})
    return themes


def placeholder_record(shape) -> dict:
    return {
        "name": shape.name,
        "index": int(shape.placeholder_format.idx),
        "type": str(shape.placeholder_format.type),
        "rect": rect_json(shape),
    }


def inspect_presentation(base: Path) -> dict:
    _, Presentation, _, _, _, _ = require_pptx()
    prs = Presentation(str(base))
    masters = []
    layouts = []
    for master_index, master in enumerate(prs.slide_masters):
        master_part = str(master.part.partname)
        masters.append({"index": master_index, "partname": master_part, "layout_count": len(master.slide_layouts)})
        for layout_index, layout in enumerate(master.slide_layouts):
            layouts.append({
                "master_index": master_index,
                "master_partname": master_part,
                "layout_index": layout_index,
                "name": layout.name,
                "partname": str(layout.part.partname),
                "placeholders": [placeholder_record(ph) for ph in layout.placeholders],
            })
    slides = []
    for number, slide in enumerate(prs.slides, 1):
        title = slide.shapes.title.text if slide.shapes.title is not None else ""
        slides.append({
            "number": number,
            "title": title,
            "layout": slide.slide_layout.name,
            "layout_partname": str(slide.slide_layout.part.partname),
            "master_partname": str(slide.slide_layout.slide_master.part.partname),
            "shape_count": len(slide.shapes),
        })
    return {
        "path": str(base),
        "sha256": sha256_file(base),
        "slide_width_in": inches(prs.slide_width),
        "slide_height_in": inches(prs.slide_height),
        "masters": masters,
        "layouts": layouts,
        "existing_slides": slides,
        "themes": theme_audit(base),
    }


def command_inspect_template(args) -> None:
    result = inspect_presentation(Path(args.base).resolve())
    result["inspected_at"] = utc_now()
    dump_json(args.out, result)
    print(json.dumps({
        "base": result["path"],
        "masters": len(result["masters"]),
        "layouts": len(result["layouts"]),
        "existing_slides": len(result["existing_slides"]),
        "out": str(args.out),
    }, ensure_ascii=False))


def chart_record(chart) -> dict:
    """Read native chart categories and series values without inventing data."""
    record = {"chart_type": "", "title": "", "categories": [], "series": []}
    try:
        record["chart_type"] = str(chart.chart_type).split(".")[-1].split(" ")[0]
    except Exception:
        pass
    try:
        if getattr(chart, "has_title", False) and chart.chart_title is not None:
            record["title"] = chart.chart_title.text_frame.text
    except Exception:
        pass
    try:
        categories = []
        for category in chart.plots[0].categories:
            label = getattr(category, "label", None)
            categories.append(label if label is not None else str(category))
        record["categories"] = categories
    except Exception as exc:
        record["category_error"] = str(exc)
    try:
        for series in chart.series:
            values = []
            for value in series.values:
                try:
                    values.append(float(value))
                except Exception:
                    values.append(value)
            record["series"].append({"name": str(series.name or ""), "values": values})
    except Exception as exc:
        record["series_error"] = str(exc)
    return record


def command_extract_pptx(args) -> None:
    _, Presentation, MSO_SHAPE_TYPE, _, _, _ = require_pptx()
    base = Path(args.base).resolve()
    outdir = Path(args.outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(base))
    records = []
    markdown = [f"# Extracted source deck — {base.name}", "", "<!-- Extraction from the actual input PPTX; not a replacement for reading the source paper. -->"]
    for number, slide in enumerate(prs.slides, 1):
        slide_record = {
            "number": number,
            "layout": slide.slide_layout.name,
            "layout_partname": str(slide.slide_layout.part.partname),
            "master_partname": str(slide.slide_layout.slide_master.part.partname),
            "shapes": [],
            "notes": "",
        }
        markdown.extend(["", f"## SOURCE SLIDE {number}", "", f"Layout: `{slide.slide_layout.name}`"])
        for shape_index, shape in enumerate(slide.shapes, 1):
            item = {"index": shape_index, "name": shape.name, "shape_type": str(shape.shape_type), "rect": rect_json(shape)}
            if shape.is_placeholder:
                item["placeholder"] = placeholder_record(shape)
            if getattr(shape, "has_text_frame", False):
                item["text"] = shape.text
                item["paragraphs"] = [{"text": p.text, "level": int(p.level)} for p in shape.text_frame.paragraphs]
                if shape.text.strip():
                    markdown.extend(["", f"### Text — {shape.name}", "", shape.text])
            if getattr(shape, "has_table", False):
                data = [[cell.text for cell in row.cells] for row in shape.table.rows]
                item["table"] = data
                markdown.extend(["", f"### Table — {shape.name}", "", json.dumps(data, ensure_ascii=False)])
            if getattr(shape, "has_chart", False):
                try:
                    record = chart_record(shape.chart)
                    item["chart"] = record
                    markdown.extend(["", f"### Chart — {shape.name}", "", json.dumps(record, ensure_ascii=False, indent=2)])
                except Exception as exc:
                    item["chart_error"] = str(exc)
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    extension = shape.image.ext
                    image_path = outdir / "assets" / f"slide-{number:02d}-shape-{shape_index:02d}.{extension}"
                    image_path.parent.mkdir(parents=True, exist_ok=True)
                    image_path.write_bytes(shape.image.blob)
                    item["picture"] = {"path": str(image_path), "sha256": sha256_file(image_path), "crop": [float(shape.crop_left), float(shape.crop_top), float(shape.crop_right), float(shape.crop_bottom)]}
                    markdown.extend(["", f"### Picture — {shape.name}", "", f"Extracted: `{image_path}`"])
                except Exception as exc:
                    item["picture_error"] = str(exc)
            slide_record["shapes"].append(item)
        if slide.has_notes_slide:
            slide_record["notes"] = slide.notes_slide.notes_text_frame.text
            if slide_record["notes"].strip():
                markdown.extend(["", "### Existing notes", "", slide_record["notes"]])
        records.append(slide_record)
    dump_json(outdir / "slides.json", {"source": {"path": str(base), "sha256": sha256_file(base)}, "slides": records})
    (outdir / "slides.md").write_text("\n".join(markdown) + "\n", encoding="utf-8", newline="\n")
    print(json.dumps({"base": str(base), "slides": len(records), "outdir": str(outdir)}, ensure_ascii=False))


def source_records(input_root: Path, base: Path) -> list[dict]:
    records = []
    excluded = {base.resolve()}
    for path in walk_files(input_root):
        if path.resolve() in excluded or path.name in {"case.json", "task.md"}:
            continue
        if path.suffix.casefold() not in {".pdf", ".docx", ".txt", ".md", ".csv", ".tsv", ".json", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg", ".pptx"}:
            continue
        records.append({
            "id": f"source-{len(records) + 1:02d}",
            "path": str(path.resolve()),
            "sha256": sha256_file(path),
        })
    return records


def command_init_plan(args) -> None:
    out = Path(args.out)
    if out.exists() and not args.force:
        raise FileExistsError(f"Refusing to overwrite existing plan without --force: {out}")
    case_path = Path(args.case).resolve()
    case = load_json(case_path)
    base = Path(args.base).resolve()
    slides = []
    for index in range(args.slides):
        slides.append({
            "id": f"S{index + 1:02d}",
            "kind": "title" if index == 0 else "content",
            "layout": None,
            "title": "",
            "subtitle": "",
            "claim": "",
            "body": [],
            "images": [],
            "tables": [],
            "notes": "",
            "sources": [],
            "uncertainties": [],
        })
    plan = {
        "schema_version": "1.0",
        "case_id": case_id_from(case),
        "base_deck": str(base),
        "replace_slides": True,
        "expected_slide_count": args.slides,
        "defaults": {
            "body_font_size": 20,
            "min_body_font_size": 16,
            "table_font_size": 14,
            "caption_font_size": 11,
            "footer_font_size": 9,
            "font_family": None
        },
        "sources": source_records(case_path.parent, base),
        "slides": slides,
    }
    dump_json(out, plan)
    print(json.dumps({"out": str(out), "slides": args.slides, "next": "Read all actual sources and replace every empty scaffold field with evidence-linked content."}, ensure_ascii=False))


def remove_all_slides(prs) -> int:
    slide_ids = list(prs.slides._sldIdLst)
    for slide_id in slide_ids:
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        prs.slides._sldIdLst.remove(slide_id)
    return len(slide_ids)


def all_layouts(prs) -> list:
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def layout_choice(prs, spec: dict):
    layouts = all_layouts(prs)
    requested_part = spec.get("layout_partname")
    if requested_part:
        matches = [layout for layout in layouts if str(layout.part.partname) == str(requested_part)]
        if len(matches) != 1:
            raise ValueError(f"layout_partname {requested_part!r} is missing or ambiguous")
        return matches[0], "explicit-partname"
    if spec.get("master_index") is not None:
        master_index = int(spec["master_index"])
        if master_index < 0 or master_index >= len(prs.slide_masters):
            raise IndexError(f"master_index {master_index} outside available masters")
        layouts = list(prs.slide_masters[master_index].slide_layouts)
    requested = spec.get("layout") if spec.get("layout") is not None else spec.get("layout_index")
    if requested is not None:
        if isinstance(requested, int) or (isinstance(requested, str) and requested.isdigit()):
            index = int(requested)
            if index < 0 or index >= len(layouts):
                raise IndexError(f"Layout index {index} outside 0..{len(layouts) - 1}")
            return layouts[index], "explicit-index"
        needle = str(requested).strip().casefold()
        exact = [layout for layout in layouts if layout.name.casefold() == needle]
        if len(exact) == 1:
            return exact[0], "explicit-name"
        partial = [layout for layout in layouts if needle and needle in layout.name.casefold()]
        if len(partial) == 1:
            return partial[0], "unique-partial-name"
        raise ValueError(f"Layout {requested!r} is missing or ambiguous. Available: {[x.name for x in layouts]}")

    kind = str(spec.get("kind", "content")).casefold()
    has_images = bool(spec.get("images"))
    has_body = bool(spec.get("body") or spec.get("claim"))
    best = None
    best_score = -10**9
    for layout in layouts:
        name = layout.name.casefold()
        types = [str(ph.placeholder_format.type) for ph in layout.placeholders]
        score = 0
        if kind == "title":
            # The title slide must be a real cover layout. Do not reward content
            # layouts merely because our subtitle/body is stored as text boxes.
            if "title slide" in name:
                score += 32
            elif name.strip() in {"title", "title only", "封面", "标题页"}:
                score += 18
            elif "title" in name:
                score += 6
            if any("SUBTITLE" in item for item in types):
                score += 8
            if any("CENTER_TITLE" in item for item in types):
                score += 6
            if "content" in name:
                score -= 8
            if "blank" in name:
                score -= 6
            if score > best_score:
                best, best_score = layout, score
            continue
        if kind == "section":
            score += 10 if "section" in name else 0
        if has_body:
            score += 5 if any(any(t in item for t in ("BODY", "OBJECT", "TEXT")) for item in types) else -5
            score += 3 if "content" in name else 0
        if has_images:
            # "Picture with Caption" puts the title at the bottom; avoid it for
            # academic slides where a title must stay on top. Prefer two-column
            # or a normal content placeholder with an image region.
            if "picture with caption" in name:
                score -= 12
            if any("PICTURE" in item for item in types) and not has_body:
                score += 4
            if "picture" in name and not has_body and "with caption" not in name:
                score += 2
            if "two content" in name and has_body:
                score += 8
            if "title and content" in name and has_body:
                score += 4
            if "with caption" in name and has_body:
                score -= 8
        if not has_body and not has_images and kind not in {"title", "section"}:
            score += 3 if "blank" in name else 0
        if "blank" in name and (has_body or has_images) and kind not in {"title", "section"}:
            score -= 4
        if score > best_score:
            best, best_score = layout, score
    if best is None:
        raise ValueError("The base presentation exposes no slide layouts.")
    return best, "scored-fallback"


def find_placeholder(slide, names: set[str], excluded=None):
    excluded = excluded or set()
    candidates = []
    for shape in slide.placeholders:
        if shape.shape_id in excluded:
            continue
        ph_type = str(shape.placeholder_format.type)
        if any(name in ph_type for name in names):
            candidates.append(shape)
    candidates.sort(key=lambda shape: (shape.top, shape.left, shape.placeholder_format.idx))
    return candidates


def set_bullet(paragraph, enabled: bool) -> None:
    _, _, _, _, OxmlElement, _ = require_pptx()
    ppr = paragraph._p.get_or_add_pPr()
    for child in list(ppr):
        if child.tag.split("}")[-1] in {"buNone", "buChar", "buAutoNum"}:
            ppr.remove(child)
    if enabled:
        bullet = OxmlElement("a:buChar")
        bullet.set("char", "•")
        ppr.append(bullet)
    else:
        ppr.append(OxmlElement("a:buNone"))


def style_run(run, size=None, family=None, bold=None, italic=None, Pt=None) -> None:
    if size is not None:
        run.font.size = Pt(float(size))
    if family:
        run.font.name = str(family)
    if bold is not None:
        run.font.bold = bool(bold)
    if italic is not None:
        run.font.italic = bool(italic)


def normalized_body_items(spec: dict) -> list[dict]:
    items = []
    if norm_text(spec.get("claim")):
        items.append({"text": spec["claim"], "level": 0, "bullet": False, "bold": True})
    for item in spec.get("body") or []:
        if isinstance(item, str):
            items.append({"text": item, "level": 0, "bullet": True})
        elif isinstance(item, dict):
            merged = {"level": 0, "bullet": True, **item}
            items.append(merged)
        else:
            raise TypeError(f"Unsupported body item type: {type(item).__name__}")
    return items


def fit_title_size(text: str, box_w, box_h, preferred: float = 40.0, minimum: float = 20.0) -> float:
    """Choose the largest readable title size that is estimated to fit its box.

    Uses the same conservative weighted-length rule as overflow_warning so the
    builder's choice and the audit agree.
    """
    value = norm_text(text)
    if not value:
        return preferred
    ems = weighted_length(value)
    usable_w = max(72.0, float(box_w) / 12700.0)
    usable_h = max(28.0, float(box_h) / 12700.0)
    for size in range(int(preferred), int(minimum) - 1, -1):
        lines = max(1, math.ceil(ems / max(1.0, usable_w / size)))
        if lines <= 3 and lines * size * 1.18 <= usable_h * 1.08:
            return float(size)
    return float(minimum)


def fill_title(slide, spec: dict, defaults: dict, Pt, slide_w, slide_h, fallbacks: list[str]):
    title = norm_text(spec.get("title"))
    shape = slide.shapes.title
    if shape is None:
        shape = slide.shapes.add_textbox(int(slide_w * .06), int(slide_h * .035), int(slide_w * .88), int(slide_h * .12))
        fallbacks.append("missing-title-placeholder:added-textbox")
    shape.text = title
    shape.name = f"AGENT_TITLE_{spec['id']}"
    title_size = spec.get("title_font_size", defaults.get("title_font_size"))
    family = spec.get("font_family", defaults.get("font_family"))
    if title_size is None:
        frame = shape.text_frame
        fitted = fit_title_size(
            title,
            shape.width - frame.margin_left - frame.margin_right,
            shape.height - frame.margin_top - frame.margin_bottom,
        )
        # Only override the template's inherited title size when the inherited
        # size would clearly overflow the placeholder box.
        if fitted < 36.0:
            title_size = fitted
    if title_size is not None or family:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                style_run(run, title_size, family, Pt=Pt)
    shape.text_frame.word_wrap = True
    return shape


def fill_subtitle(slide, spec: dict, defaults: dict, Pt, fallbacks: list[str]):
    if not norm_text(spec.get("subtitle")):
        return None
    candidates = find_placeholder(slide, {"SUBTITLE"})
    if not candidates:
        slide_w = slide.part.package.presentation_part.presentation.slide_width
        slide_h = slide.part.package.presentation_part.presentation.slide_height
        shape = slide.shapes.add_textbox(int(slide_w * .08), int(slide_h * .16), int(slide_w * .84), int(slide_h * .08))
        fallbacks.append("missing-subtitle-placeholder:added-textbox")
    else:
        shape = candidates[0]
    shape.text = str(spec["subtitle"])
    shape.name = f"AGENT_SUBTITLE_{spec['id']}"
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            style_run(run, spec.get("subtitle_font_size"), defaults.get("font_family"), Pt=Pt)
    return shape


def normalized_rect(value, slide_w, slide_h):
    if value is None:
        return None
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        raise ValueError("A rect must be [x, y, w, h] in slide-relative fractions.")
    x, y, w, h = (float(v) for v in value)
    if min(x, y, w, h) < 0 or w == 0 or h == 0 or x + w > 1.001 or y + h > 1.001:
        raise ValueError(f"Relative rect outside slide bounds: {value}")
    return (int(x * slide_w), int(y * slide_h), int(w * slide_w), int(h * slide_h))


def shape_rect(shape):
    return int(shape.left), int(shape.top), int(shape.width), int(shape.height)


def default_content_rect(slide, title_shape, slide_w, slide_h):
    candidates = find_placeholder(slide, {"BODY", "OBJECT", "TEXT", "PICTURE"})
    if candidates:
        largest = max(candidates, key=lambda shape: shape.width * shape.height)
        return shape_rect(largest)
    top = int(title_shape.top + title_shape.height + slide_h * .025) if title_shape is not None else int(slide_h * .16)
    bottom = int(slide_h * .91)
    return int(slide_w * .06), top, int(slide_w * .88), max(int(slide_h * .12), bottom - top)


def split_rect(rect, direction="horizontal", fraction=.48, gap_in=.18):
    x, y, w, h = rect
    gap = int(gap_in * EMU_PER_INCH)
    if direction == "horizontal":
        first_w = int((w - gap) * fraction)
        return (x, y, first_w, h), (x + first_w + gap, y, w - first_w - gap, h)
    first_h = int((h - gap) * fraction)
    return (x, y, w, first_h), (x, y + first_h + gap, w, h - first_h - gap)


def fill_body(slide, spec, shape, rect, defaults, Pt, fallbacks):
    items = normalized_body_items(spec)
    if not items:
        return None
    if shape is None:
        x, y, w, h = rect
        shape = slide.shapes.add_textbox(x, y, w, h)
        fallbacks.append("missing-body-placeholder:added-textbox")
    shape.name = f"AGENT_BODY_{spec['id']}"
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    family = defaults.get("font_family")
    default_size = float(spec.get("body_font_size", defaults.get("body_font_size", 20)))
    min_size = max(16.0, float(spec.get("min_body_font_size", defaults.get("min_body_font_size", 16))))
    for index, item in enumerate(items):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = str(item.get("text", ""))
        paragraph.level = max(0, int(item.get("level", 0)))
        set_bullet(paragraph, bool(item.get("bullet", True)))
        size = float(item.get("font_size", default_size))
        if size < min_size:
            raise ValueError(f"{spec['id']} body font {size} pt is below declared minimum {min_size} pt; split or condense the slide.")
        for run in paragraph.runs:
            style_run(run, size, family, item.get("bold"), item.get("italic"), Pt)
        if item.get("space_after") is not None:
            paragraph.space_after = Pt(float(item["space_after"]))
    return shape


def grid_cells(rect, count: int, gap_in=.16):
    x, y, w, h = rect
    gap = int(gap_in * EMU_PER_INCH)
    if count == 1:
        return [rect]
    if count == 2:
        return list(split_rect(rect, "horizontal", .5, gap_in))
    cols = 2
    rows = math.ceil(count / cols)
    cell_w = int((w - gap * (cols - 1)) / cols)
    cell_h = int((h - gap * (rows - 1)) / rows)
    cells = []
    for index in range(count):
        row, col = divmod(index, cols)
        cells.append((x + col * (cell_w + gap), y + row * (cell_h + gap), cell_w, cell_h))
    return cells


def add_caption(slide, text, rect, font_size, family, Pt, name):
    if not norm_text(text):
        return None
    x, y, w, h = rect
    shape = slide.shapes.add_textbox(x, y, w, h)
    shape.name = name
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = 0
    frame.margin_top = frame.margin_bottom = 0
    paragraph = frame.paragraphs[0]
    paragraph.text = str(text)
    for run in paragraph.runs:
        style_run(run, font_size, family, Pt=Pt)
    return shape


def derive_raster(image_path: Path, spec: dict, target_ar: float | None, out_path: Path) -> Path:
    try:
        from PIL import Image, ImageOps
    except ImportError as exc:
        raise RuntimeError("Pillow is required for crop/cover image operations.") from exc
    with Image.open(image_path) as image:
        image = ImageOps.exif_transpose(image)
        crop = spec.get("crop")
        if crop is not None:
            if len(crop) != 4:
                raise ValueError("crop must be [left, top, right, bottom] as fractions to remove")
            left, top, right, bottom = (float(v) for v in crop)
            if min(left, top, right, bottom) < 0 or left + right >= 1 or top + bottom >= 1:
                raise ValueError(f"Invalid crop fractions: {crop}")
            box = (int(image.width * left), int(image.height * top), int(image.width * (1 - right)), int(image.height * (1 - bottom)))
            image = image.crop(box)
        if spec.get("fit") == "cover":
            if not target_ar or target_ar <= 0:
                raise ValueError("cover fit requires a nonzero target container")
            if image.width / image.height > target_ar:
                width = max(1, int(image.height * target_ar))
                left = (image.width - width) // 2
                image = image.crop((left, 0, left + width, image.height))
            else:
                height = max(1, int(image.width / target_ar))
                top = (image.height - height) // 2
                image = image.crop((0, top, image.width, top + height))
        out_path.parent.mkdir(parents=True, exist_ok=True)
        if image.mode not in {"RGB", "RGBA"}:
            image = image.convert("RGB")
        image.save(out_path, format="PNG")
    return out_path


def add_picture_contain(slide, image_path: Path, rect):
    x, y, w, h = rect
    picture = slide.shapes.add_picture(str(image_path), x, y)
    original_w, original_h = int(picture.width), int(picture.height)
    if original_w <= 0 or original_h <= 0:
        raise ValueError(f"Image has invalid dimensions: {image_path}")
    scale = min(w / original_w, h / original_h)
    picture.width = max(1, int(original_w * scale))
    picture.height = max(1, int(original_h * scale))
    picture.left = int(x + (w - picture.width) / 2)
    picture.top = int(y + (h - picture.height) / 2)
    return picture


def add_images(slide, spec, rect, defaults, Pt, output_dir, audit):
    images = spec.get("images") or []
    if not images:
        return
    slide_w, slide_h = slide.part.package.presentation_part.presentation.slide_width, slide.part.package.presentation_part.presentation.slide_height
    caption_h = int(float(defaults.get("caption_height_in", .48)) * EMU_PER_INCH)
    gap = int(.06 * EMU_PER_INCH)
    for index, (image_spec, cell) in enumerate(zip(images, grid_cells(rect, len(images))), 1):
        if not isinstance(image_spec, dict) or not image_spec.get("path"):
            raise ValueError(f"{spec['id']} image {index} requires a path")
        image_path = Path(image_spec["path"]).resolve()
        if not image_path.is_file():
            raise FileNotFoundError(f"{spec['id']} image not found: {image_path}")
        own_rect = normalized_rect(image_spec.get("rect"), slide_w, slide_h)
        if own_rect is not None:
            cell = own_rect
        x, y, w, h = cell
        caption = image_spec.get("caption", "")
        image_h = max(1, h - caption_h - gap) if caption else h
        fit = image_spec.get("fit", "contain")
        if fit not in {"contain", "cover"}:
            raise ValueError(f"Unsupported image fit {fit!r}; use contain or cover")
        used_path = image_path
        if image_spec.get("crop") is not None or fit == "cover":
            used_path = output_dir / "assets" / f"{spec['id']}_figure_{index:02d}.png"
            derive_raster(image_path, image_spec, w / image_h, used_path)
        picture = add_picture_contain(slide, used_path, (x, y, w, image_h))
        picture.name = f"AGENT_FIGURE_{spec['id']}_{index:02d}"
        add_caption(slide, caption, (x, y + image_h + gap, w, caption_h), float(image_spec.get("caption_font_size", defaults.get("caption_font_size", 11))), defaults.get("font_family"), Pt, f"AGENT_CAPTION_{spec['id']}_{index:02d}")
        audit.append({
            "path": str(image_path),
            "sha256": sha256_file(image_path),
            "derived_path": str(used_path) if used_path != image_path else None,
            "fit": fit,
            "crop": image_spec.get("crop"),
            "source_id": image_spec.get("source_id"),
            "locator": image_spec.get("locator"),
            "rect": {"x": inches(x), "y": inches(y), "w": inches(w), "h": inches(h)},
        })


def add_tables(slide, spec, rect, defaults, Pt, audit):
    tables = spec.get("tables") or []
    if not tables:
        return
    if len(tables) > 1 and any(not table.get("rect") for table in tables):
        raise ValueError(f"{spec['id']}: multiple tables require explicit relative rect values")
    slide_w = slide.part.package.presentation_part.presentation.slide_width
    slide_h = slide.part.package.presentation_part.presentation.slide_height
    cells = grid_cells(rect, len(tables))
    for index, (table_spec, cell_rect) in enumerate(zip(tables, cells), 1):
        data = table_spec.get("data")
        if not isinstance(data, list) or not data or not all(isinstance(row, list) for row in data):
            raise ValueError(f"{spec['id']} table {index} requires nonempty rectangular data")
        columns = len(data[0])
        if columns == 0 or any(len(row) != columns for row in data):
            raise ValueError(f"{spec['id']} table {index} is not rectangular")
        own_rect = normalized_rect(table_spec.get("rect"), slide_w, slide_h)
        x, y, w, h = own_rect or cell_rect
        shape = slide.shapes.add_table(len(data), columns, x, y, w, h)
        shape.name = f"AGENT_TABLE_{spec['id']}_{index:02d}"
        size = float(table_spec.get("font_size", defaults.get("table_font_size", 14)))
        minimum = float(defaults.get("min_table_font_size", 12))
        if size < minimum:
            raise ValueError(f"{spec['id']} table font {size} pt below minimum {minimum} pt")
        for row_index, row in enumerate(data):
            for col_index, value in enumerate(row):
                cell = shape.table.cell(row_index, col_index)
                cell.text = "" if value is None else str(value)
                cell.margin_left = cell.margin_right = int(.05 * EMU_PER_INCH)
                cell.margin_top = cell.margin_bottom = int(.03 * EMU_PER_INCH)
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        style_run(run, size, defaults.get("font_family"), bold=(row_index == 0), Pt=Pt)
        audit.append({"rows": len(data), "columns": columns, "source_id": table_spec.get("source_id"), "locator": table_spec.get("locator")})


def add_charts(slide, spec, rect, defaults, Pt, audit):
    """Add native editable charts from explicit categories and series values."""
    charts = spec.get("charts") or []
    if not charts:
        return
    if len(charts) > 1 and any(not chart.get("rect") for chart in charts):
        raise ValueError(f"{spec['id']}: multiple charts require explicit relative rect values")
    try:
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE
    except Exception as exc:
        raise RuntimeError("python-pptx chart support is unavailable") from exc
    chart_types = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
        "area": XL_CHART_TYPE.AREA,
        "scatter": XL_CHART_TYPE.XY_SCATTER,
    }
    slide_w = slide.part.package.presentation_part.presentation.slide_width
    slide_h = slide.part.package.presentation_part.presentation.slide_height
    for index, (chart_spec, cell_rect) in enumerate(zip(charts, grid_cells(rect, len(charts))), 1):
        categories = [str(item) for item in (chart_spec.get("categories") or [])]
        series = chart_spec.get("series") or []
        if not categories or not series:
            raise ValueError(f"{spec['id']} chart {index} requires categories and at least one series")
        data = CategoryChartData()
        data.categories = categories
        for series_index, item in enumerate(series, 1):
            values = item.get("values") or []
            if len(values) != len(categories):
                raise ValueError(f"{spec['id']} chart {index} series {item.get('name')!r} length does not match categories")
            data.add_series(str(item.get("name") or f"Series {series_index}"), [float(v) for v in values])
        own_rect = normalized_rect(chart_spec.get("rect"), slide_w, slide_h)
        x, y, w, h = own_rect or cell_rect
        chart_type_name = str(chart_spec.get("chart_type") or "column").casefold()
        if chart_type_name not in chart_types:
            raise ValueError(f"Unsupported chart_type {chart_type_name!r}; use {sorted(chart_types)}")
        graphic = slide.shapes.add_chart(chart_types[chart_type_name], x, y, w, h, data)
        graphic.name = f"AGENT_CHART_{spec['id']}_{index:02d}"
        chart = graphic.chart
        if norm_text(chart_spec.get("title")):
            chart.has_title = True
            chart.chart_title.text_frame.text = str(chart_spec["title"])
            for paragraph in chart.chart_title.text_frame.paragraphs:
                for run in paragraph.runs:
                    style_run(run, float(defaults.get("chart_title_font_size", 13)), defaults.get("font_family"), Pt=Pt)
        else:
            chart.has_title = False
        try:
            chart.has_legend = bool(chart_spec.get("legend", len(series) > 1))
            chart.legend.include_in_layout = False
        except Exception:
            pass
        audit.append({
            "chart_type": chart_type_name,
            "categories": categories,
            "series": [{"name": str(item.get("name") or ""), "values": list(item.get("values") or [])} for item in series],
            "source_id": chart_spec.get("source_id"),
            "locator": chart_spec.get("locator"),
        })


def _looks_like_prompt(text: str) -> bool:
    value = norm_text(text).casefold()
    return (not value) or any(token in value for token in ("click to", "单击此处", "点击此处", "添加日期", "添加页脚", "添加幻灯片编号"))


def template_chrome_text(layout, marker: str) -> str:
    """Read a non-prompt footer/date template string from the layout or its master."""
    for scope in (layout, layout.slide_master):
        try:
            placeholders = scope.placeholders
        except Exception:
            continue
        for placeholder in placeholders:
            if marker not in str(placeholder.placeholder_format.type):
                continue
            text = norm_text(getattr(placeholder, "text", ""))
            if not _looks_like_prompt(text):
                return text
    return ""


def restore_chrome_placeholders(slide, layout) -> list[str]:
    """Clone template footer/date/slide-number placeholders onto a new slide.

    python-pptx does not copy these three placeholder types in add_slide; cloning
    the target layout placeholder preserves the template's actual chrome instead
    of replacing it with an added textbox.
    """
    restored = []
    existing = {str(shape.placeholder_format.type) for shape in slide.placeholders}
    for marker in ("FOOTER", "DATE", "SLIDE_NUMBER"):
        if any(marker in item for item in existing):
            continue
        source = None
        for placeholder in layout.placeholders:
            if marker in str(placeholder.placeholder_format.type):
                source = placeholder
                break
        if source is None:
            continue
        element = copy.deepcopy(source._element)
        shape_ids = [shape.shape_id for shape in slide.shapes]
        next_id = max(shape_ids or [0]) + 1
        for node in element.iter():
            if node.tag.split("}")[-1] == "cNvPr":
                node.set("id", str(next_id))
                break
        slide.shapes._spTree.append(element)
        shape = next(item for item in slide.shapes if item.shape_id == next_id)
        # Footer static text may carry real template branding; date fields carry
        # a stale cached sample date (e.g. 1/27/13) that must not leak into the deck.
        if marker == "FOOTER":
            chrome_text = template_chrome_text(layout, marker)
            if chrome_text:
                shape.text_frame.text = chrome_text
        elif marker == "DATE":
            try:
                shape.text_frame.text = ""
            except Exception:
                pass
        # Keep slide-number field elements untouched so Office can update them.
        restored.append(marker)
    return restored


def source_footer(spec: dict, number: int) -> str:
    if norm_text(spec.get("footer")):
        return norm_text(spec["footer"])
    labels = []
    seen_labels = set()
    for source in spec.get("sources") or []:
        source_id = source.get("source_id", source.get("id", "source"))
        locator = source.get("locator", "")
        label = norm_text(f"{source_id}: {locator}")
        if label and label not in seen_labels:
            seen_labels.add(label)
            labels.append(label)
    footer = f"{number:02d} | " + ("; ".join(labels) if labels else "No source mapped")
    if len(footer) > 112:
        footer = footer[:98].rstrip(" ;,") + "… [full map in notes]"
    return footer


def add_footer(slide, spec, number, defaults, Pt):
    text = source_footer(spec, number)
    candidates = find_placeholder(slide, {"FOOTER"})
    if candidates:
        # Preserve template chrome instead of overwriting its footer text.
        chrome = candidates[0]
        chrome.name = f"TEMPLATE_FOOTER_{spec['id']}"
        slide_w = slide.part.package.presentation_part.presentation.slide_width
        slide_h = slide.part.package.presentation_part.presentation.slide_height
        shape = slide.shapes.add_textbox(int(slide_w * .06), int(slide_h * .895), int(slide_w * .88), int(slide_h * .035))
        shape.name = f"AGENT_SOURCE_{spec['id']}"
        shape.text_frame.clear()
        shape.text_frame.word_wrap = True
        shape.text_frame.paragraphs[0].text = text
        for run in shape.text_frame.paragraphs[0].runs:
            style_run(run, min(8.0, float(defaults.get("footer_font_size", 9))), defaults.get("font_family"), Pt=Pt)
        for paragraph in shape.text_frame.paragraphs:
            paragraph.space_before = Pt(0)
            paragraph.space_after = Pt(0)
        return
    slide_w = slide.part.package.presentation_part.presentation.slide_width
    slide_h = slide.part.package.presentation_part.presentation.slide_height
    own_rect = normalized_rect(spec.get("footer_rect"), slide_w, slide_h)
    rect = own_rect or (int(slide_w * .06), int(slide_h * .935), int(slide_w * .88), int(slide_h * .04))
    shape = slide.shapes.add_textbox(*rect)
    shape.name = f"AGENT_FOOTER_{spec['id']}"
    shape.text_frame.clear()
    shape.text_frame.word_wrap = True
    shape.text_frame.paragraphs[0].text = text
    for run in shape.text_frame.paragraphs[0].runs:
        style_run(run, float(defaults.get("footer_font_size", 9)), defaults.get("font_family"), Pt=Pt)


def notes_text(spec: dict) -> str:
    sources = []
    for source in spec.get("sources") or []:
        item = f"- {source.get('source_id', source.get('id', 'source'))}: {source.get('locator', '[locator missing]')}"
        if source.get("supports"):
            item += f" | supports: {source['supports']}"
        if source.get("quote"):
            item += f" | exact excerpt: {source['quote']}"
        sources.append(item)
    uncertainties = [f"- {item}" for item in spec.get("uncertainties") or []]
    sections = [
        f"SLIDE {spec['id']}: {norm_text(spec.get('title'))}",
        f"CLAIM: {norm_text(spec.get('claim')) or '[no separate claim; title carries the message]'}",
        "SOURCES:\n" + ("\n".join(sources) if sources else "- [no source mapped]"),
        "UNCERTAINTY:\n" + ("\n".join(uncertainties) if uncertainties else "- None stated by the agent; see case-level limitations if applicable."),
        "SCRIPT:\n" + (norm_text(spec.get("notes")) or "[speaker script missing]"),
    ]
    return "\n\n".join(sections)


def fill_notes(slide, spec: dict) -> None:
    frame = slide.notes_slide.notes_text_frame
    frame.text = notes_text(spec)


def validate_plan(plan: dict) -> list[dict]:
    issues = []
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        return [{"code": "plan.no_slides", "message": "deck_plan.json contains no slides"}]
    expected = plan.get("expected_slide_count")
    if expected is not None and int(expected) != len(slides):
        issues.append({"code": "plan.slide_count", "message": f"expected_slide_count={expected}, actual plan entries={len(slides)}"})
    source_ids = {str(item.get("id")) for item in plan.get("sources", []) if item.get("id")}
    seen = set()
    for index, slide in enumerate(slides, 1):
        slide_id = slide.get("id", f"S{index:02d}")
        if slide_id in seen:
            issues.append({"code": "plan.duplicate_id", "slide": slide_id, "message": "Duplicate slide id"})
        seen.add(slide_id)
        if not norm_text(slide.get("title")):
            issues.append({"code": "plan.missing_title", "slide": slide_id, "message": "Missing title"})
        references = list(slide.get("sources") or [])
        references.extend(slide.get("images") or [])
        references.extend(slide.get("tables") or [])
        references.extend(slide.get("charts") or [])
        if references and not source_ids:
            issues.append({"code": "plan.empty_source_registry", "slide": slide_id, "message": "Sources are referenced but the global source registry is empty"})
        for source in references:
            source_id = str(source.get("source_id", source.get("id", "")))
            if not source_id or source_id not in source_ids:
                issues.append({"code": "plan.unknown_source", "slide": slide_id, "message": f"Unknown source id {source_id!r}"})
            if not norm_text(source.get("locator")):
                issues.append({"code": "plan.missing_locator", "slide": slide_id, "message": f"Source {source_id!r} lacks a page/figure/section locator"})
        if slide.get("source_exempt") and not any(norm_text(item) for item in slide.get("uncertainties") or []):
            issues.append({"code": "plan.exempt_without_reason", "slide": slide_id, "message": "source_exempt requires a concrete reason in uncertainties"})
    return issues


def command_build(args) -> None:
    started = time.monotonic()
    pptx, Presentation, _, PP_PLACEHOLDER, _, Pt = require_pptx()
    plan_path = Path(args.plan).resolve()
    plan = load_json(plan_path)
    plan_canonical_sha = sha256_json(plan)
    plan_issues = validate_plan(plan)
    fatal_codes = {"plan.no_slides", "plan.slide_count", "plan.duplicate_id", "plan.unknown_source", "plan.empty_source_registry", "plan.missing_locator", "plan.exempt_without_reason"}
    fatal = [issue for issue in plan_issues if issue["code"] in fatal_codes]
    if fatal:
        raise ValueError("Fatal plan errors: " + json.dumps(fatal, ensure_ascii=False))
    for source in plan.get("sources", []):
        source_path = Path(source.get("path", ""))
        if not source_path.is_file():
            raise FileNotFoundError(f"Registered source not found: {source_path}")
        actual_hash = sha256_file(source_path)
        if source.get("sha256") and str(source["sha256"]).casefold() != actual_hash:
            raise ValueError(f"Source SHA-256 mismatch for {source.get('id')}: {source_path}")
    base = Path(args.base).resolve() if args.base else Path(plan["base_deck"]).resolve()
    if not base.is_file():
        raise FileNotFoundError(f"Base template/starting deck not found: {base}")
    if base.suffix.casefold() not in {".pptx", ".pptm", ".potx", ".potm"}:
        raise ValueError(f"Base must be a real OOXML presentation/template, not: {base}")
    output = Path(args.out).resolve()
    output_dir = Path(args.output_dir).resolve() if args.output_dir else output.parent
    output_dir.mkdir(parents=True, exist_ok=True)
    base_audit = inspect_presentation(base)
    prs = Presentation(str(base))
    original_slide_count = len(prs.slides)
    replace = bool(plan.get("replace_slides", True))
    if not replace:
        raise ValueError("This deterministic builder supports template-native rebuild only (replace_slides=true); object-preserving in-place edits require a case-specific method and must not be disguised as append mode")
    removed = remove_all_slides(prs)
    slide_w, slide_h = prs.slide_width, prs.slide_height
    defaults = plan.get("defaults", {})
    selected = []
    evidence_slides = []
    all_changes = []
    if removed:
        all_changes.append(f"Removed {removed} example/original slide relationships while retaining all masters, layouts and theme parts.")
    for index, spec in enumerate(plan["slides"], 1):
        spec = {"id": f"S{index:02d}", **spec}
        layout, selection_reason = layout_choice(prs, spec)
        # A cover uses the layout's subtitle placeholder; do not add a second
        # body textbox on top of it when the plan still carries body lines.
        is_cover = str(spec.get("kind", "")).casefold() == "title" or str(spec.get("role", "")).casefold() == "title"
        has_subtitle_slot = any("SUBTITLE" in str(ph.placeholder_format.type) for ph in layout.placeholders)
        if is_cover and has_subtitle_slot:
            if not norm_text(spec.get("subtitle")):
                cover_parts = [norm_text(spec.get("claim"))] + [norm_text(item.get("text") if isinstance(item, dict) else item) for item in (spec.get("body") or [])]
                spec["subtitle"] = " · ".join(part for part in cover_parts if part)
            spec["claim"] = ""
            spec["body"] = []
        slide = prs.slides.add_slide(layout)
        fallbacks = []
        chrome_restored = restore_chrome_placeholders(slide, layout)
        title_shape = fill_title(slide, spec, defaults, Pt, slide_w, slide_h, fallbacks)
        fill_subtitle(slide, spec, defaults, Pt, fallbacks)
        content_rect = normalized_rect(spec.get("content_rect"), slide_w, slide_h) or default_content_rect(slide, title_shape, slide_w, slide_h)
        text_candidates = find_placeholder(slide, {"BODY", "OBJECT", "TEXT"})
        picture_candidates = find_placeholder(slide, {"PICTURE"})
        used = set()
        body_shape = text_candidates[0] if text_candidates else None
        if body_shape is not None:
            used.add(body_shape.shape_id)
        picture_shape = next((shape for shape in picture_candidates + text_candidates if shape.shape_id not in used), None)
        has_body = bool(normalized_body_items(spec))
        has_images = bool(spec.get("images"))
        has_tables = bool(spec.get("tables"))
        has_charts = bool(spec.get("charts"))
        body_rect = normalized_rect(spec.get("body_rect"), slide_w, slide_h)
        image_rect = normalized_rect(spec.get("image_rect"), slide_w, slide_h)
        table_rect = normalized_rect(spec.get("table_rect"), slide_w, slide_h)
        chart_rect = normalized_rect(spec.get("chart_rect"), slide_w, slide_h)
        if has_body and has_images and picture_shape is None and body_rect is None and image_rect is None:
            body_rect, image_rect = split_rect(shape_rect(body_shape) if body_shape is not None else content_rect, spec.get("split_direction", "horizontal"), float(spec.get("split_fraction", .48)))
            body_shape = None
            fallbacks.append("single-content-placeholder:split-text-and-figure-regions")
        if has_body and has_tables and not has_images and not has_charts and table_rect is None and body_rect is None:
            body_rect, table_rect = split_rect(shape_rect(body_shape) if body_shape is not None else content_rect, "vertical", float(spec.get("split_fraction", .46)))
            body_shape = None
            fallbacks.append("single-content-placeholder:split-text-and-table-regions")
        if has_body and has_charts and not has_images and not has_tables and chart_rect is None and body_rect is None:
            body_rect, chart_rect = split_rect(shape_rect(body_shape) if body_shape is not None else content_rect, "vertical", float(spec.get("split_fraction", .46)))
            body_shape = None
            fallbacks.append("single-content-placeholder:split-text-and-chart-regions")
        if has_images and has_tables and (image_rect is None or table_rect is None):
            raise ValueError(f"{spec['id']}: combined images and tables require explicit image_rect and table_rect")
        if has_charts and (has_images or has_tables) and (chart_rect is None or (has_images and image_rect is None) or (has_tables and table_rect is None)):
            raise ValueError(f"{spec['id']}: combined charts with images/tables require explicit rects")
        if has_body:
            fill_body(slide, spec, body_shape if body_rect is None else None, body_rect or (shape_rect(body_shape) if body_shape is not None else content_rect), defaults, Pt, fallbacks)
        image_audit = []
        table_audit = []
        chart_audit = []
        if has_images:
            rect = image_rect or (shape_rect(picture_shape) if picture_shape is not None else content_rect)
            add_images(slide, spec, rect, defaults, Pt, output_dir, image_audit)
        if has_tables:
            add_tables(slide, spec, table_rect or content_rect, defaults, Pt, table_audit)
        if has_charts:
            add_charts(slide, spec, chart_rect or content_rect, defaults, Pt, chart_audit)
        add_footer(slide, spec, index if replace else original_slide_count + index, defaults, Pt)
        fill_notes(slide, spec)
        selected_item = {
            "slide_number": index if replace else original_slide_count + index,
            "slide_id": spec["id"],
            "layout": layout.name,
            "layout_partname": str(layout.part.partname),
            "master_partname": str(layout.slide_master.part.partname),
            "selection_reason": selection_reason,
            "fallbacks": fallbacks,
            "chrome_restored": chrome_restored,
        }
        selected.append(selected_item)
        all_changes.extend(f"{spec['id']}: {item}" for item in fallbacks)
        if chrome_restored:
            all_changes.append(f"{spec['id']}: restored template chrome placeholders {', '.join(chrome_restored)}")
        evidence_slides.append({
            **selected_item,
            "role": spec.get("role", spec.get("kind", "")),
            "title": spec.get("title", ""),
            "claim": spec.get("claim", ""),
            "body": normalized_body_items(spec),
            "images": image_audit,
            "tables": table_audit,
            "charts": chart_audit,
            "sources": spec.get("sources") or [],
            "evidence": spec.get("evidence") or [],
            "uncertainties": spec.get("uncertainties") or [],
            "speaker_notes": spec.get("notes", ""),
            "source_slide_number": spec.get("source_slide_number"),
        })
    temporary = output.with_name(output.stem + ".tmp" + output.suffix)
    prs.save(str(temporary))
    os.replace(temporary, output)
    dump_json(output_dir / "deck_plan.json", plan)
    sources = copy.deepcopy(plan.get("sources", []))
    for source in sources:
        path = Path(source.get("path", ""))
        if path.is_file() and not source.get("sha256"):
            source["sha256"] = sha256_file(path)
    evidence = {
        "case_id": plan.get("case_id", "unknown-case"),
        "base_deck": {"path": str(base), "sha256": sha256_file(base)},
        "presentation": {"path": str(output), "sha256": sha256_file(output)},
        "sources": sources,
        "slides": evidence_slides,
        "generated_at": utc_now(),
        "mapping_rule": "Every factual slide must carry source_id plus page/section/figure/table locator; full details also appear in speaker notes.",
    }
    dump_json(output_dir / "evidence_map.json", evidence)
    notes_md = [f"# Speaker notes — {plan.get('case_id', 'unknown-case')}", "", "<!-- Generated from the actual deck plan; scientific statements remain the agent's responsibility. -->"]
    for item in evidence_slides:
        notes_md.extend(["", f"## {item['slide_id']} — {item['title']}", "", notes_text(next(s for s in plan["slides"] if s.get("id", f"S{plan['slides'].index(s)+1:02d}") == item["slide_id"]))])
    (output_dir / "speaker_notes.md").write_text("\n".join(notes_md) + "\n", encoding="utf-8", newline="\n")
    manifest = {
        "tool": "pptx_adapt.py",
        "tool_version": TOOL_VERSION,
        "python": sys.version,
        "python_pptx": pptx.__version__,
        "platform": platform.platform(),
        "started_epoch": started,
        "elapsed_seconds": round(time.monotonic() - started, 3),
        "finished_at": utc_now(),
        "inputs": {"plan": {"path": str(plan_path), "sha256": sha256_file(plan_path), "canonical_sha256": plan_canonical_sha}, "base": {"path": str(base), "sha256": sha256_file(base)}},
        "base_layout_count": len(base_audit["layouts"]),
        "output": {"path": str(output), "sha256": sha256_file(output)},
        "original_slide_count": original_slide_count,
        "removed_slide_count": removed,
        "generated_slide_count": len(plan["slides"]),
        "selected_layouts": selected,
        "changes": all_changes,
        "plan_issues": plan_issues,
    }
    dump_json(output_dir / "run_manifest.json", manifest)
    report = validate_deck(plan, base, output)
    dump_json(output_dir / "validation_report.json", report)
    print(json.dumps({"pptx": str(output), "slides": len(prs.slides), "validation_status": report["status"], "errors": len(report["errors"]), "warnings": len(report["warnings"])}, ensure_ascii=False))


def weighted_length(text: str) -> float:
    return sum(1.0 if unicodedata.east_asian_width(char) in {"W", "F"} else .55 for char in str(text))


def overflow_warning(shape, slide_id: str) -> dict | None:
    if not getattr(shape, "has_text_frame", False) or not shape.text_frame.text.strip():
        return None
    frame = shape.text_frame
    width_pt = max(1.0, (shape.width - frame.margin_left - frame.margin_right) / EMU_PER_POINT)
    height_pt = max(1.0, (shape.height - frame.margin_top - frame.margin_bottom) / EMU_PER_POINT)
    required = 0.0
    for paragraph in frame.paragraphs:
        sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
        size = max(sizes) if sizes else (28.0 if "TITLE" in shape.name else 20.0)
        capacity = max(1.0, width_pt / size)
        lines = max(1, math.ceil(weighted_length(paragraph.text) / capacity))
        required += lines * size * 1.18
        if paragraph.space_before is not None:
            required += paragraph.space_before.pt
        if paragraph.space_after is not None:
            required += paragraph.space_after.pt
    if required > height_pt * 1.08:
        return {"code": "layout.estimated_text_overflow", "slide": slide_id, "shape": shape.name, "message": f"Estimated text height {required:.1f} pt exceeds box {height_pt:.1f} pt; confirm in rendered PNG and split or revise."}
    return None


def picture_aspect_issue(shape, slide_id: str) -> dict | None:
    try:
        image_w, image_h = shape.image.size
        effective_w = image_w * (1 - float(shape.crop_left) - float(shape.crop_right))
        effective_h = image_h * (1 - float(shape.crop_top) - float(shape.crop_bottom))
        expected = effective_w / effective_h
        actual = shape.width / shape.height
        difference = abs(actual - expected) / expected
        if difference > .02:
            return {"code": "figure.aspect_ratio", "slide": slide_id, "shape": shape.name, "message": f"Picture aspect ratio differs by {difference:.1%}; use contain scaling or an explicit documented crop."}
    except Exception as exc:
        return {"code": "figure.unreadable", "slide": slide_id, "shape": shape.name, "message": f"Cannot audit embedded picture: {exc}"}
    return None


def validate_deck(plan: dict, base: Path, output: Path) -> dict:
    _, Presentation, MSO_SHAPE_TYPE, _, _, _ = require_pptx()
    base_prs = Presentation(str(base))
    prs = Presentation(str(output))
    base_layouts = {str(layout.part.partname) for layout in all_layouts(base_prs)}
    base_masters = {str(master.part.partname) for master in base_prs.slide_masters}
    errors = validate_plan(plan)
    warnings = []
    planned_count = len(plan.get("slides", []))
    replace = bool(plan.get("replace_slides", True))
    offset = len(prs.slides) - planned_count
    if replace and len(prs.slides) != planned_count:
        errors.append({"code": "deck.slide_count", "message": f"PPTX has {len(prs.slides)} slides; plan has {planned_count}"})
    if not replace and offset < 0:
        errors.append({"code": "deck.slide_count", "message": "Appended deck has fewer slides than planned"})
    metrics = {"slides": len(prs.slides), "native_layout_slides": 0, "source_mapped_slides": 0, "notes_slides": 0, "pictures": 0, "tables": 0, "charts": 0}
    for plan_index, spec in enumerate(plan.get("slides", [])):
        actual_index = plan_index + max(0, offset)
        slide_id = spec.get("id", f"S{plan_index + 1:02d}")
        if actual_index >= len(prs.slides):
            errors.append({"code": "deck.missing_slide", "slide": slide_id, "message": "Planned slide absent from PPTX"})
            continue
        slide = prs.slides[actual_index]
        layout_part = str(slide.slide_layout.part.partname)
        master_part = str(slide.slide_layout.slide_master.part.partname)
        if layout_part not in base_layouts or master_part not in base_masters:
            errors.append({"code": "template.foreign_layout", "slide": slide_id, "message": f"Slide does not inherit a base template layout/master: {layout_part}, {master_part}"})
        else:
            metrics["native_layout_slides"] += 1
        requested_part = spec.get("layout_partname")
        if requested_part and layout_part != str(requested_part):
            errors.append({"code": "template.wrong_layout_part", "slide": slide_id, "message": f"Requested {requested_part!r}, actual {layout_part!r}"})
        requested = spec.get("layout")
        if isinstance(requested, str) and not requested.isdigit() and slide.slide_layout.name.casefold() != requested.casefold():
            errors.append({"code": "template.wrong_layout", "slide": slide_id, "message": f"Requested {requested!r}, actual {slide.slide_layout.name!r}"})
        actual_title = slide.shapes.title.text if slide.shapes.title is not None else ""
        title_candidates = [shape for shape in slide.shapes if shape.name == f"AGENT_TITLE_{slide_id}"]
        if title_candidates:
            actual_title = title_candidates[0].text
        if compact_text(actual_title) != compact_text(spec.get("title")):
            errors.append({"code": "content.title_mismatch", "slide": slide_id, "message": "Actual slide title differs from the approved plan"})
        sources = spec.get("sources") or []
        if sources:
            metrics["source_mapped_slides"] += 1
        elif not spec.get("source_exempt"):
            errors.append({"code": "evidence.missing", "slide": slide_id, "message": "No source mapping and no explicit source_exempt reason"})
        if not norm_text(spec.get("notes")):
            errors.append({"code": "notes.missing_script", "slide": slide_id, "message": "Speaker script is empty"})
        else:
            metrics["notes_slides"] += 1
            actual_notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            if compact_text(spec.get("notes")) not in compact_text(actual_notes):
                errors.append({"code": "notes.script_mismatch", "slide": slide_id, "message": "Planned speaker script is not present in the embedded PPTX notes"})
        all_text = compact_text("\n".join(shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False)))
        for item in normalized_body_items(spec):
            if compact_text(item.get("text")) not in all_text:
                errors.append({"code": "content.body_missing", "slide": slide_id, "message": f"Planned text not found in slide: {norm_text(item.get('text'))[:100]}"})
        agent_shapes = [shape for shape in slide.shapes if shape.name.startswith("AGENT_")]
        for shape in agent_shapes:
            if shape.left < -1000 or shape.top < -1000 or shape.left + shape.width > prs.slide_width + 1000 or shape.top + shape.height > prs.slide_height + 1000:
                errors.append({"code": "layout.out_of_bounds", "slide": slide_id, "shape": shape.name, "message": f"Shape outside slide: {rect_json(shape)}"})
            warning = overflow_warning(shape, slide_id)
            if warning:
                warnings.append(warning)
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                metrics["pictures"] += 1
                issue = picture_aspect_issue(shape, slide_id)
                if issue:
                    errors.append(issue)
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                metrics["tables"] += 1
            if shape.shape_type == MSO_SHAPE_TYPE.CHART:
                metrics["charts"] += 1
        for source in sources:
            if not norm_text(source.get("locator")):
                errors.append({"code": "evidence.missing_locator", "slide": slide_id, "message": "A source lacks page/section/figure/table locator"})
    if plan.get("slides") and metrics["source_mapped_slides"] < len(plan["slides"]):
        warnings.append({"code": "evidence.coverage", "message": "Some slides are source-exempt; verify that each exemption is legitimate and documented."})
    return {
        "status": "pass" if not errors else "fail",
        "errors": errors,
        "warnings": warnings,
        "metrics": metrics,
        "base": {"path": str(base), "sha256": sha256_file(base)},
        "pptx": {"path": str(output), "sha256": sha256_file(output)},
        "plan_sha256": sha256_json(plan),
        "pptx_sha256": sha256_file(output),
        "checked_at": utc_now(),
        "limits": "Structural checks and text-fit estimates do not replace visual inspection or scientific source verification.",
    }


def command_validate(args) -> None:
    report = validate_deck(load_json(args.plan), Path(args.base).resolve(), Path(args.pptx).resolve())
    dump_json(args.out, report)
    print(json.dumps({"status": report["status"], "errors": len(report["errors"]), "warnings": len(report["warnings"]), "out": str(args.out)}, ensure_ascii=False))
    if args.strict and report["errors"]:
        raise SystemExit(2)


def contract_field_names(contract) -> list[str]:
    if contract is None:
        return []
    if isinstance(contract, list):
        names = []
        for item in contract:
            if isinstance(item, str):
                names.append(item)
            elif isinstance(item, dict):
                name = item.get("name", item.get("key", item.get("id")))
                if name:
                    names.append(str(name))
        return list(dict.fromkeys(names))
    if not isinstance(contract, dict):
        return []
    for key in ("fields", "properties"):
        if key in contract:
            return contract_field_names(contract[key])
    if isinstance(contract.get("required"), list) and contract["required"] and all(isinstance(x, str) for x in contract["required"]):
        return list(dict.fromkeys(contract["required"]))
    metadata = {"description", "title", "version", "type", "required", "$schema"}
    return [str(key) for key in contract if key not in metadata]


def deep_merge(base: dict, overrides: dict) -> dict:
    result = copy.deepcopy(base)
    for key, value in overrides.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = copy.deepcopy(value)
    return result


def inferred_contract_value(key: str, context: dict):
    if key in context:
        return context[key]
    normalized = key.casefold().replace("-", "_")
    artifacts = context["artifacts"]
    if normalized in {"case_id", "id"}:
        return context["case_id"]
    if "status" in normalized or "state" in normalized:
        return context["status"]
    if normalized in {"slide_count", "slides_count", "page_count", "number_of_slides"}:
        return context.get("actual_slide_count")
    if "pdf" in normalized:
        return artifacts.get("pdf")
    if any(token in normalized for token in ("preview", "png", "rendered_pages")):
        return artifacts.get("previews")
    if "evidence" in normalized or "source_map" in normalized or "citation" in normalized:
        return artifacts.get("evidence_map")
    if "note" in normalized or "script" in normalized:
        return artifacts.get("speaker_notes")
    if "uncertain" in normalized or "limitation" in normalized:
        return context.get("uncertainties")
    if "change" in normalized or "provenance" in normalized or "manifest" in normalized or "version" in normalized:
        return artifacts.get("run_manifest")
    if "validation" in normalized or "check" in normalized:
        return artifacts.get("validation_report")
    if "render" in normalized:
        return artifacts.get("render_report")
    if "pptx" in normalized or normalized in {"presentation", "deck", "slides", "presentation_path", "deck_path", "slides_path"}:
        return artifacts.get("pptx")
    if "source" in normalized:
        return context.get("sources")
    return None


def expected_case_slide_count(case: dict):
    values = []
    names = {"slide_count", "slides_count", "num_slides", "n_slides", "number_of_slides"}

    def visit(value):
        if isinstance(value, dict):
            for key, item in value.items():
                if key == "output_contract":
                    continue
                normalized = str(key).casefold().replace("-", "_")
                if normalized in names and isinstance(item, (int, float, str)) and str(item).isdigit():
                    values.append(int(item))
                elif isinstance(item, (dict, list)):
                    visit(item)
        elif isinstance(value, list):
            for item in value:
                if isinstance(item, (dict, list)):
                    visit(item)

    visit(case)
    return values[0] if values and all(item == values[0] for item in values) else None


def command_finalize(args) -> None:
    output_dir = Path(args.output_dir).resolve()
    case = load_json(args.case)
    plan = load_json(args.plan) if args.plan else {}
    output_dir.mkdir(parents=True, exist_ok=True)
    artifacts = {
        "pptx": "presentation.pptx" if (output_dir / "presentation.pptx").is_file() else None,
        "pdf": "presentation.pdf" if (output_dir / "presentation.pdf").is_file() else None,
        "previews": sorted(str(path.relative_to(output_dir)).replace("\\", "/") for path in (output_dir / "rendered").glob("slide-*.png")) if (output_dir / "rendered").is_dir() else [],
        "contact_sheet": "rendered/contact_sheet.png" if (output_dir / "rendered" / "contact_sheet.png").is_file() else None,
        "evidence_map": "evidence_map.json" if (output_dir / "evidence_map.json").is_file() else None,
        "speaker_notes": "speaker_notes.md" if (output_dir / "speaker_notes.md").is_file() else None,
        "run_manifest": "run_manifest.json" if (output_dir / "run_manifest.json").is_file() else None,
        "validation_report": "validation_report.json" if (output_dir / "validation_report.json").is_file() else None,
        "render_report": "render_report.json" if (output_dir / "render_report.json").is_file() else None,
        "deck_plan": "deck_plan.json" if (output_dir / "deck_plan.json").is_file() else None,
    }
    validation = load_json(output_dir / "validation_report.json") if artifacts["validation_report"] else {"errors": [{"code": "validation.missing"}], "warnings": []}
    render = load_json(output_dir / "render_report.json") if artifacts["render_report"] else {"errors": [{"code": "render.missing"}], "warnings": []}
    required = ["pptx", "pdf", "contact_sheet", "evidence_map", "speaker_notes", "run_manifest", "validation_report", "render_report"]
    if plan:
        required.append("deck_plan")
    missing = [key for key in required if not artifacts.get(key)]
    if not artifacts["previews"]:
        missing.append("previews")
    validation_errors = validation.get("errors") or []
    render_errors = render.get("errors") or []
    uncertainties = []
    for slide in plan.get("slides", []):
        for item in slide.get("uncertainties") or []:
            uncertainties.append({"slide_id": slide.get("id"), "text": item})
    manifest = load_json(output_dir / "run_manifest.json") if artifacts["run_manifest"] else {}
    evidence = load_json(output_dir / "evidence_map.json") if artifacts["evidence_map"] else {}
    consistency_errors = []
    actual_case_id = case_id_from(case)
    if plan and str(plan.get("case_id")) != actual_case_id:
        consistency_errors.append(f"case_id mismatch: case={actual_case_id!r}, plan={plan.get('case_id')!r}")
    expected_slides = expected_case_slide_count(case)
    if expected_slides is not None and plan and len(plan.get("slides", [])) != expected_slides:
        consistency_errors.append(f"Fixed case slide count is {expected_slides}, plan has {len(plan.get('slides', []))}")
    current_plan_sha = sha256_json(plan) if plan else None
    current_pptx_sha = sha256_file(output_dir / "presentation.pptx") if artifacts["pptx"] else None
    current_pdf_sha = sha256_file(output_dir / "presentation.pdf") if artifacts["pdf"] else None
    if artifacts["validation_report"]:
        if current_pptx_sha and validation.get("pptx_sha256") != current_pptx_sha:
            consistency_errors.append("validation_report.json is not bound to the current PPTX hash")
        if current_plan_sha and validation.get("plan_sha256") != current_plan_sha:
            consistency_errors.append("validation_report.json is not bound to the current plan hash")
    if artifacts["render_report"]:
        if current_pptx_sha and render.get("pptx_sha256") != current_pptx_sha:
            consistency_errors.append("render_report.json/PDF are not bound to the current PPTX hash")
        if current_pdf_sha and render.get("pdf_sha256") != current_pdf_sha:
            consistency_errors.append("render_report.json is not bound to the current PDF hash")
        if current_plan_sha and render.get("plan_sha256") != current_plan_sha:
            consistency_errors.append("render_report.json is not bound to the current plan hash")
        expected_previews = sorted(f"rendered/slide-{int(page['number']):02d}.png" for page in render.get("pages", []) if page.get("number") is not None)
        if expected_previews != artifacts["previews"]:
            consistency_errors.append("Rendered preview filenames/count do not exactly match the current render report")
    if artifacts["run_manifest"] and current_pptx_sha and manifest.get("output", {}).get("sha256") != current_pptx_sha:
        consistency_errors.append("run_manifest.json is not bound to the current PPTX hash")
    if artifacts["run_manifest"] and current_plan_sha and manifest.get("inputs", {}).get("plan", {}).get("canonical_sha256") != current_plan_sha:
        consistency_errors.append("run_manifest.json is not bound to the current plan hash")
    requested_status = args.status
    actual_status = requested_status
    downgrade_reasons = []
    if requested_status == "complete":
        if missing:
            downgrade_reasons.append("Missing artifacts: " + ", ".join(missing))
        if validation_errors:
            downgrade_reasons.append(f"Structural validation has {len(validation_errors)} error(s)")
        if render_errors:
            downgrade_reasons.append(f"Render validation has {len(render_errors)} error(s)")
        if consistency_errors:
            downgrade_reasons.extend(consistency_errors)
        if downgrade_reasons:
            actual_status = "partial"
    context = {
        "case_id": case_id_from(case) if case else plan.get("case_id", "unknown-case"),
        "status": actual_status,
        "artifacts": artifacts,
        "sources": evidence.get("sources", plan.get("sources", [])),
        "uncertainties": uncertainties,
        "actual_slide_count": (validation.get("metrics", {}) or {}).get("slides", render.get("pdf_pages", len(plan.get("slides", [])) if plan else None)),
    }
    result = {
        "case_id": context["case_id"],
        "status": actual_status,
        "artifacts": artifacts,
        "sources": context["sources"],
        "evidence_map": artifacts["evidence_map"],
        "uncertainties": uncertainties,
        "validation": {"structural_errors": len(validation_errors), "structural_warnings": len(validation.get("warnings") or []), "render_errors": len(render_errors), "render_warnings": len(render.get("warnings") or []), "consistency_errors": len(consistency_errors)},
        "consistency_errors": consistency_errors,
        "changes": manifest.get("changes", []),
        "missing_artifacts": missing,
        "downgrade_reasons": downgrade_reasons,
        "generated_at": utc_now(),
    }
    contract = case.get("output_contract")
    fields = contract_field_names(contract)
    contract_errors = []
    if contract not in (None, {}, []) and not fields:
        contract_errors.append("Unrecognized output_contract structure; provide explicit overrides or report partial")
    for key in fields:
        if key not in result:
            result[key] = inferred_contract_value(key, context)
    if args.overrides:
        result = deep_merge(result, load_json(args.overrides))
    if result.get("case_id") != actual_case_id:
        contract_errors.append("overrides attempted to change case_id; the actual case ID was restored")
        result["case_id"] = actual_case_id
    unresolved = [key for key in fields if result.get(key) is None]
    for key in fields:
        normalized = key.casefold().replace("-", "_")
        value = result.get(key)
        if normalized in {"slide_count", "slides_count", "page_count", "number_of_slides"} and value != context["actual_slide_count"]:
            contract_errors.append(f"{key} does not match the actual slide count {context['actual_slide_count']}")
        if isinstance(value, str) and any(token in normalized for token in ("path", "pptx", "pdf", "evidence", "notes", "manifest", "report")):
            candidate = Path(value)
            if not candidate.is_absolute():
                candidate = output_dir / candidate
            if not candidate.is_file():
                contract_errors.append(f"Contract field {key} does not point to an existing file: {value}")
            if "pdf" in normalized and candidate.suffix.casefold() != ".pdf":
                contract_errors.append(f"Contract field {key} requires a PDF, not: {value}")
            if "pptx" in normalized and candidate.suffix.casefold() != ".pptx":
                contract_errors.append(f"Contract field {key} requires a PPTX, not: {value}")
    result["contract_errors"] = contract_errors
    result["contract_fields"] = fields
    result["unresolved_contract_fields"] = unresolved
    final_reasons = list(result.get("downgrade_reasons", []))
    for issue in consistency_errors + contract_errors:
        if issue not in final_reasons:
            final_reasons.append(issue)
    if result.get("status") == "complete":
        if missing and not any(item.startswith("Missing artifacts:") for item in final_reasons):
            final_reasons.append("Missing artifacts: " + ", ".join(missing))
        if validation_errors and not any("Structural validation" in item for item in final_reasons):
            final_reasons.append(f"Structural validation has {len(validation_errors)} error(s)")
        if render_errors and not any("Render validation" in item for item in final_reasons):
            final_reasons.append(f"Render validation has {len(render_errors)} error(s)")
        if unresolved:
            final_reasons.append("Unresolved output_contract fields: " + ", ".join(unresolved))
    if final_reasons and result.get("status") == "complete":
        result["status"] = "partial"
    result["downgrade_reasons"] = final_reasons
    dump_json(output_dir / "result.json", result)
    print(json.dumps({"result": str(output_dir / "result.json"), "status": result["status"], "contract_fields": fields, "unresolved_contract_fields": unresolved, "missing_artifacts": missing, "consistency_errors": consistency_errors, "contract_errors": contract_errors}, ensure_ascii=False))


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--version", action="version", version=TOOL_VERSION)
    sub = parser.add_subparsers(dest="command", required=True)

    item = sub.add_parser("inspect-case", help="Inventory actual case files and output_contract")
    item.add_argument("--case", required=True)
    item.add_argument("--input-dir")
    item.add_argument("--out", required=True)
    item.set_defaults(func=command_inspect_case)

    item = sub.add_parser("inspect-template", help="Audit masters, layouts, placeholders and theme")
    item.add_argument("--base", required=True)
    item.add_argument("--out", required=True)
    item.set_defaults(func=command_inspect_template)

    item = sub.add_parser("extract-pptx", help="Extract actual starting-deck text, tables, pictures and notes")
    item.add_argument("--base", required=True)
    item.add_argument("--outdir", required=True)
    item.set_defaults(func=command_extract_pptx)

    item = sub.add_parser("init-plan", help="Create an empty, non-answer slide plan scaffold")
    item.add_argument("--case", required=True)
    item.add_argument("--base", required=True)
    item.add_argument("--slides", type=int, required=True)
    item.add_argument("--out", required=True)
    item.add_argument("--force", action="store_true")
    item.set_defaults(func=command_init_plan)

    item = sub.add_parser("build", help="Build a PPTX using only base-deck native layouts")
    item.add_argument("--plan", required=True)
    item.add_argument("--base")
    item.add_argument("--out", required=True)
    item.add_argument("--output-dir")
    item.set_defaults(func=command_build)

    item = sub.add_parser("validate", help="Validate template inheritance, evidence and layout")
    item.add_argument("--plan", required=True)
    item.add_argument("--base", required=True)
    item.add_argument("--pptx", required=True)
    item.add_argument("--out", required=True)
    item.add_argument("--strict", action="store_true")
    item.set_defaults(func=command_validate)

    item = sub.add_parser("finalize", help="Write result.json with all output_contract fields")
    item.add_argument("--case", required=True)
    item.add_argument("--plan")
    item.add_argument("--output-dir", required=True)
    item.add_argument("--status", choices=["complete", "partial", "failed"], required=True)
    item.add_argument("--overrides", help="Optional agent-authored JSON for contract-specific fields")
    item.set_defaults(func=command_finalize)
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    try:
        args.func(args)
    except Exception as exc:
        print(json.dumps({"status": "error", "tool": "pptx_adapt.py", "error_type": type(exc).__name__, "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
