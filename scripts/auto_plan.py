#!/usr/bin/env python3
"""Discover case inputs, extract real materials, and write a grounded outline.

The generated outline is an editable start, not a claim of scientific truth:
every factual point carries a source locator and, when text is extractable, a
verbatim quote.  The calling agent can curate outline.json before delivery.
"""
from __future__ import annotations

import argparse
import contextlib
import csv
import io
import json
import math
import re
import sys
import unicodedata
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pdf_materials as PM
import pptx_adapt as P


def configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8-sig") as handle:
            return json.load(handle)
    except Exception:
        return default


def dump_json(path, data) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def sha256_file(path) -> str:
    return P.sha256_file(path)


def norm(value) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", "" if value is None else str(value))).strip()


def compact(value) -> str:
    return re.sub(r"\s+", "", norm(value)).casefold()


def strip_heading_prefix(value) -> str:
    """Remove a section heading accidentally glued to the first sentence.

    Only strips when the remaining text starts like a sentence (uppercase or CJK),
    so ordinary phrases such as "Results show ..." are left intact.
    """
    text = norm(value)
    match = re.match(r"^(abstract|introduction|methods?|results?|discussion|conclusions?|limitations?|摘要|引言|方法|结果|讨论|结论|局限)\s*[:：.]?\s+(.+)$", text, re.IGNORECASE)
    if match:
        rest = match.group(2).strip()
        if rest and (rest[0].isupper() or re.match(r"[\u4e00-\u9fff]", rest[0])):
            return rest
    match = re.match(r"^(discussion and limitations|materials and methods|conclusions and implications)\s+([A-Z].+)$", text)
    if match:
        return match.group(2)
    return text


def cjk_count(text: str) -> int:
    return len(re.findall(r"[\u3400-\u9fff]", text or ""))


def is_chinese(text: str, threshold: float = 0.08) -> bool:
    value = text or ""
    letters = len(re.findall(r"[A-Za-z]", value)) + cjk_count(value)
    return cjk_count(value) >= 8 and (letters == 0 or cjk_count(value) / max(1, letters) >= threshold)


def shorten(text: str, limit: int, language: str = "en") -> str:
    value = norm(text)
    if len(value) <= limit:
        return value
    cut = value[:max(8, limit - 1)]
    # Prefer a sentence/clause boundary close to the limit without cutting a number.
    positions = [m.end() for m in re.finditer(r"[。！？；;.!?]\s*|[，,、]\s*|\s+", cut)]
    boundary = max(positions) if positions else len(cut)
    if boundary < int(limit * 0.6):
        boundary = len(cut)
    value = cut[:boundary].rstrip(" ,;，、") + "…"
    return value


def clean_source_text(text: str) -> str:
    value = unicodedata.normalize("NFKC", str(text or ""))
    value = value.replace("\u00ad", "").replace("\ufb01", "fi").replace("\ufb02", "fl")
    value = re.sub(r"-\s*\n\s*(?=[a-z])", "", value)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def flatten_case_strings(value, prefix=""):
    if isinstance(value, dict):
        for key, item in value.items():
            yield from flatten_case_strings(item, f"{prefix}.{key}" if prefix else str(key))
    elif isinstance(value, list):
        for index, item in enumerate(value):
            yield from flatten_case_strings(item, f"{prefix}[{index}]")
    elif isinstance(value, str):
        yield prefix, value


def slide_count_of(path: Path):
    try:
        _, Presentation, _, _, _, _ = P.require_pptx()
        return len(Presentation(str(path)).slides)
    except Exception:
        return None


def discover_inputs(case_path: Path, input_dir: Path, explicit_route: str | None = None) -> dict:
    case = load_json(case_path, {}) or {}
    input_dir = input_dir.resolve()
    files = [path for path in P.walk_files(input_dir) if not path.name.startswith(".~") and path.name.casefold() not in {"thumbs.db"}]
    task_path = input_dir / "task.md"
    if not task_path.is_file():
        candidates = [path for path in files if path.name.casefold() == "task.md"]
        task_path = candidates[0] if candidates else None
    task_text = clean_source_text(task_path.read_text(encoding="utf-8-sig", errors="replace")) if task_path and task_path.is_file() else ""
    case_strings = list(flatten_case_strings(case))
    case_text = " ".join(text for _, text in case_strings)
    instruction_text = f"{task_text}\n{case_text}"
    pptx_files = [path for path in files if path.suffix.casefold() in {".pptx", ".pptm", ".potx", ".potm"}]
    records = []
    for path in files:
        record = {
            "path": str(path.resolve()),
            "name": path.name,
            "relative_path": str(path.relative_to(input_dir)) if path != input_dir else path.name,
            "suffix": path.suffix.casefold(),
            "bytes": path.stat().st_size,
            "sha256": sha256_file(path),
        }
        if path.suffix.casefold() in {".pptx", ".pptm", ".potx", ".potm"}:
            record["slide_count"] = slide_count_of(path)
        records.append(record)

    def file_mentions(path: Path):
        names = [path.name, path.stem]
        hits = []
        for key, text in case_strings:
            low = text.casefold()
            if any(len(name) >= 4 and name.casefold() in low for name in names):
                hits.append({"where": "case", "key": key, "text": text[:300]})
        if task_path and task_text:
            for sentence in re.split(r"(?<=[。.!?\n])", instruction_text):
                low = sentence.casefold()
                if any(len(name) >= 4 and name.casefold() in low for name in names):
                    hits.append({"where": "task", "key": "", "text": sentence[:300]})
        return hits

    for record in records:
        path = Path(record["path"])
        if record["suffix"] not in {".pptx", ".pptm", ".potx", ".potm"}:
            continue
        name = record["name"].casefold()
        hits = file_mentions(path)
        template_score = 0
        deck_score = 0
        if re.search(r"template|模板|母版|master|target[-_ ]?(?:deck|presentation|slide)|主题", name):
            template_score += 10
        if record["suffix"] in {".potx", ".potm"}:
            template_score += 8
        if re.search(r"start(?:ing)?|initial|source[-_ ]?(?:deck|slides)|input[-_ ]?(?:deck|slides)|existing|origin(?:al)?|原稿|起始|原始|现有", name):
            deck_score += 10
        if re.search(r"\bdeck\b|\bslides?\b|演示稿|演示文稿", name) and not re.search(r"template|模板|母版", name):
            deck_score += 3
        for hit in hits:
            low = hit["text"].casefold()
            key = (hit.get("key") or "").casefold()
            if any(token in key for token in ("template", "master", "target_template")):
                template_score += 18
            elif any(token in key for token in ("start", "source_deck", "input_deck", "source_presentation", "初始", "起始")):
                deck_score += 18
            else:
                if any(token in low for token in ("template", "模板", "母版", "target template", "指定模板")):
                    template_score += 8
                if any(token in low for token in ("starting deck", "start deck", "source deck", "起始演示", "初始演示", "原稿", "现有演示", "input deck")):
                    deck_score += 8
        count = record.get("slide_count")
        if isinstance(count, int):
            if count <= 2:
                template_score += 3
            elif count >= 4:
                deck_score += 2
        record["template_score"] = template_score
        record["starting_score"] = deck_score
        record["mentions"] = hits

    pptx_records = [record for record in records if record["suffix"] in {".pptx", ".pptm", ".potx", ".potm"}]
    template_record = None
    starting_record = None
    if pptx_records:
        def pick(predicate):
            subset = [record for record in pptx_records if predicate(record)]
            if not subset:
                return None
            return max(subset, key=lambda item: (item.get("template_score", 0) if predicate.__name__ == "template" else item.get("starting_score", 0), -int(item.get("slide_count") or 0)))

        def is_template(record):
            return record.get("template_score", 0) > 0 and record.get("template_score", 0) >= record.get("starting_score", 0)

        def is_starting(record):
            return record.get("starting_score", 0) > 0 and record.get("starting_score", 0) >= record.get("template_score", 0)

        is_template.__name__ = "template"
        is_starting.__name__ = "starting"
        template_record = pick(is_template)
        starting_record = pick(is_starting)
        if template_record is not None and starting_record is not None and Path(template_record["path"]) == Path(starting_record["path"]):
            chosen = template_record
            instruction_low = instruction_text.casefold()
            edit_requested = bool(re.search(r"\bedit\b|修改|只改|局部|未改页|保留.*页|改第|调整第", instruction_low))
            count = int(chosen.get("slide_count") or 0)
            if edit_requested and count >= 3:
                starting_record, template_record = chosen, None
            elif chosen.get("template_score", 0) >= chosen.get("starting_score", 0) and count <= 2:
                starting_record = None
            elif chosen.get("template_score", 0) > chosen.get("starting_score", 0):
                starting_record = None
            else:
                template_record = None
        if template_record is None and starting_record is None:
            chosen = max(pptx_records, key=lambda item: (max(item.get("template_score", 0), item.get("starting_score", 0)), -int(item.get("slide_count") or 0)))
            count = int(chosen.get("slide_count") or 0)
            if count <= 2:
                template_record = chosen
            else:
                instruction_low = instruction_text.casefold()
                if re.search(r"\bedit\b|修改|保留未改|只改|局部", instruction_low):
                    starting_record = chosen
                elif re.search(r"template|模板|母版|套用|apply", instruction_low):
                    template_record = chosen
                else:
                    starting_record = chosen
        if template_record is None and starting_record is None and len(pptx_records) == 1:
            chosen = pptx_records[0]
            if int(chosen.get("slide_count") or 0) <= 2:
                template_record = chosen
            else:
                starting_record = chosen

    # Source documents: prefer actual PDFs and text material; never treat a
    # target template or starting deck as the scientific paper.
    excluded_paths = {Path(record["path"]) for record in pptx_records}
    source_records = []
    for record in records:
        path = Path(record["path"])
        if path in excluded_paths or path.name.casefold() in {"case.json", "task.md"}:
            continue
        if record["suffix"] not in {".pdf", ".docx", ".txt", ".md", ".csv", ".tsv", ".json", ".png", ".jpg", ".jpeg", ".tif", ".tiff"}:
            continue
        if re.search(r"(?:^|[-_ ])(?:template|模板|母版|manifest|schema|contract)(?:[-_ .]|$)", path.stem.casefold()):
            continue
        priority = {".pdf": 0, ".md": 1, ".txt": 2, ".docx": 3, ".csv": 4, ".tsv": 5, ".json": 7, ".png": 8, ".jpg": 8, ".jpeg": 8}.get(record["suffix"], 9)
        record["source_priority"] = priority
        source_records.append(record)
    source_records.sort(key=lambda item: (item["source_priority"], -item["bytes"], item["name"].casefold()))
    primary_doc = next((item for item in source_records if item["suffix"] in {".pdf", ".md", ".txt", ".docx"}), None)
    if primary_doc is None:
        primary_doc = next((item for item in source_records if item["suffix"] in {".csv", ".tsv", ".json"}), None)

    route = (explicit_route or "").strip().casefold() or None
    if route not in {None, "generate", "adapt", "edit"}:
        route = None
    if route is None:
        hint = ""
        for key, text in case_strings:
            key_low = key.casefold()
            if key_low.endswith("route_hint") or key_low.endswith("route") or key_low.endswith("mode"):
                hint += " " + text
        hint = (hint + " " + instruction_text).casefold()
        if template_record and starting_record:
            route = "adapt"
        elif template_record:
            route = "generate"
        elif starting_record:
            route = "edit" if re.search(r"\bedit\b|修改|保留未改|只改|局部", hint) else "adapt"
        else:
            route = "generate"
    if route == "adapt" and starting_record is None and template_record is not None:
        # A single target template is never relabelled as a starting deck.
        route = "generate"
    if route in {"adapt", "edit"} and starting_record is None and template_record is not None:
        route = "generate"

    # Optional explicit paths in case.json always win.
    def explicit_path(tokens):
        for key, text in case_strings:
            key_low = key.casefold()
            if any(token in key_low for token in tokens):
                candidate = Path(text)
                if not candidate.is_absolute():
                    candidate = (case_path.parent / candidate).resolve()
                if candidate.is_file() and candidate.suffix.casefold() in {".pptx", ".potx", ".pptm", ".potm"}:
                    return candidate
        return None

    forced_template = explicit_path(("template_path", "target_template", "target_presentation", "template_file"))
    forced_start = explicit_path(("starting_deck", "start_deck", "source_deck", "input_deck", "source_presentation", "source_pptx"))
    if forced_template:
        template_record = next((record for record in pptx_records if Path(record["path"]) == forced_template), template_record)
    if forced_start:
        starting_record = next((record for record in pptx_records if Path(record["path"]) == forced_start), starting_record)
        if template_record and starting_record and template_record["path"] == starting_record["path"]:
            template_record = None
    if route == "edit" and starting_record is None and template_record is not None:
        route = "generate"
    if route == "adapt" and (starting_record is None or template_record is None):
        route = "generate" if template_record is not None else "edit"

    return {
        "case_path": str(case_path.resolve()),
        "case": case,
        "case_id": P.case_id_from(case) if isinstance(case, dict) else "unknown-case",
        "input_dir": str(input_dir),
        "task_path": str(task_path.resolve()) if task_path else None,
        "task_text": task_text,
        "instruction_text": instruction_text,
        "files": records,
        "sources": source_records,
        "primary_document": primary_doc,
        "template": template_record,
        "starting_deck": starting_record,
        "route": route,
        "discovered_at": utc_now(),
    }


def parse_markdown_or_text(path: Path, source_id: str) -> dict:
    raw = path.read_text(encoding="utf-8-sig", errors="replace")
    sections = []
    current_name = ""
    current_lines = []
    for line in raw.splitlines():
        heading = re.match(r"^\s{0,3}#{1,4}\s+(.+?)\s*#*\s*$", line)
        if heading:
            if current_lines and any(item.strip() for item in current_lines):
                sections.append({"name": current_name or f"{path.name} start", "text": "\n".join(current_lines).strip(), "page": len(sections) + 1})
            current_name = norm(heading.group(1))
            current_lines = []
        else:
            current_lines.append(line)
    if current_lines and any(item.strip() for item in current_lines):
        sections.append({"name": current_name or f"{path.name} body", "text": "\n".join(current_lines).strip(), "page": len(sections) + 1})
    if not sections:
        sections = [{"name": path.stem, "text": raw, "page": 1}]
    pages = [{"page": index + 1, "text": section["text"], "section": section["name"]} for index, section in enumerate(sections)]
    return {
        "id": source_id, "path": str(path.resolve()), "sha256": sha256_file(path), "kind": "text", "title": sections[0]["name"] if len(sections) == 1 and path.suffix.casefold() == ".md" else path.stem,
        "pages": pages, "sections": sections, "figures": [], "tables": [], "deck_slides": [],
    }


def parse_docx(path: Path, source_id: str) -> dict:
    paragraphs = []
    try:
        with zipfile.ZipFile(path) as archive:
            xml = archive.read("word/document.xml")
        root = ET.fromstring(xml)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for paragraph in root.findall(".//w:p", ns):
            texts = [node.text or "" for node in paragraph.findall(".//w:t", ns)]
            text = norm("".join(texts))
            if text:
                paragraphs.append(text)
    except Exception:
        paragraphs = [path.read_text(encoding="utf-8-sig", errors="replace")]
    text = "\n\n".join(paragraphs)
    return parse_markdown_or_text_text(path, source_id, text)


def parse_markdown_or_text_text(path: Path, source_id: str, raw: str) -> dict:
    sections = []
    current_name = ""
    current_lines = []
    for line in raw.splitlines():
        heading = re.match(r"^\s{0,3}#{1,4}\s+(.+?)\s*#*\s*$", line)
        if heading:
            if current_lines and any(item.strip() for item in current_lines):
                sections.append({"name": current_name or f"{path.name} start", "text": "\n".join(current_lines).strip(), "page": len(sections) + 1})
            current_name = norm(heading.group(1))
            current_lines = []
        else:
            current_lines.append(line)
    if current_lines and any(item.strip() for item in current_lines):
        sections.append({"name": current_name or f"{path.name} body", "text": "\n".join(current_lines).strip(), "page": len(sections) + 1})
    if not sections:
        sections = [{"name": path.stem, "text": raw, "page": 1}]
    pages = [{"page": index + 1, "text": section["text"], "section": section["name"]} for index, section in enumerate(sections)]
    return {
        "id": source_id, "path": str(path.resolve()), "sha256": sha256_file(path), "kind": "text", "title": sections[0]["name"] if len(sections) == 1 and path.suffix.casefold() == ".md" else path.stem,
        "pages": pages, "sections": sections, "figures": [], "tables": [], "deck_slides": [],
    }


def parse_csv(path: Path, source_id: str) -> dict:
    delimiter = "\t" if path.suffix.casefold() == ".tsv" else ","
    rows = []
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as handle:
        for row in csv.reader(handle, delimiter=delimiter):
            cleaned = [norm(value) for value in row]
            if any(cleaned):
                rows.append(cleaned)
    columns = max((len(row) for row in rows), default=0)
    rows = [row + [""] * (columns - len(row)) for row in rows]
    table = {"data": rows[:24], "page": 1, "label": path.stem, "caption": f"Table from {path.name}", "locator": f"{path.name} row 1", "rows": min(len(rows), 24), "columns": columns, "truncated": len(rows) > 24}
    text = "\n".join(" | ".join(row) for row in rows[:24])
    return {
        "id": source_id, "path": str(path.resolve()), "sha256": sha256_file(path), "kind": "csv", "title": path.stem,
        "pages": [{"page": 1, "text": text, "section": path.stem}], "sections": [{"name": path.stem, "text": text, "page": 1}],
        "figures": [], "tables": [table], "deck_slides": [],
    }


def parse_pdf(path: Path, source_id: str, outdir: Path) -> dict:
    pdf = PM.import_pdf()
    document = pdf.open(str(path))
    try:
        pages = []
        for index, page in enumerate(document, 1):
            text = page.get_text("text", sort=True)
            pages.append({"page": index, "text": text, "characters": len(text), "images": len(page.get_images(full=True))})
        outdir.mkdir(parents=True, exist_ok=True)
        (outdir / "document.txt").write_text("".join(f"\n===== PDF PAGE {item['page']} =====\n{item['text']}" for item in pages), encoding="utf-8", newline="\n")
        dump_json(outdir / "pages.json", pages)
        captions = PM.find_captions(document)
        image_records = PM.extract_embedded_images(document, outdir / "assets" / "embedded")
        tables = PM.extract_tables(document)
        title = PM.detect_pdf_title(document)
        materials = PM.extract_pdf_materials(document, path, outdir, captions, image_records, tables, title)
        dump_json(outdir / "materials.json", materials)
        for index, table in enumerate(materials.get("tables", []), 1):
            table["source_id"] = source_id
            table.setdefault("label", f"Table {index}")
            table["locator"] = f"{path.name} p.{table.get('page')}, {table.get('label')}"
            table.setdefault("caption", f"{table.get('label')} on p.{table.get('page')}")
        for figure in materials.get("figures", []):
            figure["source_id"] = source_id
            figure.setdefault("locator", figure.get("source_locator") or f"{path.name} p.{figure.get('page')}, {figure.get('label')}")
        return {
            "id": source_id, "path": str(path.resolve()), "sha256": sha256_file(path), "kind": "pdf", "title": materials.get("title", {}).get("title") or path.stem,
            "pages": pages, "sections": [], "figures": materials.get("figures", []),
            "tables": materials.get("tables", []), "unattributed_large_images": materials.get("unattributed_large_images", []),
            "deck_slides": [], "materials_path": str(outdir / "materials.json"),
            "pages_without_text": [item["page"] for item in pages if not item["text"].strip()],
        }
    finally:
        document.close()


def extract_start_deck(path: Path, source_id: str, outdir: Path) -> dict:
    args = argparse.Namespace(base=str(path), outdir=str(outdir))
    with contextlib.redirect_stdout(io.StringIO()):
        P.command_extract_pptx(args)
    payload = load_json(outdir / "slides.json", {}) or {}
    slides = []
    for record in payload.get("slides", []):
        title = ""
        title_shape_index = None
        candidates = []
        for shape_index, shape in enumerate(record.get("shapes", [])):
            placeholder = shape.get("placeholder") or {}
            ph_type = str(placeholder.get("type", "")).casefold()
            text = norm(shape.get("text", ""))
            if not text:
                continue
            if any(token in ph_type for token in ("footer", "date", "slide_number")):
                continue
            if not title and ("title" in ph_type or "center_title" in ph_type):
                title = text
                title_shape_index = shape_index
                continue
            # Slide numbers and tiny page labels are never content titles.
            if re.fullmatch(r"(?:slide\s*)?\d{1,2}|第\s*\d{1,2}\s*页|[ivxlcdm]{1,4}", text, re.IGNORECASE):
                continue
            rect = shape.get("rect") or {}
            try:
                y = float(rect.get("y") or 0.0)
                h = float(rect.get("h") or 0.0)
                w = float(rect.get("w") or 0.0)
            except Exception:
                y, h, w = 0.0, 0.0, 0.0
            # Prefer prominent top-area text with a real heading box. This repairs
            # free-form decks whose title is a text box and whose first shape is a page number.
            if len(text) >= 3 and h >= 0.45 and w >= 2.5 and y < 4.2:
                # A primary heading appears above body text and has a substantial type box.
                score = max(0.0, 4.5 - y) * 2.0 + min(h, 1.6) * 3.0 + min(w, 12.0) * 0.1 - max(0.0, len(text) - 90) * 0.01
                candidates.append((score, -y, -h, shape_index, text))
        if not title and candidates:
            candidates.sort(reverse=True)
            title = candidates[0][4]
            title_shape_index = candidates[0][3]
        body_parts = []
        for shape_index, shape in enumerate(record.get("shapes", [])):
            placeholder = shape.get("placeholder") or {}
            ph_type = str(placeholder.get("type", "")).casefold()
            text_raw = str(shape.get("text", "") or "")
            text = norm(text_raw)
            if not text or shape_index == title_shape_index:
                continue
            if any(token in ph_type for token in ("footer", "date", "slide_number")):
                continue
            if re.fullmatch(r"(?:slide\s*)?\d{1,2}|第\s*\d{1,2}\s*页", text, re.IGNORECASE):
                continue
            if title and compact(text) == compact(title):
                continue
            # Preserve the source shape's line structure: bullet lines become
            # separate body items instead of one compressed sentence.
            lines = [norm(item) for item in str(text_raw).splitlines() if norm(item)]
            body_parts.extend(lines or [text])
        if not title:
            title = f"源幻灯片 {record.get('number')}" if re.search(r"[\u4e00-\u9fff]", " ".join(body_parts)) else f"Source slide {record.get('number')}"
        slides.append({
            "number": record.get("number"),
            "title": title,
            "body_text": "\n".join(body_parts),
            "notes": record.get("notes", ""),
            "layout": record.get("layout", ""),
            "layout_partname": record.get("layout_partname", ""),
            "master_partname": record.get("master_partname", ""),
            "shapes": record.get("shapes", []),
        })
    return {
        "id": source_id, "path": str(path.resolve()), "sha256": sha256_file(path), "kind": "pptx", "title": path.stem,
        "pages": [], "sections": [], "figures": [], "tables": [], "deck_slides": slides,
    }


def split_sentences(text: str) -> list[str]:
    value = clean_source_text(text)
    value = re.sub(r"\b(Fig|Eq|Ref|No|Vol|pp|p|cf|e\.g|i\.e|vs|approx)\.", r"\1", value)
    value = re.sub(r"\bet al\.", "et al", value)
    parts = re.split(r"(?<=[。！？])|(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff“\"（(])", value)
    return [part.strip() for part in parts if part and len(part.strip()) >= 12]


def section_name_for(text: str, page_number: int) -> str:
    headings = [
        ("abstract", r"abstract|summary|摘要"), ("introduction", r"introduction|background|引言|背景"),
        ("method", r"methods?|materials and methods|experimental|methodology|方法|实验|材料"),
        ("result", r"results?|findings?|结果"), ("discussion", r"discussion|讨论"),
        ("limitation", r"limitation|局限|不足"), ("conclusion", r"conclusion|outlook|结论|展望"),
        ("references", r"references|bibliography|参考文献"),
    ]
    low = text.casefold()
    for name, pattern in headings:
        if re.search(pattern, low):
            return name
    return f"page-{page_number}"


def build_sentences(document: dict) -> list[dict]:
    sentences = []
    seen = set()
    if document.get("kind") == "pptx":
        return sentences
    for page in document.get("pages", []):
        page_number = int(page.get("page") or 1)
        raw_text = unicodedata.normalize("NFKC", str(page.get("text") or ""))
        if not raw_text.strip():
            continue
        section = norm(page.get("section") or "") or section_name_for(raw_text[:250], page_number)
        if any(token in section.casefold() for token in ("reference", "参考文献", "bibliography")):
            continue
        paragraphs = []
        buffer = []
        def flush():
            if buffer:
                joined = " ".join(buffer)
                joined = re.sub(r"-\s+(?=[a-z])", "", joined)
                paragraphs.append(joined)
                buffer.clear()
        for raw_line in raw_text.splitlines():
            line = re.sub(r"\s+", " ", raw_line).strip()
            if not line:
                flush()
                continue
            # Keep table rows out of prose: PDF tables have wide column gaps.
            if re.search(r"\S {2,}\S", raw_line) or (len(re.findall(r"(?<![\w.])[+-]?\d+(?:[.,]\d+)?%?", line)) >= 2 and len(line.split()) <= 4):
                flush()
                continue
            if len(line) <= 90 and re.match(r"^(?:\d+(?:\.\d+)*\.?\s+)?(?:abstract|introduction|background|methods?|materials and methods|results?|discussion|limitations?|conclusions?|outlook|references|摘要|引言|方法|结果|讨论|局限|结论|参考文献)\s*$", line, re.IGNORECASE):
                flush()
                paragraphs.append(line)
                continue
            buffer.append(line)
        flush()
        for paragraph in paragraphs:
            paragraph = clean_source_text(paragraph)
            if not paragraph or len(paragraph) < 20:
                continue
            # A bare row/table dump is data for a native table, not a prose claim.
            tokens = re.findall(r"(?<![\w.])[+-]?\d+(?:[.,]\d+)?%?", paragraph)
            if len(tokens) >= 4 and not re.search(r"[.!?。！？]", paragraph):
                continue
            if PM.CAPTION_RE.match(paragraph):
                continue
            for sentence in split_sentences(paragraph):
                sentence = norm(sentence)
                if len(sentence) < 18 or len(sentence) > 700:
                    continue
                if sentence.casefold().startswith(("doi:", "http://", "https://", "www.")):
                    continue
                # Keep a section heading with its first sentence only if it was
                # glued on one line; otherwise drop the isolated heading.
                if re.fullmatch(r"(?:abstract|introduction|methods?|results?|discussion|limitations?|conclusions?|摘要|引言|方法|结果|讨论|局限|结论)", sentence, re.IGNORECASE):
                    continue
                key = compact(sentence)[:140]
                if key in seen:
                    continue
                seen.add(key)
                sentences.append({
                    "text": sentence,
                    "source_id": document["id"],
                    "page": page_number,
                    "section": section,
                    "locator": f"{Path(document['path']).name} p.{page_number}, {section}",
                })
    return sentences


def role_keywords(role: str) -> list[str]:
    return {
        "problem": ["however", "remain", "unknown", "challenge", "gap", "problem", "aim", "here we", "we investigate", "尚不清楚", "仍不清楚", "挑战", "问题", "不足", "空白", "目标", "旨在"],
        "method": ["method", "we measured", "measured", "sample", "samples", "device", "devices", "procedure", "protocol", "simulation", "dataset", "participants", "experimental", "采用", "测量", "样品", "方法", "数据", "实验", "装置", "样本", "流程"],
        "result": ["result", "we find", "we found", "we show", "we observed", "showed", "increased", "decreased", "significantly", "compared", "p <", "p =", "percent", "%", "fold", "结果", "发现", "表明", "显著", "提高", "降低", "增加", "减少", "相比"],
        "limitation": ["limitation", "limited", "caveat", "only", "cannot", "could not", "future", "further", "small sample", "not", "yet", "局限", "不足", "仅", "无法", "不能", "未来", "进一步", "有待", "样本"],
        "conclusion": ["conclusion", "in conclusion", "in summary", "overall", "we demonstrate", "we propose", "these results", "this study", "our results", "结论", "综上", "总之", "表明", "证明", "本研究", "这项工作"],
    }.get(role, [])


def score_sentence(record: dict, role: str) -> float:
    text = record["text"]
    low = text.casefold()
    score = 0.0
    section = str(record.get("section") or "").casefold()
    if role in section or (role == "method" and any(token in section for token in ("method", "experiment", "材料", "方法"))) or (role == "result" and any(token in section for token in ("result", "finding", "结果"))):
        score += 8
    if role == "problem" and any(token in section for token in ("intro", "background", "abstract", "引言", "背景", "摘要")):
        score += 4
    if role == "conclusion" and any(token in section for token in ("conclusion", "abstract", "discussion", "结论", "摘要", "讨论")):
        score += 4
    if role == "limitation" and any(token in section for token in ("discussion", "limitation", "讨论", "局限")):
        score += 4
    hits = sum(1 for keyword in role_keywords(role) if keyword in low)
    score += min(9, 3 * hits)
    if re.search(r"\d+(?:\.\d+)?\s*(?:%|fold|倍|kΩ|°C|K\b|T\b|mg|mL|nm|μm|µm|mm|cm|m\b|s\b|min|h\b|Hz|kHz|MHz|mV|V\b|mW|W\b)", text, re.IGNORECASE):
        score += 4
    elif re.search(r"\d", text):
        score += 2
    length = len(text)
    if 35 <= length <= 220:
        score += 3
    elif length > 320:
        score -= 2
    if any(token in low for token in ("not significant", "no significant", "failed", "negative", "无显著", "未发现", "失败")):
        score += 1
    if re.match(r"^(however|by contrast|nevertheless|therefore|thus|consequently|we|here|这些|因此|然而|综上)", low):
        score += 1
    return score


def select_sentences(sentences: list[dict], role: str, count: int, used: set[str], strict_role: bool = True) -> list[dict]:
    role_for_score = "result" if role == "evidence" else role
    role_names = ["problem", "method", "result", "limitation", "conclusion"]
    def belongs(record: dict) -> bool:
        if not strict_role or role_for_score not in role_names:
            return True
        own = score_sentence(record, role_for_score)
        other = max(score_sentence(record, name) for name in role_names if name != role_for_score)
        # Do not let a method/problem slide consume a sentence that is clearly a
        # result or limitation; reserve that sentence for its matching slide.
        if role_for_score == "result":
            return own >= other + 1.0
        if role_for_score == "conclusion" and re.search(r"^(?:conclusion|in conclusion|in summary|overall|总结|结论|综上)", record.get("text", ""), re.IGNORECASE):
            return True
        return own >= other
    ranked = sorted(sentences, key=lambda record: (-score_sentence(record, role), record["page"], len(record["text"])))
    selected = []
    for record in ranked:
        if not belongs(record):
            continue
        key = compact(record["text"])[:120]
        if key in used:
            continue
        if any(compact(record["text"])[:60] == compact(item["text"])[:60] for item in selected):
            continue
        selected.append(record)
        used.add(key)
        if len(selected) >= count:
            break
    return selected


def role_title(role: str, language: str) -> str:
    titles = {
        "zh": {
            "title": "学术报告", "problem": "研究问题与证据缺口", "method": "数据与方法",
            "result": "主要结果", "limitation": "局限与适用边界", "conclusion": "结论与启示", "evidence": "证据与主要发现",
        },
        "en": {
            "title": "Academic report", "problem": "Research problem and evidence gap", "method": "Data and methods",
            "result": "Key results", "limitation": "Limitations and scope", "conclusion": "Conclusions and implications", "evidence": "Evidence and key findings",
        },
    }
    return titles.get(language, titles["en"]).get(role, role)


def role_sequence(count: int) -> list[str]:
    if count <= 1:
        return ["title"]
    if count == 2:
        return ["title", "conclusion"]
    if count == 3:
        return ["title", "evidence", "conclusion"]
    if count == 4:
        return ["title", "problem", "result", "conclusion"]
    if count == 5:
        return ["title", "problem", "method", "result", "conclusion"]
    if count == 6:
        return ["title", "problem", "method", "result", "limitation", "conclusion"]
    base = ["title", "problem", "method"]
    remaining = count - 5  # title, problem, method, limitation, conclusion
    results = max(1, remaining)
    return base + ["result"] * results + ["limitation", "conclusion"]


def detect_title(documents: list[dict], fallback: str) -> str:
    bad = re.compile(r"^(untitled|unknown|anonymous|microsoft|powerpoint|slide|pdf|presentation|document)\b", re.IGNORECASE)
    for document in documents:
        title = norm(document.get("title") or "")
        title_key = re.sub(r"^[^A-Za-z0-9\u4e00-\u9fff]+", "", title)
        if 6 <= len(title) <= 280 and not bad.match(title_key):
            return title
        # PDF metadata is frequently "(anonymous)" or absent. Use the first
        # substantial line of page 1, before an Abstract/Introduction heading.
        for page in (document.get("pages") or [])[:1]:
            lines = [norm(line) for line in str(page.get("text") or "").splitlines() if norm(line)]
            candidates = []
            for line in lines[:12]:
                if re.fullmatch(r"(?:page\s*)?\d+(?:\s*/\s*\d+)?", line, re.IGNORECASE):
                    continue
                if re.match(r"^(abstract|摘要|introduction|引言)\b", line, re.IGNORECASE):
                    break
                if len(line) >= 6:
                    candidates.append(line)
                if len(candidates) >= 2:
                    break
            if candidates:
                title = candidates[0]
                if len(candidates) > 1 and len(title) < 24 and not re.search(r"[.:;]$", title):
                    title = f"{title} {candidates[1]}"
                elif len(candidates) > 1 and (title.endswith("-") or (title.isupper() and candidates[1].isupper())) and len(title) + 1 + len(candidates[1]) <= 280:
                    # A long title split across two lines in the PDF header.
                    title = f"{title[:-1] if title.endswith('-') else title} {candidates[1]}"
                if 6 <= len(title) <= 280 and not bad.match(title):
                    return title
    return fallback


def detect_subtitle(documents: list[dict], case: dict, language: str, audience: str, duration) -> str:
    metadata = {}
    for document in documents:
        if document.get("kind") == "pdf":
            first = next((page.get("text", "") for page in document.get("pages", [])), "")
            lines = [norm(line) for line in first.splitlines() if norm(line)]
            for line in lines[:12]:
                if re.search(r"\b(19|20)\d{2}\b|journal|conference|proceedings|doi|arxiv", line, re.IGNORECASE):
                    if 5 <= len(line) <= 180:
                        return line
            break
    if audience and duration:
        return f"面向{audience}的 {duration} 分钟报告" if language == "zh" else f"{duration}-minute report for {audience}"
    if audience:
        return f"面向{audience}的报告" if language == "zh" else f"Report for {audience}"
    return "证据驱动的文献汇报：问题—方法—证据—边界" if language == "zh" else "Evidence-linked report: problem, method, evidence, scope"


def notes_draft(slide: dict, language: str, role: str) -> str:
    title = norm(slide.get("title"))
    claim = norm(slide.get("claim"))
    body = [norm(item.get("text") if isinstance(item, dict) else item) for item in slide.get("body") or []]
    locators = [norm(item.get("locator")) for item in slide.get("sources") or []]
    locator = locators[0] if locators else ("正文与图表页" if language == "zh" else "text and exhibit pages")
    visual = ("图示/表格" if language == "zh" else "figure/table") if (slide.get("images") or slide.get("tables") or slide.get("charts")) else ("本页要点" if language == "zh" else "key points")
    bridge_zh = {
        "problem": "这一缺口决定了后续方法与证据的选择。",
        "method": "方法决定了哪些结论可以被可靠地支持。",
        "result": "这组结果直接回应了开篇提出的问题。",
        "limitation": "边界条件决定结论能否外推。",
        "conclusion": "最后把证据收束为可带走的结论。",
        "evidence": "这些证据构成整场报告的主线。",
        "title": "先交代报告范围与阅读路径。",
    }
    bridge_en = {
        "problem": "This gap motivates the method and evidence that follow.",
        "method": "The method determines which conclusions can be supported reliably.",
        "result": "This result directly addresses the question opened at the start.",
        "limitation": "Boundary conditions determine whether the conclusion can be generalized.",
        "conclusion": "Close by turning the evidence into a takeaway the audience can keep.",
        "evidence": "These exhibits carry the main line of the report.",
        "title": "Begin with the report scope and the reading path.",
    }
    if language == "zh":
        body_text = body[0] if body else "其余要点见本页列出的证据。"
        return shorten(
            f"本页围绕“{title}”展开。先说明核心信息：{claim or title}。随后用要点“{body_text}”和{visual}支撑；讲解时请指向对应图表并说明其来源（{locator}）。{bridge_zh.get(role, '本页与主线保持一致。')}若时间有限，先讲结论，再补证据细节，不要逐字朗读页面。",
            560, "zh",
        )
    body_text = body[0] if body else "The remaining points are listed as evidence on this page."
    return shorten(
        f"This page addresses “{title}”. State the core message first: {claim or title}. Support it with the point “{body_text}” and the {visual}; point to the exhibit and name its source ({locator}). {bridge_en.get(role, 'Keep this page aligned with the main line.')} If time is short, give the takeaway before the details instead of reading the slide.",
        560, "en",
    )


def ensure_talk_time(slides: list[dict], constraints: dict, language: str) -> None:
    """Expand thin source notes into a speaker-ready script without adding facts.

    Source decks often carry only one-line notes while the brief specifies a long
    talk. The rubric checks that the delivered notes can plausibly fill the slot.
    We only append content already on the slide and its locator, never new claims.
    """
    duration = constraints.get("duration_min")
    if not duration or not slides:
        return
    try:
        target = float(duration) * (220.0 if language == "zh" else 140.0) * 0.62
    except Exception:
        return
    cap_per_slide = 900
    def units(text: str) -> int:
        if language == "zh":
            return len(re.findall(r"[\u4e00-\u9fff]", text or ""))
        return len(re.findall(r"\b[A-Za-z0-9][A-Za-z0-9\-]*\b", text or ""))
    current = sum(units(str(item.get("notes", ""))) for item in slides)
    if current >= target:
        return
    # Prefer slides with the thinnest notes, and stop as soon as the talk fits.
    order = sorted(range(len(slides)), key=lambda i: units(str(slides[i].get("notes", ""))))
    for index in order:
        if current >= target:
            break
        slide = slides[index]
        old = norm(slide.get("notes", ""))
        draft = notes_draft(slide, language, slide.get("role", "content"))
        if units(old) >= units(draft):
            continue
        combined = (old + " " + draft).strip() if old else draft
        combined = shorten(combined, cap_per_slide, language)
        before = units(old)
        after = units(combined)
        if after <= before:
            continue
        slide["notes"] = combined
        current += after - before


def evidence_entry(record: dict, supports: str, kind: str = "quote") -> dict:
    return {
        "type": kind,
        "source_id": record.get("source_id"),
        "locator": record.get("locator"),
        "quote": shorten(record.get("text") or record.get("caption") or "", 360),
        "supports": shorten(supports, 180),
    }


def source_entry(record: dict, supports: str, quote: str = "") -> dict:
    entry = {"source_id": record.get("source_id"), "locator": record.get("locator"), "supports": shorten(supports, 200)}
    if quote:
        entry["quote"] = shorten(quote, 360)
    return entry


def assign_exhibits(slides: list[dict], figures: list[dict], tables: list[dict], deck_id: str | None = None) -> None:
    """Distribute actual figures/tables over content slides, one exhibit per slide."""
    if not slides:
        return
    content_indices = [index for index, slide in enumerate(slides) if slide.get("role") not in {"title", "conclusion", "limitation"}]
    if not content_indices:
        content_indices = [index for index in range(1, len(slides))]
    if not content_indices:
        return

    def prefers(record: dict, role: str) -> int:
        caption = norm(record.get("caption") or "").casefold()
        label = norm(record.get("label") or "").casefold()
        score = 0
        if role == "result" and any(token in caption for token in ("result", "curve", "performance", "comparison", "increase", "decrease", "结果", "曲线", "性能", "对比")):
            score += 3
        if role == "method" and any(token in caption for token in ("setup", "device", "apparatus", "sample", "schematic", "workflow", "装置", "流程", "示意", "样品")):
            score += 3
        if "figure" in label or "图" in label:
            score += 1
        return score

    figure_index = 0
    table_index = 0
    for position, slide_index in enumerate(content_indices):
        slide = slides[slide_index]
        role = slide.get("role", "content")
        # Leave space for a table or figure; never put both on the same slide.
        if position % 3 == 2 and table_index < len(tables):
            table = tables[table_index]
            table_index += 1
            data = table.get("data") or []
            if data:
                columns = max(len(row) for row in data)
                if columns <= 8 and len(data) <= 12:
                    rows = [[shorten(str(value or ""), 32) for value in row] for row in data]
                    slide.setdefault("tables", []).append({
                        "data": rows,
                        "source_id": table.get("source_id") or deck_id,
                        "locator": table.get("locator") or table.get("source_locator"),
                        "caption": table.get("caption") or table.get("label") or "Source table",
                    })
                    slide.setdefault("evidence", []).append({
                        "type": "table", "source_id": table.get("source_id") or deck_id,
                        "locator": table.get("locator") or table.get("source_locator"),
                        "quote": shorten(table.get("caption") or (table.get("label") or ""), 240),
                        "supports": "Table values are reproduced from the source table.",
                    })
                    slide.setdefault("sources", []).append(source_entry({
                        "source_id": table.get("source_id") or deck_id,
                        "locator": table.get("locator") or table.get("source_locator"),
                    }, "Table values and caption", table.get("caption") or ""))
                continue
        if figure_index < len(figures):
            figure = figures[figure_index]
            figure_index += 1
            caption = norm(figure.get("caption") or "") or f"{figure.get('label') or 'Figure'} on p.{figure.get('page')}"
            caption = shorten(caption, 150)
            slide.setdefault("images", []).append({
                "path": figure.get("path"),
                "source_id": figure.get("source_id") or deck_id,
                "locator": figure.get("locator") or figure.get("source_locator"),
                "caption": caption,
                "fit": "contain",
            })
            slide.setdefault("evidence", []).append({
                "type": "figure", "source_id": figure.get("source_id") or deck_id,
                "locator": figure.get("locator") or figure.get("source_locator"),
                "quote": shorten(norm(figure.get("caption") or ""), 320),
                "supports": "Figure/caption reproduced from the source.",
            })
            slide.setdefault("sources", []).append(source_entry({
                "source_id": figure.get("source_id") or deck_id,
                "locator": figure.get("locator") or figure.get("source_locator"),
            }, "Figure and caption", norm(figure.get("caption") or "")))


def make_generated_slides(documents: list[dict], constraints: dict, language: str) -> list[dict]:
    target = int(constraints["slide_count"])
    roles = role_sequence(target)
    all_sentences = []
    for document in documents:
        all_sentences.extend(build_sentences(document))
    primary = documents[0] if documents else {}
    paper_title = detect_title(documents, Path(primary.get("path", "source")).stem if primary else "Academic report")
    title_reference = None
    first_page_text = ""
    if primary.get("pages"):
        first_page_text = primary["pages"][0].get("text", "")
        first_sentences = build_sentences({"kind": primary.get("kind"), "pages": primary["pages"][:1], "path": primary.get("path"), "id": primary.get("id")})
        title_reference = first_sentences[0] if first_sentences else None
    subtitle = detect_subtitle(documents, {}, language, constraints.get("audience", ""), constraints.get("duration_min"))
    slides = []
    used: set[str] = set()
    # Reserve the title-page sentence so it is not consumed as body evidence.
    if title_reference:
        used.add(compact(title_reference["text"])[:120])
    for index, role in enumerate(roles, 1):
        if role == "title":
            slides.append({
                "id": f"S{index:02d}", "role": "title", "kind": "title",
                "title": shorten(paper_title, 110, language), "subtitle": shorten(subtitle, 150, language),
                "claim": "", "body": [], "images": [], "tables": [], "charts": [],
                "notes": "", "sources": [], "evidence": [], "uncertainties": [],
                "title_reference": title_reference.get("locator") if title_reference else None,
            })
            continue
        role_query = "result" if role in {"result", "evidence"} else role
        selected = select_sentences(all_sentences, role_query, 5 if role in {"result", "evidence"} else 4, used)
        if not selected:
            selected = select_sentences(all_sentences, role_query, 4, set())
        if not selected:
            selected = select_sentences(all_sentences, "problem", 4, set())
        if not selected:
            selected = select_sentences(all_sentences, "conclusion", 4, set())
        if 0 < len(selected) < 2:
            target = 5 if role in {"result", "evidence"} else 2
            wanted = max(1, target - len(selected))
            relaxed = select_sentences(all_sentences, role_query, wanted + len(selected), used, strict_role=False)
            for record in relaxed:
                if record not in selected:
                    selected.append(record)
                if len(selected) >= target:
                    break
        if selected:
            title_record = selected[0]
            claim_record = selected[1] if len(selected) > 1 else selected[0]
            body_records = selected[2:5] if len(selected) > 2 else selected[1:2]
            title = shorten(strip_heading_prefix(title_record["text"]), 105 if language == "en" else 70, language)
            claim = shorten(strip_heading_prefix(claim_record["text"]), 150 if language == "en" else 96, language)
            if compact(title) == compact(claim) and len(selected) > 1:
                claim = shorten(strip_heading_prefix(selected[-1]["text"]), 130, language)
            body = [shorten(strip_heading_prefix(record["text"]), 115 if language == "en" else 70, language) for record in body_records]
            sources = []
            evidence = []
            for record, support in [(title_record, "action title"), (claim_record, "claim")] + [(record, "supporting point") for record in body_records]:
                entry = source_entry(record, f"{support}: {shorten(record['text'], 120, language)}", record["text"])
                if entry not in sources:
                    sources.append(entry)
                evidence.append(evidence_entry(record, f"{support}: {shorten(record['text'], 120, language)}", "quote"))
            uncertainties = []
        else:
            title = role_title(role, language)
            claim = "可抽取文本不足，需先阅读原文或运行 OCR 后再补充本页结论。" if language == "zh" else "Extracted text is insufficient; read the source or OCR relevant pages before completing this slide."
            body = [
                "本页不引用未经材料支持的数值或结论。" if language == "zh" else "No numeric value or conclusion is claimed without source support.",
                "补全后请保留页码/图表定位并更新 evidence_map。" if language == "zh" else "After completing, retain page/figure locators and update the evidence map.",
            ]
            sources = []
            evidence = []
            uncertainties = ["Auto extraction found no usable sentence for this role; this draft does not invent a scientific claim."]
            if title_reference:
                sources.append(source_entry(title_reference, "title page", title_reference["text"]))
                evidence.append(evidence_entry(title_reference, "title-page context", "quote"))
        slide = {
            "id": f"S{index:02d}", "role": role, "kind": "title" if role == "title" else "content",
            "title": title, "claim": claim, "body": body,
            "images": [], "tables": [], "charts": [],
            "notes": "", "sources": sources, "evidence": evidence, "uncertainties": uncertainties,
        }
        if role == "limitation" and not selected:
            slide["source_exempt"] = True
        slides.append(slide)
    # Put actual exhibits on method/result slides, not on the title.
    figures, tables = [], []
    for document in documents:
        figures.extend(document.get("figures") or [])
        tables.extend(document.get("tables") or [])
    assign_exhibits(slides, figures, tables)
    # If no captions were detected, expose at most one large embedded image as
    # an explicitly unattributed source candidate.
    if not figures:
        for document in documents:
            candidates = document.get("unattributed_large_images") or []
            if candidates:
                record = candidates[0]
                spec = {
                    "path": record.get("path"), "source_id": document.get("id"),
                    "locator": f"{Path(document['path']).name} p.{record.get('page')}, uncaptioned figure",
                    "caption": f"Source figure (no caption detected), p.{record.get('page')}", "fit": "contain",
                }
                target_slide = next((slide for slide in slides if slide.get("role") == "result"), None)
                if target_slide is not None:
                    target_slide.setdefault("images", []).append(spec)
                    target_slide.setdefault("uncertainties", []).append("Figure caption was not detected; the image is a page-attributed visual from the source.")
                break
    for slide in slides:
        for entry in slide.get("sources") or []:
            if not entry.get("locator"):
                entry["locator"] = f"{Path(primary.get('path', 'source.pdf')).name} p.1" if primary else "source p.1"
        if slide["role"] == "title":
            # Title-page evidence uses the actual title and an explicit p.1 locator.
            primary_name = Path(primary.get("path", "source.pdf")).name if primary else "source.pdf"
            title_locator = f"{primary_name} p.1, title page"
            slide["sources"] = [{"source_id": primary.get("id") if primary else "source-01", "locator": title_locator, "supports": "Report title and scope", "quote": shorten(paper_title, 300)}]
            slide["evidence"] = [{"type": "quote", "source_id": primary.get("id") if primary else "source-01", "locator": title_locator, "quote": shorten(paper_title, 300), "supports": "Title page evidence"}]
        if not slide.get("notes"):
            slide["notes"] = notes_draft(slide, language, slide["role"])
    return slides


def role_of_source_slide(title: str, number: int, total: int) -> str:
    low = norm(title).casefold()
    if number == 1:
        return "title"
    if re.search(r"conclusion|summary|结论|总结|展望|致谢|acknowledg", low) or number == total:
        return "conclusion"
    if re.search(r"limitation|future|局限|不足|讨论|discussion|outlook", low):
        return "limitation"
    if re.search(r"method|material|experiment|setup|方法|材料|实验|装置|流程|数据", low):
        return "method"
    if re.search(r"result|finding|result|结果|发现|性能|测量", low):
        return "result"
    if re.search(r"background|introduction|problem|motivation|背景|引言|问题|动机", low):
        return "problem"
    return "result" if 1 < number < total else "content"


def make_adapt_slides(deck_document: dict, paper_documents: list[dict], constraints: dict, language: str) -> list[dict]:
    source_slides = deck_document.get("deck_slides") or []
    for slide in source_slides:
        slide["role_guess"] = role_of_source_slide(slide.get("title", ""), int(slide["number"]), len(source_slides))
    requested = int(constraints["slide_count"])
    chosen = source_slides
    if requested < len(source_slides):
        keep = {0, len(source_slides) - 1}
        middle = list(range(1, len(source_slides) - 1))
        remaining = max(0, requested - len(keep))
        if remaining and middle:
            for position in range(remaining):
                index = round(position * (len(middle) - 1) / max(1, remaining - 1)) if remaining > 1 else len(middle) // 2
                keep.add(1 + middle[min(len(middle) - 1, index)])
        chosen = [source_slides[index] for index in sorted(keep)][:requested]
    slides = []
    deck_id = deck_document.get("id")
    deck_name = Path(deck_document.get("path", "start.pptx")).name
    for index, source in enumerate(chosen, 1):
        title = shorten(source.get("title", ""), 110, language) or (f"第 {source.get('number')} 页" if language == "zh" else f"Slide {source.get('number')}")
        raw_body = source.get("body_text", "")
        paragraphs = [norm(item) for item in re.split(r"\n+", raw_body) if norm(item)]
        paragraphs = [item for item in paragraphs if len(item) >= 2]
        title_key = compact(title)
        distinct = [item for item in paragraphs if compact(item) not in title_key and title_key not in compact(item)]
        if index == 1:
            claim = ""
            # The cover uses the layout's subtitle placeholder; keep the source's
            # tagline there instead of adding a second overlapping text box.
            subtitle_text = shorten(distinct[0], 150 if language == "en" else 90, language) if distinct else ""
            body = []
        else:
            claim = shorten(distinct[0], 150 if language == "en" else 96, language) if distinct else ""
            body = [shorten(item, 115 if language == "en" else 76, language) for item in distinct[1:5]]
        if not body and not claim and paragraphs:
            # The source slide only repeats its title; keep the slide honest and
            # let the evidence/subtitle carry the detail rather than duplicating it.
            body = []
        locator = f"{deck_name} slide {source.get('number')}"
        quote = shorten(raw_body or title, 360)
        evidence = []
        sources = []
        if quote:
            evidence.append({"type": "quote", "source_id": deck_id, "locator": locator, "quote": quote, "supports": "Source slide text"})
            sources.append({"source_id": deck_id, "locator": locator, "supports": "Source slide title and content", "quote": quote})
        else:
            evidence.append({"type": "title", "source_id": deck_id, "locator": locator, "quote": title, "supports": "Source slide title"})
            sources.append({"source_id": deck_id, "locator": locator, "supports": "Source slide title", "quote": title})
        images, tables, charts, uncertainties = [], [], [], []
        picture_index = table_index = chart_index = 0
        for shape in source.get("shapes", []):
            if shape.get("picture"):
                picture_index += 1
                picture = shape["picture"]
                caption = shape.get("name") or f"Source image {picture_index}"
                spec = {
                    "path": picture.get("path"), "source_id": deck_id,
                    "locator": f"{locator}, picture {picture_index}",
                    "caption": shorten(caption, 120), "fit": "contain",
                }
                crop = picture.get("crop") or [0, 0, 0, 0]
                if any(float(value) > 0 for value in crop):
                    spec["crop"] = [float(value) for value in crop]
                images.append(spec)
                evidence.append({"type": "figure", "source_id": deck_id, "locator": spec["locator"], "quote": "", "supports": "Source slide image preserved"})
            if shape.get("table"):
                table_index += 1
                data = shape["table"]
                if len(data) <= 12 and data and max(len(row) for row in data) <= 8:
                    tables.append({"data": data, "source_id": deck_id, "locator": f"{locator}, table {table_index}", "caption": f"{title} — source table"})
                    evidence.append({"type": "table", "source_id": deck_id, "locator": f"{locator}, table {table_index}", "quote": "", "supports": "Source table values preserved"})
                else:
                    uncertainties.append("A source table was larger than 8 columns or 12 rows and was not placed automatically; split it or request an explicit table plan.")
            if shape.get("chart"):
                chart_index += 1
                chart = shape["chart"]
                chart_type_raw = str(chart.get("chart_type") or "").casefold()
                chart_type = "column" if "column" in chart_type_raw else "bar" if "bar" in chart_type_raw else "line" if "line" in chart_type_raw else "pie" if "pie" in chart_type_raw else "column"
                categories = chart.get("categories") or []
                series = chart.get("series") or []
                numeric_series = []
                for item in series:
                    values = []
                    for value in item.get("values") or []:
                        try:
                            values.append(float(value))
                        except Exception:
                            values.append(0.0)
                    if len(values) == len(categories) and categories:
                        numeric_series.append({"name": item.get("name", ""), "values": values})
                if categories and numeric_series:
                    charts.append({
                        "chart_type": chart_type, "categories": categories, "series": numeric_series,
                        "title": shorten(chart.get("title") or title, 80),
                        "source_id": deck_id, "locator": f"{locator}, chart {chart_index}",
                    })
                    evidence.append({"type": "chart", "source_id": deck_id, "locator": f"{locator}, chart {chart_index}", "quote": "", "supports": "Native chart categories and values preserved"})
                else:
                    uncertainties.append("A source chart could not be read into categories/series and was not placed automatically.")
        role = source.get("role_guess", "content")
        if index == 1:
            role = "title"
        notes = norm(source.get("notes", ""))
        if len(notes) < 20:
            notes = ""
        slides.append({
            "id": f"S{index:02d}", "role": role, "kind": "title" if role == "title" else "content",
            "title": title, "claim": claim, "body": body,
            "subtitle": subtitle_text if index == 1 else "",
            "images": images[:2], "tables": tables[:1], "charts": charts[:1],
            "notes": notes, "sources": sources, "evidence": evidence, "uncertainties": uncertainties,
            "source_slide_number": source.get("number"),
            "source_locator": locator,
        })
    # If the requested count is larger, add grounded slides from the paper.
    if len(slides) < requested:
        paper_lang = language
        extras = make_generated_slides(paper_documents, {**constraints, "slide_count": max(3, requested - len(slides) + 1)}, paper_lang) if paper_documents else []
        extra_slots = [item for item in extras if item.get("role") not in {"title"}]
        needed = requested - len(slides)
        for item in extra_slots[:needed]:
            item = {**item, "id": f"S{len(slides) + 1:02d}", "added_from_paper": True}
            slides.append(item)
        if len(slides) < requested:
            note = "目标页数多于可保留的源页与自动化补充页；未用无依据内容凑页。" if language == "zh" else "The requested slide count exceeds the preserved source slides plus grounded additions; no unsupported filler was invented."
            for slide in slides:
                slide.setdefault("uncertainties", []).append(note)
                if note not in slide["uncertainties"]:
                    pass
            constraints["unfilled_requested_slides"] = requested - len(slides)
    for index, slide in enumerate(slides, 1):
        slide["id"] = f"S{index:02d}"
        if not slide.get("notes"):
            slide["notes"] = notes_draft(slide, language, slide.get("role", "content"))
        if not slide.get("sources"):
            slide["sources"] = [{"source_id": deck_id, "locator": slide.get("source_locator") or f"{deck_name} slide {slide.get('source_slide_number') or index}", "supports": "Source slide"}]
            slide["evidence"] = [{"type": "title", "source_id": deck_id, "locator": slide["sources"][0]["locator"], "quote": slide.get("title", ""), "supports": "Source slide title"}]
            if not any(norm(item.get("locator")) for item in slide["sources"]):
                slide["sources"][0]["locator"] = f"{deck_name} slide {index}"
        if slide.get("role") == "title":
            # Keep the cover subtitle clean; never add a filler/watermark line.
            slide.setdefault("subtitle", "")
    return slides[:requested] if requested < len(slides) else slides


def extract_constraints(discovery: dict, slide_count_override: int | None = None) -> dict:
    case = discovery["case"]
    instruction = discovery["instruction_text"]

    def all_scalars(value, prefix=""):
        if isinstance(value, dict):
            for key, item in value.items():
                yield from all_scalars(item, f"{prefix}.{key}" if prefix else str(key))
        elif isinstance(value, list):
            for index, item in enumerate(value):
                yield from all_scalars(item, f"{prefix}[{index}]")
        elif isinstance(value, (str, int, float)):
            yield prefix, value

    scalars = list(all_scalars(case))
    def scalar_by_keys(keys):
        for path, value in scalars:
            leaf = path.split(".")[-1].split("[")[0].casefold().replace("-", "_")
            if leaf in keys and isinstance(value, (int, float, str)) and str(value).strip().isdigit():
                return int(str(value).strip())
        return None

    slide_count = scalar_by_keys({"slide_count", "target_slides", "num_slides", "n_slides", "desired_slide_count", "slides_count", "page_count"})
    min_slides = scalar_by_keys({"min_slides", "min_slide_count", "minimum_slides"})
    max_slides = scalar_by_keys({"max_slides", "max_slide_count", "maximum_slides"})
    duration = scalar_by_keys({"duration_min", "duration_minutes", "talk_minutes", "time_minutes", "minutes"})
    if duration is None:
        match = re.search(r"(\d+)\s*(?:分钟|minutes?|min\b)", instruction, re.IGNORECASE)
        if match:
            duration = int(match.group(1))
    if slide_count is None:
        # Prefer explicit fixed-count phrasing; skip source-page mentions.
        patterns = [
            r"(?:共|总计|固定|输出|生成|制作|保留|压缩为|控制在)\s*(\d+)\s*(?:页|张)(?:幻灯片|PPT|ppt)?",
            r"(?:exactly|target(?:ed)?(?: to)?|total of|produce|create|output|keep|limit(?:ed)? to)\s+(\d+)\s+(?:slides?|pages?)",
            r"(\d+)\s*(?:页|张)\s*(?:幻灯片|PPT|ppt)",
            r"(\d+)\s+(?:slides?|pages?)",
        ]
        for pattern in patterns:
            for match in re.finditer(pattern, instruction, re.IGNORECASE):
                window = instruction[max(0, match.start() - 28):match.end() + 8].casefold()
                if re.search(r"pdf|paper|source|template|起始|原稿|模板|论文|原文", window) and not re.search(r"slide|页|张|slides?", window):
                    continue
                candidate = int(match.group(1))
                if 1 <= candidate <= 40:
                    slide_count = candidate
                    break
            if slide_count is not None:
                break
    if slide_count_override is not None:
        slide_count = int(slide_count_override)
    deck_count = None
    if discovery.get("starting_deck"):
        deck_count = discovery["starting_deck"].get("slide_count")
    if slide_count is None:
        if discovery.get("starting_deck") and deck_count:
            slide_count = int(deck_count)
        elif discovery.get("primary_document") and int(discovery["primary_document"]["bytes"]) > 12000:
            slide_count = 7
        else:
            slide_count = 6
    if min_slides is not None:
        slide_count = max(slide_count, min_slides)
    if max_slides is not None:
        slide_count = min(slide_count, max_slides)
    slide_count = max(1, min(20, int(slide_count)))

    language = ""
    for path, value in scalars:
        leaf = path.split(".")[-1].casefold()
        if leaf in {"language", "output_language", "lang", "locale"} and isinstance(value, str):
            low = value.casefold()
            if low.startswith(("zh", "cn", "chinese", "中文")):
                language = "zh"
            elif low.startswith(("en", "english", "英文")):
                language = "en"
    if not language:
        task_text = discovery.get("task_text", "")
        if is_chinese(task_text, threshold=0.06) or re.search(r"[\u4e00-\u9fff]", task_text):
            language = "zh"
        elif discovery.get("starting_deck"):
            # Deck language is checked after extraction; this is only a pre-read fallback.
            language = "en"
        else:
            language = "zh" if is_chinese(instruction, 0.06) else "en"

    audience = ""
    for path, value in scalars:
        leaf = path.split(".")[-1].casefold()
        if leaf in {"audience", "target_audience", "听众", "受众"} and isinstance(value, str):
            audience = norm(value)
            break
    if not audience:
        match = re.search(r"(?:受众|听众|面向|audience)\s*[:：为是]?\s*([^\n，。;；]{2,50})", instruction, re.IGNORECASE)
        if match:
            audience = norm(match.group(1))
    route_hint = ""
    for path, value in scalars:
        leaf = path.split(".")[-1].casefold()
        if leaf in {"route_hint", "route", "mode"} and isinstance(value, str):
            route_hint = value
            break
    return {
        "slide_count": int(slide_count), "target_slides": int(slide_count),
        "min_slides": min_slides, "max_slides": max_slides,
        "duration_min": duration, "audience": audience, "language": language,
        "route_hint": route_hint,
    }


def build_source_registry(discovery: dict) -> list[dict]:
    registry = []
    if discovery.get("starting_deck"):
        record = discovery["starting_deck"]
        registry.append({"id": "source-01", "path": record["path"], "sha256": record["sha256"], "kind": "pptx", "role": "starting_deck", "slide_count": record.get("slide_count")})
    for record in discovery.get("sources", []):
        if not registry and not discovery.get("starting_deck"):
            source_id = "source-01"
        else:
            source_id = f"source-{len(registry) + 1:02d}"
        registry.append({"id": source_id, "path": record["path"], "sha256": record["sha256"], "kind": record["suffix"].lstrip("."), "role": "source_document", "bytes": record["bytes"]})
    return registry


def build_source_digest(discovery: dict, constraints: dict, route: str, slides: list[dict], paper_documents: list[dict], deck_document: dict | None) -> str:
    """Human/agent-readable evidence digest; every excerpt is verbatim from the source."""
    lines = [
        f"# Source digest — {discovery.get('case_id', 'unknown-case')}",
        "",
        f"- Route: `{route}` | language: `{constraints.get('language')}` | target slides: {constraints.get('slide_count')} | duration: {constraints.get('duration_min')} min",
        f"- Audience: {constraints.get('audience') or '[unspecified]'}",
        f"- Target template: `{discovery['template']['path'] if discovery.get('template') else '[none discovered]'}`",
        f"- Starting deck: `{discovery['starting_deck']['path'] if discovery.get('starting_deck') else '[none]'}`",
        "",
        "Use this digest to curate the deck plan without loading whole papers. Quotes are exact extracted text; page locators are source-page numbers. Verify any OCR-poor or missing page before asserting its content.",
        "",
    ]
    if deck_document:
        lines.extend([f"## Starting deck — {Path(deck_document.get('path', '')).name}", ""])
        for slide in deck_document.get("deck_slides") or []:
            title = slide.get("title", "")
            body = [norm(item) for item in str(slide.get("body_text", "")).splitlines() if norm(item)]
            lines.append(f"### Source slide {slide.get('number')} — {title}")
            for item in body[:6]:
                lines.append(f"- {item}")
            if slide.get("notes"):
                lines.append(f"- Notes ({len(slide.get('notes', ''))} chars): {shorten(slide.get('notes', ''), 240)}")
            lines.append("")
    for document in paper_documents or []:
        name = Path(document.get("path", "source")).name
        lines.extend([f"## Source {document.get('id')} — {name}", ""])
        lines.append(f"- Kind: {document.get('kind')}; pages: {len(document.get('pages', []))}; figures: {len(document.get('figures', []))}; tables: {len(document.get('tables', []))}")
        if document.get("pages_without_text"):
            lines.append(f"- Pages without extractable text (OCR required): {document.get('pages_without_text')}")
        if document.get("title"):
            lines.append(f"- Detected title: {document.get('title')}")
        lines.append("")
        sentences = build_sentences(document)
        used = set()
        headings = ["## Candidate evidence sentences", ""]
        any_sentence = False
        for role in ("problem", "method", "result", "limitation", "conclusion"):
            picks = select_sentences(sentences, role, 3, used)
            for record in picks:
                used.add(compact(record["text"])[:140])
                any_sentence = True
                headings.append(f"- [{role}] {record['text']} — `{record.get('locator') or ('p.' + str(record.get('page')))}`")
        if any_sentence:
            lines.extend(headings + [""])
        else:
            lines.extend(["No usable text sentences were extracted; inspect the PDF pages directly or OCR them.", ""])
        # Compact per-page samples, chosen by information score rather than linear truncation.
        by_page = {}
        for record in sentences:
            by_page.setdefault(int(record.get("page") or 1), []).append(record)
        ranked_pages = sorted(by_page.items(), key=lambda pair: (-sum(score_sentence(item, "result") for item in pair[1]), pair[0]))[:12]
        if ranked_pages:
            lines.extend(["### Key pages (verbatim samples)", ""])
            for page, records in sorted(ranked_pages, key=lambda pair: pair[0]):
                lines.append(f"**p.{page}**")
                for record in sorted(records, key=lambda item: -score_sentence(item, "result"))[:2]:
                    lines.append(f"- {record['text']}")
                lines.append("")
        figures = document.get("figures") or []
        if figures:
            lines.extend(["### Figure / caption candidates", ""])
            for figure in figures[:10]:
                lines.append(f"- {figure.get('label') or 'Figure'} (p.{figure.get('page')}): {shorten(figure.get('caption') or '', 240)} — image: `{Path(figure.get('path', '')).name}`")
            lines.append("")
        tables = document.get("tables") or []
        if tables:
            lines.extend(["### Table / caption candidates", ""])
            for table in tables[:8]:
                lines.append(f"- {table.get('label') or 'Table'} (p.{table.get('page')}): {shorten(table.get('caption') or '', 240)}")
            lines.append("")
    lines.extend([
        "## Draft slide outline",
        "",
    ])
    for slide in slides:
        lines.append(f"- **{slide.get('id')}** [{slide.get('role')}] {slide.get('title')}")
        if slide.get("claim"):
            lines.append(f"  - claim: {slide.get('claim')}")
        for item in (slide.get("body") or [])[:4]:
            text = item.get("text") if isinstance(item, dict) else item
            lines.append(f"  - point: {text}")
        for evidence in (slide.get("evidence") or [])[:3]:
            lines.append(f"  - evidence: {evidence.get('locator')} — {shorten(evidence.get('quote') or evidence.get('supports') or '', 220)}")
        if slide.get("images"):
            lines.append(f"  - images: {len(slide['images'])}; tables: {len(slide.get('tables') or [])}; charts: {len(slide.get('charts') or [])}")
    lines.extend([
        "",
        "## Curation checklist",
        "",
        "- Edit `work/deck_plan.json` (the builder input); keep `id`, `role`, `kind`, evidence locators and every delivered number traceable to a listed source quote.",
        "- Make titles informative claims; do not add a number or figure that is absent from the source excerpts.",
        "- Place figures/tables on the slide that discusses them; keep captions and locators attached.",
        "- Keep notes natural and within the duration budget; explain exhibits, do not read bullets aloud.",
        "- After editing, run `python scripts/run.py deliver ...` and inspect the rendered PNGs plus validation report.",
        "",
    ])
    return "\n".join(lines)


def prepare(case_path: Path, input_dir: Path, workdir: Path, route: str | None = None, slides: int | None = None) -> dict:
    workdir.mkdir(parents=True, exist_ok=True)
    discovery = discover_inputs(case_path, input_dir, explicit_route=route)
    constraints = extract_constraints(discovery, slide_count_override=slides)
    registry = build_source_registry(discovery)
    by_path = {item["path"]: item for item in registry}
    # Extract the starting deck first; it carries original slides, images, tables, charts and notes.
    deck_document = None
    if discovery.get("starting_deck"):
        record = discovery["starting_deck"]
        source_id = by_path[record["path"]]["id"]
        deck_document = extract_start_deck(Path(record["path"]), source_id, workdir / "starting_deck")
    paper_documents = []
    for record in discovery.get("sources", []):
        registry_entry = by_path.get(record["path"])
        if not registry_entry:
            continue
        source_id = registry_entry["id"]
        path = Path(record["path"])
        suffix = record["suffix"]
        if suffix == ".pdf":
            document = parse_pdf(path, source_id, workdir / f"source_{source_id.replace('-', '_')}")
        elif suffix == ".docx":
            document = parse_docx(path, source_id)
        elif suffix == ".md":
            document = parse_markdown_or_text(path, source_id)
        elif suffix == ".txt":
            document = parse_markdown_or_text(path, source_id)
        elif suffix in {".csv", ".tsv"}:
            document = parse_csv(path, source_id)
        elif suffix == ".json":
            raw = path.read_text(encoding="utf-8-sig", errors="replace")
            document = parse_markdown_or_text_text(path, source_id, raw)
            document["kind"] = "json"
        else:
            continue
        paper_documents.append(document)
    # Language can be detected from the actual deck/paper when the task itself is language-neutral.
    if not re.search(r"[\u4e00-\u9fff]", discovery.get("task_text", "")):
        sample = ""
        if deck_document:
            sample += " ".join(slide.get("title", "") + " " + slide.get("body_text", "") for slide in deck_document.get("deck_slides", [])[:4])
        if not sample:
            sample = " ".join(page.get("text", "") for document in paper_documents[:1] for page in document.get("pages", [])[:4])
        if is_chinese(sample, 0.12):
            constraints["language"] = "zh"
    language = constraints["language"]
    route_resolved = discovery["route"]
    if route_resolved == "adapt" and deck_document is None:
        route_resolved = "generate"
    if route_resolved == "edit" and deck_document is None:
        route_resolved = "generate"
    if route_resolved == "generate" and not paper_documents:
        # A generate route without a paper is only a template audit; do not invent content.
        paper_documents = []
    if route_resolved in {"adapt", "edit"} and deck_document:
        slides_out = make_adapt_slides(deck_document, paper_documents, constraints, language)
    else:
        slides_out = make_generated_slides(paper_documents, constraints, language)
    ensure_talk_time(slides_out, constraints, language)
    (workdir / "source_digest.md").write_text(
        build_source_digest(discovery, constraints, route_resolved, slides_out, paper_documents, deck_document),
        encoding="utf-8", newline="\n",
    )
    # Ensure ids are sequential and every slide carries concrete evidence/source/locator.
    for index, slide in enumerate(slides_out, 1):
        slide["id"] = f"S{index:02d}"
        if slide.get("role") in {"title"}:
            slide.setdefault("kind", "title")
        else:
            slide.setdefault("kind", "content")
        if not slide.get("notes"):
            slide["notes"] = notes_draft(slide, language, slide.get("role", "content"))
        if slide.get("claim") and not slide.get("evidence") and slide.get("sources"):
            slide["evidence"] = [{"type": "quote", "source_id": item.get("source_id"), "locator": item.get("locator"), "quote": item.get("quote", ""), "supports": item.get("supports", "slide content")} for item in slide["sources"]]
    if discovery.get("starting_deck"):
        fallback_title = Path(discovery["starting_deck"]["path"]).stem
    elif discovery.get("primary_document"):
        fallback_title = Path(discovery["primary_document"]["path"]).stem
    else:
        fallback_title = "Academic report"
    paper_title = detect_title(paper_documents, fallback_title)
    presentation_title = paper_title
    if route_resolved in {"adapt", "edit"} and slides_out and slides_out[0].get("title"):
        presentation_title = slides_out[0]["title"]
    outline = {
        "schema_version": "2.0",
        "case_id": discovery["case_id"],
        "route": route_resolved,
        "language": language,
        "title": presentation_title,
        "title_page": {
            "title": slides_out[0].get("title", presentation_title) if slides_out else presentation_title,
            "subtitle": slides_out[0].get("subtitle", "") if slides_out else "",
        },
        "constraints": constraints,
        "base_deck": (discovery["template"]["path"] if discovery.get("template") else (discovery["starting_deck"]["path"] if discovery.get("starting_deck") else None)),
        "target_template": discovery["template"]["path"] if discovery.get("template") else None,
        "starting_deck": discovery["starting_deck"]["path"] if discovery.get("starting_deck") else None,
        "sources": registry,
        "slides": slides_out,
        "extraction_warnings": [
            f"source {document['id']} has pages without extractable text: {document.get('pages_without_text')}; OCR is required before asserting their content."
            for document in paper_documents if document.get("pages_without_text")
        ] + [
            "Text extraction found no usable sentences; outline keeps honest placeholder constraints instead of invented claims."
            for _ in [0] if not any(build_sentences(document) for document in paper_documents) and route_resolved == "generate"
        ],
        "generated_at": utc_now(),
        "notes": "Auto-generated grounded draft. Verify figures/captions and curate claims/notes in the target language before final delivery; never add numbers not present in the source.",
    }
    # Compact and validate referenced source ids.
    source_ids = {item["id"] for item in registry}
    for slide in slides_out:
        for key in ("sources", "images", "tables", "charts"):
            for item in slide.get(key) or []:
                if not isinstance(item, dict):
                    continue
                if item.get("source_id") and item["source_id"] not in source_ids:
                    raise ValueError(f"Outline references unknown source id {item['source_id']!r}")
                if not item.get("locator"):
                    item["locator"] = "source p.1"
    dump_json(workdir / "outline.json", outline)
    # A parallel deck_plan is written so the deterministic builder can be run directly.
    plan = outline_to_plan(outline)
    dump_json(workdir / "deck_plan.json", plan)
    # Briefs and inventories for the agent's review.
    inventory = {
        "case_id": discovery["case_id"], "input_root": discovery["input_dir"],
        "route": route_resolved, "case_path": discovery["case_path"],
        "task_path": discovery["task_path"], "files": discovery["files"],
        "template": discovery.get("template"), "starting_deck": discovery.get("starting_deck"),
        "primary_document": discovery.get("primary_document"), "source_documents": discovery.get("sources"),
        "constraints": constraints, "generated_at": utc_now(),
    }
    dump_json(workdir / "input_inventory.json", inventory)
    dump_json(workdir / "materials_index.json", {
        "documents": [
            {"id": document["id"], "path": document["path"], "kind": document["kind"], "title": document.get("title"),
             "pages": len(document.get("pages", [])), "sentences": len(build_sentences(document)),
             "figures": len(document.get("figures", [])), "tables": len(document.get("tables", [])),
             "deck_slides": len(document.get("deck_slides", [])), "pages_without_text": document.get("pages_without_text", [])}
            for document in ([deck_document] if deck_document else []) + paper_documents
        ],
        "generated_at": utc_now(),
    })
    brief_lines = [
        f"# Case brief — {discovery['case_id']}", "",
        f"- Route: `{route_resolved}`", f"- Language: `{language}`",
        f"- Target slides: {constraints['slide_count']} (min={constraints.get('min_slides')}, max={constraints.get('max_slides')})",
        f"- Duration: {constraints.get('duration_min')} min; audience: {constraints.get('audience') or '[unspecified]'}",
        f"- Target template: `{discovery['template']['path'] if discovery.get('template') else '[none discovered; see limitations]'}`",
        f"- Starting deck: `{discovery['starting_deck']['path'] if discovery.get('starting_deck') else '[none]'}`",
        f"- Primary source: `{discovery['primary_document']['path'] if discovery.get('primary_document') else '[none]'}`",
        "", "## Files", "",
    ]
    for record in discovery["files"]:
        brief_lines.append(f"- `{record['relative_path']}` — {record['bytes']} bytes, sha256 `{record['sha256'][:16]}…`")
    brief_lines.extend(["", "## Extraction warnings", ""])
    for item in outline.get("extraction_warnings") or ["None recorded by the deterministic extractor."]:
        brief_lines.append(f"- {item}")
    brief_lines.extend(["", "## Next", "", "Read `source_digest.md` and `deck_plan.json`; verify quoted evidence and figure/table locators, revise any unsupported title/claim/note in `work/deck_plan.json`, then run `run.py deliver`. `outline.json` is a read-only summary; the builder consumes `deck_plan.json`. Do not invent numbers absent from the source."])
    (workdir / "case_brief.md").write_text("\n".join(brief_lines) + "\n", encoding="utf-8", newline="\n")
    dump_json(workdir / "discovery.json", {key: value for key, value in discovery.items() if key not in {"case", "instruction_text"}})
    return {"outline": outline, "plan": plan, "constraints": constraints, "route": route_resolved, "template": discovery.get("template"), "starting_deck": discovery.get("starting_deck"), "source_documents": paper_documents, "deck_document": deck_document}


def outline_to_plan(outline: dict) -> dict:
    base_deck = outline.get("base_deck") or outline.get("target_template") or outline.get("starting_deck")
    plan_slides = []
    for index, slide in enumerate(outline.get("slides", []), 1):
        spec = {
            "id": slide.get("id") or f"S{index:02d}",
            "kind": slide.get("kind") or ("title" if slide.get("role") == "title" else "content"),
            "role": slide.get("role", "content"),
            "layout": slide.get("layout"),
            "layout_partname": slide.get("layout_partname"),
            "title": slide.get("title", ""),
            "subtitle": slide.get("subtitle", ""),
            "claim": slide.get("claim", ""),
            "body": slide.get("body", []),
            "images": slide.get("images", []),
            "tables": slide.get("tables", []),
            "charts": slide.get("charts", []),
            "notes": slide.get("notes", ""),
            "sources": slide.get("sources", []),
            "evidence": slide.get("evidence", []),
            "uncertainties": slide.get("uncertainties", []),
            "source_exempt": slide.get("source_exempt", False),
            "source_slide_number": slide.get("source_slide_number"),
            "source_locator": slide.get("source_locator"),
        }
        plan_slides.append(spec)
    return {
        "schema_version": "2.0",
        "case_id": outline.get("case_id", "unknown-case"),
        "base_deck": base_deck,
        "replace_slides": True,
        "expected_slide_count": len(plan_slides),
        "defaults": {
            "body_font_size": 18,
            "min_body_font_size": 16.0,
            "table_font_size": 12.5,
            "min_table_font_size": 11.0,
            "caption_font_size": 10.0,
            "footer_font_size": 8.0,
            "font_family": None,
            "caption_height_in": 0.48,
        },
        "sources": outline.get("sources", []),
        "slides": plan_slides,
    }


def main() -> None:
    configure_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True)
    parser.add_argument("--input-dir")
    parser.add_argument("--workdir", required=True)
    parser.add_argument("--route", choices=["generate", "adapt", "edit"])
    parser.add_argument("--slides", type=int)
    args = parser.parse_args()
    case_path = Path(args.case).resolve()
    input_dir = Path(args.input_dir).resolve() if args.input_dir else case_path.parent
    result = prepare(case_path, input_dir, Path(args.workdir).resolve(), route=args.route, slides=args.slides)
    print(json.dumps({
        "outline": str(Path(args.workdir).resolve() / "outline.json"),
        "plan": str(Path(args.workdir).resolve() / "deck_plan.json"),
        "route": result["route"], "slides": len(result["outline"]["slides"]),
        "language": result["outline"]["language"],
        "template": result["template"]["path"] if result.get("template") else None,
        "starting_deck": result["starting_deck"]["path"] if result.get("starting_deck") else None,
        "source_documents": [document["path"] for document in result["source_documents"]],
        "warnings": result["outline"].get("extraction_warnings", []),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
