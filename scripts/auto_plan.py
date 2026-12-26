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


def clean_title(text: str) -> str:
    return re.sub(r"[。！？；;.!?：:，,\s]+$", "", norm(text)).strip()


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
        table_captions = [item for item in captions if item.get("kind") == "table"]
        for index, table in enumerate(materials.get("tables", []), 1):
            table["source_id"] = source_id
            same_page = [item for item in table_captions if int(item.get("page", 0)) == int(table.get("page", 1))]
            if same_page:
                table_bbox = table.get("bbox_pdf_points") or table.get("bbox") or [0, 0, 0, 0]
                table_y = float(table_bbox[1]) if len(table_bbox) >= 4 else 0.0
                above = [item for item in same_page if float(item.get("y1", 0)) <= table_y + 40]
                chosen = min(above or same_page, key=lambda item: abs(float(item.get("y1", 0)) - table_y))
                table["label"] = chosen.get("label") or f"Table {index}"
                table["caption"] = chosen.get("caption") or f"{table['label']} on p.{table.get('page')}"
            else:
                table.setdefault("label", f"Table {index}")
                table.setdefault("caption", f"{table.get('label')} on p.{table.get('page')}")
            table["locator"] = f"{path.name} p.{table.get('page')}, {table.get('label')}"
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
        body_parts = []
        for shape in record.get("shapes", []):
            placeholder = shape.get("placeholder") or {}
            ph_type = str(placeholder.get("type", "")).casefold()
            text = norm(shape.get("text", ""))
            if not text:
                continue
            if not title and ("title" in ph_type or "center_title" in ph_type):
                title = text
            elif any(token in ph_type for token in ("footer", "date", "slide_number")):
                continue
            else:
                body_parts.append(text)
        if not title and body_parts:
            title = body_parts[0]
            body_parts = body_parts[1:]
        if not title:
            title = f"源幻灯片 {record.get('number')}"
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
    caption_corpus = []
    for figure in document.get("figures") or []:
        if norm(figure.get("caption")):
            caption_corpus.append(compact(figure.get("caption")))
    for table in document.get("tables") or []:
        if norm(table.get("caption")):
            caption_corpus.append(compact(table.get("caption")))
    for page in document.get("pages", []):
        page_number = int(page.get("page") or 1)
        raw_text = clean_source_text(page.get("text", ""))
        if not raw_text:
            continue
        section = norm(page.get("section") or "") or section_name_for(raw_text[:250], page_number)
        if any(token in section.casefold() for token in ("reference", "参考文献", "bibliography")):
            continue
        paragraphs = re.split(r"\n\s*\n|\n", raw_text)
        for paragraph in paragraphs:
            paragraph = norm(paragraph)
            if not paragraph or len(paragraph) < 20:
                continue
            if PM.CAPTION_RE.match(paragraph):
                continue
            for sentence in split_sentences(paragraph):
                sentence = norm(sentence)
                # Strip an all-caps document header (case-sensitive) and a leading
                # section heading ("2 Methods", "5 Conclusion") without touching
                # ordinary sentences such as "The synthetic limitation is ...".
                sentence = re.sub(
                    r"^[A-Z][A-Z0-9\s\-—]{7,}?\s+(?=(?:Abstract|Introduction|Methods?|Results?|Discussion|Conclusions?)\b)",
                    "",
                    sentence,
                )
                sentence = re.sub(
                    r"^(?:\d+(?:\.\d+)*\s*)?"
                    r"(Abstract|Introduction|Background|Materials and Methods|Materials and Methods|Methods?|Experimental|Results?|Discussion|Conclusions?|Limitations?|结果与讨论|结果与分析|方法与结果|讨论与结论|结论与展望|讨论与局限|摘要|引言|背景|方法|结果|讨论|结论|局限)"
                    r"[\s:：.\-]*",
                    "",
                    sentence,
                    flags=re.IGNORECASE,
                )
                sentence = norm(sentence)
                # Drop a trailing numeric/section prefix left by a composite heading.
                sentence = re.sub(r"^\d+(?:\.\d+)*\s+", "", sentence).strip()
                if re.match(r"^(?:Figure|Fig\.?|Table|图|表)\s*[A-Za-z]?\d+\b", sentence, re.IGNORECASE):
                    continue
                numeric_tokens = re.findall(r"(?<![\w.])[+-]?\d+(?:\.\d+)?%?", sentence)
                word_tokens = re.findall(r"[A-Za-z\u4e00-\u9fff]{2,}", sentence)
                has_cjk = bool(re.search(r"[\u4e00-\u9fff]", sentence))
                if re.match(r"^(?:Condition|条件|Group|组|Sample|样品|Item|项目|Parameter|参数|Metric|指标|Value|数值)\b", sentence, re.IGNORECASE) and re.search(r"\d", sentence):
                    if has_cjk:
                        if len(sentence) < 24 and not re.search(r"[的为是达有在将可]", sentence):
                            continue
                    elif len(sentence) < 65 and len(word_tokens) <= 6:
                        continue
                if not has_cjk and len(numeric_tokens) >= 2 and len(word_tokens) <= 8 and len(sentence) < 80:
                    continue
                if len(sentence) < (12 if has_cjk else 18) or len(sentence) > 700:
                    continue
                sentence_compact = compact(sentence)
                if any(len(sentence_compact) >= 15 and sentence_compact in caption for caption in caption_corpus):
                    continue
                if sentence.casefold().startswith(("doi:", "http://", "https://", "www.")):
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
        "discussion": ["discussion", "suggest", "may", "might", "interpret", "implication", "mechanism", "explain", "讨论", "可能", "提示", "解释", "机制", "意义"],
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


def select_sentences(sentences: list[dict], role: str, count: int, used: set[str]) -> list[dict]:
    ranked = sorted(sentences, key=lambda record: (-score_sentence(record, role), record["page"], len(record["text"])))
    selected = []
    for record in ranked:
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
            "result": "主要结果", "discussion": "讨论与解释", "limitation": "局限与适用边界",
            "conclusion": "结论与启示", "evidence": "证据与主要发现",
        },
        "en": {
            "title": "Academic report", "problem": "Research problem and evidence gap", "method": "Data and methods",
            "result": "Key results", "discussion": "Discussion and interpretation", "limitation": "Limitations and scope",
            "conclusion": "Conclusions and implications", "evidence": "Evidence and key findings",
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
    if count == 7:
        return ["title", "problem", "method", "result", "result", "limitation", "conclusion"]
    if count == 8:
        return ["title", "problem", "method", "result", "result", "discussion", "limitation", "conclusion"]
    base = ["title", "problem", "method"]
    remaining = count - 6  # title, problem, method, discussion, limitation, conclusion
    results = max(1, remaining)
    return base + ["result"] * results + ["discussion", "limitation", "conclusion"]


def detect_title(documents: list[dict], fallback: str) -> str:
    for document in documents:
        title = norm(document.get("title") or "")
        if 6 <= len(title) <= 280 and not re.search(r"^(untitled|unknown|microsoft|powerpoint|slide|pdf)$", title.casefold()):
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
        "discussion": "讨论把这些结果放回问题背景中解释。",
        "limitation": "边界条件决定结论能否外推。",
        "conclusion": "最后把证据收束为可带走的结论。",
        "evidence": "这些证据构成整场报告的主线。",
        "title": "先交代报告范围与阅读路径。",
    }
    bridge_en = {
        "problem": "This gap motivates the method and evidence that follow.",
        "method": "The method determines which conclusions can be supported reliably.",
        "result": "This result directly addresses the question opened at the start.",
        "discussion": "The discussion puts the result back into the problem context.",
        "limitation": "Boundary conditions determine whether the conclusion can be generalized.",
        "conclusion": "Close by turning the evidence into a takeaway the audience can keep.",
        "evidence": "These exhibits carry the main line of the report.",
        "title": "Begin with the report scope and the reading path.",
    }
    claim_text = (claim or title).rstrip("。.!?;；,，")
    if language == "zh":
        body_text = (body[0] if body else "其余要点见本页列出的证据。").rstrip("。.!?;；,，")
        return shorten(
            f"本页围绕“{title}”展开。先说明核心信息：{claim_text}。随后用要点“{body_text}”和{visual}支撑；讲解时请指向对应图表并说明其来源（{locator}）。{bridge_zh.get(role, '本页与主线保持一致。')}时间分配上，本页只突出一个核心判断和一条证据支撑，再用一句话连接到下一页。若时间有限，先讲结论，再补证据细节，不要逐字朗读页面。",
            560, "zh",
        )
    body_text = (body[0] if body else "The remaining points are listed as evidence on this page.").rstrip("。.!?;；,，")
    return shorten(
        f"This page addresses “{title}”. State the core message first: {claim_text}. Support it with the point “{body_text}” and the {visual}; point to the exhibit and name its source ({locator}). {bridge_en.get(role, 'Keep this page aligned with the main line.')} For pacing, give one core judgement with one supporting exhibit here, then use the transition sentence to connect the next page. If time is short, give the takeaway before the details instead of reading the slide.",
        560, "en",
    )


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
    """Attach actual figures/tables to content slides, one exhibit per slide."""
    if not slides:
        return
    unique_figures = []
    seen_figures = set()
    for figure in figures or []:
        key = (figure.get("locator") or figure.get("source_locator"), figure.get("path"))
        if key not in seen_figures:
            seen_figures.add(key)
            unique_figures.append(figure)
    unique_tables = []
    seen_tables = set()
    for table in tables or []:
        key = (table.get("locator") or table.get("source_locator"), table.get("caption"))
        if key not in seen_tables:
            seen_tables.add(key)
            unique_tables.append(table)

    def has_exhibit(slide: dict) -> bool:
        return bool(slide.get("images") or slide.get("tables") or slide.get("charts"))

    def attach_table(slide: dict, table: dict) -> bool:
        data = table.get("data") or []
        if not data:
            return False
        columns = max(len(row) for row in data)
        if columns > 8 or len(data) > 12:
            return False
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
        return True

    def attach_figure(slide: dict, figure: dict) -> bool:
        if has_exhibit(slide):
            return False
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
        return True

    content_slides = [slide for slide in slides if slide.get("role") not in {"title", "conclusion", "limitation"}]
    # Tables first, on result slides; figures next, matching caption cues to method/result.
    for table in unique_tables:
        targets = [slide for slide in content_slides if slide.get("role") in {"result", "evidence"} and not has_exhibit(slide)]
        targets += [slide for slide in content_slides if slide.get("role") == "method" and not has_exhibit(slide)]
        if targets and not attach_table(targets[0], table):
            continue
    for figure in unique_figures:
        caption_low = (norm(figure.get("caption") or "") + " " + norm(figure.get("label") or "")).casefold()
        if any(token in caption_low for token in ("setup", "device", "apparatus", "schematic", "workflow", "method", "装置", "流程", "示意", "样品", "方法")):
            preferred = ["method", "result", "evidence", "problem"]
        else:
            preferred = ["result", "evidence", "method", "problem"]
        targets = []
        for role in preferred:
            targets.extend(slide for slide in content_slides if slide.get("role") == role and not has_exhibit(slide))
        if not targets:
            continue
        attach_figure(targets[0], figure)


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
    # Allocate two sentences to every slide first, then distribute remaining
    # sentences round-robin. This prevents early result slides from starving
    # the limitation/conclusion slides.
    slots = []
    for index, role in enumerate(roles, 1):
        if role == "title":
            continue
        slots.append({"index": index, "role": role, "query": "result" if role in {"result", "evidence"} else role, "pool": []})
    priority_roles = ["limitation", "conclusion", "problem", "method", "discussion", "evidence", "result", "content"]
    ordered_slots = sorted(slots, key=lambda item: (priority_roles.index(item["role"]) if item["role"] in priority_roles else 99, item["index"]))
    for pass_index in range(5):
        added_any = False
        for slot in ordered_slots:
            if len(slot["pool"]) >= 5 or len(slot["pool"]) > pass_index:
                continue
            picked = select_sentences(all_sentences, slot["query"], 1, used)
            if picked:
                slot["pool"].append(picked[0])
                added_any = True
        if not added_any:
            break
    pool_by_index = {slot["index"]: slot for slot in slots}
    for index, role in enumerate(roles, 1):
        if role == "title":
            slides.append({
                "id": f"S{index:02d}", "role": "title", "kind": "title",
                "title": clean_title(shorten(paper_title, 110, language)), "subtitle": shorten(subtitle, 150, language),
                "claim": "", "body": [], "images": [], "tables": [], "charts": [],
                "notes": "", "sources": [], "evidence": [], "uncertainties": [],
                "title_reference": title_reference.get("locator") if title_reference else None,
            })
            continue
        selected = list((pool_by_index.get(index) or {}).get("pool") or [])
        if selected:
            title_record = selected[0]
            claim_record = selected[1] if len(selected) > 1 else selected[0]
            body_records = selected[2:5]
            title = clean_title(shorten(title_record["text"], 105 if language == "en" else 48, language))
            claim = shorten(claim_record["text"], 150 if language == "en" else 96, language)
            if compact(title) == compact(claim) and len(selected) > 1:
                claim = shorten(selected[-1]["text"], 130, language)
            body = [shorten(record["text"], 115 if language == "en" else 70, language) for record in body_records]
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
        if language == "zh" and not re.search(r"[\u4e00-\u9fff]", " ".join([title, claim] + body)):
            slide["translation_needed"] = True
        if not selected:
            slide["source_exempt"] = True
            slide["source_exemption_reason"] = "No usable source sentence was extractable for this slide; no scientific claim is made."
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


def make_adapt_slides(deck_document: dict, paper_documents: list[dict], constraints: dict, language: str, preserve_notes: bool = False) -> list[dict]:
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
        paragraphs = [norm(item) for item in re.split(r"\n+|(?<=[。！？.!?])\s+", raw_body) if norm(item)]
        paragraphs = [item for item in paragraphs if len(item) >= 8]
        claim = shorten(paragraphs[0], 150 if language == "en" else 96, language) if paragraphs else ""
        body = [shorten(item, 115 if language == "en" else 70, language) for item in paragraphs[1:5]]
        if not body and claim:
            body = [claim]
            claim = title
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
        if len(notes) < 20 and not preserve_notes:
            notes = ""
        slide_out = {
            "id": f"S{index:02d}", "role": role, "kind": "title" if role == "title" else "content",
            "title": title, "claim": claim, "body": body,
            "images": images[:2], "tables": tables[:1], "charts": charts[:1],
            "notes": notes, "sources": sources, "evidence": evidence, "uncertainties": uncertainties,
            "source_slide_number": source.get("number"),
            "source_locator": locator,
        }
        if role == "title":
            # Keep authors/affiliation on the title slide in the subtitle placeholder.
            subtitle_bits = [norm(item) for item in paragraphs if norm(item)]
            slide_out["subtitle"] = shorten(" ".join(subtitle_bits[:2]), 150, language)
            slide_out["claim"] = ""
            slide_out["body"] = []
        slides.append(slide_out)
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
            if not preserve_notes:
                slide["notes"] = notes_draft(slide, language, slide.get("role", "content"))
        elif len(slide.get("notes", "")) < 60 and not preserve_notes:
            slide["notes"] = shorten(f"{slide['notes']} {notes_draft(slide, language, slide.get('role', 'content'))}", 560, language)
        if not slide.get("sources"):
            slide["sources"] = [{"source_id": deck_id, "locator": slide.get("source_locator") or f"{deck_name} slide {slide.get('source_slide_number') or index}", "supports": "Source slide"}]
            slide["evidence"] = [{"type": "title", "source_id": deck_id, "locator": slide["sources"][0]["locator"], "quote": slide.get("title", ""), "supports": "Source slide title"}]
            if not any(norm(item.get("locator")) for item in slide["sources"]):
                slide["sources"][0]["locator"] = f"{deck_name} slide {index}"
        if slide.get("role") == "title":
            # Keep title slide subtitle minimal if none was supplied.
            slide.setdefault("subtitle", f"{deck_name} 迁移稿" if language == "zh" else f"Adapted from {deck_name}")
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
        slides_out = make_adapt_slides(deck_document, paper_documents, constraints, language, preserve_notes=(route_resolved == "edit"))
    else:
        slides_out = make_generated_slides(paper_documents, constraints, language)
    # Ensure ids are sequential and every slide carries concrete evidence/source/locator.
    for index, slide in enumerate(slides_out, 1):
        slide["id"] = f"S{index:02d}"
        if slide.get("role") in {"title"}:
            slide.setdefault("kind", "title")
        else:
            slide.setdefault("kind", "content")
        if not slide.get("notes") and route_resolved != "edit":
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
    outline = {
        "schema_version": "2.0",
        "case_id": discovery["case_id"],
        "route": route_resolved,
        "language": language,
        "title": paper_title,
        "title_page": {
            "title": slides_out[0].get("title", paper_title) if slides_out else paper_title,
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
        ] + [
            "One or more draft slides still carry source-language extracts while the task language is Chinese; rewrite titles/claims/body into Chinese and keep evidence quotes verbatim before delivery."
            for _ in [0] if language == "zh" and any(slide.get("translation_needed") for slide in slides_out)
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
    brief_lines.extend([
        "", "## Next", "",
        "1. Read `task.md`, `case.json`, and this brief; verify the target template, starting deck, source files and output contract.",
        "2. Read `outline.json` and the extracted materials. Rewrite source-language titles/claims/body into the task language, keep evidence quotes verbatim, preserve page/figure/table locators, and never invent numbers or claims.",
        "3. Run `python scripts/run.py deliver` (or edit `deck_plan.json` first for layout/geometry changes; for edit routes write `edit_ops.json`). Inspect `rendered/contact_sheet.png` and the page PNGs; fix overflow, collisions or missing notes before delivery.",
        "4. Check `result.json` for status `complete`, unresolved contract fields, blocking issues and template/starting-deck preservation. Deliver only the final clean output directory.",
    ])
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
            "title_font_size": 28.0,
            "subtitle_font_size": 18.0,
            "body_font_size": 18,
            "min_body_font_size": 16.0,
            "table_font_size": 12.5,
            "min_table_font_size": 11.0,
            "caption_font_size": 10.0,
            "footer_font_size": 8.0,
            "font_family": None,
            "caption_height_in": 0.42,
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
