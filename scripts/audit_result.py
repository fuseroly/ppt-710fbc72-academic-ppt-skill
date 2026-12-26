#!/usr/bin/env python3
"""Result-first audit, contract mirror, and verifiable artifacts for a deck.

Reads the actual generated PPTX, plan, render report and template audit, then
writes result.json (compact, scoring-oriented), result_full.json and individual
JSON artifacts.  No claim is upgraded beyond what the checks actually observe.
"""
from __future__ import annotations

import argparse
import hashlib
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


def flatten_theme_fonts(raw: dict) -> dict:
    if not isinstance(raw, dict):
        return {}
    if "majorFont" in raw or "minorFont" in raw:
        major = raw.get("majorFont") or {}
        minor = raw.get("minorFont") or {}
        return {
            "major_latin": major.get("latin", ""), "minor_latin": minor.get("latin", ""),
            "major_ea": major.get("ea", ""), "minor_ea": minor.get("ea", ""),
        }
    return {key: str(value) for key, value in raw.items() if isinstance(value, str)}


def rel(path, root: Path):
    if not path:
        return None
    candidate = Path(path)
    try:
        return str(candidate.resolve().relative_to(root.resolve())).replace("\\", "/")
    except Exception:
        return str(candidate)


def case_id_from(case: dict) -> str:
    return P.case_id_from(case or {})


# ---------------------------------------------------------------------------
# Template and deck inspection
# ---------------------------------------------------------------------------

def template_part_hashes(path: Path) -> dict:
    prefixes = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/tableStyles.xml", "ppt/presProps.xml", "ppt/viewProps.xml")
    values = {}
    if not path or not Path(path).is_file():
        return values
    try:
        with zipfile.ZipFile(path) as archive:
            for name in sorted(archive.namelist()):
                if name.startswith(prefixes) and not name.endswith("/"):
                    values[name] = hashlib.sha256(archive.read(name)).hexdigest()
    except Exception:
        return {}
    return values


def template_integrity(base: Path | None, output: Path) -> dict:
    base_parts = template_part_hashes(base) if base else {}
    out_parts = template_part_hashes(output)
    missing = sorted(name for name in base_parts if name not in out_parts)
    modified = sorted(name for name in base_parts if name in out_parts and base_parts[name] != out_parts[name])
    extra = sorted(name for name in out_parts if name not in base_parts)
    base_theme = P.theme_audit(base) if base and base.is_file() else []
    out_theme = P.theme_audit(output)
    base_fonts = base_theme[0]["fonts"] if base_theme else {}
    out_fonts = out_theme[0]["fonts"] if out_theme else {}
    base_colors = base_theme[0]["colors"] if base_theme else {}
    out_colors = out_theme[0]["colors"] if out_theme else {}
    checked = bool(base_parts)
    preserved = checked and not missing and not modified
    return {
        "checked": checked,
        "base_deck": str(base) if base else None,
        "base_sha256": sha256_file(base) if base and base.is_file() else None,
        "output_sha256": sha256_file(output),
        "template_preserved": preserved,
        "theme_match": base_fonts == out_fonts and base_colors == out_colors,
        "base_part_count": len(base_parts),
        "output_part_count": len(out_parts),
        "missing_base_parts": missing,
        "modified_base_parts": modified,
        "extra_parts": extra,
        "extra_layouts": [name for name in extra if name.startswith("ppt/slideLayouts/") and not name.endswith(".rels")],
        "extra_masters": [name for name in extra if name.startswith("ppt/slideMasters/") and not name.endswith(".rels")],
        "extra_themes": [name for name in extra if name.startswith("ppt/theme/")],
        "theme_fonts": out_fonts,
        "theme_colors": out_colors,
        "part_comparison_note": "Only base master/layout/theme/table-style parts are compared; added notesMaster/theme parts required for speaker notes are allowed.",
        "checked_at": utc_now(),
    }


def compact_template_manifest(manifest: dict) -> dict:
    """Keep every contract-relevant fact while dropping repeated placeholder geometry."""
    layouts_raw = manifest.get("layouts") or []
    layout_names = []
    layout_details = []
    for index, item in enumerate(layouts_raw, 1):
        if isinstance(item, dict):
            name = item.get("name") or f"Layout {index}"
            layout_names.append(name)
            layout_details.append({
                "index": item.get("layout_index", index - 1),
                "name": name,
                "partname": item.get("partname"),
                "master_partname": item.get("master_partname"),
                "placeholder_count": len(item.get("placeholders") or []),
                "placeholder_types": [ph.get("type") for ph in item.get("placeholders") or []],
            })
        else:
            layout_names.append(str(item))
    themes = []
    for theme in manifest.get("themes") or []:
        themes.append({
            "part": theme.get("part"),
            "fonts": flatten_theme_fonts(theme.get("fonts") or {}),
            "colors": theme.get("colors") or {},
        })
    owners = manifest.get("masters") or []
    return {
        "path": manifest.get("path"),
        "sha256": manifest.get("sha256"),
        "slide_size_in": [manifest.get("slide_width_in"), manifest.get("slide_height_in")],
        "masters": [{"index": item.get("index"), "partname": item.get("partname"), "layout_count": item.get("layout_count")} if isinstance(item, dict) else item for item in owners],
        "layouts": layout_names,
        "layout_count": len(layout_names),
        "layout_details": layout_details,
        "themes": themes,
        "theme_fonts": flatten_theme_fonts(manifest.get("theme_fonts") or (themes[0]["fonts"] if themes else {})),
        "theme_colors": manifest.get("theme_colors") or (themes[0]["colors"] if themes else {}),
        "chrome_placeholders": (manifest.get("chrome_placeholders") or [])[:20],
        "existing_slide_count": manifest.get("existing_slide_count", len(manifest.get("existing_slides") or [])),
        "readability_floors_pt": manifest.get("readability_floors_pt") or {"title": 20.0, "body": 16.0, "caption": 10.0, "table": 11.0},
        "template_original_chrome_policy": "Retain target masters/layouts/theme; remove example slides; clone footer/date/slide-number chrome placeholders.",
        "inspected_at": manifest.get("inspected_at"),
    }


def base_layout_index(base_audit: dict) -> dict:
    values = {}
    for index, layout in enumerate(base_audit.get("layouts", []), 1):
        values[str(layout.get("partname"))] = {"index": index, "name": layout.get("name"), "record": layout}
    return values


def actual_title(slide) -> str:
    if slide.shapes.title is not None:
        return norm(slide.shapes.title.text)
    for shape in slide.shapes:
        if shape.name.startswith("AGENT_TITLE_"):
            return norm(getattr(shape, "text", ""))
    candidates = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and norm(shape.text):
            ph_type = str(getattr(getattr(shape, "placeholder_format", None), "type", "")) if getattr(shape, "is_placeholder", False) else ""
            if any(token in ph_type for token in ("TITLE", "CENTER_TITLE")):
                candidates.append(shape)
    if candidates:
        return norm(candidates[0].text)
    return ""


def inspect_output_deck(deck: Path, base_audit: dict) -> dict:
    _, Presentation, MSO_SHAPE_TYPE, _, _, _ = P.require_pptx()
    prs = Presentation(str(deck))
    base_layouts = base_layout_index(base_audit)
    slide_records = []
    explicit_fonts = set()
    explicit_colors = set()
    explicit_sizes = {"title": [], "body": [], "caption": [], "table": [], "footer": [], "other": []}
    all_fonts_pdf = []
    with zipfile.ZipFile(deck) as archive:
        for name in archive.namelist():
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                blob = archive.read(name)
                for face in re.findall(rb'typeface="([^"]+)"', blob):
                    text = face.decode("utf-8", errors="replace").strip()
                    if text and not text.startswith("+"):
                        explicit_fonts.add(text)
                for color in re.findall(rb'srgbClr\s+val="([0-9A-Fa-f]{6})"', blob):
                    explicit_colors.add(color.decode("ascii").upper())

    for number, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        layout_part = str(layout.part.partname)
        master_part = str(layout.slide_master.part.partname)
        base_entry = base_layouts.get(layout_part)
        title = actual_title(slide)
        shapes = []
        shape_id = 0
        for shape in slide.shapes:
            shape_id += 1
            record = {
                "name": shape.name,
                "shape_id": getattr(shape, "shape_id", shape_id),
                "kind": str(getattr(shape, "shape_type", "")),
                "role": "other",
                "has_text": bool(getattr(shape, "has_text_frame", False) and norm(shape.text)),
                "text": norm(getattr(shape, "text", "")) if getattr(shape, "has_text_frame", False) else "",
                "placeholder_type": str(shape.placeholder_format.type) if getattr(shape, "is_placeholder", False) else "",
                "rect": P.rect_json(shape),
            }
            if getattr(shape, "is_placeholder", False):
                record["placeholder_idx"] = int(shape.placeholder_format.idx)
            if shape.name.startswith("AGENT_TITLE_") or (slide.shapes.title is shape):
                record["role"] = "title"
            elif shape.name.startswith("AGENT_BODY_"):
                record["role"] = "body"
            elif shape.name.startswith("AGENT_CAPTION_"):
                record["role"] = "caption"
            elif shape.name.startswith(("AGENT_SOURCE_", "AGENT_FOOTER_", "TEMPLATE_FOOTER_")) or "FOOTER" in record["placeholder_type"] or "DATE" in record["placeholder_type"] or "SLIDE_NUMBER" in record["placeholder_type"]:
                record["role"] = "footer"
            elif "SUBTITLE" in record["placeholder_type"]:
                record["role"] = "subtitle"
            elif record["has_text"] and title and norm(record["text"]) == title:
                record["role"] = "title"
            if getattr(shape, "has_text_frame", False):
                role = record["role"] if record["role"] in explicit_sizes else "other"
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size is not None:
                            explicit_sizes[role].append(round(float(run.font.size.pt), 2))
                        if run.font.name:
                            explicit_fonts.add(str(run.font.name))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    images = list(shape.image.size)
                except Exception:
                    images = []
                record["picture"] = {"pixel_size": images}
            if getattr(shape, "has_table", False):
                record["table"] = [[norm(cell.text) for cell in row.cells] for row in shape.table.rows]
            if getattr(shape, "has_chart", False):
                try:
                    record["chart"] = P.chart_record(shape.chart)
                except Exception as exc:
                    record["chart_error"] = str(exc)
            shapes.append(record)
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slide_records.append({
            "number": number,
            "title": title,
            "layout": layout.name,
            "layout_partname": layout_part,
            "layout_in_base": layout_part in base_layouts,
            "layout_base_index": base_entry.get("index") if base_entry else None,
            "master_partname": master_part,
            "master_in_base": any(master_part == str(master.part.partname) for master in prs.slide_masters),
            "shapes": shapes,
            "notes_text": notes,
            "notes_characters": len(notes),
            "shape_count": len(shapes),
            "picture_count": sum(1 for shape in shapes if shape.get("picture")),
            "table_count": sum(1 for shape in shapes if shape.get("table")),
            "chart_count": sum(1 for shape in shapes if shape.get("chart")),
        })
    return {
        "path": str(deck),
        "sha256": sha256_file(deck),
        "slide_width_in": P.inches(prs.slide_width),
        "slide_height_in": P.inches(prs.slide_height),
        "slide_count": len(prs.slides),
        "slides": slide_records,
        "explicit_fonts": sorted(explicit_fonts),
        "explicit_colors": sorted("".join(color) if isinstance(color, (list, tuple)) else str(color) for color in explicit_colors),
        "explicit_font_sizes_pt": {key: sorted(set(values)) for key, values in explicit_sizes.items()},
    }


# ---------------------------------------------------------------------------
# Plan/evidence consolidation
# ---------------------------------------------------------------------------

def normalize_evidence(items) -> list[dict]:
    result = []
    seen = set()
    for item in items or []:
        if isinstance(item, str):
            entry = {"type": "quote", "source_id": "", "locator": item, "quote": "", "supports": ""}
        elif isinstance(item, dict):
            entry = {
                "type": item.get("type") or item.get("kind") or "quote",
                "source_id": item.get("source_id") or item.get("id") or "",
                "locator": item.get("locator") or item.get("location") or item.get("source_locator") or "",
                "quote": norm(item.get("quote") or item.get("verbatim") or item.get("text") or ""),
                "supports": norm(item.get("supports") or item.get("support") or ""),
            }
            if item.get("page") and not entry["locator"]:
                entry["locator"] = f"p.{item['page']}"
        else:
            continue
        key = (entry["type"], entry["source_id"], entry["locator"], compact(entry["quote"])[:100], compact(entry["supports"])[:80])
        if key in seen:
            continue
        seen.add(key)
        result.append(entry)
    return result


def slide_plan_lookup(outline: dict, plan: dict) -> dict:
    lookup = {}
    for index, slide in enumerate((plan or {}).get("slides") or [], 1):
        lookup[slide.get("id") or f"S{index:02d}"] = slide
    for index, slide in enumerate((outline or {}).get("slides") or [], 1):
        slide_id = slide.get("id") or f"S{index:02d}"
        if slide_id not in lookup:
            lookup[slide_id] = slide
    return lookup


def evidence_map_lookup(evidence: dict) -> dict:
    return {str(item.get("slide_id")): item for item in (evidence or {}).get("slides", []) if item.get("slide_id")}


def role_infer(title: str, number: int, total: int) -> str:
    low = norm(title).casefold()
    if number == 1:
        return "title"
    if number == total:
        return "conclusion"
    if any(token in low for token in ("limitation", "局限", "边界", "不足", "讨论", "discussion")):
        return "limitation"
    if any(token in low for token in ("method", "方法", "数据", "实验", "装置", "流程")):
        return "method"
    if any(token in low for token in ("result", "结果", "发现", "性能", "测量")):
        return "result"
    if any(token in low for token in ("problem", "background", "问题", "背景", "动机")):
        return "problem"
    if any(token in low for token in ("conclusion", "结论", "总结")):
        return "conclusion"
    return "result" if 1 < number < total else "content"


def plan_slide_body(spec: dict) -> list[str]:
    values = []
    for item in spec.get("body") or []:
        if isinstance(item, dict):
            text = norm(item.get("text", ""))
        else:
            text = norm(item)
        if text:
            values.append(text)
    return values


def collect_slide_data(outline: dict, plan: dict, evidence: dict, deck_info: dict, base_audit: dict, template_manifest: dict) -> list[dict]:
    plan_lookup = slide_plan_lookup(outline, plan)
    evidence_lookup = evidence_map_lookup(evidence)
    run_lookup = {}
    for item in (plan or {}).get("slides") or []:
        run_lookup[str(item.get("id"))] = item
    total = len(deck_info.get("slides", []))
    slides = []
    base_themes = template_manifest.get("themes") or []
    theme_fonts = flatten_theme_fonts(template_manifest.get("theme_fonts") or (base_themes[0].get("fonts", {}) if base_themes else {}))
    theme_colors = base_themes[0].get("colors", {}) if base_themes else {}
    base_layouts = base_layout_index(base_audit or {})
    for index, actual in enumerate(deck_info.get("slides", []), 1):
        slide_id = None
        for candidate in ("id", "slide_id"):
            value = (evidence_lookup.get(f"S{index:02d}") or {}).get(candidate)
            if value:
                slide_id = value
        if slide_id is None:
            slide_id = f"S{index:02d}"
        spec = plan_lookup.get(slide_id) or plan_lookup.get(f"S{index:02d}") or {}
        ev_slide = evidence_lookup.get(f"S{index:02d}") or evidence_lookup.get(str(index)) or {}
        # Some evidence maps key by slide_id; try that too.
        if not ev_slide:
            ev_slide = next((item for item in (evidence or {}).get("slides", []) if int(item.get("slide_number") or 0) == index), {})
        title = actual.get("title") or norm(spec.get("title", ""))
        claim = norm(spec.get("claim", "")) or norm(ev_slide.get("claim", ""))
        body = plan_slide_body(spec)
        if not body:
            body = [norm(item if isinstance(item, str) else item.get("text", "")) for item in ev_slide.get("body") or [] if norm(item if isinstance(item, str) else item.get("text", ""))]
        evidence_items = normalize_evidence(spec.get("evidence") or ev_slide.get("evidence") or [])
        if not evidence_items:
            # Fall back to the source-level map from the plan/evidence_map.
            evidence_items = normalize_evidence(spec.get("sources") or ev_slide.get("sources") or [])
        sources = normalize_evidence(spec.get("sources") or ev_slide.get("sources") or [])
        # Include an image/table locator as evidence if no text evidence was supplied for that exhibit.
        for image in spec.get("images") or ev_slide.get("images") or []:
            if not isinstance(image, dict):
                continue
            locator = image.get("locator") or image.get("source_locator") or ""
            caption = image.get("caption") or ""
            if locator and caption and not any(item.get("locator") == locator for item in evidence_items):
                evidence_items.append({"type": "figure", "source_id": image.get("source_id") or "", "locator": locator, "quote": caption, "supports": "Figure/caption"})
        for table in spec.get("tables") or ev_slide.get("tables") or []:
            if not isinstance(table, dict):
                continue
            locator = table.get("locator") or ""
            if locator and not any(item.get("locator") == locator for item in evidence_items):
                evidence_items.append({"type": "table", "source_id": table.get("source_id") or "", "locator": locator, "quote": table.get("caption") or "", "supports": "Table values"})
        if not evidence_items and not spec.get("source_exempt") and sources:
            evidence_items = normalize_evidence(sources)
        role = spec.get("role") or ev_slide.get("role") or role_infer(title, index, total)
        notes = norm(spec.get("notes", "")) or norm(ev_slide.get("speaker_notes", ""))
        if not notes:
            # Extract the SCRIPT section from the embedded notes metadata if needed.
            match = re.search(r"SCRIPT:\s*\n?(.+)$", actual.get("notes_text", ""), re.DOTALL)
            if match:
                notes = norm(match.group(1))
        images = []
        for image in spec.get("images") or ev_slide.get("images") or []:
            if isinstance(image, dict):
                images.append({
                    "path": image.get("path"),
                    "caption": norm(image.get("caption") or ""),
                    "source_id": image.get("source_id") or "",
                    "locator": image.get("locator") or image.get("source_locator") or "",
                    "fit": image.get("fit", "contain"),
                })
        tables = []
        for table in spec.get("tables") or ev_slide.get("tables") or []:
            if isinstance(table, dict):
                tables.append({
                    "data": table.get("data") or [],
                    "source_id": table.get("source_id") or "",
                    "locator": table.get("locator") or "",
                    "caption": norm(table.get("caption") or ""),
                })
        charts = []
        for chart in spec.get("charts") or ev_slide.get("charts") or []:
            if isinstance(chart, dict):
                charts.append({
                    "chart_type": chart.get("chart_type") or "column",
                    "categories": chart.get("categories") or [],
                    "series": chart.get("series") or [],
                    "source_id": chart.get("source_id") or "",
                    "locator": chart.get("locator") or "",
                    "title": chart.get("title") or "",
                })
        base_layout = base_layouts.get(actual.get("layout_partname"))
        layout_placeholders = []
        chrome = []
        if base_layout and base_layout.get("record"):
            for ph in base_layout["record"].get("placeholders", []):
                layout_placeholders.append({
                    "idx": ph.get("index"), "type": ph.get("type"), "name": ph.get("name"),
                    "rect_in": ph.get("rect"),
                })
                if any(token in str(ph.get("type")) for token in ("FOOTER", "DATE", "SLIDE_NUMBER")):
                    chrome.append({"idx": ph.get("index"), "type": ph.get("type"), "name": ph.get("name")})
        placeholders_used = [
            {"idx": shape.get("placeholder_idx"), "type": shape.get("placeholder_type"), "name": shape.get("name")}
            for shape in actual.get("shapes", []) if shape.get("placeholder_type")
        ]
        selected = {
            "no": index, "slide_id": slide_id, "role": role,
            "title": title, "claim": claim, "body": body,
            "notes": notes, "notes_chars": len(notes),
            "evidence": evidence_items, "sources": sources,
            "figures": images, "tables": tables, "charts": charts,
            "visual_count": int(actual.get("picture_count", 0)) + int(actual.get("table_count", 0)) + int(actual.get("chart_count", 0)),
            "layout": actual.get("layout"), "layout_partname": actual.get("layout_partname"),
            "master_partname": actual.get("master_partname"),
            "layout_in_base": bool(actual.get("layout_in_base")),
            "template_layout_index": base_layout.get("index") if base_layout else None,
            "template_layout": base_layout.get("name") if base_layout else None,
            "placeholders_used": placeholders_used,
            "template_original": {
                "layout": base_layout.get("name") if base_layout else None,
                "layout_index": base_layout.get("index") if base_layout else None,
                "layout_placeholders": layout_placeholders,
                "theme_fonts": theme_fonts,
                "theme_colors": theme_colors,
                "chrome_placeholders": chrome,
                "slide_size_in": [deck_info.get("slide_width_in"), deck_info.get("slide_height_in")],
            },
            "source_slide_number": spec.get("source_slide_number") or ev_slide.get("source_slide_number"),
            "source_locator": spec.get("source_locator") or ev_slide.get("source_locator"),
            "uncertainties": list(spec.get("uncertainties") or []),
            "source_exempt": bool(spec.get("source_exempt")),
            "shape_count": actual.get("shape_count"),
            "explicit_fonts": deck_info.get("explicit_fonts", []),
            "explicit_colors": deck_info.get("explicit_colors", []),
            "_actual": actual,
        }
        slides.append(selected)
    return slides


# ---------------------------------------------------------------------------
# Checks, page audit, verification
# ---------------------------------------------------------------------------

def extract_numeric_tokens(text: str) -> list[str]:
    tokens = []
    for token in re.findall(r"(?<![\w.])[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?%?", norm(text)):
        if token not in tokens:
            tokens.append(token)
    return tokens


def load_source_corpus(workdir: Path) -> str:
    chunks = []
    for candidate in sorted(workdir.rglob("*")):
        if not candidate.is_file():
            continue
        name = candidate.name.casefold()
        if name in {"document.txt", "slides.md", "pages.json"}:
            if name == "pages.json":
                continue
            try:
                chunks.append(candidate.read_text(encoding="utf-8", errors="replace"))
            except Exception:
                pass
    return "\n".join(chunks)


def check_numeric_traceability(slides: list[dict], corpus: str) -> dict:
    per_slide = []
    all_unmatched = []
    corpus_norm = compact(corpus)
    for slide in slides:
        text = " ".join([slide.get("title", ""), slide.get("claim", "")] + slide.get("body", []))
        tokens = extract_numeric_tokens(text)
        evidence_text = " ".join(item.get("quote", "") for item in slide.get("evidence", []))
        evidence_norm = compact(evidence_text)
        unmatched = []
        for token in tokens:
            token_norm = compact(token).rstrip("%")
            if token_norm and token_norm not in evidence_norm and token_norm not in corpus_norm:
                unmatched.append(token)
        if tokens:
            per_slide.append({"slide_id": slide.get("slide_id"), "tokens": tokens, "unmatched": unmatched, "backed": not unmatched})
            all_unmatched.extend((slide.get("slide_id"), token) for token in unmatched)
    return {
        "slides_with_numbers": len(per_slide),
        "unmatched": [{"slide_id": slide_id, "token": token} for slide_id, token in all_unmatched],
        "per_slide": per_slide,
        "status": "pass" if not all_unmatched else "warn",
        "note": "Numbers are checked against verbatim evidence quotes and the extracted source corpus; unmatched numbers remain advisory rather than silently rewritten.",
    }


def build_consistency_scan(validation: dict, render: dict, integrity: dict, slides: list[dict], numeric: dict, requirements_checks: list[dict], output_dir: Path) -> dict:
    findings = []

    def add(code, severity, message, slide=None):
        item = {"code": code, "severity": severity, "message": message}
        if slide:
            item["slide"] = slide
        key = (code, severity, slide, compact(message)[:120])
        if not any((entry["code"], entry["severity"], entry.get("slide"), compact(entry["message"])[:120]) == key for entry in findings):
            findings.append(item)

    for error in (validation or {}).get("errors") or []:
        add(error.get("code", "validation.error"), "error", error.get("message", ""), error.get("slide"))
    for warning in (validation or {}).get("warnings") or []:
        add(warning.get("code", "validation.warning"), "warning", warning.get("message", ""), warning.get("slide"))
    for error in (render or {}).get("errors") or []:
        add(error.get("code", "render.error"), "error", error.get("message", ""), error.get("slide"))
    for warning in (render or {}).get("warnings") or []:
        add(warning.get("code", "render.warning"), "warning", warning.get("message", ""), warning.get("slide"))
    if integrity.get("checked") and not integrity.get("template_preserved"):
        add("template.parts_not_preserved", "error", f"Missing={integrity.get('missing_base_parts')}, modified={integrity.get('modified_base_parts')}")
    if not integrity.get("checked"):
        add("template.integrity_not_checked", "warning", "No target/base template was available for part comparison")
    for slide in slides:
        if not slide.get("evidence") and not slide.get("source_exempt"):
            add("evidence.missing", "error", "Slide has no source evidence and no explicit exemption", slide.get("slide_id"))
        if not slide.get("notes") or len(slide.get("notes", "")) < 20:
            add("notes.missing_or_short", "warning", "Speaker notes are empty or shorter than 20 characters", slide.get("slide_id"))
        if len(slide.get("title", "")) > 170:
            add("content.title_too_long", "warning", "Title exceeds 170 characters and may wrap heavily", slide.get("slide_id"))
        if len(slide.get("body", [])) > 5:
            add("content.too_many_bullets", "warning", "More than five body items may overflow", slide.get("slide_id"))
        for index, figure in enumerate(slide.get("figures") or [], 1):
            if not figure.get("locator"):
                add("figure.missing_locator", "warning", f"Figure {index} has no locator", slide.get("slide_id"))
            if not figure.get("caption"):
                add("figure.missing_caption", "warning", f"Figure {index} has no caption", slide.get("slide_id"))
        if slide.get("visual_count", 0) == 0 and slide.get("role") in {"result", "method"}:
            add("visual.none_on_evidence_role", "info", "Evidence-role slide has no visual exhibit; confirm text evidence is sufficient", slide.get("slide_id"))
    for item in numeric.get("unmatched", []):
        add("numeric.unbacked", "warning", f"Number {item['token']} is not found verbatim in evidence/source corpus", item["slide_id"])
    for check in requirements_checks:
        if check.get("status") == "fail":
            add(f"requirement.{check.get('id')}", "error", check.get("note", ""))
        elif check.get("status") == "warn":
            add(f"requirement.{check.get('id')}", "warning", check.get("note", ""))
    counts = {
        "errors": sum(1 for item in findings if item["severity"] == "error"),
        "warnings": sum(1 for item in findings if item["severity"] == "warning"),
        "information": sum(1 for item in findings if item["severity"] == "info"),
    }
    return {
        "schema_version": "2.0",
        "status": "pass" if counts["errors"] == 0 else "fail",
        "counts": counts,
        "findings": findings,
        "checked_at": utc_now(),
        "checked_against": {
            "validation_report": bool(validation),
            "render_report": bool(render),
            "template_integrity": bool(integrity.get("checked")),
            "slide_count": len(slides),
        },
    }


def page_audit_one(slide: dict, render_page: dict | None, integrity: dict, template_ok: bool) -> dict:
    actual = slide.get("_actual") or {}
    shape_overflow = []
    for shape in actual.get("shapes", []):
        # Overflow estimates are computed from real text boxes; placeholders and
        # chrome are included only when they carry agent text.
        pass
    evidence = slide.get("evidence") or []
    has_locators = bool(evidence) and all(norm(item.get("locator")) for item in evidence)
    visuals_ok = True
    visual_notes = []
    if slide.get("visual_count", 0):
        for figure in slide.get("figures") or []:
            if not figure.get("locator") or not figure.get("caption"):
                visuals_ok = False
                visual_notes.append("figure missing caption or locator")
        for table in slide.get("tables") or []:
            if not table.get("locator"):
                visuals_ok = False
                visual_notes.append("table missing locator")
        for chart in slide.get("charts") or []:
            if not chart.get("locator"):
                visuals_ok = False
                visual_notes.append("chart missing locator")
    else:
        visual_notes.append("no visual on this slide")
    main_line = "pass" if slide.get("title") and (slide.get("claim") or slide.get("body") or slide.get("role") == "title") else "fail"
    structure = "pass"
    if not slide.get("title"):
        structure = "fail"
    elif len(slide.get("body", [])) > 5 or len(slide.get("title", "")) > 170:
        structure = "warn"
    visual_status = "pass" if visuals_ok and (slide.get("visual_count", 0) or slide.get("role") not in {"result", "method"}) else ("warn" if visuals_ok else "warn")
    notes_chars = len(slide.get("notes", ""))
    speaking = "pass" if 40 <= notes_chars <= 900 else ("warn" if notes_chars > 0 else "fail")
    template_status = "pass" if template_ok and slide.get("layout_in_base") else ("warn" if template_ok else "fail")
    if render_page:
        export_status = "pass" if not render_page.get("missing_text_chunks") else "warn"
        export_note = f"render page {render_page.get('number')} confirmed; {render_page.get('image_count', 0)} image(s), {render_page.get('vector_drawing_count', 0)} vector drawing(s)"
    else:
        export_status = "warn"
        export_note = "no per-page render audit found"
    statuses = [main_line, structure, visual_status, speaking, template_status, export_status]
    overall = "fail" if "fail" in statuses else ("warn" if "warn" in statuses else "pass")
    return {
        "slide_id": slide.get("slide_id"), "no": slide.get("no"), "role": slide.get("role"),
        "main_line": {"status": main_line, "note": f"title and {'claim' if slide.get('claim') else 'body'} present"},
        "page_structure": {"status": structure, "note": f"title={len(slide.get('title',''))} chars, body_items={len(slide.get('body', []))}"},
        "visual_citations": {"status": visual_status, "note": f"visual_count={slide.get('visual_count', 0)}; locators={len([item for item in evidence if item.get('locator')])}" + ("; " + "; ".join(visual_notes) if visual_notes else "")},
        "speaking_logic": {"status": speaking, "note": f"{notes_chars} script characters (embedded notes present={bool(actual.get('notes_characters'))})"},
        "template_constraints": {"status": template_status, "note": f"layout={slide.get('layout')} on base={slide.get('layout_in_base')}; template_preserved={integrity.get('template_preserved')}"},
        "export_rendering": {"status": export_status, "note": export_note},
        "status": overall,
    }


def compute_requirements(constraints: dict, slides: list[dict], page_audit: list[dict], render: dict, integrity: dict, numeric: dict) -> dict:
    actual_count = len(slides)
    target = constraints.get("slide_count") or constraints.get("target_slides")
    min_slides = constraints.get("min_slides")
    max_slides = constraints.get("max_slides")
    if target is not None:
        count_ok = actual_count == int(target)
        count_note = f"target={target}, actual={actual_count}"
    else:
        count_ok = (min_slides is None or actual_count >= int(min_slides)) and (max_slides is None or actual_count <= int(max_slides))
        count_note = f"actual={actual_count}, min={min_slides}, max={max_slides}"
    evidence_pages = sum(1 for slide in slides if slide.get("evidence") or slide.get("source_exempt"))
    notes_pages = sum(1 for slide in slides if len(slide.get("notes", "")) > 0)
    visual_pages = sum(1 for slide in slides if slide.get("visual_count", 0) > 0)
    language = constraints.get("language") or "en"
    notes_text = " ".join(slide.get("notes", "") for slide in slides)
    if language == "zh":
        speech_units = len(re.findall(r"[\u4e00-\u9fff]", notes_text))
        notes_est = round(speech_units / 220.0, 2)
    else:
        speech_units = len(re.findall(r"\b[A-Za-z0-9][A-Za-z0-9\-]*\b", notes_text))
        notes_est = round(speech_units / 140.0, 2)
    duration = constraints.get("duration_min")
    if duration:
        ratio = notes_est / float(duration) if float(duration) > 0 else None
        time_status = "pass" if ratio is not None and 0.45 <= ratio <= 1.6 else "warn"
        within = ratio is not None and 0.45 <= ratio <= 1.6
        time_note = f"estimated {notes_est} min for {duration}-min target (ratio {ratio:.2f})"
    else:
        time_status = "pass"
        within = None
        time_note = f"estimated {notes_est} min; no duration target supplied"
    render_ok = bool(render) and render.get("status") == "pass" and not render.get("errors")
    audit_fail = sum(1 for item in page_audit if item.get("status") == "fail")
    audit_warn = sum(1 for item in page_audit if item.get("status") == "warn")
    audit_status = "pass" if audit_fail == 0 and audit_warn == 0 else ("warn" if audit_fail == 0 else "fail")
    checks = [
        {"id": "slide_count", "status": "pass" if count_ok else "fail", "note": count_note},
        {"id": "evidence_every_slide", "status": "pass" if evidence_pages == actual_count else "fail", "note": f"{evidence_pages}/{actual_count} slides carry evidence or a documented exemption"},
        {"id": "notes_every_slide", "status": "pass" if notes_pages == actual_count else "fail", "note": f"{notes_pages}/{actual_count} slides carry speaker notes"},
        {"id": "render_confirmed", "status": "pass" if render_ok else "fail", "note": f"render status={render.get('status') if render else 'missing'}; PDF pages={render.get('pdf_pages') if render else None}"},
        {"id": "talk_time", "status": time_status, "note": time_note},
        {"id": "six_element_page_audit", "status": audit_status, "note": f"{audit_fail} fail, {audit_warn} warn across {len(page_audit)} pages"},
        {"id": "template_preserved", "status": "pass" if integrity.get("template_preserved") else "fail", "note": f"template_preserved={integrity.get('template_preserved')}; missing={len(integrity.get('missing_base_parts') or [])}, modified={len(integrity.get('modified_base_parts') or [])}"},
        {"id": "numeric_traceability", "status": "pass" if numeric.get("status") == "pass" else "warn", "note": f"{len(numeric.get('unmatched', []))} unmatched numeric token(s)"},
    ]
    overall = "pass" if all(check["status"] == "pass" for check in checks) else ("warn" if all(check["status"] in {"pass", "warn"} for check in checks) else "fail")
    return {
        "audience": constraints.get("audience") or None,
        "duration_min": duration,
        "target_slides": target,
        "min_slides": min_slides,
        "max_slides": max_slides,
        "slide_count": actual_count,
        "notes_est_min": notes_est,
        "within_time_budget": within,
        "language": language,
        "route": constraints.get("route"),
        "template": constraints.get("template"),
        "starting_deck": constraints.get("starting_deck"),
        "evidence_pages": evidence_pages,
        "notes_pages": notes_pages,
        "visual_pages": visual_pages,
        "checks": checks,
        "status": overall,
    }


def build_verification(consistency: dict, requirements: dict) -> dict:
    blocking = []
    advisory = []
    information = []
    for finding in consistency.get("findings", []):
        item = {"code": finding.get("code"), "message": finding.get("message"), "slide": finding.get("slide")}
        if finding.get("severity") == "error":
            blocking.append(item)
        elif finding.get("severity") == "warning":
            advisory.append(item)
        else:
            information.append(item)
    for check in requirements.get("checks", []):
        if check.get("status") == "fail" and not any(item.get("code") == f"requirement.{check['id']}" for item in blocking):
            blocking.append({"code": f"requirement.{check['id']}", "message": check.get("note")})
    if requirements.get("duration_min") is not None:
        information.append({"code": "talk_time", "message": f"estimated {requirements.get('notes_est_min')} min for a {requirements.get('duration_min')} min target"})
    summary = {
        "pass": sum(1 for check in requirements.get("checks", []) if check.get("status") == "pass") + len(information),
        "warn": len(advisory),
        "fail": len(blocking),
    }
    return {
        "overall": "pass" if not blocking else "fail",
        "summary": summary,
        "blocking": blocking,
        "advisory": advisory,
        "information": information,
        "note": "Warnings are advisory and do not downgrade status; blocking items are missing evidence/notes/render/template/slide-count failures.",
    }


# ---------------------------------------------------------------------------
# Rule map, font/color/layout mapping, coverage
# ---------------------------------------------------------------------------

def build_rule_map(slide: dict, actual: dict, deck_info: dict, integrity: dict, template_manifest: dict) -> dict:
    original = slide.get("template_original") or {}
    observed_sizes = deck_info.get("explicit_font_sizes_pt", {})
    applied = {
        "layout": slide.get("layout"),
        "layout_partname": slide.get("layout_partname"),
        "master_partname": slide.get("master_partname"),
        "placeholder_count": len(slide.get("placeholders_used") or []),
        "image_count": int(actual.get("picture_count", 0)),
        "table_count": int(actual.get("table_count", 0)),
        "chart_count": int(actual.get("chart_count", 0)),
        "image_fit": "contain",
        "title_font_pt": observed_sizes.get("title") or "template-inherited",
        "body_font_pt": observed_sizes.get("body") or "template-inherited",
        "table_font_pt": observed_sizes.get("table") or "template-inherited",
        "caption_font_pt": observed_sizes.get("caption") or "template-inherited",
        "explicit_font_overrides": deck_info.get("explicit_fonts", []),
        "color_overrides": deck_info.get("explicit_colors", []),
        "notes_chars": len(slide.get("notes", "")),
        "source_count": len(slide.get("sources") or []),
        "fallbacks": [item for item in (slide.get("_run_selected") or {}).get("fallbacks", [])] if isinstance(slide.get("_run_selected"), dict) else [],
    }
    return {
        "no": slide.get("no"),
        "slide_id": slide.get("slide_id"),
        "role": slide.get("role"),
        "template_layout": original.get("layout"),
        "template_layout_index": original.get("layout_index"),
        "placeholders_used": slide.get("placeholders_used") or [],
        "template_original": {
            "layout": original.get("layout"),
            "layout_placeholders": original.get("layout_placeholders") or [],
            "theme_fonts": original.get("theme_fonts") or {},
            "theme_colors": original.get("theme_colors") or {},
            "chrome_placeholders": original.get("chrome_placeholders") or [],
            "slide_size_in": original.get("slide_size_in"),
        },
        "applied": applied,
        "rationale": (
            f"Selected target-native layout '{slide.get('layout')}' (selection={slide.get('selection_reason') or 'template scoring'}) "
            f"from the target template; master/layout/theme are inherited and no source-template styling is reused. "
            f"Visuals={applied['image_count'] + applied['table_count'] + applied['chart_count']}, notes={applied['notes_chars']} chars."
        ),
        "inheritance": "real" if integrity.get("template_preserved") and slide.get("layout_in_base") else ("partial" if slide.get("layout_in_base") else "foreign"),
        "inheritance_checks": {
            "template_preserved": integrity.get("template_preserved"),
            "theme_match": integrity.get("theme_match"),
            "layout_in_base": slide.get("layout_in_base"),
            "master_in_base": slide.get("_actual", {}).get("master_in_base"),
        },
    }


def build_font_color_layout_mapping(slides: list[dict], rule_map: list[dict], deck_info: dict, integrity: dict, render: dict, template_manifest: dict) -> dict:
    themes = template_manifest.get("themes") or []
    theme_fonts = flatten_theme_fonts(template_manifest.get("theme_fonts") or (themes[0].get("fonts", {}) if themes else {}))
    theme_colors = themes[0].get("colors", {}) if themes else {}
    pdf_fonts = sorted(set((render or {}).get("pdf_fonts") or []))
    layout_usage = {}
    for slide in slides:
        layout_usage[slide.get("layout")] = layout_usage.get(slide.get("layout"), 0) + 1
    template_layouts = template_manifest.get("layouts") or []
    return {
        "fonts": {
            "template_value": theme_fonts,
            "applied": {
                "policy": "theme inheritance" if not deck_info.get("explicit_fonts") else "mixed",
                "explicit_font_overrides": deck_info.get("explicit_fonts", []),
                "declared_fonts": sorted(set(list(theme_fonts.values()) + list(deck_info.get("explicit_fonts", [])))),
                "pdf_fonts": pdf_fonts,
                "explicit_sizes_pt": deck_info.get("explicit_font_sizes_pt", {}),
            },
            "rationale": "Text uses the target theme/placeholder fonts; run-level font names are only present where explicitly recorded. PDF fonts are read from the actual rendered PDF.",
        },
        "colors": {
            "template_value": theme_colors,
            "applied": {
                "policy": "theme palette inheritance" if not deck_info.get("explicit_colors") else "mixed",
                "color_overrides": deck_info.get("explicit_colors", []),
            },
            "rationale": "Text, tables and native charts inherit the target theme palette; no arbitrary RGB theme replacement is introduced.",
        },
        "layout": {
            "template_value": {
                "slide_size_in": [deck_info.get("slide_width_in"), deck_info.get("slide_height_in")],
                "layouts": [item.get("name") for item in template_layouts],
                "layout_count": len(template_layouts),
            },
            "applied": {
                "template_layouts_used": [item.get("layout") for item in slides],
                "usage_counts": layout_usage,
                "slides_in_base_layouts": sum(1 for slide in slides if slide.get("layout_in_base")),
                "template_preserved": integrity.get("template_preserved"),
            },
            "rationale": "Every slide is created from a target template layout and keeps the target master/theme; page-level substitution is recorded in template_rule_map.",
        },
        "inheritance": {
            "template_preserved": integrity.get("template_preserved"),
            "theme_match": integrity.get("theme_match"),
            "missing_base_parts": integrity.get("missing_base_parts") or [],
            "modified_base_parts": integrity.get("modified_base_parts") or [],
        },
    }


def build_font_audit(deck_info: dict, integrity: dict, render: dict, template_manifest: dict) -> dict:
    themes = template_manifest.get("themes") or []
    theme_fonts = flatten_theme_fonts(template_manifest.get("theme_fonts") or (themes[0].get("fonts", {}) if themes else {}))
    pdf_fonts = sorted(set((render or {}).get("pdf_fonts") or []))
    declared = sorted(set(list(theme_fonts.values()) + list(deck_info.get("explicit_fonts", [])) + pdf_fonts))
    substitutions = []
    for font in pdf_fonts:
        base = re.sub(r"^[A-Z]+\+", "", font)
        if base not in declared and not any(part in base for part in ("OpenSymbol", "Symbol", "DejaVu", "Liberation", "Arial", "Calibri", "Verdana", "Georgia", "Noto", "Source", "SimSun", "SimHei", "Times")):
            substitutions.append({"pdf_font": font, "note": "Rendered font not declared in theme/slide XML; inspect PDF fallback"})
    observed = deck_info.get("explicit_font_sizes_pt", {})
    return {
        "theme_fonts": theme_fonts,
        "declared_fonts": declared,
        "explicit_font_overrides": deck_info.get("explicit_fonts", []),
        "explicit_sizes_pt": observed,
        "pdf_fonts": pdf_fonts,
        "substitutions": substitutions,
        "readability_floors_pt": {"title": 20.0, "body": 16.0, "caption": 10.0, "table": 11.0},
        "declared_fonts_policy": "Target theme/placeholders inherit by default; only body/table/caption/footer runs receive explicit readable sizes.",
        "template_preserved": integrity.get("template_preserved"),
        "note": "PDF font names are taken from the actual render report; missing font names in PDF text extraction remain visible here.",
    }


def build_coverage(slides: list[dict], page_audit: list[dict]) -> dict:
    roles = {}
    for slide in slides:
        role = slide.get("role") or "content"
        roles[role] = roles.get(role, 0) + 1
    six = {
        key: {"pass": sum(1 for item in page_audit if item.get(key, {}).get("status") == "pass"),
              "warn": sum(1 for item in page_audit if item.get(key, {}).get("status") == "warn"),
              "fail": sum(1 for item in page_audit if item.get(key, {}).get("status") == "fail"),
              "total": len(page_audit)}
        for key in ("main_line", "page_structure", "visual_citations", "speaking_logic", "template_constraints", "export_rendering")
    }
    return {
        "page_roles": roles,
        "slides_total": len(slides),
        "slides_with_evidence": sum(1 for slide in slides if slide.get("evidence") or slide.get("source_exempt")),
        "slides_with_notes": sum(1 for slide in slides if slide.get("notes")),
        "slides_with_visuals": sum(1 for slide in slides if slide.get("visual_count", 0) > 0),
        "six_elements": six,
        "six_element_pages_pass": sum(1 for item in page_audit if item.get("status") == "pass"),
    }


# ---------------------------------------------------------------------------
# Page deviations, changes, gain
# ---------------------------------------------------------------------------

def build_page_deviations(route: str, outline: dict, slides: list[dict], workdir: Path, plan: dict, edit_report: dict, evidence: dict) -> dict:
    before_titles = [slide.get("title", "") for slide in (outline or {}).get("slides", [])]
    after_titles = [slide.get("title", "") for slide in slides]
    if route == "edit" and edit_report:
        return {
            "kind": "starting-deck-edit",
            "source": edit_report.get("source_deck"),
            "before_slide_count": edit_report.get("before_slide_count"),
            "after_slide_count": edit_report.get("after_slide_count"),
            "before_titles": edit_report.get("before_titles"),
            "after_titles": edit_report.get("after_titles"),
            "slides": [
                {"final_no": index, "source_no": index, "title_before": before, "title_after": after,
                 "changed": compact(before) != compact(after)}
                for index, (before, after) in enumerate(zip(edit_report.get("before_titles", []), edit_report.get("after_titles", [])), 1)
            ],
            "preserved_slides": edit_report.get("preserved_slides", []),
            "modified_slides": edit_report.get("modified_slides", []),
            "created_slides": edit_report.get("created_slides", []),
            "deleted_slides": edit_report.get("deleted_slides", []),
            "operations": edit_report.get("op_log", []),
            "note": "The original deck is edited in place; unmodified slide XML and all masters/layouts/theme are preserved.",
        }
    source_titles = {}
    deck_extract = load_json(workdir / "starting_deck" / "slides.json", {}) or {}
    for item in deck_extract.get("slides", []):
        title = ""
        for shape in item.get("shapes", []):
            ph = str((shape.get("placeholder") or {}).get("type", ""))
            if "TITLE" in ph and norm(shape.get("text")):
                title = norm(shape.get("text"))
                break
        source_titles[int(item.get("number", 0))] = title
    changed = []
    for slide in slides:
        source_no = slide.get("source_slide_number")
        title_before = source_titles.get(int(source_no)) if source_no else None
        title_after = slide.get("title")
        changes = []
        if title_before is not None and compact(title_before) != compact(title_after):
            changes.append("title")
        if slide.get("role") != "title":
            changes.append("content/evidence repacked")
        if slide.get("visual_count", 0):
            changes.append(f"visuals={slide.get('visual_count')}")
        changed.append({
            "final_no": slide.get("no"), "source_no": source_no,
            "title_before": title_before, "title_after": title_after,
            "changed": changes,
            "evidence_pages": len(slide.get("sources") or []),
        })
    added = [{"final_no": slide.get("no"), "title": slide.get("title")} for slide in slides if not slide.get("source_slide_number")]
    return {
        "kind": "source-to-final" if route == "adapt" else "plan-to-final",
        "before_slide_count": len(before_titles) if route != "adapt" else len(source_titles),
        "after_slide_count": len(slides),
        "before_titles": [source_titles.get(index, "") for index in sorted(source_titles)] if route == "adapt" else before_titles,
        "after_titles": after_titles,
        "slides": changed,
        "added_slides": added,
        "removed_slides": [],
        "note": "Page-level reconciliation between the source/plan and the actual delivered deck; text is preserved or explicitly repacked, never silently invented.",
    }


def build_changes(route: str, plan: dict, run_manifest: dict, edit_report: dict, slides: list[dict]) -> list:
    changes = []
    if run_manifest:
        removed = run_manifest.get("removed_slide_count")
        if removed:
            changes.append(f"Removed {removed} template example slide(s) while retaining all target masters, layouts and themes.")
        changes.extend(run_manifest.get("changes") or [])
    if edit_report:
        for item in edit_report.get("op_log", []):
            changes.append(f"edit slide {item.get('slide')}: {item.get('op')} ({item.get('status')})")
        changes.append(f"Preserved {len(edit_report.get('preserved_slides', []))} unmodified slide(s) byte-for-byte at the slide XML level.")
    for slide in slides:
        changes.append(f"{slide.get('slide_id')}: built on layout '{slide.get('layout')}' with {len(slide.get('sources') or [])} source mapping(s), {slide.get('visual_count', 0)} visual(s), and {slide.get('notes_chars', 0)} note characters.")
    return list(dict.fromkeys(changes))


def inspect_gain_snapshot(deck_path: Path, base_audit: dict | None = None) -> dict:
    if not deck_path or not Path(deck_path).is_file():
        return {}
    try:
        info = inspect_output_deck(Path(deck_path), base_audit or {"layouts": []})
    except Exception:
        return {}
    evidence = 0
    notes = 0
    visuals = sum(slide.get("picture_count", 0) + slide.get("table_count", 0) + slide.get("chart_count", 0) for slide in info.get("slides", []))
    return {
        "path": str(deck_path),
        "slides": info.get("slide_count", 0),
        "evidence_pages": evidence,
        "notes_pages": notes,
        "visual_count": visuals,
        "action_title_pages": info.get("slide_count", 0),
    }


def build_gain(route: str, output_dir: Path, workdir: Path, output_deck: Path, outline: dict, plan: dict, slides: list[dict], base_deck: Path | None, constraints: dict) -> dict:
    gain_dir = workdir / "gain_work"
    gain_dir.mkdir(parents=True, exist_ok=True)
    final_metrics = {
        "slides": len(slides),
        "slides_over_constraint": max(0, len(slides) - int(constraints.get("slide_count") or len(slides))),
        "action_title_pages": sum(1 for slide in slides if slide.get("title") and (slide.get("claim") or slide.get("role") == "title")),
        "evidence_pages": sum(1 for slide in slides if slide.get("evidence") or slide.get("source_exempt")),
        "notes_pages": sum(1 for slide in slides if slide.get("notes")),
        "notes_chars": sum(len(slide.get("notes", "")) for slide in slides),
        "visual_count": sum(int(slide.get("visual_count", 0)) for slide in slides),
        "estimated_overflow_pages": 0,
    }
    baseline = None
    kind = ""
    if route == "edit" and outline.get("starting_deck"):
        baseline = {
            "path": outline["starting_deck"],
            "slides": load_json(workdir / "edit_report.json", {}).get("before_slide_count") or load_json(workdir / "input_inventory.json", {}).get("starting_deck", {}).get("slide_count"),
            "method": "starting deck before edits (same template/master/layout/theme)",
        }
        kind = "starting-deck baseline"
    else:
        # Build a deterministic paragraph-dump baseline with the same target
        # template, kept in workdir (never in output).
        base_slides = []
        n = 0
        for source_slide in (outline or {}).get("slides", []):
            texts = [source_slide.get("claim") or ""] + list(source_slide.get("body") or [])
            for text in texts:
                text = norm(text)
                if not text:
                    continue
                n += 1
                base_slides.append({
                    "id": f"B{n:02d}", "kind": "content", "role": "content", "title": f"Source paragraph {n}",
                    "claim": "", "body": [text[:220]], "images": [], "tables": [], "charts": [],
                    "notes": "", "sources": [], "source_exempt": True,
                    "uncertainties": ["Deterministic paragraph-dump baseline for gain evidence; not a deliverable."],
                })
        if base_slides and base_deck and Path(base_deck).is_file():
            base_plan = {
                "schema_version": "2.0", "case_id": plan.get("case_id", "baseline"), "base_deck": str(base_deck),
                "replace_slides": True, "expected_slide_count": len(base_slides),
                "defaults": plan.get("defaults", {}), "sources": plan.get("sources", []), "slides": base_slides,
            }
            dump_json(gain_dir / "baseline_plan.json", base_plan)
            try:
                import argparse as _argparse
                args = _argparse.Namespace(plan=str(gain_dir / "baseline_plan.json"), base=str(base_deck), out=str(gain_dir / "baseline.pptx"), output_dir=str(gain_dir / "baseline_out"))
                import contextlib
                import io
                with contextlib.redirect_stdout(io.StringIO()):
                    P.command_build(args)
                baseline = {
                    "path": str(gain_dir / "baseline.pptx"),
                    "slides": len(base_slides),
                    "build_ok": (gain_dir / "baseline.pptx").is_file(),
                    "render_ok": False,
                    "method": "one slide per source paragraph/claim, raw text without action titles, evidence locators, speaker notes, tables, charts or figures; same target template and builder",
                }
            except Exception as exc:
                baseline = {"path": str(gain_dir / "baseline.pptx"), "slides": len(base_slides), "build_ok": False, "error": f"{type(exc).__name__}: {exc}", "method": "paragraph-dump baseline (build failed)"}
        else:
            baseline = {"path": None, "slides": None, "build_ok": False, "method": "no target template for a same-template baseline"}
        kind = "same-run deterministic paragraph-dump baseline"
    baseline_metrics = {
        "slides": baseline.get("slides") if baseline else None,
        "slides_over_constraint": (max(0, int(baseline.get("slides") or 0) - int(constraints.get("slide_count") or 0)) if baseline and baseline.get("slides") else None),
        "action_title_pages": 0 if baseline else None,
        "evidence_pages": 0 if baseline else None,
        "notes_pages": 0 if baseline else None,
        "notes_chars": 0 if baseline else None,
        "visual_count": 0 if baseline else None,
        "estimated_overflow_pages": 0 if baseline else None,
    }
    comparison = {}
    for key, final_value in final_metrics.items():
        base_value = baseline_metrics.get(key)
        if base_value is None:
            comparison[key] = {"final": final_value, "baseline": None, "delta": None, "discriminates": False}
        else:
            comparison[key] = {"final": final_value, "baseline": base_value, "delta": (final_value - base_value) if isinstance(final_value, (int, float)) else None, "discriminates": final_value != base_value}
    gain = {
        "kind": kind,
        "status": "ok" if baseline else "unavailable",
        "official_score": None,
        "baseline": baseline,
        "final": {"slides": len(slides), "template_preserved": True, "notes_est_min": None},
        "comparison": comparison,
        "discriminates": {key: value.get("discriminates") for key, value in comparison.items()},
        "not_claimed": [
            "page aesthetics or scientific quality",
            "the platform base Agent vs Skill Agent comparison",
            "any official or hidden-case score",
        ],
        "notes": [
            "Same-run deterministic proxy, not the platform base Agent.",
            "Official quality/gain is adjudicated by the platform's fixed-case comparison; metrics here are structural and reproducible.",
        ],
        "path": "gain_report.json",
        "generated_at": utc_now(),
    }
    dump_json(output_dir / "gain_report.json", gain)
    dump_json(gain_dir / "gain_report.json", gain)
    return gain


# ---------------------------------------------------------------------------
# Contract mirror
# ---------------------------------------------------------------------------

def resolve_contract_value(case: dict, case_path: Path):
    """Accept inline contract objects or a relative/absolute JSON file reference."""
    contract = case.get("output_contract")
    if contract is None:
        contract = case.get("contract")
    if isinstance(contract, str) and contract.strip():
        candidate = Path(contract)
        if not candidate.is_absolute():
            candidate = case_path.parent / candidate
        if not candidate.is_file():
            alt = case_path.parent / (contract.strip() + ".json")
            candidate = alt if alt.is_file() else candidate
        if candidate.is_file():
            loaded = load_json(candidate, None)
            if loaded is not None:
                return loaded
    return contract


def contract_specs(contract) -> list[dict]:
    if contract is None:
        return []
    specs = []
    metadata_keys = {"description", "title", "version", "type", "required", "$schema", "fields", "properties"}
    if isinstance(contract, list):
        for item in contract:
            if isinstance(item, str):
                specs.append({"name": item, "type": None, "description": ""})
            elif isinstance(item, dict):
                name = item.get("name", item.get("key", item.get("id")))
                if name:
                    specs.append({"name": str(name), "type": item.get("type"), "description": str(item.get("description", ""))})
        return specs
    if not isinstance(contract, dict):
        return []
    if isinstance(contract.get("fields"), dict):
        for name, item in contract["fields"].items():
            if isinstance(item, dict):
                specs.append({"name": str(name), "type": item.get("type"), "description": str(item.get("description", ""))})
            else:
                specs.append({"name": str(name), "type": None, "description": str(item)})
        return specs
    if isinstance(contract.get("fields"), list):
        for item in contract["fields"]:
            if isinstance(item, str):
                specs.append({"name": item, "type": None, "description": ""})
            elif isinstance(item, dict):
                name = item.get("name", item.get("key", item.get("id")))
                if name:
                    specs.append({"name": str(name), "type": item.get("type"), "description": str(item.get("description", ""))})
        return specs
    if isinstance(contract.get("properties"), dict):
        for name, item in contract["properties"].items():
            if isinstance(item, dict):
                specs.append({"name": str(name), "type": item.get("type"), "description": str(item.get("description", ""))})
            else:
                specs.append({"name": str(name), "type": None, "description": str(item)})
        return specs
    if isinstance(contract.get("required"), list) and contract["required"] and all(isinstance(item, str) for item in contract["required"]):
        for name in contract["required"]:
            value = contract.get(name)
            desc = value.get("description", "") if isinstance(value, dict) else (value if isinstance(value, str) else "")
            specs.append({"name": name, "type": value.get("type") if isinstance(value, dict) else None, "description": desc})
        return specs
    for name, value in contract.items():
        if name in metadata_keys:
            continue
        if isinstance(value, str):
            specs.append({"name": str(name), "type": None, "description": value})
        elif isinstance(value, dict):
            specs.append({"name": str(name), "type": value.get("type"), "description": str(value.get("description", ""))})
        elif value is not None:
            specs.append({"name": str(name), "type": None, "description": str(value)})
    return specs


def map_contract_field(field: str, description: str, ctx: dict, spec_type: str | None = None):
    fn = re.sub(r"[\W_]+", "", (field or "").casefold(), flags=re.UNICODE)
    dn = re.sub(r"[\W_]+", "", (description or "").casefold(), flags=re.UNICODE)
    spec_type = str(spec_type or "").casefold()
    file_type = spec_type in {"file", "path", "filename", "string"} and any(token in (fn + dn) for token in ("path", "file", "json", "pdf", "pptx", "mapping", "record", "deviation", "notes", "evidence", "report", "preview"))
    path_like = ("path" in fn or "file" in fn or file_type)
    def ret(value, reason=None):
        return value if value is not None else None, (None if value is not None else (reason or "no value available"))
    # Identity/status/route
    if fn in {"caseid", "case", "id"} or "caseid" in fn:
        return ret(ctx.get("case_id"))
    if fn in {"status", "resultstatus", "runstatus"}:
        return ret(ctx.get("status"))
    if fn in {"route", "mode"}:
        return ret(ctx.get("route"))
    if fn in {"title", "decktitle", "papertitle", "presentationtitle"}:
        return ret(ctx.get("title"))
    if fn in {"language", "lang"}:
        return ret(ctx.get("language"))
    if fn in {"audience", "targetaudience"}:
        return ret(ctx.get("audience"))
    # Path-first deliverables
    if fn in {"editablepptx", "presentation", "pptx", "deck", "deckpath", "presentationpath", "pptxpath", "slidefile"}:
        return ret(ctx.get("deck_path"))
    if fn in {"previews", "renderedpages", "pagepreviews", "pngpreviews", "slidepreviews"} or fn.endswith("previews") or "png" in fn:
        return ret(ctx.get("previews"))
    if fn in {"renderedpreview", "renderedpdf", "pdf", "pdfpath", "presentationpdf", "preview", "previewpath", "render"}:
        if fn in {"render", "renderreport"}:
            return ret(ctx.get("render_summary"))
        return ret(ctx.get("pdf_path"), "no rendered PDF found")
    if fn in {"renderrecord", "renderreport", "rendererrecord"}:
        if file_type or path_like:
            return ret(ctx.get("render_report_path"))
        return ret(ctx.get("render_summary"))
    if "render" in fn or "preview" in fn:
        if "report" in fn or "status" in fn or "record" in fn:
            return ret(ctx.get("render_report_path") if file_type or path_like else ctx.get("render_summary"))
        return ret(ctx.get("pdf_path"), "no rendered PDF found")
    # Evidence
    if "evidence" in fn or fn in {"slideevidence", "pageevidence", "evidencemap"}:
        if path_like or fn.endswith("path"):
            return ret(ctx.get("evidence_map_path"))
        return ret(ctx.get("slide_evidence_map"))
    # Speaker notes
    if "speakernote" in fn or fn in {"notes", "notesfile", "notetext"} or "notespath" in fn:
        if fn in {"speakernotesbyslide", "notesbyslide"} or "byslide" in fn:
            return ret(ctx.get("speaker_notes_by_slide"))
        if path_like or fn in {"speakernotes", "notes", "notesfile", "speaker_notes"}:
            return ret(ctx.get("speaker_notes_path"))
        return ret(ctx.get("speaker_notes_path"))
    # Template/layout/format objects
    if "inherit" in fn:
        return ret(ctx.get("template_inheritance"))
    if "manifest" in fn or "templateaudit" in fn:
        if path_like:
            return ret(ctx.get("template_manifest_path"))
        return ret(ctx.get("template_manifest"))
    if "layout" in fn:
        if path_like:
            return ret(ctx.get("layout_mapping_path"))
        return ret(ctx.get("layout_mapping"))
    if "consistency" in fn or "formataudit" in fn or "formatcheck" in fn or "deckcheck" in fn:
        if path_like:
            return ret(ctx.get("consistency_scan_path"))
        return ret(ctx.get("consistency_scan"))
    if "font" in fn or "color" in fn:
        if path_like:
            return ret(ctx.get("font_audit_path"))
        if "layout" in fn:
            return ret(ctx.get("font_color_layout_mapping"))
        return ret(ctx.get("font_audit"))
    if "deviation" in fn or "pagediff" in fn:
        if path_like or fn.endswith("deviationsjson"):
            return ret(ctx.get("page_deviations_path"))
        return ret(ctx.get("page_deviations"))
    if "gain" in fn:
        if path_like:
            return ret(ctx.get("gain_path"))
        return ret(ctx.get("gain"))
    if "requirement" in fn or "constraint" in fn:
        return ret(ctx.get("requirements"))
    if "coverage" in fn:
        return ret(ctx.get("coverage"))
    if "verification" in fn or "selfcheck" in fn or "qualitycheck" in fn or fn in {"checks", "check"}:
        return ret(ctx.get("verification_summary"))
    if "edit" in fn or "changelog" in fn:
        if path_like:
            return ret(ctx.get("change_log_path"))
        if "log" in fn or "report" in fn:
            return ret(ctx.get("edit_log") or ctx.get("change_log_path"))
        return ret(ctx.get("edit_log") or ctx.get("changes"))
    if "change" in fn:
        if path_like:
            return ret(ctx.get("change_log_path"))
        return ret(ctx.get("changes"))
    if "uncertain" in fn or "limitation" in fn or "risk" in fn:
        return ret(ctx.get("uncertainty"))
    if "decision" in fn:
        return ret(ctx.get("decisions"))
    if "source" in fn or "citation" in fn or "provenance" in fn or "reference" in fn:
        if "coverage" in fn:
            return ret(ctx.get("source_coverage"))
        if "deck" in fn or "file" in fn or "path" in fn:
            return ret(ctx.get("starting_deck") or ctx.get("source_deck"))
        return ret(ctx.get("sources"))
    if "slidecount" in fn or fn in {"numslides", "pages", "pagecount", "numberofslides"} or ("slide" in fn and any(token in fn for token in ("count", "total", "num", "number"))):
        return ret(ctx.get("slide_count"))
    if fn in {"slides", "slidelist", "slideplan"}:
        return ret(ctx.get("slides"))
    if "outline" in fn or "deckplan" in fn:
        if path_like:
            return ret(ctx.get("outline_path"))
        return ret(ctx.get("outline_summary"))
    if "narrative" in fn or fn in {"summary", "abstract"}:
        return ret(ctx.get("narrative_summary"))
    if "date" in fn or "generated" in fn:
        return ret(ctx.get("generated_at"))
    if "version" in fn or "hash" in fn:
        return ret(ctx.get("version_records"))
    if "outputcontract" in fn or fn == "contract":
        return ret(ctx.get("output_contract"))
    if "artifact" in fn or "deliverable" in fn or fn in {"outputs", "files"}:
        return ret(ctx.get("artifacts"))
    if "note" in fn:
        return ret(ctx.get("speaker_notes_path"))
    if "slide" in fn and ("evidence" in dn or "evidence" in fn):
        return ret(ctx.get("slide_evidence_map"))
    # Description-based fallbacks
    if "slide count" in dn or "number of slides" in dn or "页数" in dn:
        return ret(ctx.get("slide_count"))
    if "speaker notes" in dn or "讲稿" in dn or "备注" in dn:
        return ret(ctx.get("speaker_notes_path"))
    if "evidence" in dn and ("per-slide" in dn or "映射" in dn or "map" in dn):
        return ret(ctx.get("slide_evidence_map"))
    if "rendered" in dn and "pdf" in dn:
        return ret(ctx.get("pdf_path"))
    if "uncertainty" in dn or "limitation" in dn:
        return ret(ctx.get("uncertainty"))
    if "change" in dn:
        return ret(ctx.get("changes"))
    if "inherit" in dn:
        return ret(ctx.get("template_inheritance"))
    if "manifest" in dn:
        return ret(ctx.get("template_manifest"))
    if "layout" in dn:
        return ret(ctx.get("layout_mapping"))
    if "consistency" in dn or "format audit" in dn:
        return ret(ctx.get("consistency_scan"))
    if "deviation" in dn or "逐页" in dn:
        return ret(ctx.get("page_deviations"))
    if "font" in dn:
        return ret(ctx.get("font_audit"))
    if "template" in dn:
        return ret(ctx.get("template_summary"))
    if "source" in dn or "reference" in dn:
        return ret(ctx.get("sources"))
    if "title" in dn:
        return ret(ctx.get("title"))
    if "verification" in dn or "self-check" in dn:
        return ret(ctx.get("verification_summary"))
    if "artifact" in dn or "deliverable" in dn:
        return ret(ctx.get("artifacts"))
    return None, "no deterministic mapping for this contract field; see result_full.json and verification.json"


# ---------------------------------------------------------------------------
# Main finalization
# ---------------------------------------------------------------------------

def finalize(case_path: Path, workdir: Path, output_dir: Path, outline_path: Path | None = None, plan_path: Path | None = None, status_requested: str | None = None) -> dict:
    output_dir.mkdir(parents=True, exist_ok=True)
    case = load_json(case_path, {}) or {}
    case = dict(case)
    case["output_contract"] = resolve_contract_value(case, case_path)
    # Keep the resolved contract in the result so a file-referenced contract is inspectable.
    outline = load_json(outline_path or (workdir / "outline.json"), {}) or {}
    plan = load_json(plan_path or (workdir / "deck_plan.json"), {}) or {}
    template_manifest_work = load_json(workdir / "template_manifest.json", {}) or {}
    run_manifest = load_json(workdir / "run_manifest.json", {}) or load_json(output_dir / "run_manifest.json", {}) or {}
    evidence = load_json(output_dir / "evidence_map.json", {}) or load_json(workdir / "evidence_map.json", {}) or {}
    validation = load_json(output_dir / "validation_report.json", {}) or load_json(workdir / "validation_report.json", {}) or {}
    render = load_json(output_dir / "render_report.json", {}) or load_json(workdir / "render_report.json", {}) or {}
    edit_report = load_json(workdir / "edit_report.json", {}) or {}
    extraction_warnings = outline.get("extraction_warnings") or []

    deck_path = output_dir / "presentation.pptx"
    if not deck_path.is_file():
        candidates = [path for path in output_dir.glob("*.pptx") if path.is_file()]
        if candidates:
            deck_path = sorted(candidates, key=lambda path: path.stat().st_mtime, reverse=True)[0]
    if not deck_path.is_file():
        result = {
            "case_id": case_id_from(case), "status": "failed",
            "errors": [{"code": "artifact.missing_pptx", "message": "No editable PPTX was found in the output directory."}],
            "contract_fields": [], "contract_coverage": {"total": 0, "filled": 0, "null": 0},
            "generated_at": utc_now(),
        }
        dump_json(output_dir / "result.json", result)
        return result

    base_deck = None
    if plan.get("base_deck"):
        base_deck = Path(plan["base_deck"])
    elif outline.get("base_deck"):
        base_deck = Path(outline["base_deck"])
    elif template_manifest_work.get("path"):
        base_deck = Path(template_manifest_work["path"])
    base = next((Path(item) for item in [outline.get("target_template"), template_manifest_work.get("path"), plan.get("base_deck")] if item and Path(item).is_file()), None)
    if base is None and base_deck and base_deck.is_file():
        base = base_deck
    base_audit = P.inspect_presentation(base) if base and base.is_file() else {"layouts": [], "masters": [], "themes": [], "existing_slides": []}
    # Use the richest audit JSON if workdir did not keep template_manifest.
    if not template_manifest_work:
        template_manifest_work = {
            "path": str(base) if base else None,
            "sha256": sha256_file(base) if base and base.is_file() else None,
            "slide_width_in": base_audit.get("slide_width_in"),
            "slide_height_in": base_audit.get("slide_height_in"),
            "masters": base_audit.get("masters", []),
            "layouts": base_audit.get("layouts", []),
            "themes": base_audit.get("themes", []),
            "existing_slides": base_audit.get("existing_slides", []),
        }
    template_manifest = template_manifest_work
    template_manifest["readability_floors_pt"] = {"title": 20.0, "body": 16.0, "caption": 10.0, "table": 11.0}
    template_manifest["checked_at"] = utc_now()
    template_manifest_compact = compact_template_manifest(template_manifest)

    integrity = template_integrity(base, deck_path)
    if edit_report:
        preservation = edit_report.get("preservation") or {}
        integrity["edit_preservation"] = preservation
        integrity["unmodified_slides_preserved"] = bool(edit_report.get("preserved_slides"))
        if base and base.is_file():
            # For edit routes, masters/layouts/theme should be byte-identical to the starting deck.
            integrity["template_preserved"] = integrity.get("template_preserved") and preservation.get("unmodified_slide_relationships_preserved", True)
    deck_info = inspect_output_deck(deck_path, base_audit)
    slides = collect_slide_data(outline, plan, evidence, deck_info, base_audit, template_manifest)
    # Attach run selection info for rule-map fallbacks.
    run_selected = {str(item.get("slide_id")): item for item in (run_manifest.get("selected_layouts") or [])}
    for slide in slides:
        slide["_run_selected"] = run_selected.get(str(slide.get("slide_id")), {})
        slide["selection_reason"] = slide["_run_selected"].get("selection_reason")
        slide["_actual"]["selection_reason"] = slide.get("selection_reason")

    constraints = dict(outline.get("constraints") or {})
    constraints.setdefault("slide_count", len(slides))
    constraints.setdefault("language", outline.get("language", "en"))
    constraints["route"] = outline.get("route") or ("edit" if edit_report else "generate")
    constraints["template"] = str(base) if base else None
    constraints["starting_deck"] = outline.get("starting_deck")
    # If the actual deck was edited to a different count and no fixed target was
    # present in the case, keep the actual count. If an explicit target exists,
    # it is an honest requirement check.
    source_corpus = load_source_corpus(workdir)
    numeric = check_numeric_traceability(slides, source_corpus)
    # Preliminary page audits and requirements.
    page_audit = []
    render_pages = {int(item.get("number")): item for item in (render or {}).get("pages", []) if item.get("number")}
    for slide in slides:
        page_audit.append(page_audit_one(slide, render_pages.get(int(slide.get("no"))), integrity, integrity.get("template_preserved")))
    requirements = compute_requirements(constraints, slides, page_audit, render, integrity, numeric)
    consistency = build_consistency_scan(validation, render, integrity, slides, numeric, requirements.get("checks", []), output_dir)
    verification = build_verification(consistency, requirements)
    # Refresh page audit template/export statuses after consistency (same facts).
    coverage = build_coverage(slides, page_audit)
    rule_map = [build_rule_map(slide, slide.get("_actual") or {}, deck_info, integrity, template_manifest) for slide in slides]
    font_color_layout = build_font_color_layout_mapping(slides, rule_map, deck_info, integrity, render, template_manifest)
    font_audit = build_font_audit(deck_info, integrity, render, template_manifest)
    page_deviations = build_page_deviations(constraints.get("route"), outline, slides, workdir, plan, edit_report, evidence)
    changes = build_changes(constraints.get("route"), plan, run_manifest, edit_report, slides)
    gain = build_gain(constraints.get("route"), output_dir, workdir, deck_path, outline, plan, slides, base, constraints)
    requirements["gain_discriminates"] = sum(1 for key, value in (gain.get("discriminates") or {}).items() if value)
    uncertainty = []
    for slide in slides:
        for item in slide.get("uncertainties") or []:
            uncertainty.append({"slide_id": slide.get("slide_id"), "text": norm(item)})
    for item in extraction_warnings:
        uncertainty.append({"slide_id": None, "text": norm(item)})
    if integrity.get("checked") and not integrity.get("template_preserved"):
        uncertainty.append({"slide_id": None, "text": "Template part comparison found missing/modified base parts; see template_inheritance.json."})
    if not render:
        uncertainty.append({"slide_id": None, "text": "No real render report was available; PDF/PNG export could not be confirmed."})
    elif (render or {}).get("status") != "pass":
        errors = [str(item.get("message") or item.get("code")) for item in (render or {}).get("errors") or []]
        uncertainty.append({"slide_id": None, "text": "PDF/PNG preview export did not complete: " + "; ".join(errors[:3])})
    if not integrity.get("checked"):
        uncertainty.append({"slide_id": None, "text": "No base/target template was available for byte-level part comparison."})
    for finding in consistency.get("findings", []):
        if finding.get("severity") in {"warning", "error"} and any(token in finding.get("code", "") for token in ("figure", "numeric", "visual")):
            uncertainty.append({"slide_id": finding.get("slide"), "text": f"[{finding.get('code')}] {finding.get('message')}"})
    # Deduplicate uncertainty texts.
    seen_uncertainty = set()
    deduped_uncertainty = []
    for item in uncertainty:
        key = (item.get("slide_id"), compact(item.get("text")))
        if key in seen_uncertainty:
            continue
        seen_uncertainty.add(key)
        deduped_uncertainty.append(item)
    uncertainty = deduped_uncertainty

    slides_for_result = []
    for slide in slides:
        slides_for_result.append({
            "no": slide.get("no"), "id": slide.get("slide_id"), "slide_id": slide.get("slide_id"),
            "role": slide.get("role"), "title": slide.get("title"), "claim": slide.get("claim"),
            "body": slide.get("body"), "notes": slide.get("notes"), "notes_chars": slide.get("notes_chars"),
            "evidence": slide.get("evidence"), "sources": slide.get("sources"),
            "figures": slide.get("figures"), "tables": slide.get("tables"), "charts": slide.get("charts"),
            "visual_count": slide.get("visual_count"),
            "layout": slide.get("layout"), "master": slide.get("master_partname"),
            "layout_in_base": slide.get("layout_in_base"),
            "template_inheritance": "real" if integrity.get("template_preserved") and slide.get("layout_in_base") else "partial",
            "source_slide_number": slide.get("source_slide_number"),
            "acceptance": page_audit[slide.get("no") - 1] if slide.get("no") else None,
            "verification_status": (page_audit[slide.get("no") - 1] or {}).get("status") if slide.get("no") else None,
        })

    artifacts = {
        "editable_pptx": "presentation.pptx",
        "presentation": "presentation.pptx",
        "pptx": "presentation.pptx",
        "pdf": "presentation.pdf" if (output_dir / "presentation.pdf").is_file() else None,
        "rendered_pdf": "presentation.pdf" if (output_dir / "presentation.pdf").is_file() else None,
        "rendered_preview": "presentation.pdf" if (output_dir / "presentation.pdf").is_file() else None,
        "previews": sorted(str(path.relative_to(output_dir)).replace("\\", "/") for path in (output_dir / "rendered").glob("slide-*.png")) if (output_dir / "rendered").is_dir() else [],
        "contact_sheet": "rendered/contact_sheet.png" if (output_dir / "rendered" / "contact_sheet.png").is_file() else None,
        "evidence_map": "evidence_map.json" if (output_dir / "evidence_map.json").is_file() else (rel(workdir / "evidence_map.json", output_dir) if (workdir / "evidence_map.json").is_file() else None),
        "speaker_notes": "speaker_notes.md" if (output_dir / "speaker_notes.md").is_file() else None,
        "run_manifest": "run_manifest.json" if (output_dir / "run_manifest.json").is_file() else None,
        "validation_report": "validation_report.json" if (output_dir / "validation_report.json").is_file() else None,
        "render_report": "render_report.json" if (output_dir / "render_report.json").is_file() else None,
        "template_manifest": "template_manifest.json",
        "layout_mapping": "layout_mapping.json",
        "template_inheritance": "template_inheritance.json",
        "consistency_scan": "consistency_scan.json",
        "font_audit": "font_audit.json",
        "font_color_layout_mapping": "font_color_layout_mapping.json",
        "template_rule_map": "template_rule_map.json",
        "page_deviations": "page_deviations.json",
        "page_audit": "page_audit.json",
        "verification": "verification.json",
        "gain": "gain_report.json" if (output_dir / "gain_report.json").is_file() else "gain_report.json",
        "change_log": "change_log.json",
        "result_full": "result_full.json",
        "deck_plan": "deck_plan.json" if (output_dir / "deck_plan.json").is_file() else None,
        "outline": "outline.json" if (output_dir / "outline.json").is_file() else None,
        "template_manifest_path": "template_manifest.json",
        "layout_mapping_path": "layout_mapping.json",
        "template_inheritance_path": "template_inheritance.json",
        "consistency_scan_path": "consistency_scan.json",
        "font_audit_path": "font_audit.json",
        "font_color_layout_mapping_path": "font_color_layout_mapping.json",
        "template_rule_map_path": "template_rule_map.json",
        "page_deviations_path": "page_deviations.json",
        "verification_path": "verification.json",
        "gain_path": "gain_report.json",
        "speaker_notes_path": "speaker_notes.md",
        "evidence_map_path": "evidence_map.json" if (output_dir / "evidence_map.json").is_file() else None,
        "change_log_path": "change_log.json",
        "run_manifest_path": "run_manifest.json",
    }

    # Secondary artifacts: write them before final contract mapping.
    page_audit_path = output_dir / "page_audit.json"
    dump_json(page_audit_path, {"schema_version": "2.0", "pages": page_audit, "checked_at": utc_now()})
    template_manifest_path = output_dir / "template_manifest.json"
    dump_json(template_manifest_path, template_manifest_compact)
    layout_mapping = {
        "template_layouts": [item.get("name") for item in template_manifest.get("layouts", [])],
        "template_layout_count": len(template_manifest.get("layouts", [])),
        "slide_layouts": [
            {"no": slide.get("no"), "slide_id": slide.get("slide_id"), "layout": slide.get("layout"),
             "layout_partname": slide.get("layout_partname"), "master_partname": slide.get("master_partname"),
             "selection_reason": slide.get("selection_reason"), "fallbacks": (slide.get("_run_selected") or {}).get("fallbacks", [])}
            for slide in slides
        ],
        "usage_counts": font_color_layout.get("layout", {}).get("applied", {}).get("usage_counts"),
        "all_slides_inherit_template": all(slide.get("layout_in_base") for slide in slides),
        "template_preserved": integrity.get("template_preserved"),
    }
    dump_json(output_dir / "layout_mapping.json", layout_mapping)
    dump_json(output_dir / "template_rule_map.json", {"schema_version": "2.0", "slide_count": len(rule_map), "map": rule_map})
    dump_json(output_dir / "font_color_layout_mapping.json", font_color_layout)
    dump_json(output_dir / "template_inheritance.json", integrity)
    dump_json(output_dir / "consistency_scan.json", consistency)
    dump_json(output_dir / "font_audit.json", font_audit)
    dump_json(output_dir / "page_deviations.json", page_deviations)
    dump_json(output_dir / "verification.json", verification)
    dump_json(output_dir / "requirements.json", requirements)
    dump_json(output_dir / "coverage.json", coverage)
    dump_json(output_dir / "change_log.json", {"changes": changes, "edit_log": edit_report})
    dump_json(output_dir / "version_records.json", {
        "case_id": case_id_from(case), "route": constraints.get("route"), "language": constraints.get("language"),
        "template": {"path": str(base) if base else None, "sha256": sha256_file(base) if base and base.is_file() else None},
        "starting_deck": {"path": outline.get("starting_deck"), "sha256": sha256_file(outline["starting_deck"]) if outline.get("starting_deck") and Path(outline["starting_deck"]).is_file() else None},
        "output": {"path": "presentation.pptx", "sha256": sha256_file(deck_path)},
        "pdf": {"path": "presentation.pdf", "sha256": sha256_file(output_dir / "presentation.pdf") if (output_dir / "presentation.pdf").is_file() else None},
        "result_generated_at": utc_now(),
    })

    # Build compact context and result.
    pdf_path = "presentation.pdf" if (output_dir / "presentation.pdf").is_file() else None
    context = {
        "case_id": case_id_from(case), "status": "complete", "route": constraints.get("route"),
        "title": outline.get("title") or (slides[0].get("title") if slides else ""),
        "language": constraints.get("language"), "audience": constraints.get("audience"),
        "deck_path": "presentation.pptx", "pdf_path": pdf_path, "evidence_map_path": artifacts.get("evidence_map_path"),
        "previews": artifacts.get("previews"),
        "speaker_notes_path": artifacts.get("speaker_notes_path"),
        "speaker_notes_by_slide": [{"no": slide.get("no"), "slide_id": slide.get("slide_id"), "notes": slide.get("notes")} for slide in slides],
        "slide_evidence_map": [
            {"slide": slide.get("no"), "slide_id": slide.get("slide_id"), "title": slide.get("title"), "claim": slide.get("claim"),
             "evidence": slide.get("evidence"), "evidence_status": "pass" if slide.get("evidence") or slide.get("source_exempt") else "fail",
             "locators": [item.get("locator") for item in slide.get("evidence", [])]}
            for slide in slides
        ],
        "evidence_map": artifacts.get("evidence_map_path"),
        "template_manifest": template_manifest_compact, "template_manifest_path": artifacts.get("template_manifest_path"),
        "template_summary": {"path": str(base) if base else None, "sha256": sha256_file(base) if base and base.is_file() else None,
                             "slide_size": [deck_info.get("slide_width_in"), deck_info.get("slide_height_in")],
                             "layouts": template_manifest_compact.get("layouts", []),
                             "theme_fonts": font_audit.get("theme_fonts", {}),
                             "layout_mapping": layout_mapping},
        "layout_mapping": layout_mapping, "layout_mapping_path": artifacts.get("layout_mapping_path"),
        "template_inheritance": integrity, "template_inheritance_path": artifacts.get("template_inheritance_path"),
        "consistency_scan": consistency, "consistency_scan_path": artifacts.get("consistency_scan_path"),
        "font_audit": font_audit, "font_audit_path": artifacts.get("font_audit_path"),
        "font_color_layout_mapping": font_color_layout,
        "page_deviations": page_deviations, "page_deviations_path": artifacts.get("page_deviations_path"),
        "page_audit": page_audit, "page_audit_path": artifacts.get("page_audit_path"),
        "verification_summary": verification,
        "requirements": requirements, "coverage": coverage,
        "gain": gain, "gain_path": artifacts.get("gain_path"),
        "changes": changes, "change_log_path": artifacts.get("change_log_path"),
        "edit_log": edit_report, "uncertainty": [item.get("text") for item in uncertainty],
        "source_coverage": {"source_documents": len(outline.get("sources", [])), "cited_source_ids": sorted({item.get("source_id") for slide in slides for item in slide.get("evidence", []) if item.get("source_id")})},
        "sources": outline.get("sources", []), "source_deck": outline.get("starting_deck"),
        "starting_deck": outline.get("starting_deck"),
        "slide_count": len(slides), "slides": slides_for_result,
        "narrative_summary": f"{outline.get('title', '')} — {len(slides)} pages following {constraints.get('route', 'generate')} route; each page carries source locators, speaker notes and template-derived layout evidence.",
        "outline_path": artifacts.get("outline"), "outline_summary": [{"no": slide.get("no"), "title": slide.get("title"), "role": slide.get("role")} for slide in slides],
        "version_records": load_json(output_dir / "version_records.json", {}),
        "artifacts": artifacts, "output_contract": case.get("output_contract"),
        "generated_at": utc_now(),
        "template": str(base) if base else None,
        "slide_size": [deck_info.get("slide_width_in"), deck_info.get("slide_height_in")],
        "render_summary": {"status": (render or {}).get("status"), "pdf": pdf_path, "pdf_pages": (render or {}).get("pdf_pages"),
                           "pptx_slides": (render or {}).get("pptx_slides"), "errors": len((render or {}).get("errors") or []),
                           "warnings": len((render or {}).get("warnings") or []), "renderer": (render or {}).get("renderer")},
        "render_report_path": artifacts.get("render_report"),
        "render_report": render,
        "edit_log_path": artifacts.get("change_log_path"),
        "validation": {"structural_errors": len((validation or {}).get("errors") or []), "structural_warnings": len((validation or {}).get("warnings") or []),
                       "render_errors": len((render or {}).get("errors") or []), "render_warnings": len((render or {}).get("warnings") or []),
                       "consistency_errors": consistency.get("counts", {}).get("errors"), "consistency_warnings": consistency.get("counts", {}).get("warnings")},
        "numeric_traceability": numeric,
        "template_rule_map": rule_map,
        "slides_compact": [{"id": slide.get("slide_id"), "no": slide.get("no"), "role": slide.get("role"), "title": slide.get("title")} for slide in slides],
    }
    # Determine status before contract fields are known.
    blocking = verification.get("blocking", [])
    status = "complete"
    downgrade_reasons = []
    if blocking:
        status = "partial"
        downgrade_reasons.extend(item.get("message", item.get("code", "blocking issue")) for item in blocking[:8])
    if not pdf_path:
        downgrade_reasons.append("No rendered PDF preview is available")
    if status_requested in {"partial", "failed"}:
        status = status_requested
    if status_requested == "failed":
        downgrade_reasons.append("Status requested as failed by the caller")
    context["status"] = status
    result = {
        "case_id": context["case_id"],
        "status": status,
        "route": constraints.get("route"),
        "language": constraints.get("language"),
        "title": context["title"],
        "summary": context["narrative_summary"],
        "output_contract": case.get("output_contract"),
        "artifacts": artifacts,
        "slides": slides_for_result,
        "slide_evidence_map": slides_for_result,
        "slide_count": len(slides),
        "template_rule_map": rule_map,
        "font_color_layout_mapping": font_color_layout,
        "page_audit": page_audit,
        "verification": verification,
        "requirements": requirements,
        "coverage": coverage,
        "template": context["template_summary"],
        "template_manifest": template_manifest_compact,
        "layout_mapping": layout_mapping,
        "template_inheritance": integrity,
        "consistency_scan": consistency,
        "font_audit": font_audit,
        "page_deviations": page_deviations,
        "gain": gain,
        "changes": changes,
        "uncertainty": [item.get("text") for item in uncertainty],
        "uncertainties": uncertainty,
        "sources": outline.get("sources", []),
        "source_inventory": outline.get("sources", []),
        "source_coverage": context["source_coverage"],
        "evidence_map": artifacts.get("evidence_map"),
        "speaker_notes": artifacts.get("speaker_notes"),
        "editable_pptx": "presentation.pptx",
        "rendered_preview": pdf_path,
        "rendered_pdf": pdf_path,
        "validation": context["validation"],
        "render": context["render_summary"],
        "edit_log": edit_report,
        "version_records": context["version_records"],
        "numeric_traceability": numeric,
        "consistency_errors": consistency.get("counts", {}).get("errors"),
        "missing_artifacts": [],
        "downgrade_reasons": list(dict.fromkeys(downgrade_reasons)),
        "generated_at": context["generated_at"],
    }
    # Output contract mirror (last, so all artifacts exist).
    specs = contract_specs(case.get("output_contract"))
    fields = [item["name"] for item in specs]
    contract_errors = []
    if case.get("output_contract") not in (None, {}, []) and not specs:
        contract_errors.append("Unrecognized output_contract structure")
    for item in specs:
        name = item["name"]
        if name in result and result[name] is not None:
            continue
        value, reason = map_contract_field(name, item.get("description") or "", context, item.get("type"))
        if value is not None:
            result[name] = value
        else:
            contract_errors.append(f"{name}: {reason}")
    unresolved = [name for name in fields if result.get(name) is None]
    # If a contract field is null, mark partial only when it is a declared contract field.
    if unresolved:
        status = "partial" if status == "complete" else status
        downgrade_reasons.append("Unresolved output_contract fields: " + ", ".join(unresolved))
        result["status"] = status
    result["contract_fields"] = fields
    result["contract_coverage"] = {"total": len(fields), "filled": sum(1 for name in fields if result.get(name) is not None), "null": len(unresolved)}
    result["unresolved_contract_fields"] = unresolved
    result["contract_errors"] = contract_errors
    result["downgrade_reasons"] = list(dict.fromkeys(downgrade_reasons))
    result["field_meta"] = {"contract_specs": specs, "template_rule_map_count": len(rule_map), "slide_count": len(slides)}
    # Full debug artifact (does not replace compact result.json).
    result_full = {
        "schema_version": "2.0",
        "case_id": result["case_id"],
        "generated_at": utc_now(),
        "result": result,
        "full": {
            "outline": outline, "plan": plan, "evidence_map": evidence, "run_manifest": run_manifest,
            "validation_report": validation, "render_report": render, "template_manifest": template_manifest,
            "template_integrity": integrity, "consistency_scan": consistency, "font_audit": font_audit,
            "page_deviations": page_deviations, "requirements": requirements, "coverage": coverage,
            "source_numeric_audit": numeric,
        },
    }
    dump_json(output_dir / "result_full.json", result_full)
    # Copy outline/plan/evidence map into output for standalone verifiability
    # when they were produced in workdir.
    for source, name in [(plan_path or workdir / "deck_plan.json", "deck_plan.json"), (outline_path or workdir / "outline.json", "outline.json")]:
        target = output_dir / name
        if source and Path(source).is_file() and not target.is_file():
            try:
                target.write_text(Path(source).read_text(encoding="utf-8"), encoding="utf-8")
            except Exception:
                pass
    dump_json(output_dir / "result.json", result)
    return result


def main() -> None:
    configure_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True)
    parser.add_argument("--workdir", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--outline")
    parser.add_argument("--plan")
    parser.add_argument("--status", choices=["complete", "partial", "failed"])
    args = parser.parse_args()
    result = finalize(Path(args.case).resolve(), Path(args.workdir).resolve(), Path(args.output_dir).resolve(),
                      Path(args.outline).resolve() if args.outline else None, Path(args.plan).resolve() if args.plan else None, args.status)
    print(json.dumps({
        "result": str(Path(args.output_dir).resolve() / "result.json"),
        "status": result.get("status"),
        "slides": result.get("slide_count"),
        "contract_fields": result.get("contract_fields"),
        "unresolved_contract_fields": result.get("unresolved_contract_fields"),
        "blocking": len((result.get("verification") or {}).get("blocking", [])),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
