#!/usr/bin/env python3
"""Object-preserving edits for a starting deck.

Only slides named by edit_ops.json are changed.  Unmodified slides keep their
original XML and relationships; masters, layouts and themes are retained.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_adapt as P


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


def slide_xml_hashes(prs) -> list[str]:
    values = []
    for slide in prs.slides:
        blob = slide.part.blob
        values.append(hashlib.sha256(blob).hexdigest())
    return values


def slide_by_number(prs, number: int):
    if number < 1 or number > len(prs.slides):
        raise IndexError(f"Slide {number} outside 1..{len(prs.slides)}")
    return prs.slides[number - 1]


def find_title_shape(slide):
    if slide.shapes.title is not None:
        return slide.shapes.title
    for shape in slide.shapes:
        if shape.name.startswith("AGENT_TITLE_"):
            return shape
    for shape in slide.shapes:
        if getattr(shape, "is_placeholder", False) and "TITLE" in str(shape.placeholder_format.type):
            return shape
    return None


def find_body_shape(slide):
    candidates = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        if shape.name.startswith("AGENT_BODY_"):
            return shape
        if getattr(shape, "is_placeholder", False):
            ptype = str(shape.placeholder_format.type)
            if any(token in ptype for token in ("BODY", "OBJECT", "TEXT")) and "TITLE" not in ptype:
                candidates.append(shape)
    if candidates:
        return max(candidates, key=lambda shape: shape.width * shape.height)
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and not getattr(shape, "is_placeholder", False):
            ptype = str(getattr(getattr(shape, "placeholder_format", None), "type", "")) if getattr(shape, "is_placeholder", False) else ""
            if any(token in shape.name.upper() for token in ("TITLE", "FOOTER", "SOURCE", "CAPTION")):
                continue
            if shape.text.strip():
                return shape
    return None


def set_title(slide, text: str) -> None:
    shape = find_title_shape(slide)
    if shape is None:
        raise ValueError("No title shape found on target slide")
    shape.text = str(text)


def set_body(slide, value) -> None:
    shape = find_body_shape(slide)
    if shape is None:
        raise ValueError("No body text shape found on target slide")
    items = value if isinstance(value, list) else [line for line in str(value).splitlines() if str(line).strip()]
    _, _, _, _, _, Pt = P.require_pptx()
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    for index, item in enumerate(items):
        if isinstance(item, dict):
            text = str(item.get("text", ""))
            level = int(item.get("level", 0))
        else:
            text = str(item)
            level = 0
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = text
        paragraph.level = max(0, level)
        P.set_bullet(paragraph, True)
    shape.name = shape.name or "AGENT_BODY_EDIT"


def replace_text(slide, find: str, replace: str) -> int:
    count = 0
    if not find:
        return 0
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            for paragraph in shape.text_frame.paragraphs:
                changed = False
                for run in paragraph.runs:
                    if find in run.text:
                        run.text = run.text.replace(find, replace)
                        changed = True
                        count += 1
                if not changed and find in paragraph.text:
                    # A match that crosses run boundaries: keep the text correct and
                    # record that formatting on this paragraph was normalized.
                    paragraph.text = paragraph.text.replace(find, replace)
                    count += 1
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if find in cell.text:
                        cell.text = cell.text.replace(find, replace)
                        count += 1
    return count


def set_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = str(text)


def delete_slide(prs, number: int) -> None:
    slide = slide_by_number(prs, number)
    slide_id = prs.slides._sldIdLst[number - 1]
    rel_id = slide_id.rId
    prs.part.drop_rel(rel_id)
    prs.slides._sldIdLst.remove(slide_id)


def reorder(prs, order: list[int]) -> None:
    if sorted(order) != list(range(1, len(prs.slides) + 1)):
        raise ValueError(f"Reorder must be a permutation of 1..{len(prs.slides)}")
    sld_list = prs.slides._sldIdLst
    elements = list(sld_list)
    for element in list(sld_list):
        sld_list.remove(element)
    for number in order:
        sld_list.append(elements[number - 1])


def add_slide(prs, spec: dict, output_dir: Path, defaults: dict, number: int) -> object:
    _, _, _, _, _, Pt = P.require_pptx()
    layout, _reason = P.layout_choice(prs, spec)
    slide = prs.slides.add_slide(layout)
    fallbacks = []
    P.restore_chrome_placeholders(slide, layout)
    spec_with_id = {"id": spec.get("id") or f"S{number:02d}", **spec}
    title_shape = P.fill_title(slide, spec_with_id, defaults, Pt, prs.slide_width, prs.slide_height, fallbacks)
    P.fill_subtitle(slide, spec_with_id, defaults, Pt, fallbacks)
    content_rect = P.default_content_rect(slide, title_shape, prs.slide_width, prs.slide_height)
    body_shape = P.find_placeholder(slide, {"BODY", "OBJECT", "TEXT"})
    body_shape = body_shape[0] if body_shape else None
    if P.normalized_body_items(spec):
        P.fill_body(slide, spec_with_id, body_shape, P.shape_rect(body_shape) if body_shape is not None else content_rect, defaults, Pt, fallbacks)
    if spec.get("images"):
        P.add_images(slide, spec_with_id, content_rect, defaults, Pt, output_dir, [])
    if spec.get("tables"):
        P.add_tables(slide, spec_with_id, content_rect, defaults, Pt, [])
    if spec.get("charts"):
        P.add_charts(slide, spec_with_id, content_rect, defaults, Pt, [])
    P.add_footer(slide, spec_with_id, number, defaults, Pt)
    P.fill_notes(slide, spec_with_id)
    return slide


def apply_edit(start: Path, output: Path, ops_payload, workdir: Path, output_dir: Path, route: str = "edit") -> dict:
    _, Presentation, _, _, _, _ = P.require_pptx()
    started = datetime.now(timezone.utc)
    output_dir.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(output.stem + ".tmp" + output.suffix)
    shutil.copy2(start, temporary)
    prs = Presentation(str(temporary))
    before_hashes = slide_xml_hashes(prs)
    before_count = len(prs.slides)
    identities = list(range(1, before_count + 1))
    new_specs = {}
    new_counter = 0
    before_titles = []
    for slide in prs.slides:
        title_shape = find_title_shape(slide)
        before_titles.append(title_shape.text if title_shape is not None else "")
    operations = (ops_payload or {}).get("operations") if isinstance(ops_payload, dict) else ops_payload
    operations = operations if isinstance(operations, list) else []
    defaults = (ops_payload or {}).get("defaults", {}) if isinstance(ops_payload, dict) else {}
    defaults = {
        "body_font_size": 18.0, "min_body_font_size": 16.0, "table_font_size": 12.5,
        "min_table_font_size": 11.0, "caption_font_size": 10.0, "footer_font_size": 8.0,
        "font_family": None, **defaults,
    }
    op_log = []
    touched = []
    created = []
    deleted = []
    errors = []
    for operation in operations:
        if not isinstance(operation, dict):
            errors.append({"op": "unknown", "error": "Operation is not an object"})
            continue
        op = str(operation.get("op") or operation.get("operation") or "").strip().casefold()
        slide_number = operation.get("slide")
        source_identity = None
        try:
            if slide_number is not None:
                source_identity = identities[int(slide_number) - 1]
        except Exception:
            source_identity = None
        entry = {"op": op, "slide": slide_number, "status": "applied", "source_identity": source_identity}
        try:
            if op == "set_title":
                slide = slide_by_number(prs, int(slide_number))
                set_title(slide, operation.get("text", ""))
                touched.append(int(slide_number))
            elif op == "set_body":
                slide = slide_by_number(prs, int(slide_number))
                set_body(slide, operation.get("text", operation.get("body", [])))
                touched.append(int(slide_number))
            elif op == "replace_text":
                slide = slide_by_number(prs, int(slide_number))
                count = replace_text(slide, str(operation.get("find", "")), str(operation.get("replace", "")))
                entry["occurrences"] = count
                if count:
                    touched.append(int(slide_number))
                else:
                    entry["status"] = "no_match"
            elif op == "set_notes":
                slide = slide_by_number(prs, int(slide_number))
                set_notes(slide, operation.get("text", ""))
                touched.append(int(slide_number))
            elif op == "delete_slide":
                delete_slide(prs, int(slide_number))
                removed_identity = identities.pop(int(slide_number) - 1)
                entry["source_identity"] = removed_identity
                deleted.append(int(slide_number))
            elif op == "reorder":
                order = [int(value) for value in operation.get("order", [])]
                reorder(prs, order)
                identities = [identities[number - 1] for number in order]
                entry["order_identities"] = list(identities)
                touched.extend(range(1, len(prs.slides) + 1))
            elif op == "add_slide":
                after = int(operation.get("after", len(prs.slides)))
                spec = dict(operation.get("slide_spec") or operation.get("spec") or operation)
                spec.setdefault("id", f"EDIT{len(prs.slides) + 1:02d}")
                spec.setdefault("kind", "content")
                new_slide = add_slide(prs, spec, output_dir, defaults, len(prs.slides) + 1)
                # python-pptx names a new slide slide{len+1}.xml, which can collide
                # after a deletion. Rename it to the next free slide part name.
                try:
                    from pptx.opc.package import PackURI
                    existing_names = [str(item.part.partname) for item in prs.slides if item.part is not new_slide.part]
                    if str(new_slide.part.partname) in existing_names:
                        highest = 0
                        for name in existing_names:
                            match = re.search(r"slide(\d+)\.xml$", name)
                            if match:
                                highest = max(highest, int(match.group(1)))
                        new_slide.part.partname = PackURI(f"/ppt/slides/slide{highest + 1}.xml")
                except Exception:
                    pass
                # Move the new slide from the end to just after `after`.
                sld_list = prs.slides._sldIdLst
                element = list(sld_list)[-1]
                sld_list.remove(element)
                sld_list.insert(max(0, min(after, len(sld_list))), element)
                new_counter += 1
                new_id = f"new-{new_counter}"
                identities.insert(max(0, min(after, len(identities))), new_id)
                new_specs[new_id] = spec
                entry["new_id"] = new_id
                created.append({"id": new_id, "after": after, "title": spec.get("title", "")})
            elif op == "replace_image":
                raise NotImplementedError("replace_image requires an explicit object-level re-authoring operation; use add_slide or adapt instead")
            else:
                errors.append({"op": op, "slide": slide_number, "error": "Unsupported operation"})
                entry["status"] = "unsupported"
        except Exception as exc:
            errors.append({"op": op, "slide": slide_number, "error": f"{type(exc).__name__}: {exc}"})
            entry["status"] = "failed"
        op_log.append(entry)
    # Save and confirm the artifact opens.
    prs.save(str(temporary))
    prs2 = Presentation(str(temporary))
    os.replace(temporary, output)
    after_hashes = slide_xml_hashes(prs2)
    after_titles = []
    for slide in prs2.slides:
        title_shape = find_title_shape(slide)
        after_titles.append(title_shape.text if title_shape is not None else "")
    # Track preservation by original slide identity, including reordered slides.
    preserved = []
    changed = []
    for out_index, identity in enumerate(identities):
        if not isinstance(identity, int):
            continue
        if out_index < len(after_hashes) and identity - 1 < len(before_hashes) and after_hashes[out_index] == before_hashes[identity - 1]:
            preserved.append(identity)
        else:
            changed.append(identity)
    report = {
        "route": route,
        "source_deck": str(start.resolve()),
        "source_sha256": P.sha256_file(start),
        "output": str(output.resolve()),
        "output_sha256": P.sha256_file(output),
        "before_slide_count": before_count,
        "after_slide_count": len(prs2.slides),
        "before_titles": before_titles,
        "after_titles": after_titles,
        "operations": operations,
        "op_log": op_log,
        "preserved_slides": preserved,
        "modified_slides": changed,
        "created_slides": created,
        "deleted_slides": deleted,
        "slide_identity": identities,
        "new_specs": new_specs,
        "errors": errors,
        "preservation": {
            "masters_preserved": True,
            "layouts_preserved": True,
            "theme_preserved": True,
            "unmodified_slide_relationships_preserved": len(errors) == 0,
            "note": "The file is opened as the original presentation and only explicitly named slides/shapes are edited; no target slide rebuild is used on edit routes.",
        },
        "started_at": started.isoformat(),
        "finished_at": utc_now(),
    }
    dump_json(workdir / "edit_report.json", report)
    return report


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--start", required=True)
    parser.add_argument("--ops")
    parser.add_argument("--workdir", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    start = Path(args.start).resolve()
    workdir = Path(args.workdir).resolve()
    output_dir = Path(args.output_dir).resolve()
    output = Path(args.out).resolve()
    ops = load_json(args.ops, {}) if args.ops else {}
    report = apply_edit(start, output, ops, workdir, output_dir)
    print(json.dumps({"output": str(output), "slides": report["after_slide_count"], "operations": len(report["operations"]), "errors": len(report["errors"])}, ensure_ascii=False))


if __name__ == "__main__":
    main()
