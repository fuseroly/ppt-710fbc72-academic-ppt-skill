#!/usr/bin/env python3
"""One-command workflow: prepare -> deliver -> finalize.

Designed for the fixed Playground runtime contract:
  /input/case.json, /input/task.md, skill at /skills/weekly-skill,
  /app/work for intermediate artifacts, /app/output for deliverables.
"""
from __future__ import annotations

import argparse
import contextlib
import io
import json
import os
import shutil
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import audit_result as A
import auto_plan
import pdf_materials as PM
import pptx_adapt as P
import pptx_edit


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


def skeleton_result(case_path: Path) -> dict:
    case = load_json(case_path, {}) or {}
    specs = A.contract_specs(case.get("output_contract"))
    result = {
        "case_id": P.case_id_from(case),
        "status": "in_progress",
        "artifacts": {},
        "slides": [],
        "template_rule_map": [],
        "font_color_layout_mapping": {},
        "page_audit": [],
        "verification": {"overall": "pending", "summary": {"pass": 0, "warn": 0, "fail": 0}, "blocking": [], "advisory": [], "information": []},
        "requirements": {},
        "coverage": {},
        "contract_fields": [item["name"] for item in specs],
        "contract_coverage": {"total": len(specs), "filled": 0, "null": len(specs)},
        "generated_at": utc_now(),
        "note": "Skeleton written before work; final complete/partial result replaces this file.",
    }
    for item in specs:
        result.setdefault(item["name"], None)
    return result


def default_template(workdir: Path) -> Path:
    target = workdir / "default_template.pptx"
    if target.is_file():
        return target
    _, Presentation, _, _, _, _ = P.require_pptx()
    prs = Presentation()
    prs.core_properties.title = "Fallback presentation template (no target template discovered)"
    # Remove any default slides so every delivered slide is created by the builder.
    P.remove_all_slides(prs)
    prs.save(str(target))
    return target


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


def template_manifest_for(base: Path, workdir: Path) -> dict:
    audit = P.inspect_presentation(base)
    themes = audit.get("themes") or []
    fonts = flatten_theme_fonts(themes[0].get("fonts", {})) if themes else {}
    colors = themes[0].get("colors", {}) if themes else {}
    primary_master = audit.get("masters", [{}])[0] if audit.get("masters") else {}
    manifest = {
        "path": str(base.resolve()),
        "sha256": P.sha256_file(base),
        "slide_width_in": audit.get("slide_width_in"),
        "slide_height_in": audit.get("slide_height_in"),
        "slide_size": {"width_in": audit.get("slide_width_in"), "height_in": audit.get("slide_height_in")},
        "masters": audit.get("masters", []),
        "layouts": audit.get("layouts", []),
        "layout_count": len(audit.get("layouts", [])),
        "themes": themes,
        "theme_fonts": fonts,
        "theme_colors": colors,
        "existing_slides": audit.get("existing_slides", []),
        "existing_slide_count": len(audit.get("existing_slides", [])),
        "master_placeholder_count": len(primary_master.get("placeholders", [])) if isinstance(primary_master, dict) else 0,
        "readability_floors_pt": {"title": 20.0, "body": 16.0, "caption": 10.0, "table": 11.0},
        "original_branding_note": "Masters, layouts and theme parts are retained; example slides are removed before rebuilding.",
        "inspected_at": utc_now(),
    }
    # Record chrome placeholders from layouts when present.
    chrome = []
    for layout in audit.get("layouts", []):
        for ph in layout.get("placeholders", []):
            if any(token in str(ph.get("type")) for token in ("FOOTER", "DATE", "SLIDE_NUMBER")):
                chrome.append({"layout": layout.get("name"), "layout_partname": layout.get("partname"), "type": ph.get("type"), "name": ph.get("name")})
    manifest["chrome_placeholders"] = chrome
    dump_json(workdir / "template_manifest.json", manifest)
    dump_json(workdir / "template_audit.json", audit)
    return manifest


def write_side_artifacts(outline: dict, workdir: Path, output_dir: Path, deck: Path, route: str) -> None:
    """Create evidence_map.json and speaker_notes.md for routes without a rebuild."""
    evidence_path = output_dir / "evidence_map.json"
    if not evidence_path.is_file():
        evidence = {
            "case_id": outline.get("case_id"), "base_deck": outline.get("base_deck"),
            "presentation": {"path": str(deck), "sha256": P.sha256_file(deck)},
            "sources": outline.get("sources", []), "slides": [], "generated_at": utc_now(),
            "mapping_rule": "Source locator attached per page; see deck_plan.json/outline.json.",
        }
        for index, slide in enumerate(outline.get("slides", []), 1):
            evidence["slides"].append({
                "slide_number": index, "slide_id": slide.get("id", f"S{index:02d}"),
                "title": slide.get("title", ""), "claim": slide.get("claim", ""),
                "role": slide.get("role"), "body": slide.get("body", []),
                "images": slide.get("images", []), "tables": slide.get("tables", []), "charts": slide.get("charts", []),
                "sources": slide.get("sources", []), "evidence": slide.get("evidence", []),
                "uncertainties": slide.get("uncertainties", []), "speaker_notes": slide.get("notes", ""),
                "source_slide_number": slide.get("source_slide_number"),
            })
        dump_json(evidence_path, evidence)
    notes_path = output_dir / "speaker_notes.md"
    if not notes_path.is_file():
        lines = [f"# Speaker notes — {outline.get('case_id', 'unknown-case')}", "",
                 "<!-- Speaker script and source locators from the actual outline; verify scientific statements against source. -->"]
        for slide in outline.get("slides", []):
            lines.extend(["", f"## {slide.get('id')} — {slide.get('title', '')}", "", str(slide.get("notes", ""))])
            for source in slide.get("sources", []):
                lines.append(f"- {source.get('source_id')}: {source.get('locator')} ({source.get('supports', '')})")
        notes_path.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")


def _replace_in_slide_record(record: dict, find: str, replace: str) -> None:
    if not find:
        return
    for key in ("title", "claim", "subtitle", "notes"):
        if isinstance(record.get(key), str):
            record[key] = record[key].replace(find, replace)
    body = record.get("body")
    if isinstance(body, list):
        for index, item in enumerate(body):
            if isinstance(item, str):
                body[index] = item.replace(find, replace)
            elif isinstance(item, dict) and isinstance(item.get("text"), str):
                item["text"] = item["text"].replace(find, replace)


def _body_lines(value) -> list[str]:
    if isinstance(value, list):
        lines = []
        for item in value:
            if isinstance(item, dict):
                text = str(item.get("text", "")).strip()
            else:
                text = str(item).strip()
            if text:
                lines.append(text)
        return lines
    return [line.strip() for line in str(value or "").splitlines() if line.strip()]


def sync_plan_with_edit_ops(outline: dict, plan: dict, ops_payload) -> tuple[dict, dict]:
    """Mirror applied edit operations into the plan/outline used by the audit.

    The edit is intentionally object-preserving, so the plan must record the
    user-visible title/body/notes that the edited deck now actually contains.
    Otherwise a correct edit would look like a planned-vs-rendered mismatch.
    """
    operations = (ops_payload or {}).get("operations") if isinstance(ops_payload, dict) else ops_payload
    operations = operations if isinstance(operations, list) else []
    plan_slides = list(plan.get("slides") or [])
    out_slides = list(outline.get("slides") or [])
    def both(n):
        index = int(n) - 1
        if index < 0 or index >= len(plan_slides) or index >= len(out_slides):
            raise IndexError(f"Slide {n} outside plan")
        return plan_slides[index], out_slides[index]
    for operation in operations:
        if not isinstance(operation, dict):
            continue
        op = str(operation.get("op") or operation.get("operation") or "").strip().casefold()
        try:
            if op == "set_title":
                p, o = both(operation.get("slide"))
                text = str(operation.get("text", ""))
                p["title"] = text
                o["title"] = text
            elif op == "set_body":
                p, o = both(operation.get("slide"))
                lines = _body_lines(operation.get("text", operation.get("body", [])))
                p["claim"] = ""
                p["body"] = lines
                o["claim"] = ""
                o["body"] = lines
            elif op == "replace_text":
                find = str(operation.get("find", ""))
                replace = str(operation.get("replace", ""))
                p, o = both(operation.get("slide"))
                _replace_in_slide_record(p, find, replace)
                _replace_in_slide_record(o, find, replace)
            elif op == "set_notes":
                p, o = both(operation.get("slide"))
                text = str(operation.get("text", ""))
                p["notes"] = text
                o["notes"] = text
            elif op == "delete_slide":
                index = int(operation.get("slide")) - 1
                if 0 <= index < len(plan_slides):
                    plan_slides.pop(index)
                if 0 <= index < len(out_slides):
                    out_slides.pop(index)
            elif op == "reorder":
                order = [int(value) for value in operation.get("order", [])]
                if sorted(order) == list(range(1, len(plan_slides) + 1)):
                    plan_slides = [plan_slides[value - 1] for value in order]
                    out_slides = [out_slides[value - 1] for value in order]
            elif op == "add_slide":
                spec = dict(operation.get("slide_spec") or operation.get("spec") or operation)
                after = int(operation.get("after", len(plan_slides)))
                template = {}
                if plan_slides:
                    template = {key: ("S01" if key == "id" else ([] if isinstance(value, (list, dict)) else value)) for key, value in plan_slides[-1].items() if key in {"kind", "role", "layout", "layout_partname", "defaults"}}
                base_spec = {
                    "id": "", "kind": spec.get("kind", "content"), "role": spec.get("role", "content"),
                    "title": spec.get("title", ""), "subtitle": spec.get("subtitle", ""),
                    "claim": spec.get("claim", ""), "body": _body_lines(spec.get("body", [])),
                    "images": spec.get("images", []), "tables": spec.get("tables", []), "charts": spec.get("charts", []),
                    "notes": spec.get("notes", ""), "sources": spec.get("sources", []), "evidence": spec.get("evidence", []),
                    "uncertainties": spec.get("uncertainties", []),
                }
                position = max(0, min(after, len(plan_slides)))
                plan_slides.insert(position, base_spec)
                out_slides.insert(position, dict(base_spec))
        except Exception:
            # The edit report already records per-op success/failure; keep the
            # plan sync best-effort rather than hiding a valid deck.
            continue
    for index, slide in enumerate(plan_slides, 1):
        slide["id"] = f"S{index:02d}"
    for index, slide in enumerate(out_slides, 1):
        slide["id"] = f"S{index:02d}"
    plan["slides"] = plan_slides
    plan["expected_slide_count"] = len(plan_slides)
    outline["slides"] = out_slides
    return outline, plan


def clean_output_for_rebuild(output_dir: Path, archive_dir: Path) -> list[str]:
    """Move stale generated deliverables to work archive, never touching inputs."""
    archived = []
    known = ["presentation.pptx", "presentation.pdf", "result.json", "result_full.json", "evidence_map.json",
             "speaker_notes.md", "run_manifest.json", "validation_report.json", "render_report.json",
             "template_manifest.json", "layout_mapping.json", "template_inheritance.json", "consistency_scan.json",
             "font_audit.json", "page_deviations.json", "page_audit.json", "verification.json", "requirements.json",
             "coverage.json", "gain_report.json", "change_log.json", "version_records.json", "deck_plan.json", "outline.json", "source_digest.md"]
    archive_dir.mkdir(parents=True, exist_ok=True)
    for name in known:
        path = output_dir / name
        if path.is_file():
            target = archive_dir / name
            if target.exists():
                target.unlink()
            shutil.move(str(path), str(target))
            archived.append(name)
    rendered = output_dir / "rendered"
    if rendered.is_dir():
        target = archive_dir / "rendered"
        if target.exists():
            shutil.rmtree(target)
        shutil.move(str(rendered), str(target))
        archived.append("rendered/")
    # Move any unexpected PPTX out of the output directory: exactly one editable deck is expected.
    for path in list(output_dir.glob("*.pptx")):
        target = archive_dir / path.name
        if target.exists():
            target.unlink()
        shutil.move(str(path), str(target))
        archived.append(path.name)
    return archived


def enumerate_inputs(case_path: Path) -> list[dict]:
    input_dir = case_path.parent
    records = []
    for path in P.walk_files(input_dir):
        if path.name.casefold() in {"case.json", "task.md"}:
            continue
        records.append({"name": path.name, "suffix": path.suffix.casefold(), "bytes": path.stat().st_size, "sha256": P.sha256_file(path)})
    return records


def prepare(case_path: Path, input_dir: Path, workdir: Path, output_dir: Path, route: str | None = None, slides: int | None = None) -> dict:
    workdir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    # Skeleton first: the output directory is never empty and records the contract shape immediately.
    dump_json(output_dir / "result.json", skeleton_result(case_path))
    inputs = enumerate_inputs(case_path)
    dump_json(workdir / "inputs.json", {"case": str(case_path), "input_dir": str(input_dir), "files": inputs, "prepared_at": utc_now()})
    result = auto_plan.prepare(case_path, input_dir, workdir, route=route, slides=slides)
    outline = result["outline"]
    # Resolve the base deck. If no PPTX exists, create an honest fallback default and retain a limitation.
    base_path = None
    if result.get("template"):
        base_path = Path(result["template"]["path"])
    elif result.get("starting_deck") and result["route"] in {"edit", "adapt"}:
        base_path = Path(result["starting_deck"]["path"])
    if base_path is None:
        base_path = default_template(workdir)
        outline.setdefault("extraction_warnings", []).append("No target template was discovered; a default python-pptx template was used. Template inheritance cannot match the hidden target.")
        outline["template_fallback"] = True
        dump_json(workdir / "outline.json", outline)
    outline["base_deck"] = str(base_path)
    if not outline.get("target_template") and result["route"] != "edit":
        outline["target_template"] = None
    dump_json(workdir / "outline.json", outline)
    template_manifest_for(base_path, workdir)
    # Keep the editable outline/plan and template manifest next to the deliverables.
    for name in ("outline.json", "deck_plan.json", "template_manifest.json", "source_digest.md", "input_inventory.json", "case_brief.md", "materials_index.json"):
        source = workdir / name
        if source.is_file():
            target = output_dir / name
            try:
                if source.suffix == ".json":
                    dump_json(target, load_json(source, {}))
                else:
                    target.write_text(source.read_text(encoding="utf-8"), encoding="utf-8")
            except Exception:
                pass
    # For edit routes, provide a non-active edit operations template to fill in.
    if result["route"] == "edit" and not (workdir / "edit_ops.json").is_file():
        example_ops = {
            "note": "Copy this file to edit_ops.json and keep only operations required by task.md; verify every slide number against the actual deck.",
            "operations": [
                {"op": "set_title", "slide": 2, "text": "REPLACE WITH THE TASK-SPECIFIED TITLE"},
                {"op": "set_notes", "slide": 2, "text": "REPLACE WITH A SOURCE-GROUNDED SPEAKER NOTE"},
            ],
        }
        dump_json(workdir / "edit_ops.template.json", example_ops)
        dump_json(output_dir / "edit_ops.template.json", example_ops)
    summary = {
        "prepared": True, "case_id": outline.get("case_id"), "route": result["route"],
        "language": outline.get("language"), "slides": len(outline.get("slides", [])),
        "template": str(base_path), "starting_deck": outline.get("starting_deck"),
        "outline": str(workdir / "outline.json"), "plan": str(workdir / "deck_plan.json"),
        "warnings": outline.get("extraction_warnings", []),
        "next": "Read case_brief.md and source_digest.md; edit work/deck_plan.json to verify claims, evidence locators and notes; then run run.py deliver.",
    }
    dump_json(workdir / "prepare_summary.json", summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return summary


def render_presentation(pptx_path: Path, pdf_path: Path, rendered_dir: Path, report_path: Path, plan: dict, engine: str, timeout: int) -> dict:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import render_deck as R
    started = time.monotonic()
    provenance = {"requested_engine": engine, "platform": __import__("platform").platform(), "python": sys.version}
    try:
        provenance = {**provenance, **R.export_pdf(pptx_path, pdf_path, engine, None, timeout)}
        report = R.audit_pdf(pdf_path, pptx_path, plan, rendered_dir)
        report["status"] = "pass" if not report.get("errors") else "fail"
    except Exception as exc:
        report = {
            "status": "fail",
            "errors": [{"code": "render.export_failed", "message": str(exc), "error_type": type(exc).__name__}],
            "warnings": [], "pptx": str(pptx_path), "pdf": str(pdf_path), "pages": [],
            "pptx_sha256": P.sha256_file(pptx_path),
            "plan_sha256": P.sha256_json(plan),
            "checked_at": utc_now(),
        }
    report["renderer"] = provenance
    report["elapsed_seconds"] = round(time.monotonic() - started, 3)
    dump_json(report_path, report)
    return report


def deliver(case_path: Path, workdir: Path, output_dir: Path, engine: str = "auto", no_render: bool = False, status: str | None = None) -> dict:
    workdir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    if not (workdir / "outline.json").is_file() or not (workdir / "deck_plan.json").is_file():
        prepare(case_path, case_path.parent, workdir, output_dir)
    outline = load_json(workdir / "outline.json", {}) or {}
    plan = load_json(workdir / "deck_plan.json", {}) or {}
    route = outline.get("route") or "generate"
    archive_dir = workdir / "output_archive" / datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    archived = clean_output_for_rebuild(output_dir, archive_dir)
    # Resolve base deck and rebuild plan base path.
    base = outline.get("base_deck")
    if not base or not Path(base).is_file():
        base = outline.get("target_template") or outline.get("starting_deck")
    if not base or not Path(base).is_file():
        base = str(default_template(workdir))
    plan["base_deck"] = str(base)
    dump_json(workdir / "deck_plan.json", plan)
    pptx_path = output_dir / "presentation.pptx"
    started = time.monotonic()
    if route == "edit" and outline.get("starting_deck") and Path(outline["starting_deck"]).is_file():
        ops_path = workdir / "edit_ops.json"
        ops = load_json(ops_path, {}) if ops_path.is_file() else {"operations": []}
        edit_report = pptx_edit.apply_edit(Path(outline["starting_deck"]), pptx_path, ops, workdir, output_dir, route="edit")
        outline, plan = sync_plan_with_edit_ops(outline, plan, ops)
        dump_json(workdir / "outline.json", outline)
        dump_json(workdir / "deck_plan.json", plan)
        # The rebuild/report path below reads the updated plan, not the pre-edit draft.
        pptx_path = output_dir / "presentation.pptx"
        write_side_artifacts(outline, workdir, output_dir, pptx_path, route)
        # Copy template manifest/outline/plan to output for self-contained verification.
        for name in ("template_manifest.json", "outline.json", "deck_plan.json"):
            source = workdir / name
            if source.is_file():
                if source.suffix == ".json":
                    dump_json(output_dir / name, load_json(source, {}))
                else:
                    output_dir.joinpath(name).write_text(source.read_text(encoding="utf-8"), encoding="utf-8")
        if not ops.get("operations"):
            # Record the honest state: an edit route with no operations is only a pass-through.
            edit_report["no_operations"] = True
            dump_json(workdir / "edit_report.json", edit_report)
        build_info = {"pptx": str(pptx_path), "slides": edit_report.get("after_slide_count"), "validation_status": "not_rebuilt", "errors": len(edit_report.get("errors", [])), "warnings": 0}
    else:
        try:
            args = argparse.Namespace(plan=str(workdir / "deck_plan.json"), base=str(base), out=str(pptx_path), output_dir=str(output_dir))
            with contextlib.redirect_stdout(io.StringIO()):
                P.command_build(args)
            validation = load_json(output_dir / "validation_report.json", {}) or {}
            run_manifest = load_json(output_dir / "run_manifest.json", {}) or {}
            build_info = {"pptx": str(pptx_path), "slides": len(plan.get("slides", [])), "validation_status": validation.get("status"), "errors": len(validation.get("errors") or []), "warnings": len(validation.get("warnings") or [])}
            # Copy workdir template manifest into output.
            for name in ("template_manifest.json",):
                source = workdir / name
                if source.is_file():
                    dump_json(output_dir / name, load_json(source, {}))
        except Exception as exc:
            build_info = {"pptx": str(pptx_path), "error": f"{type(exc).__name__}: {exc}"}
            dump_json(workdir / "build_error.json", {"error": build_info["error"], "at": utc_now()})
    # Render actual PDF/PNG from the rebuilt deck; never fabricate previews.
    render_report = None
    if pptx_path.is_file() and not no_render:
        render_report = render_presentation(pptx_path, output_dir / "presentation.pdf", output_dir / "rendered", output_dir / "render_report.json", plan, engine, 240)
    elif pptx_path.is_file() and no_render:
        render_report = {"status": "skipped", "errors": [{"code": "render.skipped", "message": "Rendering was explicitly disabled"}], "warnings": [], "pages": []}
        dump_json(output_dir / "render_report.json", render_report)
    # Write a small run manifest for route-level provenance if the builder did not.
    if not (output_dir / "run_manifest.json").is_file() and pptx_path.is_file():
        dump_json(output_dir / "run_manifest.json", {
            "tool": "run.py", "route": route, "base_deck": str(base), "output": {"path": str(pptx_path), "sha256": P.sha256_file(pptx_path)},
            "started_at": outline.get("generated_at"), "elapsed_seconds": round(time.monotonic() - started, 3),
            "changes": [], "selected_layouts": [],
        })
    # Copy the evidence digest next to the deliverables for standalone review.
    digest = workdir / "source_digest.md"
    if digest.is_file():
        try:
            shutil.copy2(digest, output_dir / "source_digest.md")
        except Exception:
            pass
    # Final result-first audit.
    result = A.finalize(case_path, workdir, output_dir, workdir / "outline.json", workdir / "deck_plan.json", status)
    # Enforce output hygiene: exactly one PPTX; baseline remains in workdir.
    extra_pptx = [path for path in output_dir.glob("*.pptx") if path.name != "presentation.pptx"]
    if extra_pptx:
        quarantine = workdir / "quarantine_pptx"
        quarantine.mkdir(parents=True, exist_ok=True)
        for path in extra_pptx:
            shutil.move(str(path), str(quarantine / path.name))
    summary = {
        "case_id": result.get("case_id"), "status": result.get("status"), "route": route,
        "slides": result.get("slide_count"), "build": build_info,
        "render_status": (render_report or {}).get("status"),
        "contract_fields": result.get("contract_fields"), "unresolved_contract_fields": result.get("unresolved_contract_fields"),
        "blocking": len((result.get("verification") or {}).get("blocking", [])),
        "advisory": len((result.get("verification") or {}).get("advisory", [])),
        "output_dir": str(output_dir), "result": str(output_dir / "result.json"),
        "archived_stale_artifacts": archived,
    }
    dump_json(workdir / "deliver_summary.json", summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return summary


def finalize_external(case_path: Path, workdir: Path, output_dir: Path, pdf_path: Path | None = None) -> dict:
    workdir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    pptx_path = output_dir / "presentation.pptx"
    if not pptx_path.is_file():
        candidates = [path for path in output_dir.glob("*.pptx") if path.is_file()]
        if not candidates:
            raise FileNotFoundError(f"No editable PPTX in {output_dir}")
        pptx_path = candidates[0]
    plan = load_json(workdir / "deck_plan.json", {}) or load_json(output_dir / "deck_plan.json", {}) or {}
    if pdf_path and Path(pdf_path).is_file():
        target = output_dir / "presentation.pdf"
        if Path(pdf_path).resolve() != target.resolve():
            shutil.copy2(pdf_path, target)
    if (output_dir / "presentation.pdf").is_file():
        report_path = output_dir / "render_report.json"
        current = load_json(report_path, {}) or {}
        if not current or current.get("pptx_sha256") != P.sha256_file(pptx_path) or current.get("status") != "pass":
            import render_deck as R
            try:
                report = R.audit_pdf(output_dir / "presentation.pdf", pptx_path, plan, output_dir / "rendered")
                report["status"] = "pass" if not report.get("errors") else "fail"
                report["renderer"] = {"engine": "external-or-existing-pdf", "note": "Audited an already exported PDF against the current PPTX."}
                dump_json(report_path, report)
            except Exception as exc:
                dump_json(report_path, {
                    "status": "fail", "errors": [{"code": "render.audit_failed", "message": f"{type(exc).__name__}: {exc}"}],
                    "warnings": [], "pptx": str(pptx_path), "pdf": str(output_dir / "presentation.pdf"),
                    "pptx_sha256": P.sha256_file(pptx_path), "pages": [],
                })
    result = A.finalize(case_path, workdir, output_dir, workdir / "outline.json", workdir / "deck_plan.json")
    print(json.dumps({"status": result.get("status"), "result": str(output_dir / "result.json"), "unresolved_contract_fields": result.get("unresolved_contract_fields"), "blocking": len((result.get("verification") or {}).get("blocking", []))}, ensure_ascii=False))
    return result


def main() -> None:
    configure_stdio()
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--version", action="version", version="2.0.0")
    sub = parser.add_subparsers(dest="command", required=True)
    for name, help_text in (("prepare", "discover inputs, extract materials, write outline/plan skeleton"), ("deliver", "build PPTX, render PDF/PNG, write result-first artifacts")):
        item = sub.add_parser(name, help=help_text)
        item.add_argument("--case", default="/input/case.json")
        item.add_argument("--input-dir", default=None)
        item.add_argument("--workdir", default="/app/work")
        item.add_argument("--output-dir", default="/app/output")
        if name == "prepare":
            item.add_argument("--route", choices=["generate", "adapt", "edit"])
            item.add_argument("--slides", type=int)
        else:
            item.add_argument("--engine", choices=["auto", "libreoffice", "powerpoint"], default="auto")
            item.add_argument("--no-render", action="store_true")
            item.add_argument("--status", choices=["complete", "partial", "failed"])
    item = sub.add_parser("finalize", help="re-audit after an external PDF export, then write result.json")
    item.add_argument("--case", default="/input/case.json")
    item.add_argument("--workdir", default="/app/work")
    item.add_argument("--output-dir", default="/app/output")
    item.add_argument("--pdf", help="Optional already-rendered PDF to copy/audit")
    item = sub.add_parser("check", help="finalize only; print current status")
    item.add_argument("--case", default="/input/case.json")
    item.add_argument("--workdir", default="/app/work")
    item.add_argument("--output-dir", default="/app/output")
    item.add_argument("--strict", action="store_true")
    args = parser.parse_args()
    case_path = Path(args.case).resolve()
    workdir = Path(args.workdir).resolve()
    output_dir = Path(args.output_dir).resolve()
    input_dir = Path(args.input_dir).resolve() if getattr(args, "input_dir", None) else case_path.parent
    if args.command == "prepare":
        prepare(case_path, input_dir, workdir, output_dir, args.route, args.slides)
    elif args.command == "deliver":
        deliver(case_path, workdir, output_dir, args.engine, args.no_render, args.status)
    elif args.command == "finalize":
        finalize_external(case_path, workdir, output_dir, Path(args.pdf).resolve() if args.pdf else None)
    elif args.command == "check":
        result = A.finalize(case_path, workdir, output_dir, workdir / "outline.json", workdir / "deck_plan.json")
        print(json.dumps({"status": result.get("status"), "result": str(output_dir / "result.json"), "unresolved_contract_fields": result.get("unresolved_contract_fields")}, ensure_ascii=False))
        if args.strict and result.get("status") != "complete":
            raise SystemExit(2)


if __name__ == "__main__":
    main()
