#!/usr/bin/env python3
"""Synthetic end-to-end smoke test; never uses official cases or prepared answers."""
from __future__ import annotations

import argparse
import copy
import json
import subprocess
import sys
import tempfile
from pathlib import Path


def dump_json(path: Path, data) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")


def run(command, expect_failure: bool = False):
    print("+", " ".join(str(item) for item in command), flush=True)
    completed = subprocess.run([str(item) for item in command], text=True, encoding="utf-8", errors="replace", stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    print(completed.stdout, flush=True)
    if expect_failure:
        if completed.returncode == 0:
            raise RuntimeError("A negative test unexpectedly succeeded")
        print("Expected failure confirmed.", flush=True)
    elif completed.returncode != 0:
        raise RuntimeError(f"Command failed with exit {completed.returncode}")


def make_inputs(input_dir: Path):
    from pptx import Presentation
    try:
        import pymupdf as pdf_module
    except ImportError:
        import fitz as pdf_module
    input_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    example = prs.slides.add_slide(prs.slide_layouts[0])
    example.shapes.title.text = "Synthetic template example slide to be replaced"
    prs.core_properties.title = "Synthetic template"
    template = input_dir / "template.pptx"
    prs.save(template)

    source_pdf = input_dir / "source.pdf"
    document = pdf_module.open()
    page = document.new_page(width=595, height=842)
    page.insert_text((60, 60), "SYNTHETIC SELF-TEST SOURCE - NOT AN OFFICIAL CASE", fontsize=14)
    page.insert_text((60, 100), "Methods: a deterministic synthetic procedure with three invented samples.", fontsize=11)
    page.insert_text((60, 125), "Results: the illustrative value is 42.0 arbitrary units, 18% above baseline.", fontsize=11)
    page.insert_text((60, 150), "Limitations: no scientific inference is intended and the sample is artificial.", fontsize=11)
    figure_rect = pdf_module.Rect(60, 220, 320, 410)
    page.draw_rect(figure_rect, color=(0.1, 0.25, 0.55), width=1.5)
    page.draw_line((80, 370), (290, 250), color=(0.8, 0.2, 0.15), width=3)
    page.insert_text((60, 435), "Figure A. Synthetic line; value 42.0.", fontsize=10)
    document.save(source_pdf)
    document.close()
    (input_dir / "task.md").write_text(
        "# Synthetic test\nCreate exactly three slides in English from source.pdf. This is not an official task or answer. "
        "Use the supplied template, keep evidence locators, write speaker notes, and never invent numbers.\n",
        encoding="utf-8",
    )
    case = {
        "case_id": "synthetic-self-test",
        "example_only": True,
        "slide_count": 3,
        "output_contract": {
            "fields": [
                {"name": "editable_pptx", "type": "file", "description": "editable presentation"},
                {"name": "rendered_preview", "type": "file", "description": "real rendered PDF preview"},
                {"name": "slide_evidence_map", "type": "object", "description": "per-slide evidence"},
                {"name": "speaker_notes", "type": "file", "description": "speaker notes file"},
                {"name": "template_manifest", "type": "object", "description": "template manifest"},
                {"name": "uncertainty", "type": "array", "description": "honest uncertainties"},
                {"name": "status", "type": "string", "description": "run status"},
            ]
        },
    }
    dump_json(input_dir / "case.json", case)
    return template, source_pdf, input_dir / "case.json"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workdir", help="Keep test artifacts here; default is an automatically removed temporary directory")
    parser.add_argument("--render", action="store_true", help="Require real PDF/PNG rendering and a complete result")
    parser.add_argument("--engine", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    args = parser.parse_args()
    temporary = None
    if args.workdir:
        root = Path(args.workdir).resolve()
        if root.exists() and any(root.iterdir()):
            raise SystemExit(f"Refusing to reuse a nonempty test directory: {root}")
        root.mkdir(parents=True, exist_ok=True)
    else:
        temporary = tempfile.TemporaryDirectory(prefix="ppt-skill-self-test-")
        root = Path(temporary.name)
    try:
        scripts = Path(__file__).resolve().parent
        input_dir = root / "input"
        work = root / "work"
        output = root / "output"
        work.mkdir()
        output.mkdir()
        template, source_pdf, case = make_inputs(input_dir)
        run([sys.executable, scripts / "run.py", "prepare", "--case", case, "--workdir", work, "--output-dir", output])
        plan_path = work / "deck_plan.json"
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
        assert plan.get("slides"), "prepare did not create a plan"
        # Negative layout checks: missing image and below-floor body font must fail.
        missing = copy.deepcopy(plan)
        missing["slides"][1].setdefault("images", []).append({"path": str(work / "does-not-exist.png"), "locator": "synthetic missing image"})
        dump_json(work / "missing-image-plan.json", missing)
        run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", work / "missing-image-plan.json", "--out", work / "missing-image.pptx", "--output-dir", work / "missing-image-output"], expect_failure=True)
        small = copy.deepcopy(plan)
        small["slides"][1]["body"] = [{"text": "This must not be compressed into unreadable text.", "font_size": 10}]
        dump_json(work / "small-font-plan.json", small)
        run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", work / "small-font-plan.json", "--out", work / "small-font.pptx", "--output-dir", work / "small-font-output"], expect_failure=True)
        deliver_command = [sys.executable, scripts / "run.py", "deliver", "--case", case, "--workdir", work, "--output-dir", output, "--engine", args.engine]
        if not args.render:
            deliver_command.append("--no-render")
        run(deliver_command)
        result = json.loads((output / "result.json").read_text(encoding="utf-8"))
        assert result["case_id"] == "synthetic-self-test", result.get("case_id")
        assert result["slide_count"] == 3, result.get("slide_count")
        assert (output / "presentation.pptx").is_file()
        assert (output / "evidence_map.json").is_file()
        assert (output / "speaker_notes.md").is_file()
        assert result.get("editable_pptx") == "presentation.pptx"
        if args.render:
            assert result["status"] == "complete", result.get("verification")
            assert (output / "presentation.pdf").is_file() and (output / "presentation.pdf").stat().st_size > 0
            assert not result.get("unresolved_contract_fields"), result.get("unresolved_contract_fields")
            assert len(list((output / "rendered").glob("slide-*.png"))) == 3
        else:
            assert result["status"] == "partial", "No-render run must be honest partial"
            assert not (output / "presentation.pdf").exists()
            assert any("render" in item.get("code", "") for item in (result.get("verification") or {}).get("blocking", []))
        print(json.dumps({"self_test": "PASS", "rendered": args.render, "status": result["status"], "artifacts": str(output)}, ensure_ascii=False, indent=2))
    finally:
        if temporary is not None:
            temporary.cleanup()


if __name__ == "__main__":
    main()
