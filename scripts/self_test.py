#!/usr/bin/env python3
"""Synthetic end-to-end test; never uses official cases or prepared answers."""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def dump_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")


def run(command, expect_failure=False):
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
    original = prs.slides.add_slide(prs.slide_layouts[0])
    original.shapes.title.text = "Synthetic template example slide to be replaced"
    prs.core_properties.title = "Synthetic template"
    template = input_dir / "template.pptx"
    prs.save(template)

    source_pdf = input_dir / "source.pdf"
    document = pdf_module.open()
    page = document.new_page(width=595, height=842)
    page.insert_text((60, 60), "SYNTHETIC SELF-TEST SOURCE - NOT AN OFFICIAL CASE", fontsize=14)
    page.insert_text((60, 100), "Methods: deterministic synthetic input.", fontsize=11)
    page.insert_text((60, 125), "Result: the illustrative value is 42.0 arbitrary units.", fontsize=11)
    page.insert_text((60, 150), "Limitation: no scientific inference is intended.", fontsize=11)
    figure_rect = pdf_module.Rect(60, 220, 320, 410)
    page.draw_rect(figure_rect, color=(0.1, 0.25, 0.55), width=1.5)
    page.draw_line((80, 370), (290, 250), color=(0.8, 0.2, 0.15), width=3)
    page.insert_text((60, 435), "Figure A. Synthetic line; value 42.0.", fontsize=10)
    document.save(source_pdf)
    document.close()
    (input_dir / "task.md").write_text("# Synthetic test\nCreate exactly three slides. This is not an official task or answer.\n", encoding="utf-8")
    case = {
        "case_id": "synthetic-self-test",
        "example_only": True,
        "slide_count": 3,
        "output_contract": {
            "fields": {
                "pptx_path": "Editable PPTX",
                "presentation_pdf_path": "Real PDF export; name intentionally tests inference order",
                "previews": "Rendered page PNGs",
                "slides_evidence": "Evidence map; name intentionally tests inference order",
                "slides_notes": "Speaker notes; name intentionally tests inference order",
                "slide_count": "Actual slide count",
                "status": "Run status",
                "uncertainties": "Known limitations"
            }
        }
    }
    dump_json(input_dir / "case.json", case)
    return template, source_pdf, input_dir / "case.json"


def make_plan(path: Path, template: Path, source_pdf: Path, figure: Path):
    sources = [{"source_id": "source-01", "locator": "source.pdf p. 1", "supports": "All synthetic statements"}]
    plan = {
        "schema_version": "1.0",
        "case_id": "synthetic-self-test",
        "base_deck": str(template),
        "replace_slides": True,
        "expected_slide_count": 3,
        "defaults": {"body_font_size": 20, "min_body_font_size": 16, "table_font_size": 14, "caption_font_size": 11, "footer_font_size": 9, "font_family": None},
        "sources": [{"id": "source-01", "path": str(source_pdf), "sha256": sha256(source_pdf)}],
        "slides": [
            {
                "id": "S01", "kind": "title", "layout": "Title Slide",
                "title": "Synthetic template adaptation", "subtitle": "Integration test only — no scientific claim",
                "claim": "", "body": [], "images": [], "tables": [],
                "notes": "Introduce this as a synthetic interface test and state that no scientific conclusion is intended.",
                "sources": sources, "uncertainties": ["Synthetic source; no external scientific validity is claimed."]
            },
            {
                "id": "S02", "kind": "content", "layout": "Title and Content",
                "title": "The source states an illustrative value of 42.0",
                "claim": "The value is a deliberate synthetic fixture, not a measured result.",
                "body": ["The crop comes from Figure A on source page 1.", "The figure and text use the same source identifier."],
                "images": [{"path": str(figure), "source_id": "source-01", "locator": "source.pdf p. 1, Figure A", "caption": "Figure A — synthetic source crop", "fit": "contain"}],
                "tables": [],
                "notes": "Explain that the number and figure exist solely to test text, image scaling, evidence mapping and rendering.",
                "sources": [{"source_id": "source-01", "locator": "source.pdf p. 1, Figure A and Result paragraph", "supports": "42.0 and Figure A", "quote": "the illustrative value is 42.0 arbitrary units"}],
                "uncertainties": []
            },
            {
                "id": "S03", "kind": "conclusion", "layout": "Title and Content",
                "title": "The test preserves editable text and tables",
                "claim": "A native table supports structural and numeric checks.",
                "body": ["No claim extends beyond the synthetic source."],
                "images": [],
                "tables": [{"data": [["Item", "Value"], ["Illustrative result", "42.0"], ["Units", "arbitrary"]], "source_id": "source-01", "locator": "source.pdf p. 1, Result paragraph"}],
                "notes": "Close by distinguishing structural test success from scientific validity and identifying the synthetic limitation.",
                "sources": [{"source_id": "source-01", "locator": "source.pdf p. 1, Result and Limitation paragraphs", "supports": "Table and limitation"}],
                "uncertainties": ["Rendering checks cannot certify scientific content, even in a real case."]
            }
        ]
    }
    dump_json(path, plan)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workdir", help="Keep test artifacts here; default is an automatically removed temporary directory")
    parser.add_argument("--render", action="store_true", help="Require real PDF/PNG rendering")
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
        run([sys.executable, scripts / "pptx_adapt.py", "inspect-case", "--case", case, "--input-dir", input_dir, "--out", work / "input_inventory.json"])
        run([sys.executable, scripts / "pptx_adapt.py", "inspect-template", "--base", template, "--out", work / "template_audit.json"])
        run([sys.executable, scripts / "pptx_adapt.py", "extract-pptx", "--base", template, "--outdir", work / "starting-deck"])
        run([sys.executable, scripts / "pdf_materials.py", "extract", "--pdf", source_pdf, "--outdir", work / "source"])
        figure = work / "figure-a.png"
        run([sys.executable, scripts / "pdf_materials.py", "crop", "--pdf", source_pdf, "--page", "1", "--rect", "60", "220", "320", "410", "--out", figure])
        plan = work / "deck_plan.json"
        make_plan(plan, template, source_pdf, figure)
        original_plan = json.loads(plan.read_text(encoding="utf-8"))
        missing_image_plan = copy.deepcopy(original_plan)
        missing_image_plan["slides"][1]["images"][0]["path"] = str(work / "does-not-exist.png")
        dump_json(work / "missing-image-plan.json", missing_image_plan)
        run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", work / "missing-image-plan.json", "--out", work / "missing-image.pptx", "--output-dir", work / "missing-image-output"], expect_failure=True)
        small_font_plan = copy.deepcopy(original_plan)
        small_font_plan["slides"][1]["body"][0] = {"text": "This must not be compressed into unreadable text.", "font_size": 10}
        dump_json(work / "small-font-plan.json", small_font_plan)
        run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", work / "small-font-plan.json", "--out", work / "small-font.pptx", "--output-dir", work / "small-font-output"], expect_failure=True)
        run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", plan, "--out", output / "presentation.pptx"])
        run([sys.executable, scripts / "pptx_adapt.py", "validate", "--plan", plan, "--base", template, "--pptx", output / "presentation.pptx", "--out", output / "validation_report.json", "--strict"])
        run([sys.executable, scripts / "pptx_adapt.py", "finalize", "--case", case, "--plan", plan, "--output-dir", output, "--status", "complete"])
        result = json.loads((output / "result.json").read_text(encoding="utf-8"))
        if not args.render:
            assert result["status"] == "partial", "Missing real rendering must produce an honest partial result"
            assert "presentation_pdf_path" in result["unresolved_contract_fields"], "A missing PDF must remain explicit in the contract"
        else:
            run([sys.executable, scripts / "render_deck.py", "--pptx", output / "presentation.pptx", "--plan", plan, "--pdf", output / "presentation.pdf", "--rendered-dir", output / "rendered", "--report", output / "render_report.json", "--engine", args.engine, "--strict"])
            run([sys.executable, scripts / "pptx_adapt.py", "finalize", "--case", case, "--plan", plan, "--output-dir", output, "--status", "complete"])
            result = json.loads((output / "result.json").read_text(encoding="utf-8"))
            assert result["status"] == "complete", result
            assert result["presentation_pdf_path"] == "presentation.pdf"
            assert result["slides_evidence"] == "evidence_map.json"
            assert result["slides_notes"] == "speaker_notes.md"
            assert result["slide_count"] == 3
            revised_plan = copy.deepcopy(original_plan)
            revised_plan["slides"][0]["notes"] += " Revised final checkpoint."
            plan = work / "final-plan.json"
            dump_json(plan, revised_plan)
            run([sys.executable, scripts / "pptx_adapt.py", "build", "--plan", plan, "--out", output / "presentation.pptx"])
            run([sys.executable, scripts / "pptx_adapt.py", "finalize", "--case", case, "--plan", plan, "--output-dir", output, "--status", "complete"])
            stale_result = json.loads((output / "result.json").read_text(encoding="utf-8"))
            assert stale_result["status"] == "partial" and stale_result["consistency_errors"], "A stale PDF/report must not certify a rebuilt PPTX"
            run([sys.executable, scripts / "render_deck.py", "--pptx", output / "presentation.pptx", "--plan", plan, "--pdf", output / "presentation.pdf", "--rendered-dir", output / "rendered", "--report", output / "render_report.json", "--engine", args.engine, "--strict"])
            run([sys.executable, scripts / "pptx_adapt.py", "finalize", "--case", case, "--plan", plan, "--output-dir", output, "--status", "complete"])
            result = json.loads((output / "result.json").read_text(encoding="utf-8"))
            assert result["status"] == "complete", result
            assert len(result["previews"]) == 3
            assert not result["unresolved_contract_fields"], result
        assert result["case_id"] == "synthetic-self-test"
        assert (output / "evidence_map.json").is_file()
        assert (output / "speaker_notes.md").is_file()
        print(json.dumps({"self_test": "PASS", "rendered": args.render, "status": result["status"], "artifacts": str(output)}, ensure_ascii=False, indent=2))
    finally:
        if temporary is not None:
            temporary.cleanup()


if __name__ == "__main__":
    main()
