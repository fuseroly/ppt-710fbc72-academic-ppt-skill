# Academic PPT Template & Evidence Adapter (v2.0.0)

An agent-callable skill for turning research materials into a **template-native,
editable academic presentation** with page-level evidence mapping, speaker notes, real
PDF/PNG previews, and a result-first audit. It was developed for the Playground
challenge `ppt-710fbc72` (学术 PPT 模板与格式适配) and is reusable for similar paper →
PPTX workflows.

## Install / use

The Playground installs this directory to `/skills/weekly-skill`. To use it locally,
keep the whole directory together (text-only resources) and call the scripts with the
directory containing `SKILL.md` as `$SKILL_DIR`:

```bash
python "$SKILL_DIR/scripts/run.py" prepare \
  --case /input/case.json --workdir /app/work --output-dir /app/output

# optional: inspect /app/work/case_brief.md, outline.json, deck_plan.json
python "$SKILL_DIR/scripts/run.py" deliver \
  --case /input/case.json --workdir /app/work --output-dir /app/output

python "$SKILL_DIR/scripts/run.py" check \
  --case /input/case.json --workdir /app/work --output-dir /app/output --strict
```

On a non-Playground host use any absolute or relative paths. `prepare` is deterministic
and offline; `deliver` needs a real renderer for `complete` (LibreOffice headless on
Linux, PowerPoint COM + pywin32 on Windows as fallback).

## What it does

1. **Discovers actual inputs** — finds `task.md`, `case.json`, template PPTX, starting
   deck, PDF/MD/TXT/DOCX/CSV/JSON source files; records SHA-256 and file inventory.
2. **Extracts materials** — PDF title, paragraphs, captions (Figure/Table/图/表), embedded
   figure crops, tables, native starting-deck titles/body/notes/images/tables/charts;
   writes `outline.json` and `deck_plan.json` scaffolds plus `case_brief.md`.
3. **Builds natively on the template** — removes template example slides, keeps real
   masters/layouts/theme and chrome placeholders, writes editable text boxes, native
   tables and editable charts, embeds images proportionally (`contain`) with captions,
   and records every layout/placeholder/fallback decision.
4. **Adapts a starting deck** — preserves slide count, wording, notes and source
   objects (pictures, tables, native charts), remaps to target layouts, keeps
   `start.pptx slide N` locators, reconciles before/after pages.
5. **Edits a starting deck in place** — `edit_ops.json` supports `set_title`, `set_body`,
   `replace_text`, `set_notes`, `delete_slide`, `add_slide`, `reorder`; untouched slides
   and package parts stay byte-identical where possible; records identity/op logs.
6. **Renders and audits** — exports a real PDF and per-page PNGs via LibreOffice or
   PowerPoint, audits planned text/numbers/render page consistency, computes
   result-first `result.json` with contract mirroring, per-slide `template_rule_map`,
   `font_color_layout_mapping`, `page_audit`, `consistency_scan`, `page_deviations`,
   `uncertainty` and `changes`.
7. **Fails honestly** — a missing renderer, unreadable source, missing image or unknown
   contract field produces `partial` with a concrete blocker/uncertainty; no placeholder
   PDFs/images or invented scientific numbers.

## Inputs

`/input/case.json` may contain inline `output_contract` or a relative/absolute JSON file
reference (`"output_contract": "contract.json"`). Recognized contract shapes: `fields` as
dict/list, `properties` JSON-schema style, list of strings, or required-name style.
`/input/task.md` supplies the language, slide count, audience, duration, route and edit
instructions. Materials are read from their actual files; labels are not trusted as
content.

## Outputs

Final deliverables in `/app/output`:

- `presentation.pptx` — the editable deck (only one `.pptx` allowed in output root)
- `presentation.pdf` — real render, when a renderer is available
- `rendered/slide-01.png …`, `rendered/contact_sheet.png`
- `result.json` — compact, result-first, contract fields resolved at top level and
  mirrored under `output_contract`; `result_full.json` holds full audit payloads
- `template_manifest.json`, `layout_mapping.json`, `template_inheritance.json`,
  `consistency_scan.json`, `font_audit.json`, `page_deviations.json`, `page_audit.json`,
  `verification.json`, `requirements.json`, `coverage.json`, `change_log.json`,
  `version_records.json`, `evidence_map.json`, `speaker_notes.md`, `outline.json`,
  `deck_plan.json`, `template_rule_map.json`, `font_color_layout_mapping.json`
- route-specific `edit_report.json` inside work, and `edit_log` embedded in `result.json`

Intermediate files, baselines, archives, failed builds and extra PPTX files stay under
`/app/work`, never in `/app/output`.

## Requirements

- Python 3.10+ (Playground Python 3.15 tested)
- `python-pptx>=1.0`, `PyMuPDF>=1.24`, `Pillow>=10`, `lxml>=5`
- Optional local fallback: `pywin32` on Windows for PowerPoint COM rendering
- A real office renderer for `complete`: LibreOffice/soffice, or PowerPoint on Windows
- No network calls, no LLM API calls inside the scripts; the calling agent supplies
  scientific curation and wording.

`requirements.txt` lists the Python packages. Playground runtime already provides them.

## CLI reference

`scripts/run.py`:

| Command | Purpose |
|---|---|
| `prepare --case … --workdir … --output-dir … [--route generate|adapt|edit] [--slides N]` | Discover/extract inputs and write outline/plan/brief. |
| `deliver --case … --workdir … --output-dir … [--engine auto|libreoffice|powerpoint] [--no-render] [--status …]` | Build/edit, render, audit and write `result.json`. |
| `finalize --case … --workdir … --output-dir … [--pdf path]` | Re-audit an already rendered PDF/output (e.g. after an external export). |
| `check --case … --workdir … --output-dir … [--strict]` | Re-run finalize and print status/unresolved contract fields. |

The lower-level scripts (`pptx_adapt.py`, `pptx_edit.py`, `pdf_materials.py`,
`render_deck.py`, `audit_result.py`) also expose CLIs; see `--help`.

## Architecture

```
case.json + task.md + actual materials
        │
        ▼
auto_plan.py ── pdf_materials.py ── template extraction
        │  outline.json / deck_plan.json / case_brief.md
        ▼
run.py deliver ── route generate/adapt → pptx_adapt.py (real template layouts)
                └─ route edit             → pptx_edit.py (in-place object-preserving)
        │  presentation.pptx
        ▼
render_deck.py → LibreOffice / PowerPoint → presentation.pdf + rendered/*.png
        │
        ▼
audit_result.py → result.json (+ full audit JSONs, contract mirror, rule maps,
                  page audit, consistency scan, deviations, uncertainty)
```

### Method details

- **Template fidelity by structure, not by screenshot:** the builder opens the actual
  template, records master/layout/placeholder/theme geometry and hashes, removes sample
  slides, and adds slides only from the template's real layouts. `template_inheritance`
  compares base and output parts by SHA-256; `template_rule_map` states original layout
  and placeholders, applied shapes/geometry, rationale and inheritance checks per page.
- **Language-aware text fitting:** font sizes are explicit in the plan and validated
  against readability floors (title 28, body 18/min 16, table 12.5/min 11, caption 10,
  footer 8). Long titles are shortened at clause boundaries and stripped of trailing
  punctuation; body overflow is split/reduced with advisories rather than hidden.
- **Evidence-linked content:** each slide carries sources/evidence with source IDs,
  locators and verbatim excerpts; figures/tables/charts are attached from extracted
  materials with locators; numeric traceability checks every numeric token against source
  text/table/chart data.
- **Page audit:** every page is evaluated for main line, page structure, visual
  citations, speaking logic, template constraints and export rendering. Findings feed
  `verification.blocking`/`advisory`, `consistency_scan`, `requirements` and status.
- **Reconciliation:** adapt/edit routes compare before/after slide count, titles, source
  identities and hashes; `page_deviations` and `changes` state what was preserved,
  repacked, added, removed or unsupported.
- **Result-first contract handling:** contract fields are mapped by name + description +
  declared type (`file`/`string` mapping to actual artifact paths, object fields to
  embedded structured values); unknown fields stay unresolved and downgrade to partial.

## Repository layout

```
SKILL.md                    operating manual for the agent
README.md                   this file
SUBMISSION.md               challenge submission statement
TESTING.md                  local synthetic test matrix/results
requirements.txt            Python dependencies
GITHUB_URL.txt              public repository link
scripts/                    runnable code (no precomputed answers)
references/                 schema, rules, edit ops, failure/checklist notes
examples/                   text-only minimal illustrative example
```

## Validation and limits

`TESTING.md` lists synthetic self-tests (English/Chinese paper generation, starting-deck
adaptation, simple and structural edit routes, blank/no-text PDF, no-template fallback,
render-failure honesty, contract variants). These are **synthetic local tests**, not
official case results or leaderboard scores.

Known limits: deterministic extraction is a draft scaffold; OCR is not bundled;
renderer fonts differ by host; caption/figure heuristics need review; hidden-target
template inheritance cannot be claimed when no template is provided; no scientific or
benchmark score is invented. See `SKILL.md` for the full failure-handling table.

## Version

- `2.0.0` — result-first redesign: single-command `prepare/deliver/finalize/check`,
  template rule map + font/color/layout mapping, page audit/consistency/deviations,
  Chinese/English extraction improvements, mixed exhibit layout, structural edit ops
  with identity/preservation logs, real renderer fallback + honest partial handling.
- `1.x` — original baseline scaffold (archived in earlier challenge attempt).
