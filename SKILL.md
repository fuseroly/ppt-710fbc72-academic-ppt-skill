---
name: academic-ppt-template-evidence
description: "Generate, adapt, or edit an editable academic PowerPoint deck that truly inherits a target master/layout/theme, preserves source evidence and figures/tables, writes speaker notes, renders a real PDF/PNG preview, and emits a result-first result.json with per-slide template rule maps, evidence locators, font/color/layout mappings, page audits, consistency scans, deviations and uncertainty. Use for 学术 PPT 模板与格式适配、论文汇报 PPT、起始演示稿迁移、按模板重排、逐页证据映射、讲稿与导出校验。"
---

# Academic PPT: template adaptation with page-level evidence

This skill turns a paper/PDF/Markdown/CSV/JSON/DOCX source, a starting deck, and a target
PowerPoint template into an editable `.pptx` plus a real rendered PDF/PNG preview and a
result-first `result.json`. It is built for the Playground academic-PPT task and for the
same workflow outside the benchmark.

**Default to doing the task, not describing it.** The deterministic scripts do the OOXML,
template, rendering and audit work. The calling agent reads the actual inputs, curates
the scientific wording in the required language, verifies evidence, and inspects the
rendered pages. Never claim a number, citation, layout, font or render result that is not
present in the actual inputs/outputs.

## Runtime contract

At execution time the platform provides:

- `/input/case.json` and `/input/task.md` (plus PDF/PPTX/DOCX/CSV/MD/JSON materials).
- A writable work directory `/app/work` for intermediate files, baselines and archives.
- A writable output directory `/app/output` for final deliverables.
- The installed skill at `/skills/weekly-skill` (use the directory containing this
  `SKILL.md`; the commands below call it `$SKILL_DIR`).

Deliverables in `/app/output` (the exact contract field names come from
`case.json.output_contract`; top-level aliases are also written when they resolve):

| Field | Value |
|---|---|
| `editable_pptx` | `presentation.pptx` — exactly one PPTX in the output root |
| `rendered_preview` / `rendered_pdf` | `presentation.pdf` — real Office/LibreOffice export, never a placeholder |
| `slides` / `slide_evidence_map` | per-page title, claim, body, notes, evidence, figures, tables, charts, layout, source slide |
| `speaker_notes` | `speaker_notes.md` and notes embedded in the PPTX |
| `template_manifest` | compact master/layout/theme/slide-size/chrome manifest |
| `layout_mapping` | layout selected per slide and why |
| `template_inheritance` | byte-level base-part hashes, missing/modified parts, chrome preservation |
| `template_rule_map` | per-slide `template_original → applied → rationale → inheritance` |
| `font_color_layout_mapping` | theme fonts/colors, explicit overrides, layout and readability |
| `font_audit` | theme fonts, explicit run fonts, PDF-embedded fonts |
| `consistency_scan` | whole-deck evidence/numeric/render/overflow consistency findings |
| `page_audit` | six-element page audit (`main_line`, `page_structure`, `visual_citations`, `speaking_logic`, `template_constraints`, `export_rendering`) |
| `page_deviations` | source→final reconciliation and unsupported/removed items |
| `uncertainty` / `uncertainties` | honest limitations with slide IDs and reasons |
| `changes` | what changed, what was preserved, route and tool version |
| `status` | `complete` or `partial`; a partial result names its blockers |

`result.json` is result-first and compact; full audit payloads are also written as
individual JSON artifacts and `result_full.json`. The original contract object is
mirrored under `result.output_contract` and every contract field is also available at
top level. If a contract field is a file path, a relative path, or a schema object, the
mapper resolves it; genuinely unknown fields stay in `unresolved_contract_fields` and
force `partial` rather than being fabricated.

## Five-step workflow (budget-friendly)

Use `$SKILL_DIR` for the installed skill directory. Keep one work directory per task.

### 1. Inspect actual inputs

Read `/input/case.json` and `/input/task.md`. Do not assume content from filenames.
Confirm: route (generate / adapt / edit), target template, starting deck, primary paper,
language, slide count, duration, audience and the full `output_contract`.

```bash
python "$SKILL_DIR/scripts/run.py" prepare \
  --case /input/case.json \
  --workdir /app/work \
  --output-dir /app/output
```

`prepare` discovers files, extracts the template manifest, starting-deck slide objects,
PDF text/figures/tables (with page locators), builds `outline.json` and `deck_plan.json`,
and writes `case_brief.md`, `input_inventory.json`, `materials_index.json` and
`case_brief.md` warnings. It never fabricates scientific claims. If extraction is weak
(no text, no captions, missing template), it records explicit warnings/uncertainties.

### 2. Read and curate the outline

Open `work/case_brief.md` and `work/outline.json`. For each slide verify and, where
needed, rewrite in the task language:

- a claim-style `title` (not a generic section label when evidence supports a claim),
- `claim` + 2–4 short `body` bullets,
- 2–4 `sources`/`evidence` entries with `source_id`, `locator` (`paper.pdf p.4, Figure 2`
  or `start.pptx slide 3`), verbatim `quote` and `supports`,
- figures/tables/charts with their actual path/data, locator and caption,
- `notes` with a 40–600 character speaker script (embedded in the PPTX and written to
  `speaker_notes.md`),
- `uncertainties` for anything not supportable from the source.

Rules: preserve numbers, units, figure/table numbers and verbatim quotes from the actual
source; do not add a number or claim absent from the material; flag OCR/no-text pages
instead of inventing them. If `language` is Chinese and the extractor left English
source extracts, rewrite titles/claims/body/notes in Chinese while keeping evidence
quotes verbatim. Keep 3–5 distinct role types from title → problem → method → result →
limitation/discussion → conclusion; do not repeat the same sentence as title, claim and
bullet.

For a **layout or geometry change**, edit `deck_plan.json` directly (layout name, relative
rects, font sizes, table/chart specs, image `fit`/`rect`, notes). Relative rects are
`[x, y, w, h]` fractions of slide width/height. The builder reads the updated plan.

### 3. Route-specific instructions

**generate** (paper + optional template):

- No template given: `prepare` uses a default clean template and records an explicit
  uncertainty that hidden-target inheritance cannot be matched. Do not pretend otherwise.
- Template examples are removed; target masters/layouts/theme/chrome are retained.
- Titles/body are real editable text; tables are native PPTX tables; charts are native
  editable charts when chart data is supplied; figures are embedded proportional crops
  (`fit: contain`) with a caption.

**adapt** (starting deck + target template):

- `prepare` extracts every starting slide's title, body, notes, images, native tables and
  native chart data. Output keeps the starting slide count and content while remapping to
  target layouts. Source images/tables/charts/notes are never silently dropped.
- Keep source slide locators (`start.pptx slide N`) in page evidence and reconciliation.
  Mixed exhibits on one slide are auto-arranged into a body band + exhibit row; record
  any geometry decision in `rationale`/`fallbacks`.
- Source slide titles and wording should remain faithful; only move to target language if
  the task explicitly asks for translation.

**edit** (starting deck only):

- Do not rebuild the deck. Write `work/edit_ops.json` with only the operations required by
  the task; `run.py deliver` opens the original file in place and preserves unmodified
  slides, masters, layouts, themes and relationships.
- Supported operations: `set_title`, `set_body`, `replace_text`, `set_notes`,
  `delete_slide`, `add_slide`, `reorder`. `replace_image` is intentionally unsupported;
  use `add_slide` or an adapt/generate route when object-level replacement is required.
- Example:

```json
{"operations": [
  {"op": "set_title", "slide": 2, "text": "研究问题与可复现性缺口"},
  {"op": "set_notes", "slide": 3, "text": "强调流程可复现，并保留原始图表与表格。"},
  {"op": "delete_slide", "slide": 5},
  {"op": "reorder", "order": [1, 2, 4, 3, 5]},
  {"op": "add_slide", "after": 4, "slide_spec": {
    "role": "result", "title": "新增对比页", "claim": "新增页只使用起始演示稿中的数据。",
    "body": ["要点一", "要点二"], "notes": "新增页为结构编辑测试。",
    "sources": [{"source_id": "source-01", "locator": "start.pptx slide 4"}]
  }}
]}
```

- Slide numbers in `edit_ops.json` refer to the deck state at the time of each operation
  (after earlier operations). The tool records `slide_identity`, `op_log`,
  `preserved_slides`, `modified_slides`, `created_slides` and `deleted_slides`. An edit
  with no operations is a pass-through and is reported as such; it is not a completed
  edit.

### 4. Build, render and audit

```bash
python "$SKILL_DIR/scripts/run.py" deliver \
  --case /input/case.json \
  --workdir /app/work \
  --output-dir /app/output
```

`deliver` archives stale output, rebuilds/edits `presentation.pptx`, exports a real PDF
and PNGs with LibreOffice (or PowerPoint COM on Windows), and runs the result-first
audit. Rendering is mandatory for `complete`: a missing/failed renderer produces an
honest `partial` result with the renderer error in `uncertainty`; the tool never writes
placeholder PDFs/PNGs.

On Linux the renderer search includes `soffice`/`libreoffice` on `PATH`,
`/usr/bin`, `/usr/local/bin`, `/usr/lib/libreoffice/program`, `/opt/libreoffice*`,
`/app/libreoffice*` and `/snap/bin/libreoffice`. If the host lacks a renderer, install
LibreOffice in the environment before delivery or finalize honestly as partial. On
Windows, PowerPoint COM is attempted headlessly and then with a window; pywin32 is
required for that fallback.

### 5. Inspect the real output and finish

Read `output/rendered/contact_sheet.png` and the per-page PNGs (or open them with
`read_image`). Check:

- no clipped/overflowing title, body, caption, table or footer; no text over other objects;
- one readable title, claim, body and exhibit per page; 4:3 and 16:9 geometry respected;
- figure aspect ratio preserved; table cells within the slide; chart axes/legend visible;
- template chrome (footer/date/slide number), theme fonts/colors and layout inheritance
  visible and recorded in `template_rule_map`;
- all required pages present (title → problem → method → result → limitation/conclusion);
- speaker notes exist on every page and are readable;
- `result.json.status == "complete"`, no blocking findings and no unresolved contract
  fields. If not, inspect `verification.blocking`, `consistency_scan.findings`,
  `page_audit` and `density`/overflow notes, fix the plan or source, and re-run.

Only the final clean `/app/output` should be returned to the platform. Keep baselines,
test PDFs, scratch files and extra PPTX files in `/app/work`, not in `/app/output`.

## Layout, typography and template rules

- **Real inheritance:** every slide is created on the target template's actual layouts
  and master; the tool removes example slides, preserves masters/layouts/theme parts
  byte-for-byte, and clones `FOOTER` / `DATE` / `SLIDE_NUMBER` chrome placeholders. It
  records `template_original → applied → rationale → inheritance` per page rather than
  claiming inheritance without proof.
- **Text fit without unreadable micro-type:** default readable floors are title 28 pt,
  body 18 pt (minimum 16), tables 12.5 pt (minimum 11), captions 10 pt, footer 8 pt.
  Prefer shortening/splitting text or using a different layout over going below the
  floor. If a box would overflow, the validator emits an advisory; fix the content or
  geometry instead of hiding the text.
- **Images:** always `fit: contain` unless a deliberate crop is requested; preserve
  aspect ratio; never stretch. Captions carry the figure label and locator and must be
  readable.
- **Tables/charts:** native PPTX tables/charts are editable and retain category/series
  data. Do not flatten a source chart into a picture on adapt/generate routes; preserve
  original chart data under `charts`.
- **Consistency:** page numbers, footer source line, title position, margin and font
  ladder come from the template/plan; run the audit's whole-deck consistency scan and
  fix any finding before delivery.
- **No fabricated chrome:** if a placeholder is missing, the builder records an explicit
  fallback (`missing-*`) in the page rationale; it does not silently move content off
  canvas.

## Evidence and numeric traceability

- Every non-title slide either has at least one `source_id` + locator + quote/support,
  or a concrete `source_exempt: true` with `source_exemption_reason`/`uncertainties`.
- `evidence` types: `quote` (verbatim source excerpt), `figure` (caption/locator),
  `table` (caption/locator, exact values), `chart` (data locator), `title` (title page).
- `numeric_traceability` compares every numeric token on slides against the source text,
  table data and chart data. Unmatched numbers become warnings/uncertainties; do not add
  numbers just to satisfy a table.
- `page_deviations` records source→final reconciliation: before/after counts, preserved
  slides, changed slides, dropped/unsupported items and reasons. Adapt and edit routes
  must report what was preserved, not claim a rebuild.
- `uncertainty` is not decoration: include missing templates, OCR/no-text pages,
  unmatched captions, missing figure paths, render failures, short notes, and any
  ambiguous source attribution. A partial result must state its limits.

## Failure handling

| Situation | Required behavior |
|---|---|
| No target template found | Use the default clean template; record an explicit `uncertainty` and `template` limitation. Do not claim hidden-target inheritance. |
| Template has no suitable layout/placeholder | Use the closest real layout, record `fallback` in `template_rule_map.rationale`; if no title/body placeholder exists add a textbox fallback and record it. Never rebuild a fake template. |
| PDF page has no extractable text | Flag `pages_without_text`; ask for OCR/read the page rather than inventing text; use explicit placeholders + `source_exempt` + `uncertainty` if delivery must proceed. |
| Figure image path missing/corrupt | Builder fails validation with the exact path; fix the plan or omit it with an uncertainty. Never stretch a placeholder image. |
| Text overflow/collision | Shorten text, split the slide, change layout, or adjust geometry; respect readability floors. Record the decision; do not blindly reduce font size. |
| Source deck corrupt / unreadable | Report `partial` with the actual error; do not regenerate an unrelated deck and call it an edit. |
| Renderer missing/fails | Keep the editable PPTX; report `partial` with renderer error in `verification.blocking` and `uncertainty`; leave preview fields null/unresolved rather than faking PDF/PNG. |
| Contract field unknown | Leave it unresolved and status `partial`; never fill with a placeholder string. |
| Budget nearly exhausted | Save the honest best partial output and mention `partial` + limits; do not start an unbounded rewrite. |

## Files in this skill

| Path | Purpose |
|---|---|
| `SKILL.md` | This operating manual |
| `README.md` | Install, CLI, architecture, dependencies, limitations |
| `SUBMISSION.md` | Task/work/evidence statement for the challenge submission |
| `TESTING.md` | Local synthetic validation matrix and reproduction commands |
| `requirements.txt` | Python packages (preinstalled on Playground) |
| `GITHUB_URL.txt` | Public repository link |
| `scripts/run.py` | One-command `prepare` / `deliver` / `finalize` / `check` |
| `scripts/auto_plan.py` | Input discovery, PDF/PPTX/text extraction, outline/plan scaffold |
| `scripts/pdf_materials.py` | PDF captions, figure crops, embedded images, tables, title |
| `scripts/pptx_adapt.py` | Template-native builder: text, native images/tables/charts, chrome, validation |
| `scripts/pptx_edit.py` | Object-preserving edit operations and preservation report |
| `scripts/render_deck.py` | LibreOffice/PowerPoint PDF export, PNG render, page audit |
| `scripts/audit_result.py` | Result-first result.json, rule/font/layout maps, page audit, consistency, contract mirror |
| `scripts/self_test.py` | Synthetic end-to-end self-test (never official cases/answers) |
| `references/*.md` | Result schema, template rules, edit ops, failure playbook, checklist |
| `examples/*` | Minimal text-only illustrative input/contract/output excerpt (marked synthetic) |

## Minimal call example

See `examples/minimal_case/` (`case.json`, `task.md`, `contract.json`) and
`examples/example_result_excerpt.json` (explicitly synthetic, not a formal case result):

```bash
python scripts/run.py prepare --case examples/minimal_case/case.json \
  --workdir /tmp/ppt-example/work --output-dir /tmp/ppt-example/output
# read case_brief.md/outline.json, then
python scripts/run.py deliver --case examples/minimal_case/case.json \
  --workdir /tmp/ppt-example/work --output-dir /tmp/ppt-example/output
# inspect result.json + rendered/contact_sheet.png
```

The example input is not a hidden test; the evaluator runs its own fixed cases. A
non-rendered local run is expected to be `partial` because no real preview exists.

## Limits and honest claims

- The deterministic extractor is a scaffold, not a scientific author: caption/figure
  heuristics, OCR quality, source language and typography judgment need the agent's
  review. Never present an auto-draft as verified science without reading the source.
- No OCR engine is bundled; image-only PDF pages are flagged and must be handled
  explicitly (read with an available OCR/vision tool or mark partial).
- PDF/PNG rendering is only as faithful as the host's installed office renderer and
  fonts. Font substitution is recorded in `font_audit` and `consistency_scan`; inspect
  the PNGs.
- Template inheritance is verified against the actual target part hashes. If no target
  template was supplied, inheritance to a hidden target cannot be claimed.
- This skill does not invent benchmark/leaderboard scores. Local synthetic test outcomes
  are in `TESTING.md`; the challenge platform computes official scores.
