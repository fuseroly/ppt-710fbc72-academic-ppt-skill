# `result.json` schema (v2.0)

`result.json` is result-first: the top-level object is the deliverable the grader/reader
should open first. Full audit payloads are repeated in separate JSON files and in
`result_full.json` for deep inspection.

## Mandatory top-level fields

| Field | Type | Meaning |
|---|---|---|
| `case_id` | string | From `case.json` (or `unknown-case` if absent) |
| `status` | `complete` / `partial` | `complete` only when no blocking issue, real render pass, no unresolved contract and recognized contract |
| `route` | `generate` / `adapt` / `edit` | Actual route used |
| `language` | `zh` / `en` / other | Target content language |
| `title` | string | Deck title |
| `summary` | string | One-line deck narrative summary |
| `output_contract` | object/list/string | Resolved original contract (inline or referenced JSON) |
| `contract_fields` | list[string] | Contract field names in input order |
| `contract_coverage` | object | `{total, filled, null}` |
| `unresolved_contract_fields` | list[string] | Fields with no truthful value |
| `contract_errors` | list[string] | Contract shape errors |
| `editable_pptx` | string | `presentation.pptx` |
| `rendered_preview` / `rendered_pdf` | string/null | `presentation.pdf` or null on render failure |
| `slides` | list | One object per final slide (title, claim, body, notes, sources, evidence, figures, tables, charts, layout, source slide, acceptance) |
| `slide_count` | int | Actual final slide count |
| `template_manifest` | object | Compact manifest: path/sha256/size/masters/layout names/details/themes/fonts/colors/floors |
| `layout_mapping` | object | Template layouts, per-slide selected layout/reason/fallbacks, usage counts, inheritance bool |
| `template_inheritance` | object | Base/output part hashes, missing/modified parts, chrome/placeholder/edit preservation, `template_preserved` |
| `template_rule_map` | list | Per-slide `{no, slide_id, role, template_layout, template_layout_index, placeholders_used, template_original, applied, rationale, inheritance, inheritance_checks}` |
| `font_color_layout_mapping` | object | `template_color`, `template_font`, `layout`, `applied` mapping with theme/explicit/actual values |
| `font_audit` | object | Theme fonts, explicit fonts/colors, PDF fonts, missing/substituted findings |
| `consistency_scan` | object | Whole-deck findings + counts + evidence/numeric/render checks |
| `page_audit` | list | Six elements per page: `main_line`, `page_structure`, `visual_citations`, `speaking_logic`, `template_constraints`, `export_rendering` with pass/warn/fail notes |
| `page_deviations` | object | Source→final reconciliation, added/removed/changed pages, unsupported/dropped items |
| `changes` | list | Tool/route changes, preserved items, rationale |
| `uncertainty` / `uncertainties` | list | Flat strings / structured `{slide_id, text}` |
| `numeric_traceability` | object | `status`, numbers checked, unmatched tokens, source IDs |
| `sources` / `source_inventory` | list | Source registry with IDs, paths, hashes, kinds |
| `evidence_map` | string | `evidence_map.json` |
| `speaker_notes` | string | `speaker_notes.md` |
| `render` | object | Render summary `{status, pdf, pdf_pages, pptx_slides, errors, warnings, renderer}` |
| `edit_log` | object/null | Full edit report on edit routes |
| `verification` | object | `blocking`, `advisory`, `requirements`, `checks` |
| `artifacts` | object | Relative artifact paths |

## Contract mapping rules

- Contract shape can be `fields` (dict or list of strings/objects), `properties`,
  `required` names, top-level list, or a bare mapping. Field spec type and description
  drive inference (`file`/`path`/`string` with artifact-ish descriptions → relative path;
  objects → embedded structured value; arrays/strings → top-level list/value).
- A contract field that is the name of a result key is returned directly. Common aliases
  (`editable_pptx`, `pptx`, `pptx_path`, `rendered_preview`, `pdf`, `pdf_path`,
  `slide_evidence_map`, `page_evidence_mapping`, `speaker_notes`, `template_manifest`,
  `layout_mapping`, `template_inheritance`, `consistency_scan`, `font_audit`,
  `page_deviations`, `deviations`, `changes`, `uncertainty`, `status`, `case_id`, etc.)
  are mapped.
- A contract field with no truthful value is never filled with an invented placeholder;
  it is listed in `unresolved_contract_fields` and status becomes `partial`.
- If `output_contract` is a string path, it is resolved relative to `case.json` first
  (also tries `name + ".json"`); a resolved contract is embedded in `result.output_contract`.

## Status rules

`status = partial` if any of: blocking verification findings; render not pass; unresolved
contract fields; unrecognized contract structure; caller requests partial/failed. All
downgrade reasons are recorded in `downgrade_reasons`. `complete` is a statement about
mechanical delivery and real rendering, not scientific peer review.
