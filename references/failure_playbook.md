# Failure playbook and recovery

The skill is designed so failure is **explicit and recoverable**, not disguised as a
finished deck. Use the actual error text/locator; never fabricate.

## Input-side failures

| Symptom | Detection | Action |
|---|---|---|
| No `case.json`/`task.md` | `prepare` cannot resolve case | Stop and report missing input; do not guess paths |
| No template | `prepare` warning + default template | Proceed honestly with default template, record uncertainty; hidden-target inheritance cannot be claimed |
| Starting deck corrupt/unreadable | extraction/build error | Keep error in `uncertainties`/`build_error.json`; return `partial`; do not regenerate an unrelated deck on an edit route |
| PDF page has no text | `pages_without_text` warning | Read/OCR page if tool available; otherwise use explicit placeholder `source_exempt` + uncertainty; no invented claims |
| Caption/figure not detected | `figures`/`tables` empty or `unattributed_large_images` | Use extracted page crop candidate with explicit "caption not detected" uncertainty, or leave out and record; never fabricate a caption |
| Table extraction fails | `tables` empty or malformed | Use source text/quotes or an explicit table from verified source values; record uncertainty; never infer table cells |
| Missing/corrupt image path | `pptx_adapt build` fails validation with path | Fix path/crop or remove image and add uncertainty; do not stretch a placeholder |
| Citation/source unknown | `outline references unknown source id` | Fix source registry/plan; no output until resolved |

## Build/layout failures

| Symptom | Detection | Action |
|---|---|---|
| Overflow / estimated text too tall | `layout.estimated_text_overflow`, page audit warning | Shorten/split body, choose multi-content layout, adjust rects, or reduce within readability floors; record rationale. Do not hide text |
| Font below floor | builder rejects (`font_size` below floor) | Keep >= floor; shorten text or split slide |
| Placeholder/layout missing | `template_rule_map` fallback reason | Use closest real layout/placeholder; add textbox fallback with named reason; do not fake template parts |
| Mixed exhibits collide | missing rect error or visual inspection | Builder auto-allocates body band + exhibit row when rects absent; if still crowded, split page or supply explicit rects |
| Table too wide/tall | validation warning/overflow | Reduce cell text, split rows, or use a table subset from source; do not shrink below floor |
| Images distorted | visual inspection | Use `fit: contain`; supply intentional crop only with `fit: cover` + focus |

## Render/export failures

| Symptom | Detection | Action |
|---|---|---|
| LibreOffice missing | `render.export_failed` "not found" | Install renderer on host if possible; otherwise keep editable PPTX, no preview, `partial` with uncertainty |
| LibreOffice/COM export nonzero/empty PDF | `render_report.error`, no PDF | Check path/permissions; try PowerPoint fallback on Windows; do not create placeholder PDF/PNG |
| PowerPoint COM open/close failure | `render.export_failed` message | Export retried headlessly then with window; close errors ignored only when nonempty PDF exists; otherwise `partial` |
| Font substitution in PDF | `font_audit`/`consistency_scan` missing font/warning | Inspect PNGs; adjust to available font/template theme or document substitution in uncertainty |
| PDF/PPTX page count mismatch | `render.page_count` blocking | Rebuild/re-render from same plan; never deliver mismatched preview |
| Planned text/title missing in PDF | `render.missing_title`/`missing_text` | Check text was actually added, line breaks/ligatures, update plan sync (edit route) or fix content; don't mark complete |
| Stale PDF after rebuild | consistency scan `stale` error | Re-render actual current PPTX; `finalize` external PDF must copy/audit the actual current file |

## Contract/status failures

| Symptom | Detection | Action |
|---|---|---|
| Unknown contract field | `unresolved_contract_fields` | Leave null/unresolved; status `partial`; do not invent a value |
| Contract is a file reference | `output_contract` string | `finalize` resolves relative path (or `name + .json`); verify fields resolve |
| Unrecognized contract shape | `contract_errors` | Return partial; report shape to caller |
| Short/empty notes | `notes.missing_or_short`, page audit speaking_logic | Add grounded script for generated/adapt pages; edit route preserves original notes and reports advisory |
| Talk-time outside 0.45–1.6× target | `requirement.talk_time` advisory | Adjust notes detail level in curated plan; do not pad with fabricated claims |
| Unknown/unsupported edit op | `edit_report.errors` | Report unsupported op/error; partially applied ops are recorded in `op_log`; status reflects errors |

## Recovery order (within budget)

1. Save honest `partial` output early (build + result) if time/budget is tight.
2. Inspect `result.json.verification.blocking` → `consistency_scan.findings` →
   `page_audit` → `render_report.json`/contact sheet.
3. Fix the smallest relevant thing: input path/locator, source evidence, plan geometry,
   notes/contract; rerun `deliver` (archives previous output).
4. Re-inspect the contact sheet and status; stop when complete or the remaining blocker
   needs a missing external tool/data/user decision.
