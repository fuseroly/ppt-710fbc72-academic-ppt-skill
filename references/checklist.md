# Delivery checklist

Use before returning `/app/output` to the platform/user. Items marked **blocking** must
be resolved or status must be `partial` with a concrete reason.

## Inputs and route

- [ ] Read actual `case.json`, `task.md`, template, starting deck and source files.
- [ ] Correct route: `generate` (paper/template), `adapt` (starting deck → target
      template, keep content), or `edit` (starting deck only, minimal ops).
- [ ] Slide count / language / audience / duration respected; edit task only edits named
      slides, untouched slides preserved.

## Content and evidence

- [ ] Title slide, problem, method, result, limitation/discussion and conclusion covered
      as far as the target count and source allow.
- [ ] Claim-style titles; 2–4 evidence-linked bullets per content page; no duplicate
      title/claim/bullet sentence.
- [ ] Each page has `sources`/`evidence` with source id, locator and verbatim quote, or a
      documented `source_exempt` + uncertainty.
- [ ] Every number/unit/figure/table value is in the actual source; no invented claims.
- [ ] Figures/tables/charts have locators/captions; captions and table cells match
      source; native charts/tables remain editable.
- [ ] Speaker notes on every page (40–600 chars recommended); notes embedded in PPTX and
      `speaker_notes.md`.
- [ ] Limitations/no-text/OCR/missing assets recorded in `uncertainty` (structured with
      slide IDs where possible).

## Template and layout

- [ ] `template_manifest` reflects actual masters/layout names/theme fonts/colors/size.
- [ ] `template_inheritance.template_preserved == true` for target-template routes;
      masters/layouts/theme byte-preserved; missing/modified base parts checked.
- [ ] `template_rule_map` has one entry per slide with original layout/placeholders,
      applied geometry/text, rationale and inheritance checks.
- [ ] Chrome (`FOOTER`/`DATE`/`SLIDE_NUMBER`) retained; source footer deduped and
      readable; date/footer from template not overwritten.
- [ ] Every slide uses a real base layout; fallbacks are recorded, not hidden.
- [ ] Font floors respected (title 28, body ≥16, table ≥11, caption 10, footer 8);
      overflow/collision checked in actual rendered PNGs.
- [ ] Images contain-fit/proportional; no stretched figures; captions visible; table and
      chart axes/legend readable.

## Render and artifacts

- [ ] `rendered_preview` is a real nonempty `presentation.pdf`; `rendered/slide-*.png`
      and `contact_sheet.png` exist; page counts match PPTX.
- [ ] `render_report` status pass; no `render.missing_title/missing_text/page_count/
      export_failed/empty_page`; no stale PDF/PPTX mismatch.
- [ ] Exactly one `presentation.pptx` in output root; baseline/scratch files remain in
      work; no `.gitignore`/binary/template inputs in submission package.
- [ ] `result.json` is present, valid JSON, has all required contract fields resolved
      (or unresolved list honest + `partial`), `status` accurate.
- [ ] `result.json` contains `template_rule_map`, `font_color_layout_mapping`,
      `font_audit`, `page_audit` six elements, `consistency_scan`, `page_deviations`,
      `numeric_traceability`, `changes`, `uncertainty`, `output_contract`.
- [ ] Edit route: `edit_log` has `slide_identity`, preserved/modified/created/deleted,
      op log; preservation booleans true; no-op edit flagged.
- [ ] Partial result names blockers in `verification.blocking` and uncertainty; no fake
      previews or invented fields.
- [ ] Final `check --strict`/inspection confirms status and no unresolved fields when
      claiming `complete`.
