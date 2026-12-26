# TESTING — local synthetic validation

All tests below use **synthetic, self-authored fixtures** (invented text, values and
graphics). They are not official cases, hidden tests, whiteboards or leaderboard
results. The fixtures live only in the development workspace and are not shipped in this
Skill package.

## Test matrix and observed outcomes (v2.0.0)

| Test fixture | What it exercises | Observed result |
|---|---|---|
| `e2e1` (old 3-slide smoke fixture: 6-field contract with `pptx_path`, `pdf_path`, `previews`, `evidence`, `status`, `uncertainties`) | generate route; contract inference; render | `complete`, 3 slides, 0 blocking, 0 unresolved contract fields, real PDF + 3 PNGs |
| `generate` (English synthetic paper PDF with 2 figures + ruled table, 16:9 template with 2 example slides and master footer/date, 8-slide Chinese task, 12-field organizer-like contract) | generate route; figure caption/crop; table extraction; Chinese role titles/notes; 12 contract fields; template rule map/audit | `complete`, 8 slides, 0 blocking, 0 unresolved; native table + 2 figures; title 28 pt; all 12 fields filled; template manifest compact; only `talk_time` advisory (then improved notes) |
| `chinese_pdf` (Chinese synthetic PDF, 5-slide Chinese task, 5-field contract) | Chinese extraction, sentence/heading/caption filters, Chinese title/clause handling, CJK rendering | `complete`, 5 slides, 0 blocking, 0 unresolved; Chinese text rendered; no fabrication; native template preserved |
| `adapt` (Chinese 6-slide starting deck with 2 images, native table, native column chart, embedded notes → 16:9 template with footer/date chrome, 12-field contract) | adapt route; source object preservation; mixed exhibit layout; chrome clone; target inheritance; notes and source locators | `complete`, 6 slides, 0 blocking, 0 unresolved; `slide_evidence_map` has figure/table/chart evidence; template parts preserved; 2 covers/chrome/footer/date/slide number present; notes ≥160 chars |
| `edit` (Chinese 6-slide starting deck; ops `set_title` slide 2 + `set_notes` slide 3) | edit route; object-preserving edit; plan sync; unchanged slides/parts preservation | `complete`, 6 slides, 0 blocking; `preserved_slides=[1,3,4,5,6]`, `modified_slides=[2]`; masters/layouts/theme preserved; `edit_log` present |
| `edit_struct` (Chinese 6-slide starting deck; ops `set_title`, `delete_slide`, `reorder`, `add_slide` with notes) | structural edit; slide identity tracking; part-name collision after delete; plan rebuild; render audit | `complete`, 6 slides, 0 blocking; titles order correct; `slide_identity=[1,2,4,3,"new-1",6]`; preserved `[1,4,3,6]`, modified `[2]`, created `new-1`, deleted `[5]`; notes all present; only short-notes advisory |
| `blank_pdf` (4-page image/blank PDF, no extractable text, 4-slide task) | no-text/OCR honesty; placeholders; explicit `source_exempt`; uncertainties | `complete` mechanically only with explicit `source_exempt` placeholders and warnings `pages_without_text` / OCR required; no invented scientific claim, number or caption; status is not a scientific-completeness claim |
| `no_template` (English paper PDF only, 3-slide task) | default template fallback; uncertainty | `complete` mechanically with explicit uncertainty: default template used, hidden-target inheritance cannot be matched |
| `contract_file` (case with `"output_contract": "contract.json"` + intentionally unknown field `unknown_metric`) | contract file resolution; unknown-field honesty | known fields resolved, `unknown_metric` in `unresolved_contract_fields`, `status=partial`, 0 blocking |
| Render failure (`--engine libreoffice` on Windows host without LibreOffice) | renderer unavailable honesty | `partial`; `verification.blocking` includes `render.export_failed` + `requirement.render_confirmed`; no PDF/PNG created; uncertainty records failure |
| Negative build checks (from self-test) | missing image path, body font size 10 below floor | builder rejects as expected (non-zero), no fake image / no unreadable forced text |
| `self_test.py` smoke | end-to-end synthetic template + PDF via new/legacy CLIs | run per command below; no official data involved |

Notes:

- `result.json` for the 8-slide generate case is ~130 KB with full per-page evidence,
  rule map, page audit and contract mirror; the compact `template_manifest` is ~7.5 KB.
- On Windows local tests used PowerPoint COM (`WithWindow=False` then `True` fallback)
  because LibreOffice is not installed. On Playground Linux the renderer search prefers
  `soffice`/`libreoffice` headless.
- Intermittent local PowerPoint COM `Presentation.Close` failures were handled by
  exporting inside a safe retry loop (close errors ignored when a nonempty PDF exists).
- `result.json` status is downgraded on any blocking issue, render failure, unresolved
  contract field or unrecognized contract; partial results carry reasons.

## Reproduce the synthetic smoke test

From the skill root (uses a temporary or specified empty work directory; requires
`python-pptx` and `PyMuPDF`):

```bash
python scripts/self_test.py --workdir /tmp/ppt-self-test --render --engine auto
# or without --render to verify honest partial when no PDF exists:
python scripts/self_test.py --workdir /tmp/ppt-self-test-norender
```

The self-test creates a synthetic 3-slide template/PDF input, a 3-slide plan and checks
that a missing image and a below-floor font size are rejected. It is a smoke test, not
the full fixture matrix above.

## Reproduce a manual local run (with your own synthetic input)

```bash
python scripts/run.py prepare --case /tmp/case/input/case.json \
  --workdir /tmp/case/work --output-dir /tmp/case/output
# read /tmp/case/work/case_brief.md, outline.json, deck_plan.json; edit/curate
python scripts/run.py deliver --case /tmp/case/input/case.json \
  --workdir /tmp/case/work --output-dir /tmp/case/output
python scripts/run.py check --case /tmp/case/input/case.json \
  --workdir /tmp/case/work --output-dir /tmp/case/output --strict
```

Inspect `output/rendered/contact_sheet.png` and `output/result.json` after delivery.
For an edit task write `work/edit_ops.json`; for layout changes edit
`work/deck_plan.json` before delivery.

## Known local gaps / not covered

- No OCR engine bundled: an image-only PDF is flagged, not OCR'd. A real vision/OCR tool
  must read it or the output stays partial/placeholder.
- No LibreOffice on the local Windows development host; Linux headless LibreOffice export
  was verified by code path/search but not on this Windows machine (PowerPoint COM was
  used for actual local renders).
- Figure/caption heuristics were tested on synthetic ruled figures/tables and body-text
  references; real papers with multi-panel captions or exotic layouts need agent review.
- No official case inputs, hidden whiteboards, or benchmark scores were accessed or
  fabricated. Official results are computed by the Playground platform.
