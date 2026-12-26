# Template, layout and typography rules

## Inheritance invariants

1. The base for `generate`/`adapt` is the target template; for `edit` it is the starting
   deck. The output is built by opening the actual base file and using its real masters,
   layouts and theme. No fake template or rasterised background is substituted.
2. Example slides present in a template are removed before adding final slides; their
   removal is recorded in `run_manifest`/`changes`.
3. Masters, slide layouts and theme parts are compared by SHA-256 between base and
   output (`template_inheritance.json`). Missing/modified base parts are blocking for a
   target-template route unless the template itself lacked them.
4. Chrome placeholders on a layout (`FOOTER`, `DATE`, `SLIDE_NUMBER`) are cloned onto new
   slides with unique shape IDs; template footer text/date text is retained and the
   agent source/footer line is added separately (or a footer textbox is created and
   recorded as a fallback when no footer placeholder exists).
5. `template_rule_map` lists, per slide, the original layout/placeholders, the applied
   shapes/geometry/fonts, the layout/typography rationale, and the inheritance checks.

## Layout selection

- `layout_choice` scores actual template layouts by name/placeholders and content
  requirements: body+image prefers multi-content/two-content layouts; picture-only can
  use picture layouts; tables/charts prefer layouts with enough content placeholders.
- Explicit `slide.layout` in the plan is honoured if the named layout exists in the base
  template; otherwise a fallback is chosen and recorded.
- Mixed exhibits (e.g. image + table + chart on one page) are laid out as a body top band
  plus one exhibit row (up to 3 columns when the region is wide, otherwise a 2-column
  grid). Each exhibit gets one cell; captions sit below images.
- Missing placeholders: the builder adds a textbox with explicit `missing-*-placeholder`
  fallback notes; it never moves content off-slide.

## Text fitting and readability floors

| Element | Default | Floor / notes |
|---|---|---|
| Slide title | 28 pt (auto plan default), template title style/font/colour retained | Shorten at clause boundary; strip trailing punctuation; never shrink below readable title size silently |
| Subtitle | 18 pt | Title slide authors/affiliation may share the subtitle line |
| Body/claim | 18 pt, min 16 pt | Claim bold; bullets below; respect placeholder insets |
| Table | 12.5 pt, min 11 pt | Cell margins reduced before font goes below floor |
| Figure caption | 10 pt | Caption height default 0.42 in; short caption; full caption in evidence/notes |
| Chart labels | 13 pt title, smaller axis labels | Prefer native chart; do not rasterise |
| Footer/source | 8 pt | Deduped source locators, max 3 labels in footer; full map in notes/evidence |

Validation estimates text height against box height and emits
`layout.estimated_text_overflow` advisories. Fix content/geometry/layout rather than
hiding text. Do not set a body font below the floor; the builder rejects it.

## Images, tables and charts

- Images: `fit: "contain"` preserves aspect ratio; `fit: "cover"` only for deliberate
  crops with `focus`; image path must exist (missing path fails build). Captions carry
  actual source locator; caption visibility is `caption_visible` (edit route preserves
  source images where shape names such as "Picture 3" are internal labels, not visible
  captions).
- Tables: native `python-pptx` tables built from `rows` data; source table values are
  copied exactly (no inferred totals); table captions/locators map to evidence.
- Charts: native `python-pptx` charts from `{chart_type, categories, series}` for
  column/bar/line/pie/area/scatter; category/series values preserved; chart title shown
  as configured. Do not convert a source native chart to a flat picture on adapt.

## Consistency and verification

- Page numbers, title position, margins, font ladder and footer source line are applied
  uniformly; whole-deck scan checks count, evidence, notes, template preservation,
  export confirmation, numeric traceability and render fit.
- `render_report.json` audits that planned title/visible text and numeric tokens are
  extractable from the rendered PDF, pages are not empty, images/drawings exist and text
  spans stay inside the page. These are structural checks, not a substitute for visual
  inspection of `rendered/contact_sheet.png`.
