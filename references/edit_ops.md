# `edit_ops.json` reference

For route `edit`, the output is the starting deck opened in place. Only names in
`edit_ops.json` are touched; unmodified slides keep original XML/relationships, and
masters/layouts/theme parts are untouched. `run.py deliver` applies the file, then syncs
`deck_plan.json`/`outline.json` so render auditing and `result.json` reflect the actual
edited deck.

## Shape

```json
{
  "operations": [
    {"op": "set_title", "slide": 2, "text": "研究问题与可复现性缺口"},
    {"op": "set_body", "slide": 3, "text": "要点一\n要点二"},
    {"op": "replace_text", "slide": 4, "find": "旧短语", "replace": "新短语"},
    {"op": "set_notes", "slide": 4, "text": "讲稿内容（至少 40 字符更利于讲解）"},
    {"op": "delete_slide", "slide": 5},
    {"op": "reorder", "order": [1, 2, 4, 3, 5]},
    {"op": "add_slide", "after": 4, "slide_spec": {
      "role": "result", "kind": "content",
      "title": "新增对比页", "claim": "本页只使用起始演示稿中的数据。",
      "body": ["要点一", "要点二"],
      "notes": "新增页说明。",
      "images": [], "tables": [], "charts": [],
      "sources": [{"source_id": "source-01", "locator": "start.pptx slide 4", "quote": "…"}],
      "evidence": [{"type": "quote", "source_id": "source-01", "locator": "start.pptx slide 4", "quote": "…", "supports": "…"}]
    }}
  ]
}
```

`slide` is the current deck position at the time that operation is applied. Resolve
numbers by reading the actual deck after earlier operations; do not assume original slide
numbers after a delete/add/reorder.

## Supported operations

| `op` | Arguments | Notes |
|---|---|---|
| `set_title` | `slide`, `text` | Sets the slide's title placeholder (or adds a title textbox if absent, recorded as fallback) |
| `set_body` | `slide`, `text` or `body` (string/list) | Replaces all body/object placeholders with bullet paragraphs |
| `replace_text` | `slide`, `find`, `replace` | Replaces literal text in runs across shapes (no risk to unrelated slides) |
| `set_notes` | `slide`, `text` | Writes speaker notes |
| `delete_slide` | `slide` | Drops slide relationship; part names are checked so a later add cannot collide |
| `reorder` | `order` | Must be a permutation of `1..N` at that moment |
| `add_slide` | `after`, `slide_spec` | Uses a real layout from the deck; supports text/notes/images/tables/charts/sources/evidence; inserts after position `after` (0 = before first) |
| `replace_image` | — | Intentionally unsupported: raises an explicit error; use `add_slide` or an adapt/generate route when object-level replacement is required |

Unsupported/malformed operations appear in `op_log` with `status` `unsupported`/`failed`
and in `errors`; they never silently pass as complete. An edit file with no operations is
a pass-through, marked `no_operations` and not sold as a completed edit.

## Preservation and audit

`edit_report.json` (work) and `result.edit_log` include:

- `before_slide_count` / `after_slide_count`, `before_titles` / `after_titles`;
- `operations`, `op_log` (with `source_identity`, `new_id`, `occurrences`, status);
- `slide_identity` — final output positions mapped to original source numbers or new IDs;
- `preserved_slides`, `modified_slides`, `created_slides`, `deleted_slides`;
- `preservation`: `masters_preserved`, `layouts_preserved`, `theme_preserved`,
  `unmodified_slide_relationships_preserved`;
- `source_sha256` / `output_sha256`.

Notes:

- Source deck images may have internal shape names such as `Picture 3`; these are not
  visible captions. The edit route marks `caption_visible: false` so render auditing does
  not expect text the deck never displayed.
- On edit routes, source notes are preserved exactly (including short/empty notes); the
  audit records `notes.missing_or_short` as an advisory if they are short. Do not append
  invented speech to untouched slides.
- If the task asks to edit content that is not present or unsupported, report the limit
  in `uncertainties` and return `partial`; do not rebuild the entire deck and call it an
  edit.
