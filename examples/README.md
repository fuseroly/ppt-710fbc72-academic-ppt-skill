# Examples

These files are **synthetic and illustrative only**; they are not official cases, prepared
answers or benchmark results.

`minimal_case/` is a runnable text-only input: `paper.md` (invented study), `task.md`,
`case.json`, and a file-referenced `contract.json`. It intentionally supplies no template
PPTX, so the run uses the default template and records that inheritance cannot be matched
to a hidden target. To try it:

```bash
python scripts/run.py prepare --case examples/minimal_case/case.json \
  --workdir /tmp/ppt-example/work --output-dir /tmp/ppt-example/output
python scripts/run.py deliver --case examples/minimal_case/case.json \
  --workdir /tmp/ppt-example/work --output-dir /tmp/ppt-example/output
```

A host without a real renderer produces `status=partial` with an explicit render
blocker, which is the correct honest behavior. `example_result_excerpt.json` shows the
shape of a result (shortened; marked illustrative), not an actual run record.
