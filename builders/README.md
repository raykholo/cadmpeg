# Builder maintenance

From a clean builder branch, run `python3 builders/tools/merge_main.py` at the
repository root. It fetches origin, merges origin/main without committing, and
uses the output locations declared by `builders/gen/generate.py` to recognize
generated conflicts. It selects an available side, regenerates the outputs and
stages them. Review the resulting merge before committing; it never pushes.

If hand-written files conflict, the helper lists them and stops before running
the generator. Resolve those files, then run `python3 builders/gen/generate.py`
and stage the resolved files and generated outputs manually. Do not rerun the
helper with an unfinished merge or local edits.

The final report lists changed dist apps, their current BUILDER_VERSION and
next_version(), and whether changed Solid Edge VB source requires rebuilding the
Windows executable in FixtureBuilder-SolidEdge.zip. Version bumps remain a
reviewed source edit: use today's date and the next counter above origin/main,
regenerate, and leave LAST_PUBLISHED unchanged. Apps without version metadata
are reported as unavailable.

## Compare builder rounds

Compare two builders' `results.json` files from the repository root:

```sh
python3 builders/tools/rounddiff.py old/results.json new/results.json
python3 builders/tools/rounddiff.py old/results.json new/results.json --tsv
```

Each input is a JSON list of result objects with unique string `id` values.
Recipes are matched by ID and printed in sorted order only when changed, new,
or dropped. Changes include status and `volume`, `faces`, and `bbox` in
`measured` and every `readback` format; other metadata is ignored. Missing
measurements appear as `null`. Numeric values use relative tolerance `1e-6`
with no absolute tolerance, including each bounding-box coordinate (so zero
versus any nonzero value differs).

The default output is an aligned table. `--tsv` writes a tab-separated header
and rows suitable for a spreadsheet. Both end with a `# summary:` line counting
new, dropped, changed, and unchanged recipes. A successful comparison exits 0,
even when differences exist; unreadable or invalid input exits 2.

Run the focused synthetic-fixture tests with
`python3 -m unittest builders.tests.test_rounddiff`.

### Solid Edge VB local scopes

`builders/tools/vb_scope.py` checks the generated `FixtureBuilder-SolidEdge.vb`
without Windows or COM. `builders.tests.test_vb_scope` checks block balance,
case-insensitive duplicate/shadowing declarations, and references to locals
outside their declaring blocks, including Try/Catch/Finally branches. It handles
continuations, statement separators, comments, strings, line labels and
single-line If statements. This is a lexical guard for generated code, not a VB
type checker: unknown names and member accesses require the Windows compiler.
Run it on any VB file with `python3 builders/tools/vb_scope.py FILE.vb`; it exits 1 when it finds a problem.
