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
