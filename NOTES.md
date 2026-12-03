# Component ownership

The decoder rejected every component owner whose feature native stream had a document prefix. `member_component` returned `None` for these streams before span calculation and after each settle round. The rejection did not depend on the feature operation or on whether the owner was in the span.

CADIR v11 §5.1 permits an explicit component for each feature of a scope that spans several definitions. The component is the established model owner, including the scope definition for a root component. A member document prefix does not forbid this value. Span membership and the existing uncertain-operation exclusions still control assignment. Owners outside the span still produce the loss.

The decoder now retains the initial component assignments and copies an established owner after the span and uncertain-operation checks. Synthetic tests cover prefixed feature streams in a root scope and unplaced embedded definitions in a member scope. The existing tests cover owners outside the span and uncertain operations.

# Tally status

The task supplied a count of 42 loss notes for the second input. No independent tally or feature-kind inspection is complete. The first four decode jobs failed or can fail because the remote checkout has no `.lane` directory. Replacement jobs create their output directories, require the absolute input directory, and request output transfer:

| Input order in task | Replacement job | Output |
| --- | --- | --- |
| 1 | 1796313273.148235-4c7d0cb0 | `.lane/mini/out.cadir.json` |
| 2 | 1796313272.042783-78e4728c | `.lane/zl/out.cadir.json` |
| 3 | 1796313274.219409-8c69e47e | `.lane/zlt/out.cadir.json` |
| 4 | 1796313275.457719-cda32226 | `.lane/v1/out.cadir.json` |

These jobs were queued at handoff. Per-file and per-scope/owner counts, feature kinds, and observed span membership remain blocked on their outputs. The static decoder defect is fixed; its contribution to each input's losses remains to be measured.

# Checks

Rustfmt completed. `git diff --check` passed. `CADMPEG_JOBS=3 python3 scripts/check-source-policy.py` passed before the final synthetic test was added. Cargo was not run, as required by the task. Compile checks, synthetic tests, golden review, and rebuilt archive decodes remain to run in CI or on an available worker. The supplied binary does not include this change.
