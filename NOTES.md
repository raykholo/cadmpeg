# Member component ownership

## Tally

The task brief supplies the first-pass counts: 24, 19, and 1 remaining
`history.member-component-unstated` losses for three inputs, respectively.
These counts are not results of this pass. The fourth count and all
(scope definition, owner definition) counts remain unmeasured.

## Cause

`settle_components` assigns an owner only when the scope spans several
definitions, the owner belongs to that span, and the native feature is not
in `unstated_components`. Base Feature, CutPaste, and Component Insert
records enter that set. A Base Feature leaves the set when every stored
body entity binds one body and the model owner holds every bound body.

CADIR §5.1 stops the span at a definition with its own design scope and at
file boundaries. A component cannot name such an excluded definition.
CADIR open item 33 keeps the owner unresolved for the feature kinds whose
owning context is not established. The F3D specification incorrectly cited
item 36 and still excluded all archive-member features after the first-pass
change. This pass corrects those statements and adds a synthetic test for
the boundary at a child design scope.

The cause of the remaining input losses is not confirmed. No decoder
behavior was changed without the reports and feature records.

## Execution

The first decode job failed before decoding because the remote job could
not find NOTES.md. The file now exists. A replacement decode is queued.
The small-input decode is running; three other decode jobs are queued.
No report or per-feature query result has returned. Job identities:

- Small input: 1796318329.526915-bb296db6.
- Replacement input: 1796318360.018230-ac5c36e8.
- Third input: 1796318418.406944-f2bc2e25.
- Fourth input: 1796318419.496491-c6cd9ac6.
- Source policy: 1796318967.153541-5f2e5e00; queued with CADMPEG_JOBS=3.

Rustfmt completed. `git diff --check` passed. Cargo was not run, as the
task prohibits it. The new synthetic test remains uncompiled and unrun.
The remaining work requires decode reports, pair counts, model feature
queries, and span checks before a decoder change can be selected. The
lane instructions require queued jobs to remain queued and prohibit
waiting for a build slot.
