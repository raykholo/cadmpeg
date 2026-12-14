# Dutchman cadmpeg fork

This branch carries cadmpeg 0.7.7 plus backports that Dutchman needs until upstream includes them. When an upstream merge contains a carried change, drop that change here on the next rebase. The goal is zero carried changes.

The eight Solid Edge changes below are carried together in commit 79d5af55d0 (applied by hand onto 0.7.7, not cherry-picked); the original fork commits are listed for tracing.

| Carried in | Original SHA | Subject | Upstream status | Owner |
| --- | --- | --- | --- | --- |
| 79d5af55d0 | addb783b13 | solidedge: backport the assembly occurrence reader onto pin8460 | OPEN #2056 | cadmpeg solid edge |
| 79d5af55d0 | e8e58a5a8c | solidedge: adapt the backport to pin8460 cadmpeg-ir | OPEN #2056 | cadmpeg solid edge |
| 79d5af55d0 | 60650573be | solidedge: match the occurrence layout anchors to the specification | OPEN #2056 | cadmpeg solid edge |
| 79d5af55d0 | 24f44c2dc8 | solidedge: name the option map type in test operations | OPEN #2056 | cadmpeg solid edge |
| 79d5af55d0 | 60dfdc003c | solidedge: read both assembly relation class spellings | MISSING | cadmpeg solid edge |
| 79d5af55d0 | ed777ccc55 | Keep operand prefixes and control bytes of short Solid Edge relations | MISSING | cadmpeg solid edge |
| 79d5af55d0 | 497bd68d8c | Decode old Solid Edge relation collection framing | MISSING | cadmpeg solid edge |
| 79d5af55d0 | 5ad8a9e4cb | solidedge: number the old relation control open item | MISSING | cadmpeg solid edge |

## Conflict resolutions and adaptations

- `addb783b13`: Conflict: existing part readers, tests, loss registry, layouts and specifications. Retain 0.7.7 part readers; add assembly modules, layouts, loss codes and decode dispatch.
- `e8e58a5a8c`: Conflict: feature, dress-up, integration and unit tests. Retain current IR constructors and optional fields; adapt pattern counts and pitches and the folder variant match. Retain current unit decoding.
- `60650573be`: Conflict: generated layout reference. Carry occurrence anchors and tail interpretation.
- `24f44c2dc8`: Conflict: existing dress-up and integration test constructors. Retain current constructors; use named option maps in pattern tests.
- `60dfdc003c`: Conflict: test-support exports and layout reference. Add relation class exports and both class spellings.
- `ed777ccc55`: Conflict: layout reference. Carry operand prefixes, short relation control bytes and loss codes.
- `497bd68d8c`: Conflict: open items and layout reference. Carry old collection framing, control losses and layout records.
- `5ad8a9e4cb`: Conflict: open items. Add DR-1246.

## Verification

`cargo fmt --all --check` passed. Builds and tests were not run, as requested. Compilation and behavior checks remain pending.

Dropped: 31ce680f5a and 5f385a6e81 (Inventor result-slot validation) are obsolete upstream: #2712 removed that validator, and the revolve decoder reads body-form results at its body slot.
