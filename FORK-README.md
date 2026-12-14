# Dutchman cadmpeg fork

This branch carries cadmpeg 0.7.7 plus backports that Dutchman needs until upstream includes them. When an upstream merge contains a carried change, drop that change here on the next rebase. The goal is zero carried changes.

The lane rules prohibit git metadata writes. These changes are prepared in the working tree. New SHAs remain pending until the commits are created; this table does not claim a cherry-pick history.

| New SHA | Original SHA | Subject | Upstream status | Owner |
| --- | --- | --- | --- | --- |
| pending | addb783b13 | solidedge: backport the assembly occurrence reader onto pin8460 | OPEN #2056 | cadmpeg solid edge |
| pending | e8e58a5a8c | solidedge: adapt the backport to pin8460 cadmpeg-ir | OPEN #2056 | cadmpeg solid edge |
| pending | 60650573be | solidedge: match the occurrence layout anchors to the specification | OPEN #2056 | cadmpeg solid edge |
| pending | 24f44c2dc8 | solidedge: name the option map type in test operations | OPEN #2056 | cadmpeg solid edge |
| pending | 60dfdc003c | solidedge: read both assembly relation class spellings | MISSING | cadmpeg solid edge |
| pending | ed777ccc55 | Keep operand prefixes and control bytes of short Solid Edge relations | MISSING | cadmpeg solid edge |
| pending | 497bd68d8c | Decode old Solid Edge relation collection framing | MISSING | cadmpeg solid edge |
| pending | 5ad8a9e4cb | solidedge: number the old relation control open item | MISSING | cadmpeg solid edge |
| pending | 31ce680f5a | inventor: validate older feature results through the versioned result slot | MISSING | cadmpeg worker 2 |
| pending | 5f385a6e81 | inventor: validate a body-form revolve result at its body slot | MISSING | cadmpeg worker 2 |

## Conflict resolutions and adaptations

- `addb783b13`: Conflict: existing part readers, tests, loss registry, layouts and specifications. Retain 0.7.7 part readers; add assembly modules, layouts, loss codes and decode dispatch.
- `e8e58a5a8c`: Conflict: feature, dress-up, integration and unit tests. Retain current IR constructors and optional fields; adapt pattern counts and pitches and the folder variant match. Retain current unit decoding.
- `60650573be`: Conflict: generated layout reference. Carry occurrence anchors and tail interpretation.
- `24f44c2dc8`: Conflict: existing dress-up and integration test constructors. Retain current constructors; use named option maps in pattern tests.
- `60dfdc003c`: Conflict: test-support exports and layout reference. Add relation class exports and both class spellings.
- `ed777ccc55`: Conflict: layout reference. Carry operand prefixes, short relation control bytes and loss codes.
- `497bd68d8c`: Conflict: open items and layout reference. Carry old collection framing, control losses and layout records.
- `5ad8a9e4cb`: Conflict: open items. Add DR-1246.
- `31ce680f5a`: Conflict: feature selection and validation tests. Retain current carrier validation and compact extrusion selection; add versioned result slots and a current-API slot test.
- `5f385a6e81`: Conflict: feature dispatch. Add revolve body-form selection before the collection case.

## Verification

`cargo fmt --all --check` passed. Builds and tests were not run, as requested. Compilation and behavior checks remain pending.
