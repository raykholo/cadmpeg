# Remove body scope

No decoder change is required by the available census. The release build and the reference build produce equal final body counts, feature counts, evaluation counts, feature kinds, and conversion exit codes for all inputs checked.

The reported empty final state needs a reproducible input. Private recipe identifiers, state counts, and run results are in `.lane/FINDINGS.md`. No private input content is included here.

The Remove decoder selects the body operand group in `crates/cadmpeg-codec-f3d/src/design_v11/bodies.rs`. Current-body admission uses the body-map bindings in `crates/cadmpeg-codec-f3d/src/design/decode/body.rs` and `crates/cadmpeg-codec-f3d/src/decode.rs`. The census does not establish an incorrect deletion in these paths.
