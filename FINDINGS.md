# Sketch container projection

`crates/cadmpeg-codec-f3d/src/design_v11/sketch.rs` already creates feature owners for unlisted planar and spatial sketches. Its `hold` function appends those owners to `projected.features` and creates a root group when there is no timeline. `crates/cadmpeg-codec-f3d/src/design_v11/mod.rs` transfers those features to `ir.design.features`.

The synthetic test `unlisted_owners_join_the_first_timeline_or_stay_in_a_root_group` in `crates/cadmpeg-codec-f3d/src/design_v11/sketch/tests.rs` asserts feature retention for the root group.

A further change requires a reproducing input that reaches this path and omits its feature. No code change was made. Private census results and the reproduction script are in `.lane/`.
