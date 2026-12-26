# Suggested split

These changes can form four independent pull requests in this order. Each includes its corresponding paragraphs in `docs/formats/step.md` and `docs/formats/step-open-items.md`.

1. Trim preference: `reader/geometry.rs`, the additions in `reader/geometry/tests/pcurves.rs` and `reader/geometry/tests/trims.rs`, and `TrimSelectorAssumed` in `loss.rs`.
2. Outer bounds: `reader/topology/outer_bounds.rs`, `reader/topology.rs`, the call in `reader/mod.rs`, and the outer-bound additions in `reader/topology/tests/faces.rs`. The independent unknown-surface test can stay with this pull request.
3. PMI values: `reader/pmi.rs`, `reader/pmi/qualifications.rs`, `reader/pmi/dimensions.rs`, and the additions in `reader/pmi/tests/associations.rs` and `reader/pmi/tests/words.rs`.
4. Transparency: `reader/presentation.rs`, `reader/presentation/tests/surface_styles.rs`, and `SurfaceTransparencyOutOfRange` in `loss.rs`.

The existing occurrence-style and validation-claim implementations remain in place. The three annotation presentation expectations remain as specified on the base branch.
