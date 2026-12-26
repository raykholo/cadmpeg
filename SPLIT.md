<!-- SPDX-License-Identifier: CC-BY-4.0 -->

# Proposed split

These three changes can each apply to main. Apply them in this order. Shared files need the corresponding hunks only; each change includes its own module declarations and documentation.

1. IGES 4.0 boundaries and composite curves. Include `writer/bounded_faces.rs`, `writer/bounded_faces/tests.rs`, the classification and Type 102 hunks in `writer.rs`, `entities/trimming.rs`, and the assumed-classification loss in `loss.rs`. Include the unclassified-loop, composite-parameter-curve and lone-constituent tests from `integration_tests/write_targets.rs`. Include the matching sections in `docs/formats/iges.md`.
2. Vertex uses in trimmed-surface targets. Include `writer/vertex_loops.rs`, its tests, the shared restatement predicate in `writer/unjoined.rs`, the vertex preparation call in `writer/degrade.rs`, and the vertex loss in `loss.rs`. Include the sphere and cone readback tests and the vertex-use specification paragraph. The preparation call can precede the existing retry loop; it does not require document partitioning.
3. Mixed sheets and solids, including partial solids. Include `writer/mixed_shells.rs`, its tests, the `WrittenPart`, complete-topology preparation and entity-reference joining hunks in `writer.rs`, and the part retry loop in `writer/degrade.rs`. Include `writer/tests/partial.rs`, `writer/tests/cages.rs`, the changed mixed-body test in `writer/tests/encode/mod.rs`, and the remaining target readback tests. Include `test_support::beside`, its callers, and the target-coverage open item. Preserve main's wire-body tolerance and face-refusal code in this change.
