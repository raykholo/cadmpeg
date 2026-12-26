# STEP writer split

The change can form three pull requests in this order. Each part includes its
README paragraphs and its loss enum entries. Shared files are split by function.
No part requires a change to the IR wire format.

1. Layers and mesh visibility: the layer and hidden-mesh changes in `src/export.rs`,
   `src/export/loss_names.rs`, `src/writer/tests/layers.rs`, and the hidden-mesh
   test in `src/writer/tests/round_trips.rs`.
2. Part properties: `src/export/part_properties.rs`, its module and product
   definition maps in `src/export.rs`, the title loss, the physics dispositions
   in `src/writer/target.rs`, `src/writer/tests/part_properties.rs` and its module
   declaration, the metadata tests in `src/writer/tests/reports.rs`, and
   `src/integration_tests/item_names.rs`.
3. PMI values and paths: `src/export/pmi.rs`, `src/export/pmi/aspects.rs`,
   `src/export/pmi/dimensions.rs`, the occurrence definition map in `src/export.rs`,
   and `src/writer/tests/pmi.rs`, `src/writer/tests/pmi/components.rs`,
   `src/writer/tests/pmi/rules.rs`, and `src/writer/tests/pmi/semantics.rs`.

All `src/` paths are relative to `crates/cadmpeg-codec-step/`. These parts have
independent behavior and tests. The order keeps shared-file edits small.
