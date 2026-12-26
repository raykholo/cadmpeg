# Proposed split

Each pull request must compile and retain the earlier pull requests. Split shared files by the named responsibilities.

1. Note presentation and sheet placement. Include `entities/annotation/frame.rs`, the General Note and New General Note parts of `entities/annotation/notes.rs`, the sheet annotation handoff in `entities/drawing.rs` and `entities/geometry.rs`, and the note native-option loss changes in `loss.rs`. Include the note, sheet, and font tests in `entities/annotation/notes/tests.rs`, the related native and integration expectations, and their golden changes.
2. Dimension and callout presentation. Include `entities/annotation/callouts.rs`, its declaration in `entities/annotation.rs`, owner and measured-geometry linking in `entities/annotation/notes.rs`, and the dimension and geometry losses in `loss.rs`. Include `entities/annotation/callouts/tests.rs` except the colored witness-segment test, plus the related note-owner tests and golden changes. Apply after 1.
3. Line displays and display attributes. Include the Type 106 handoff in `entities/copious.rs`, line colors in `entities/presentation.rs`, shared carrier bindings and layer admission in `entities/presentation/carriers.rs`, and segment construction and admission in `entities/annotation/notes.rs`. Include the line-display tests in `entities/annotation/notes/tests.rs`, the colored witness-segment test in `entities/annotation/callouts/tests.rs`, and `test_support/test_owned.rs`. Apply after 2.

Split `docs/formats/iges.md` and the goldens with the behavior each pull request adds. The current trimmed-boundary and writer code requires no split changes.
