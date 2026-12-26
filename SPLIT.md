# Suggested split

1. Note and leader output. Add the annotation loss codes, annotation status values, Hollerith-safe pointer resolution, and the note and leader functions in `writer/annotations.rs`. Include `annotation_writer_round_trips_note_metrics_literal_pointer_text_and_latin1` and the note/font documentation.
2. Dimension output. Add the remaining dimension, witness, property, and component functions, the remaining tests in `integration_tests/annotation_writing.rs`, the pointer coverage in `writer/tests/physical_dependence.rs`, PMI coverage, and the dimension documentation. This change depends on the first change.

Each change keeps the reader and IR wire unchanged. The final README omission table belongs with the second change.
