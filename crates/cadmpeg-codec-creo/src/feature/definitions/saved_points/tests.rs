// SPDX-License-Identifier: Apache-2.0

use super::super::{depdb_definitions, FeatureDefinition, FeatureSavedEntity};
use super::{saved_point_table, with_saved_points, SavedPointTable};
use crate::scalar::ScalarCache;

const CLASS: u32 = 0x2a;
const LABELLED: &[u8] = b"\xe0\x00entity(point)\0\xe3\xe0\x01id\0\x00\xe0\x01type\0\x01\
    \xe0\x00gen_info\0\xe2\xf7\x29\x01\x00\xe0\x01flip\0\x01\xe0\x02pnt\0\xf8\x03\
    \x48\x44\x00\x48\x34\x00\x18\xe0\x01ref_id\0\xf6\xe0\x01feat_id\0\xf6\xf1\xf7\x2a\xe3";
/// The table open and first row of a table without a label. The row holds a
/// class reference between its `gen_info` and `flip` fields.
const UNLABELLED: &[u8] =
    b"\xe3\xf7\x2a\xe3\x00\x01\xe2\x01\x00\xf7\x2e\x01\x48\x44\x00\x48\x34\x00\x18\xf6\xf6\
    \xf7\x2a\xe3";
const POINT_1: &[u8] = b"\x01\x01\xe2\x01\x00\x01\x48\x44\x00\x2f\x34\x00\x18\xf6\xf6";
const POINT_2: &[u8] = b"\x02\x01\xe2\x01\x00\x01\x2f\x44\x00\x2f\x34\x00\x18\xf6\xf6";
const LINE_3: &[u8] = b"\x03\xc0\x80\x02\xe2\x08\x18\xe5\x18\x48\x34\x00\x18";
const LINE_4: &[u8] = b"\x04\xc0\x80\x02\xe2\x08\x18\xe5\x48\x34\x00\x18\xe4";
const FRAME_CLASS: &[u8] = b"\xf7\x2d";

fn read(payload: &[u8], class: Option<u32>) -> Option<SavedPointTable> {
    saved_point_table(payload, (0, payload.len()), class, &ScalarCache::default())
}

/// The point rows after `open`, then the line rows and the frame class.
fn table(open: &[u8]) -> Vec<u8> {
    [
        open,
        POINT_1,
        b"\xe3",
        POINT_2,
        b"\xf7\x2b\xe3",
        LINE_3,
        b"\xf1\xf7\x2b\xe3",
        LINE_4,
        FRAME_CLASS,
    ]
    .concat()
}

fn points(entities: &[FeatureSavedEntity]) -> Vec<(u32, [Option<f64>; 3])> {
    entities
        .iter()
        .filter_map(|entity| match entity {
            FeatureSavedEntity::Point(point) => Some((point.entity_id, point.position)),
            _ => None,
        })
        .collect()
}

fn lines(entities: &[FeatureSavedEntity]) -> Vec<(u32, [[Option<f64>; 3]; 2])> {
    entities
        .iter()
        .filter_map(|entity| match entity {
            FeatureSavedEntity::Line(line) => Some((line.entity_id, line.endpoints)),
            _ => None,
        })
        .collect()
}

fn expected_points() -> Vec<(u32, [Option<f64>; 3])> {
    vec![
        (0, [Some(-40.0), Some(-20.0), Some(0.0)]),
        (1, [Some(-40.0), Some(20.0), Some(0.0)]),
        (2, [Some(40.0), Some(20.0), Some(0.0)]),
    ]
}

#[test]
fn a_labelled_point_opens_the_table_and_names_its_class() {
    let read = read(&table(LABELLED), None).expect("table");
    assert_eq!(read.class, CLASS);
    assert_eq!(points(&read.entities), expected_points());
    let zero = Some(0.0);
    assert_eq!(
        lines(&read.entities),
        [
            (3, [[zero; 3], [zero, Some(-20.0), zero]]),
            (4, [[zero; 3], [Some(-20.0), zero, zero]]),
        ]
    );
}

#[test]
fn a_table_without_a_label_opens_with_the_class_of_the_labelled_record() {
    let payload = table(UNLABELLED);
    let known = read(&payload, Some(CLASS)).expect("table");
    assert_eq!(points(&known.entities), expected_points());
    assert_eq!(lines(&known.entities).len(), 2);
    assert!(read(&payload, None).is_none());
    assert!(read(&payload, Some(CLASS + 1)).is_none());
}

#[test]
fn point_rows_keep_their_bytes_and_offsets() {
    let read = read(&table(LABELLED), None).expect("table");
    let [FeatureSavedEntity::Point(first), FeatureSavedEntity::Point(second), ..] =
        read.entities.as_slice()
    else {
        panic!("two points");
    };
    assert_eq!(first.offset, 0);
    assert!(first.body.ends_with(b"feat_id\0\xf6"));
    assert_eq!(second.offset, LABELLED.len());
    assert_eq!(second.body, POINT_1);
}

#[test]
fn a_point_row_of_another_layout_refuses_the_table() {
    for row in [
        // Another type.
        &b"\x01\x02\xe2\x01\x00\x01\x48\x44\x00\x2f\x34\x00\x18\xf6\xf6"[..],
        // Other `gen_info` fields.
        b"\x01\x01\xe2\x01\x01\x01\x48\x44\x00\x2f\x34\x00\x18\xf6\xf6",
        // Another flip.
        b"\x01\x01\xe2\x01\x00\x00\x48\x44\x00\x2f\x34\x00\x18\xf6\xf6",
        // A reference that is not null.
        b"\x01\x01\xe2\x01\x00\x01\x48\x44\x00\x2f\x34\x00\x18\x05\xf6",
        // Two coordinates.
        b"\x01\x01\xe2\x01\x00\x01\x48\x44\x00\x2f\x34\x00\xf6\xf6",
    ] {
        let payload = [LABELLED, row, FRAME_CLASS].concat();
        assert!(read(&payload, None).is_none(), "{row:02x?}");
    }
}

#[test]
fn a_table_that_no_class_reference_follows_is_refused() {
    let closed = [LABELLED, POINT_1, FRAME_CLASS].concat();
    assert_eq!(points(&read(&closed, None).expect("table").entities).len(), 2);
    for after in [&b""[..], b"\xe1", b"\xe3\xe1"] {
        let payload = [LABELLED, POINT_1, after].concat();
        assert!(read(&payload, None).is_none(), "{after:02x?}");
    }
}

#[test]
fn two_tables_in_one_section_are_refused() {
    assert!(read(&[table(LABELLED), table(LABELLED)].concat(), None).is_none());
    let unlabelled = [table(UNLABELLED), table(UNLABELLED)].concat();
    assert!(read(&unlabelled, Some(CLASS)).is_none());
}

#[test]
fn line_rows_of_another_layout_leave_the_points() {
    for (row, close) in [
        // No type.
        (&b"\x03\xe2\x08\x18\xe5\x18\x48\x34\x00\x18"[..], &b"\xf1\xf7\x2b\xe3"[..]),
        // The close names another class.
        (LINE_3, b"\xf1\xf7\x2c\xe3"),
        (LINE_3, b"\xe3"),
    ] {
        let payload = [
            LABELLED,
            POINT_1,
            b"\xf7\x2b\xe3",
            row,
            close,
            LINE_4,
            FRAME_CLASS,
        ]
        .concat();
        let read = read(&payload, None).expect("points");
        assert_eq!(points(&read.entities).len(), 2);
        assert!(lines(&read.entities).is_empty(), "{row:02x?} {close:02x?}");
    }
}

#[test]
fn a_section_without_a_table_keeps_its_saved_entities() {
    assert!(with_saved_points(None, None).is_none());
    let joined = with_saved_points(None, read(&table(LABELLED), None)).expect("section");
    assert_eq!(joined.offset, 0);
    assert_eq!(joined.entities.len(), 5);
}

#[test]
fn a_section_takes_the_point_class_of_an_earlier_section() {
    let payload = [
        b"feat_defs_911\0".as_slice(),
        b"\xe3S2D0001\0",
        &table(LABELLED),
        b"\xe1\xe3S2D0002\0",
        &table(UNLABELLED),
    ]
    .concat();
    let definitions = depdb_definitions(&payload).expect("definitions");
    let read = definitions
        .iter()
        .filter_map(|definition: &FeatureDefinition| definition.saved_section.as_ref())
        .map(|section| points(&section.entities))
        .collect::<Vec<_>>();
    assert_eq!(read, [expected_points(), expected_points()]);
    assert!(definitions
        .iter()
        .all(|definition| definition.order_table.is_none()));
}
