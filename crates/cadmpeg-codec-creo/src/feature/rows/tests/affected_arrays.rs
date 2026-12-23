// SPDX-License-Identifier: Apache-2.0
use super::super::{replay_affected_ids, FeatureReplayAffectedIds, FeatureRow};
use super::ReplayExtentSource::{Explicit, Inherited};
use crate::feature::schema::SchemaClass;

const ROUND: SchemaClass = SchemaClass::Round;
const CHAMFER: SchemaClass = SchemaClass::Chamfer;
const HOLE: SchemaClass = SchemaClass::Hole;

/// The `attributes` words of two rows that differ in bit 6.
const WORD: &[u8] = &[0xc8, 0x80, 0x01];
const WORD_WITH_BIT_6: &[u8] = &[0xc8, 0x80, 0x41];

/// The labelled member that opens the first affected record of a stream.
const LABELLED_BODIES: &[u8] = b"\xe0\x01sld_bodies_affected\0\xf8\x01";

/// A row of feature `id`, whose affected record has the class `class` and the
/// members `lists` before the affected bodies.
fn row(id: u8, schema: SchemaClass, class: &[u8], word: &[u8], lists: &[u8]) -> FeatureRow {
    let mut body = vec![0x00, 0xf1, 0xf7];
    for part in [class, word, &[0xe3], lists, &[0xf5, 0x96, 0x92, 0x00, 0xe1]] {
        body.extend_from_slice(part);
    }
    FeatureRow {
        feature_id: u32::from(id),
        root_schema_class: Some(schema),
        stream_offset: 100,
        body: body.try_into().expect("row body"),
        body_offset: 200 * usize::from(id) + 1,
        offset: 200 * usize::from(id),
    }
}

/// The row that states the class `class` of the stream.
fn labelled(class: &[u8]) -> FeatureRow {
    row(1, SchemaClass::Cut, class, WORD, LABELLED_BODIES)
}

fn read(rows: &[FeatureRow]) -> Vec<FeatureReplayAffectedIds> {
    replay_affected_ids(rows, &[]).expect("affected lists are admitted")
}

fn lists(rows: &[FeatureRow]) -> Vec<(u32, Vec<u32>, Vec<u32>)> {
    read(rows)
        .into_iter()
        .map(|record| (record.feature_id, record.geometry_ids, record.edge_ids))
        .collect()
}

const TWO_AND_THREE: &[u8] = &[0xf8, 2, 10, 11, 0xf8, 3, 20, 21, 22];

#[test]
fn the_labelled_row_states_the_class_of_the_later_rows() {
    for class in [&[0x3f][..], &[0x42], &[0x44], &[0x81, 0x02]] {
        let blend = row(2, ROUND, class, WORD, TWO_AND_THREE);
        let expected = vec![(2, vec![10, 11], vec![20, 21, 22])];
        assert_eq!(lists(&[labelled(class), blend.clone()]), expected);
        // The row of a feature outside the model can hold the labels.
        let read = replay_affected_ids(&[blend], &[labelled(class)]).expect("affected lists");
        assert_eq!(read.len(), 1);
        assert_eq!(read[0].offset, 402);
    }
}

#[test]
fn a_class_that_no_labelled_row_states_leaves_the_row_unread() {
    for class in [0x3f, 0x42] {
        let blend = row(2, ROUND, &[class], WORD, TWO_AND_THREE);
        assert!(read(std::slice::from_ref(&blend)).is_empty());
        assert!(read(&[labelled(&[0x40]), blend.clone()]).is_empty());
        let mut other_stream = labelled(&[class]);
        other_stream.stream_offset = 900;
        assert!(read(&[other_stream, blend]).is_empty());
    }
}

#[test]
fn labelled_rows_that_state_two_classes_leave_the_stream_unread() {
    let blend = row(3, ROUND, &[0x3f], WORD, TWO_AND_THREE);
    let mut second = labelled(&[0x40]);
    second.offset += 200;
    assert!(read(&[labelled(&[0x3f]), second, blend]).is_empty());
}

#[test]
fn the_attributes_word_does_not_change_the_lists() {
    for word in [
        WORD,
        WORD_WITH_BIT_6,
        &[0xd8, 0x80, 0x01],
        &[0xc8, 0xa0, 0x41],
        &[0xea, 0x88, 0x80, 0x41],
    ] {
        assert_eq!(
            lists(&[
                labelled(&[0x3f]),
                row(2, ROUND, &[0x3f], word, TWO_AND_THREE)
            ]),
            [(2, vec![10, 11], vec![20, 21, 22])]
        );
    }
}

#[test]
fn a_chamfer_inherits_the_counts_of_the_round_before_it() {
    let rows = [
        labelled(&[0x3f]),
        row(2, ROUND, &[0x3f], WORD_WITH_BIT_6, TWO_AND_THREE),
        row(
            3,
            CHAMFER,
            &[0x3f],
            WORD_WITH_BIT_6,
            &[12, 13, 23, 24, 0x81, 0x02],
        ),
    ];
    let read = read(&rows);
    assert_eq!(read.len(), 2);
    assert_eq!(
        [read[0].geometry_extent, read[0].edge_extent],
        [Explicit; 2]
    );
    assert_eq!(read[1].geometry_ids, [12, 13]);
    assert_eq!(read[1].edge_ids, [23, 24, 258]);
    assert_eq!(
        [read[1].geometry_extent, read[1].edge_extent],
        [Inherited; 2]
    );
}

#[test]
fn a_hole_row_states_the_face_count_that_the_next_round_inherits() {
    let rows = [
        labelled(&[0x3f]),
        row(2, ROUND, &[0x3f], WORD, TWO_AND_THREE),
        row(
            3,
            HOLE,
            &[0x3f],
            WORD,
            &[0xf7, 0x80, 0xa1, 0xf8, 1, 30, 0xf7, 0x80, 0x8d],
        ),
        row(4, ROUND, &[0x3f], WORD, &[12, 23, 24, 25]),
    ];
    assert_eq!(
        lists(&rows),
        [
            (2, vec![10, 11], vec![20, 21, 22]),
            (4, vec![12], vec![23, 24, 25]),
        ]
    );
}

#[test]
fn an_omitted_count_with_no_list_before_it_leaves_the_row_unread() {
    let omitted = row(2, ROUND, &[0x3f], WORD, &[10, 11, 0xf8, 1, 20]);
    assert!(read(&[labelled(&[0x3f]), omitted]).is_empty());
}

#[test]
fn an_inherited_count_that_does_not_reach_the_affected_bodies_is_refused() {
    for lists in [&[12, 13, 23, 24][..], &[12, 13, 23, 24, 25, 26]] {
        let rows = [
            labelled(&[0x3f]),
            row(2, ROUND, &[0x3f], WORD, TWO_AND_THREE),
            row(3, ROUND, &[0x3f], WORD, lists),
        ];
        let read = read(&rows);
        assert_eq!(read.len(), 1, "{lists:?}");
        assert_eq!(read[0].feature_id, 2);
    }
}

#[test]
fn a_truncated_list_is_unread_and_its_counts_are_not_inherited() {
    for truncated in [
        &[0xf8, 2, 10, 11, 0xf8, 3, 20, 21][..],
        &[0xf8, 9, 10, 11],
        &[0xf8, 2, 10, 11, 0xf8],
    ] {
        let rows = [
            labelled(&[0x3f]),
            row(2, ROUND, &[0x3f], WORD, TWO_AND_THREE),
            row(3, ROUND, &[0x3f], WORD, truncated),
            row(4, ROUND, &[0x3f], WORD, &[12, 13, 23, 24, 25]),
        ];
        let read = read(&rows);
        assert_eq!(read.len(), 1, "{truncated:?}");
        assert_eq!(read[0].feature_id, 2);
    }
    // The stream can end in the last list.
    let full = row(2, ROUND, &[0x3f], WORD, TWO_AND_THREE);
    for end in 2..full.body.len() - 2 {
        let mut cut = full.clone();
        cut.body = full.body[..end].to_vec().try_into().expect("row body");
        assert!(read(&[labelled(&[0x3f]), cut]).is_empty(), "{end}");
    }
}

#[test]
fn a_row_with_two_affected_records_is_unread() {
    let mut twice = row(2, ROUND, &[0x3f], WORD, TWO_AND_THREE);
    let body = [&*twice.body, &*twice.body].concat();
    twice.body = body.try_into().expect("row body");
    assert!(read(&[labelled(&[0x3f]), twice]).is_empty());
}
