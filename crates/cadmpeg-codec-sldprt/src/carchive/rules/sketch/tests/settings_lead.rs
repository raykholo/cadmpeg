// SPDX-License-Identifier: Apache-2.0
//! The word before the group counts of a sketch's settings.

use super::super::settings_lead;
use crate::carchive::reader::{Stop, WalkedSketch};
use crate::test_support::carchive::read_with_classes;
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;
use std::sync::Arc;

const CLASSES: [(u32, &str); 3] = [
    (1, "sgLineHandle"),
    (2, "sgPointHandle"),
    (3, "moSketchExtRef_w"),
];
/// The map index of the first object that a test reads.
const FIRST: u32 = 0x30;
/// The group count, the reference count and the settings' next words.
const AFTER: &str = "00*8 02 00 01 00";

/// Reads the lead after `behind` bytes of `fields`; gives the relations, their operand slots and
/// the bytes that stay unread.
fn lead(fields: &str, behind: usize, version: u32) -> Result<(Vec<Option<u16>>, usize), Stop> {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, fields);
    let known = HashMap::from(CLASSES.map(|(index, class)| (index, Arc::from(class))));
    read_with_classes(&bytes, known, FIRST, Some(version), |reader| {
        reader.p = behind;
        let mut walked = WalkedSketch::default();
        settings_lead(reader, &mut walked)?;
        let slots = walked.rows.iter().map(|row| {
            assert_eq!(row.operands.len(), 1);
            assert!(row.applied);
            row.operands[0].1
        });
        Ok((slots.collect(), bytes.len() - reader.p))
    })
}

/// A relation of type 86 on the line `slot`, up to its null pointer.
fn row(slot: u16) -> String {
    format!(
        "00*8 ff ff ff ff 00*16 u32:86 u32:2 00 00 u32:0xfffe \
         01 80 u16:{slot} ff ff ff ff 00*4 00 00"
    )
}

fn handle(tag: &str, slot: u16) -> String {
    format!("{tag} 80 u16:{slot} ff ff ff ff 00*4")
}

/// Two relations; the second names the previous line and its own by back-reference to `earlier`.
fn list(earlier: [u32; 2]) -> String {
    let [previous, own] = earlier;
    [
        "u32:1 00*4".to_owned(),
        handle("02", 4),
        "02 00".to_owned(),
        row(7),
        handle("02", 4),
        handle("01", 6),
        handle("01", 7),
        handle("01", 8),
        row(8),
        handle("02", 4),
        format!("u16:{previous} u16:{own}"),
        handle("01", 9),
        AFTER.to_owned(),
    ]
    .join(" ")
}

#[test]
fn a_list_of_neighbour_relations_stands_before_the_group_count() {
    // The shared handle, the operand, and the shared handle and the previous line of the first
    // relation come before the two handles that the second relation names again.
    let fields = list([FIRST + 4, FIRST + 5]);
    assert_eq!(lead(&fields, 0, 16_000), Ok((vec![Some(7), Some(8)], 12)));
}

#[test]
fn a_neighbour_that_is_no_handle_is_refused() {
    let stop = lead(&list([1, FIRST + 5]), 0, 16_000);
    assert!(
        matches!(&stop, Err(Stop::Bad(message)) if message.contains("neighbour relation handle")),
        "{stop:?}"
    );
}

#[test]
fn a_list_of_no_neighbour_relations_is_refused() {
    let fields = format!("u32:1 00*4 {} 00 00 {AFTER}", handle("02", 4));
    let stop = lead(&fields, 0, 16_000);
    assert!(
        matches!(&stop, Err(Stop::Bad(message)) if message.contains("neighbour relation count")),
        "{stop:?}"
    );
}

/// Before `swVersion` 10000 a relation has another head, and no such list is known.
#[test]
fn a_list_of_neighbour_relations_before_10000_is_refused() {
    let stop = lead(&list([FIRST + 4, FIRST + 5]), 0, 9_000);
    assert!(
        matches!(&stop, Err(Stop::Bad(message)) if message.contains("settings u32 0")),
        "{stop:?}"
    );
}

#[test]
fn a_sketch_without_the_list_writes_four_zero_bytes() {
    assert_eq!(lead(&format!("00*4 {AFTER}"), 0, 16_000), Ok((vec![], 12)));
    let stop = lead(&format!("u32:2 00*4 {} 02 00", handle("02", 4)), 0, 16_000);
    assert!(
        matches!(&stop, Err(Stop::Bad(message)) if message.contains("settings u32 0")),
        "{stop:?}"
    );
}

#[test]
fn a_reference_count_follows_two_zero_bytes_before_9000() {
    let groups = "u16:1 u16:8 03 80 00*20";
    let unread = Ok((vec![], 26));
    assert_eq!(lead(&format!("9a 72 00 00 {groups}"), 4, 8_000), unread);
    for (fields, version) in [
        (format!("9a 72 00 00 {groups}"), 9_000),
        (format!("9a 72 01 00 {groups}"), 8_000),
        ("9a 72 00 00 u16:1 u16:8 01 80 00*20".to_owned(), 8_000),
        ("9a 72 00 00 u16:1 u16:0 03 80 00*20".to_owned(), 8_000),
    ] {
        let stop = lead(&fields, 4, version);
        assert!(
            matches!(&stop, Err(Stop::Bad(message)) if message.contains("settings u32 0")),
            "{fields}: {stop:?}"
        );
    }
}
