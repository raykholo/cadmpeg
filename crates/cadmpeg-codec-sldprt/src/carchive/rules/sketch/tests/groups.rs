// SPDX-License-Identifier: Apache-2.0
//! The entries of a relation group and the relations that bind its members.

use crate::carchive::reader::{Ptr, Reader, Stop, V};
use crate::carchive::reader::{WalkedEntry, WalkedForm, WalkedOffset, WalkedRow};
use crate::carchive::rules::sketch::{
    bound_member, core, direction_after_two_words, linpatt, next_dimension_group_at,
    offset_dimension, polygon, slot, splinetangency, Rel,
};
use crate::test_support::carchive::read_with_classes;
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;
use std::sync::Arc;

const LINE: u16 = 0x8001;
const POINT: u16 = 0x8002;
const PLACEHOLDER: u16 = 0x777f;
const VERSION: u32 = 12_000;

fn read<T>(bytes: &[u8], read: impl FnOnce(&mut Reader<'_>) -> T) -> T {
    let known = [(1, "sgLineHandle"), (2, "sgPointHandle")];
    let known = known.map(|(index, class)| (index, class.into()));
    read_with_classes(bytes, known.into(), 3, Some(VERSION), read)
}

/// A handle of class `tag`; the placeholder ends with a u32 `0`.
fn handle(tag: u16, slot: Option<u16>) -> Vec<u8> {
    let mut bytes = tag.to_le_bytes().to_vec();
    bytes.extend_from_slice(&slot.unwrap_or(PLACEHOLDER).to_le_bytes());
    let minus = if slot.is_some() { -1_i32 } else { -2 };
    bytes.extend_from_slice(&minus.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    if slot.is_none() {
        bytes.extend_from_slice(&[0; 4]);
    }
    bytes
}

fn words(words: &[u16]) -> Vec<u8> {
    words.iter().flat_map(|word| word.to_le_bytes()).collect()
}

#[test]
fn a_polygon_entry_names_its_ordinal_and_its_center() {
    let mut bytes = words(&[5, 0, 6, 0, 0, 0, 0, 2, 0, 6, 6]);
    bytes.extend_from_slice(&[0; 24]);
    bytes.extend(handle(LINE, None));
    bytes.extend(handle(LINE, None));
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend(handle(LINE, Some(4)));
    bytes.extend_from_slice(&[1, 0, 1, 0]);
    bytes.extend(handle(POINT, Some(3)));
    bytes.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 0]);
    let entry_read = read(&bytes, |reader| polygon(reader, 6));
    let form = WalkedForm::Polygon {
        ordinal: 2,
        sides: 6,
        circle: Some(4),
        center: Some(3),
        at: [0.0; 2],
    };
    let entry = WalkedEntry {
        id: Some(5),
        count: None,
        form,
    };
    assert_eq!(entry_read.ok(), Some((6, Rel::Group(entry))));
}

#[test]
fn a_linear_entry_names_the_entries_and_the_counts_of_its_directions() {
    let mut bytes = words(&[12, 0, 14, 0, 0, 0, 0, 2, 7, 2, 7, 0, 1]);
    for value in [0.6_f64, 0.8, 0.0] {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes.extend(handle(LINE, Some(9)));
    bytes.extend(handle(LINE, None));
    bytes.extend_from_slice(&[1, 0]);
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&0.25_f64.to_le_bytes());
    bytes.extend_from_slice(&[1, 0]);
    let entry_read = read(&bytes, |reader| linpatt(reader, 5));
    let form = WalkedForm::Linear {
        ordinals: [0, 1],
        instances: [2, 7],
        direction: [0.6, 0.8],
        line: Some(9),
        pitch: 0.25,
    };
    let entry = WalkedEntry {
        id: Some(12),
        count: None,
        form,
    };
    assert_eq!(entry_read.ok(), Some((5, Rel::Group(entry))));
}

#[test]
fn a_relation_names_its_type_its_operands_and_its_last_word() {
    let mut bytes = vec![0; 8];
    bytes.extend_from_slice(&[0xff; 4]);
    bytes.extend_from_slice(&[0; 16]);
    let at = bytes.len();
    bytes.extend(words(&[47, 0, 2, 0, 0, 3, 0]));
    let cells = bytes.len();
    bytes.extend(handle(LINE, Some(1)));
    bytes.extend(handle(LINE, Some(8)));
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(&[0xff; 8]);
    bytes.extend_from_slice(&[0; 24]);
    let row = read(&bytes, |reader| core(reader, 2));
    let operand = |slot| ("sgLineHandle".to_owned(), Some(slot));
    assert_eq!(
        row.ok(),
        Some(WalkedRow {
            at,
            cells,
            place: None,
            applied: true,
            index: 3,
            operands: vec![operand(1), operand(8)],
        })
    );
    // The word after the operand count is the flag of the row.
    let mut flagged = bytes.clone();
    flagged[at + 6] = 1;
    let row = read(&flagged, |reader| core(reader, 2));
    assert_eq!(row.ok().map(|row| row.applied), Some(false));
}

#[test]
fn an_offset_dimension_names_what_it_sizes() {
    let object = |class: &str, value: V| Ptr::Obj {
        class: class.into(),
        value,
    };
    let parameter = V::map([
        ("name", V::Str("D4".to_owned())),
        ("ops", V::List(vec![V::Int(7), V::Int(1)])),
        ("role", V::Int(2)),
    ]);
    let dimension = |class: &str| {
        let parameter = object("moLengthParameter_c", parameter.clone());
        offset_dimension(&object(class, V::from(parameter)))
    };
    let offset = |sketch| {
        Some(WalkedOffset {
            name: "D4".to_owned(),
            sketch,
            applied: true,
            operand: Some(7),
        })
    };
    assert_eq!(dimension("sgOffsetDim"), offset(false));
    assert_eq!(dimension("sgSkOffsetDim"), offset(true));
    assert_eq!(dimension("sgPntPntDist"), None);
}

#[test]
fn a_slot_keeps_where_its_record_head_stands() {
    let mut bytes = words(&[1, 0, 2, 0]);
    bytes.extend_from_slice(&[0; 72]);
    for index in 0..6 {
        bytes.extend(handle(if index < 4 { LINE } else { POINT }, Some(index)));
    }
    let slots = read(&bytes, |reader| slot(reader).map(|_| reader.slots.clone()));
    assert_eq!(slots.ok(), Some(vec![8]));
}

/// A relation before `swVersion` 7000 on two lines, then the words of its group member record.
fn member(record: &str) -> Vec<u8> {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*8 ff*4 00*14 u32:57 u32:2 u32:0 u32:0xfffe \
         01 80 u16:3 ff*4 01 80 u16:4 ff*4 00*8 ff*8 00*24",
    );
    push_fields(&mut bytes, record);
    bytes
}

#[test]
fn a_group_member_record_before_5000_ends_before_the_steps_in_each_direction() {
    let entry = |form| WalkedEntry {
        id: None,
        count: None,
        form,
    };
    let circular = entry(WalkedForm::Circular {
        ordinal: 0,
        instances: 6,
        center: None,
        at: [0.0; 2],
    });
    let linear = entry(WalkedForm::Linear {
        ordinals: [0, 1],
        instances: [6, 6],
        direction: [1.0, 0.0],
        line: None,
        pitch: 1.0,
    });
    let bound = |record: &str, version, entry: &WalkedEntry| {
        let mut bytes = member(record);
        let end = bytes.len();
        bytes.extend([0; 16]);
        let known = HashMap::from([(1, Arc::from("sgLineHandle"))]);
        read_with_classes(&bytes, known, 3, Some(version), |reader| {
            let member = bound_member(reader, 6, std::slice::from_ref(entry))?;
            Ok::<_, Stop>((member.entry, member.steps, end == reader.p))
        })
    };
    let short = "u16:1 u16:5 u16:4 u16:3 u16:2 u16:1";
    let long = "u16:1 u16:5 u16:4 u16:3 u16:2 u16:1 u16:2 u16:0 u16:4 u16:0";
    assert_eq!(bound(short, 4_700, &circular), Ok((1, [2, 0], true)));
    assert_eq!(bound(long, 5_000, &linear), Ok((1, [2, 4], true)));
    let refused = bound(short, 4_700, &linear);
    assert!(
        matches!(&refused, Err(Stop::Bad(message)) if message.contains("linear pattern member")),
        "{refused:?}"
    );
}

/// The two words before the helper data of a spline's relation are not small counts only.
#[test]
fn the_helper_data_of_a_relation_can_start_with_the_words_32_and_16() {
    let known = || {
        HashMap::from([
            (1, Arc::from("sgLineHandle")),
            (2, Arc::from("suObArray")),
            (3, Arc::from("sgDimEntityHelpData_c")),
        ])
    };
    let relation = |first: u16| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "00*8 ff*4 00*16 u32:8 u32:2 00 00 u32:0xfffe \
             01 80 u16:14 ff*4 00*4 01 80 u16:23 ff*4 00*4",
        );
        let operands_end = bytes.len();
        push_fields(
            &mut bytes,
            &format!("u16:{first} u16:16 02 80 02 00 00 00 03 80"),
        );
        push_fields(&mut bytes, "f64:0 00*4 00*4 01 00 00 00 ff*8 00*24");
        (bytes, operands_end)
    };
    for (first, helped) in [(2, true), (32, true), (33, false)] {
        let (bytes, operands_end) = relation(first);
        read_with_classes(&bytes, known(), 4, Some(VERSION), |reader| {
            let row = core(reader, 3).expect("the relation");
            assert_eq!(row.operands.len(), 2);
            let end = if helped { bytes.len() } else { operands_end };
            assert_eq!(reader.p, end, "{first}");
        });
    }
}

/// The low bytes of the f64 `0.125` are zero, so its value alone does not tell u32 `0` from u32 `0`
/// twice.
#[test]
fn the_values_of_a_pattern_direction_end_at_the_count_dimension() {
    let doubled = |lead: usize, first: f64, after: &str| {
        let mut bytes = vec![0; lead];
        for value in [first, 0.0, -0.1, 0.0, 1e-16, -1.0, 0.0] {
            bytes.extend(value.to_le_bytes());
        }
        push_fields(&mut bytes, after);
        let known = HashMap::from([(1, Arc::from("sgLinearPattCntDim"))]);
        read_with_classes(&bytes, known, 3, Some(VERSION), |reader| {
            direction_after_two_words(reader)
        })
    };
    let dimension = "00*3 01 80 00*4";
    assert!(!doubled(4, 0.125, dimension));
    assert!(doubled(8, 0.125, dimension));
    assert!(!doubled(4, 0.1, dimension));
    assert!(doubled(8, 0.1, dimension));
    // Without a count dimension behind either reading, the zero bytes alone decide.
    assert!(doubled(4, 0.125, "00*3 02 00 00*4"));
}

/// A placeholder handle of a linear pattern ends with i32 `-1` in a file below `swVersion` 7000,
/// and no u32 `0` follows it.
#[test]
fn an_early_linear_entry_reads_its_placeholder_handles() {
    let mut bytes = words(&[12, 0, 14, 0, 0, 0, 0, 2, 7, 0, 0, 0, 1]);
    for value in [0.6_f64, 0.8, 0.0] {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    push_fields(
        &mut bytes,
        "01 80 7f 77 i32:-2 i32:-1 01 80 7f 77 i32:-2 i32:-1 00*2 00*8 00*2 f64:0.25 u16:1",
    );
    let known = HashMap::from([(1, "sgLineHandle".into()), (2, "sgPointHandle".into())]);
    let left = |version| {
        read_with_classes(&bytes, known.clone(), 3, Some(version), |reader| {
            linpatt(reader, 5).map(|_| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(6000), Ok(0));
    assert!(left(VERSION).is_err());
}

/// A tangency control of a file below `swVersion` 7000 writes no u32 behind each i32 `-1`.
#[test]
fn an_early_tangency_control_writes_no_words_behind_its_references() {
    let left = |version: u32, gap: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("05 00 00*2 ff*4 {gap} 03 00 ff*4 {gap} f64:1 f64:2 f64:3 f64:4 f64:5 f64:6"),
        );
        read_with_classes(&bytes, HashMap::new(), 9, Some(version), |reader| {
            splinetangency(reader).map(|_| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(6000, ""), Ok(0));
    assert_eq!(left(VERSION, "00*4"), Ok(0));
    assert!(left(VERSION, "").is_err());
}

/// The count of the next dimension group and its first dimension end the last dimension of a group.
#[test]
fn a_dimension_group_starts_with_its_count_and_a_dimension() {
    let starts = |fields: &str| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, fields);
        bytes.extend_from_slice(&[0; 32]);
        let known = HashMap::from([(1, "sgPntPntDist".into()), (2, "sgPointHandle".into())]);
        read_with_classes(&bytes, known, 9, Some(5000), |reader| {
            next_dimension_group_at(reader, 0)
        })
    };
    assert_eq!(starts("u16:15 01 80"), Ok(true));
    assert_eq!(starts("u16:0 u16:15 01 80"), Ok(true));
    assert_eq!(starts("u16:15 02 80"), Ok(false));
    assert_eq!(starts("u16:5000 01 80"), Ok(false));
}

/// Before `swVersion` 7000 the two handles of a pattern's member relation are four bytes shorter.
#[test]
fn a_pattern_ends_before_its_member_relations_of_either_length() {
    let follow = |version: u32, word: &str| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, "u16:2");
        for slot in [4, 5] {
            push_fields(
                &mut bytes,
                &format!(
                    "00*8 ff*4 00*14 u32:57 u16:2 00*6 fe ff 00 00 01 80 u16:{slot} ff*4 {word} \
                     01 80 u16:8 ff*4 {word} 00*6 u16:0 ff*8 00*24 u16:35 u16:1 00*16"
                ),
            );
        }
        let classes = std::collections::HashMap::from([(1, "sgLineHandle".into())]);
        crate::test_support::carchive::read_with_classes(
            &bytes,
            classes,
            9,
            Some(version),
            |reader| super::super::pattern_relations_follow(reader),
        )
    };
    assert!(follow(6000, ""));
    assert!(follow(8000, "00*4"));
    assert!(!follow(6000, "00*4"));
    assert!(!follow(8000, ""));
}
