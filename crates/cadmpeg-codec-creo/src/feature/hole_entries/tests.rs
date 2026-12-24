// SPDX-License-Identifier: Apache-2.0
use super::{hole_entries, HoleEntry, Operand};

/// `f8 <count> f7 <class> fb e3 f7 <member class>`.
fn array(count: u8, class: u8, member: u8) -> Vec<u8> {
    vec![0xf8, count, 0xf7, class, 0xfb, 0xe3, 0xf7, member]
}

/// An instruction with its fields up to the member selectors, zero selectors
/// and attributes, and a `plin_info` array of class 12 with a closed member.
fn instruction(fields: &[u8]) -> Vec<u8> {
    let mut row = fields.to_vec();
    row.extend_from_slice(&[0x00, 0x00, 0x00, 0xe6]);
    row.extend(array(1, 12, 13));
    row.extend_from_slice(&[0x00, 0xe3, 0x18, 0x18]);
    row
}

/// Axes `x = (-1, 0, 0)`, `y = (0, 1, 0)`, `z = (0, 0, -1)` and the origin
/// `(8, -9, 0)`.
const FRAME: &[u8] = &[
    0x10, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x10, 0x2f, 0x20, 0x00, 0x48, 0x22, 0x00, 0x18,
];

/// The body of one entry with `instructions` and two transforms.
fn body(instructions: &[Vec<u8>], declared: u8) -> Vec<u8> {
    let mut bytes = FRAME.to_vec();
    bytes.extend_from_slice(&[0xf6, 0x00]);
    bytes.extend(array(declared, 2, 4));
    for (index, row) in instructions.iter().enumerate() {
        match index {
            0 => {}
            1 => bytes.extend_from_slice(&[0xf1, 0xf7, 0x02, 0xe3]),
            _ => bytes.push(0xe3),
        }
        bytes.extend_from_slice(row);
    }
    bytes.extend_from_slice(&[0xf2, 0xf7, 0x0b]);
    bytes.extend(array(2, 0x0b, 0x0c));
    bytes.extend_from_slice(&[0x0c, 0xf6, 0x00]);
    bytes.extend_from_slice(FRAME);
    bytes.extend_from_slice(&[0xf1, 0xf7, 0x0b, 0xe3, 0x1d, 0xf6, 0x23]);
    bytes.extend_from_slice(FRAME);
    bytes.extend_from_slice(&[0xf2, 0xf7, 0x10, 0xe1, 0x00]);
    bytes
}

/// A constant of kind 5536, a diameter 3 of dimension 7, a depth 38 of the
/// section dimension 2 on surface 21, and a reserved operand.
fn rows() -> Vec<Vec<u8>> {
    vec![
        instruction(&[0x95, 0xa0, 0x0d, 0xf6, 0xf6, 0xf6, 0x15]),
        instruction(&[0x93, 0xf0, 0x2f, 0x08, 0x00, 0x07, 0xf6, 0x01, 0xf6]),
        instruction(&[0x95, 0xa2, 0x2f, 0x43, 0x00, 0xf6, 0xf6, 0x02, 0x15]),
        instruction(&[0x18, 0x18, 0xf6, 0xf6, 0xf5, 0x96, 0x92, 0xf6]),
    ]
}

fn payload(declared: u8, entries: &[(u8, Vec<u8>)]) -> Vec<u8> {
    let mut bytes = b"\x01\xe0\x00feat_defs_911\0\xf2".to_vec();
    bytes.extend(array(declared, 9, 3));
    for (index, (key, body)) in entries.iter().enumerate() {
        if index > 0 {
            bytes.push(0xe3);
        }
        bytes.extend_from_slice(&[*key, 0xf6, 0x02, 0xe1, 0xe3]);
        bytes.extend_from_slice(body);
    }
    bytes.extend_from_slice(b"\xe0\x00feat_defs_916\0\xe3\x09\xf6\x02\xe1\xe3");
    bytes
}

fn two_entries() -> Vec<HoleEntry> {
    let body = body(&rows(), 4);
    hole_entries(&payload(2, &[(5, body.clone()), (6, body)]), 1000)
}

#[test]
fn a_keyed_entry_states_its_frame_instructions_and_transforms() {
    let entries = two_entries();
    let [first, second] = entries.as_slice() else {
        panic!("two entries: {entries:?}");
    };
    assert_eq!([first.feature_id, second.feature_id], [5, 6]);
    assert_eq!(first.range.end, second.range.start);
    assert!(first.range.start > 1000);
    assert_eq!(
        first.frame.axes,
        [[-1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, -1.0]]
    );
    assert_eq!(first.frame.origin, [8.0, -9.0, 0.0]);
    assert_eq!(first.instructions.len(), 4);
    assert_eq!(first.instructions[0].value, None);
    let diameter = first.instruction(5104).expect("diameter");
    assert_eq!(diameter.value, Some(3.0));
    assert_eq!(diameter.dimension, Operand::Id(7));
    assert_eq!(diameter.geometry, [Operand::Id(1), Operand::Null]);
    let depth = first.instruction(5538).expect("depth");
    assert_eq!(depth.value, Some(38.0));
    assert_eq!(depth.geometry, [Operand::Id(2), Operand::Id(21)]);
    let reserved = first.instruction(24).expect("reserved operand");
    assert_eq!(reserved.geometry[0], Operand::Reserved);
    assert_eq!(first.transforms.len(), 2);
    assert!(first.transform(29, 35).is_some());
    assert!(first.transform(29, 36).is_none());
}

#[test]
fn a_repeat_token_in_an_identifier_lane_reads_no_entry() {
    let mut rows = rows();
    rows[0] = instruction(&[0x95, 0xa0, 0x0d, 0xf6, 0xe4, 0xf6, 0x15]);
    assert_eq!(hole_entries(&payload(1, &[(5, body(&rows, 4))]), 0), []);
}

#[test]
fn an_instruction_kind_that_occurs_twice_selects_no_row() {
    let mut rows = rows();
    rows.push(rows[2].clone());
    let entries = hole_entries(&payload(1, &[(5, body(&rows, 5))]), 0);
    assert_eq!(entries.len(), 1);
    assert_eq!(entries[0].instruction(5538), None);
}

#[test]
fn a_count_that_the_rows_do_not_meet_reads_no_entry() {
    let good = body(&rows(), 4);
    for (declared, entries) in [
        (1, vec![(5, good.clone()), (6, good.clone())]),
        (3, vec![(5, good.clone()), (6, good.clone())]),
        (2, vec![(5, good.clone()), (5, good.clone())]),
        (2, vec![(5, good.clone()), (6, body(&rows(), 3))]),
        (2, vec![(5, good), (6, body(&rows(), 5))]),
    ] {
        assert_eq!(hole_entries(&payload(declared, &entries), 0), []);
    }
}

#[test]
fn a_second_array_or_another_array_state_reads_no_entry() {
    let one = payload(1, &[(5, body(&rows(), 4))]);
    assert_eq!(hole_entries(&one, 0).len(), 1);
    assert_eq!(hole_entries(&[one.clone(), one.clone()].concat(), 0), []);
    let state = one
        .iter()
        .position(|&byte| byte == 0xf2)
        .expect("array state");
    let mut other = one;
    other[state] = 0xf4;
    assert_eq!(hole_entries(&other, 0), []);
}

#[test]
fn a_truncated_array_reads_no_entry() {
    let one = payload(1, &[(5, body(&rows(), 4))]);
    let closed = one
        .windows(2)
        .rposition(|pair| pair == [0xf2, 0xf7])
        .expect("transform close")
        + 2;
    for end in 0..closed {
        assert_eq!(hole_entries(&one[..end], 0), [], "{end}");
    }
}
