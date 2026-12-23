// SPDX-License-Identifier: Apache-2.0
//! Body lists of synthetic `moMoveCopyBodyData_c` and `moDeleteBodyData_c`
//! objects.

use super::{listed, Listed, PickedBody};

const BODY_TAG: u16 = 0x8457;
const COMPONENT_TAG: u16 = 0x802d;

/// A body reference of `identity`, whose identity list starts with `first`.
fn reference(identity: u32, first: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend(BODY_TAG.to_le_bytes());
    bytes.extend(COMPONENT_TAG.to_le_bytes());
    bytes.extend(2_u32.to_le_bytes());
    bytes.extend([0; 3]);
    bytes.extend(identity.to_le_bytes());
    bytes.extend(first.to_le_bytes());
    bytes.extend([0; 28]);
    bytes.extend([0xff; 16]);
    bytes
}

/// The references of faces that the features `producers` made.
fn faces(producers: &[u32]) -> Vec<u8> {
    let mut bytes = vec![0; 20];
    bytes.extend([0x9c, 0x82, 1, 0, 0, 0, 0, 0, 0, 0]);
    bytes.extend(u32::try_from(producers.len()).unwrap().to_le_bytes());
    bytes.extend([0, 2, 0, 0, 0x25, 0x58, 0x1b, 0]);
    bytes.extend(super::COMPACT_EDGE_VECTOR_MARKER);
    bytes.extend([0; 2]);
    for (local, producer) in (1_u32..).zip(producers) {
        bytes.extend([0xdc, 0x83, 0, 0, 0xf5, 0x80, 0x75, 0x04]);
        bytes.extend(producer.to_le_bytes());
        bytes.extend(0x5f8d_b1d3_u32.to_le_bytes());
        bytes.extend(local.to_le_bytes());
    }
    bytes.extend([0; 10]);
    bytes.extend(10000_u32.to_le_bytes());
    bytes
}

/// The identities `ids` after their zero bytes, and the two words that close
/// the entry.
fn identities(ids: &[u32], close: [u32; 2]) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend(u32::try_from(ids.len()).unwrap().to_le_bytes());
    bytes.extend(ids.iter().flat_map(|id| id.to_le_bytes()));
    bytes.extend(u32::MAX.to_le_bytes());
    bytes.extend(close.iter().flat_map(|word| word.to_le_bytes()));
    bytes
}

fn entry(ids: &[u32], producers: &[u32]) -> Vec<u8> {
    [
        reference(ids[0], ids[0]),
        faces(producers),
        identities(ids, [0, 0]),
    ]
    .concat()
}

/// A step whose data object counts `count` bodies and holds `entries`.
fn step(count: u16, entries: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = vec![0; 40];
    bytes.extend(count.to_le_bytes());
    bytes.extend(entries.concat());
    bytes.extend(1.0_f64.to_le_bytes());
    bytes.extend([0; 40]);
    bytes
}

fn read(bytes: &[u8]) -> Listed {
    listed(bytes, 0, bytes.len())
}

fn picked(identity: u32, maker: Option<u32>) -> PickedBody {
    PickedBody { identity, maker }
}

#[test]
fn a_step_lists_one_body_for_each_entry() {
    let one = step(1, &[entry(&[126], &[446, 446])]);
    assert_eq!(read(&one), Listed::Bodies(vec![picked(126, Some(446))]));
    let three = step(
        3,
        &[
            entry(&[116], &[291]),
            entry(&[113, 115], &[291]),
            entry(&[119], &[495, 319]),
        ],
    );
    assert_eq!(
        read(&three),
        Listed::Bodies(vec![
            picked(116, Some(291)),
            picked(113, None),
            picked(119, None)
        ])
    );
}

/// The identities after the first are earlier ones of the same body.
#[test]
fn the_identity_list_of_a_body_names_no_further_body() {
    let bytes = step(1, &[entry(&[111, 109, 108, 110, 104], &[112])]);
    assert_eq!(read(&bytes), Listed::Bodies(vec![picked(111, None)]));
}

#[test]
fn an_entry_can_close_with_two_words_that_are_not_zero() {
    let entries = [
        reference(176, 176),
        faces(&[470]),
        identities(&[176, 133], [176, 966]),
        entry(&[180], &[470]),
    ]
    .concat();
    assert_eq!(
        read(&step(2, &[entries])),
        Listed::Bodies(vec![picked(176, None), picked(180, Some(470))])
    );
}

#[test]
fn a_reference_after_the_list_adds_no_body() {
    let mut bytes = step(1, &[entry(&[176], &[470])]);
    bytes.extend(reference(176, 176));
    bytes.extend([0; 30]);
    assert_eq!(read(&bytes), Listed::Bodies(vec![picked(176, Some(470))]));
}

#[test]
fn a_count_that_differs_from_the_entries_is_unread() {
    let entries = [entry(&[116], &[291]), entry(&[113], &[291])];
    for count in [0, 1, 3] {
        assert_eq!(read(&step(count, &entries)), Listed::Unread, "{count}");
    }
}

#[test]
fn a_body_that_two_entries_name_is_unread() {
    let entries = [entry(&[116], &[291]), entry(&[116], &[291])];
    assert_eq!(read(&step(2, &entries)), Listed::Unread);
}

#[test]
fn two_counted_lists_are_unread() {
    let bytes = [
        step(1, &[entry(&[116], &[291])]),
        step(1, &[entry(&[113], &[291])]),
    ]
    .concat();
    assert_eq!(read(&bytes), Listed::Unread);
}

#[test]
fn an_entry_without_its_identity_list_is_unread() {
    let other = [
        reference(116, 116),
        faces(&[291]),
        identities(&[117], [0, 0]),
    ]
    .concat();
    assert_eq!(read(&step(1, &[other])), Listed::Unread);
    let bytes = step(1, &[entry(&[116], &[291])]);
    let cut = bytes.len() - 49;
    assert_eq!(listed(&bytes, 0, cut), Listed::Unread);
    assert_eq!(
        listed(&bytes, 0, cut + 1),
        Listed::Bodies(vec![picked(116, Some(291))])
    );
}

/// A Move/Copy Body writes references without an identity before its bodies.
#[test]
fn an_object_without_an_identified_body_lists_nothing() {
    let mut bytes = vec![0; 40];
    assert_eq!(read(&bytes), Listed::Nothing);
    bytes.extend(reference(0, 0));
    bytes.extend([0; 40]);
    assert_eq!(read(&bytes), Listed::Nothing);
    bytes.extend(step(1, &[entry(&[126], &[446])]));
    assert_eq!(read(&bytes), Listed::Bodies(vec![picked(126, Some(446))]));
}
