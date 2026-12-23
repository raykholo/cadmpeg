// SPDX-License-Identifier: Apache-2.0

use super::{face_items, propagation_word, WORD_LEAD, WORD_TRAIL};
use crate::records::FeatureInputLane;
use crate::test_support::hops::Class::Tag;
use crate::test_support::hops::{EdgeLane, ItemFace, ITEM_PAIR};

fn word(value: u32) -> Vec<u8> {
    [&WORD_LEAD[..], &value.to_le_bytes(), &WORD_TRAIL].concat()
}

#[test]
fn one_word_states_propagation() {
    let bytes = |value| [vec![0x55; 8], word(value), vec![0x55; 8]].concat();
    assert_eq!(propagation_word(&bytes(0)), Some(false));
    assert_eq!(propagation_word(&bytes(1)), Some(true));
}

#[test]
fn another_value_two_words_and_no_word_state_nothing() {
    assert_eq!(propagation_word(&word(2)), None);
    assert_eq!(propagation_word(&[word(0), word(0)].concat()), None);
    assert_eq!(propagation_word(&[word(0), word(1)].concat()), None);
    assert_eq!(propagation_word(&[0x55; 64]), None);
    let cut = word(0);
    assert_eq!(propagation_word(&cut[..cut.len() - 1]), None);
}

/// A new reference of one face.
const NEW: ItemFace<'static> = ItemFace::New((Tag(0x0238), [9, 100], &[1]));

/// A lane whose face fillet counts `count` item pairs and holds the items
/// `items`, and the offset of the marker of each face reference it writes.
fn paired_faces(count: u16, version: u32, items: &[ItemFace<'_>]) -> (FeatureInputLane, Vec<u64>) {
    let mut lane = EdgeLane::new();
    lane.append_bytes(&[0; 4]);
    let markers = lane.item_pairs(count, version, items);
    lane.append_bytes(&[0x55; 8]);
    (lane.lane(), markers)
}

#[test]
fn the_items_of_each_pair_are_the_two_sides_of_a_face_fillet() {
    let (lane, at) = paired_faces(1, 10_000, &[NEW; 2]);
    assert_eq!(face_items(&lane), Some([vec![at[0]], vec![at[1]]]));
    let (lane, at) = paired_faces(2, 10_000, &[NEW; 4]);
    assert_eq!(
        face_items(&lane),
        Some([vec![at[0], at[2]], vec![at[1], at[3]]])
    );
}

#[test]
fn an_item_can_refer_to_the_face_of_the_first_item() {
    let first = ItemFace::Held(ITEM_PAIR + 4);
    let items = [NEW, NEW, first, NEW, first, NEW];
    let (lane, at) = paired_faces(3, 10_000, &items);
    assert_eq!(
        face_items(&lane),
        Some([vec![at[0]], vec![at[1], at[2], at[3]]])
    );
    // An index of any other object names no face that the reader knows.
    let items = [NEW, NEW, ItemFace::Held(ITEM_PAIR + 5), NEW];
    assert_eq!(face_items(&paired_faces(2, 10_000, &items).0), None);
}

#[test]
fn bytes_that_do_not_hold_the_counted_pairs_give_no_sides() {
    // More pairs than the object writes, no pair, and no version number.
    assert_eq!(face_items(&paired_faces(2, 10_000, &[NEW; 2]).0), None);
    assert_eq!(face_items(&paired_faces(0, 10_000, &[NEW; 2]).0), None);
    assert_eq!(face_items(&paired_faces(1, 0, &[NEW; 2]).0), None);
    // A lane that declares no pair, and one that declares two.
    assert_eq!(face_items(&EdgeLane::new().lane()), None);
    let (mut lane, _) = paired_faces(1, 10_000, &[NEW; 2]);
    lane.classes.push(lane.classes[0].clone());
    assert_eq!(face_items(&lane), None);
}
