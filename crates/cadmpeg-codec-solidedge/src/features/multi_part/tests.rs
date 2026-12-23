// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::read;
use crate::test_support::multi_part::{multi_part_body, EMBEDDED_FEATURE};

/// The object of `body` with its frame.
fn object(body: Vec<u8>) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend(body);
    bytes
}

#[test]
fn the_items_name_the_occurrences_and_the_embedded_feature() {
    let bytes = object(multi_part_body(&[20, 21], &[(4, 110), (2, 102)]));
    let stored = read(&bytes).unwrap();
    assert_eq!(stored.occurrences, [20, 21]);
    assert_eq!(stored.embedded, [EMBEDDED_FEATURE]);
    assert!(stored.other.is_empty());
    assert_eq!(stored.pairs, [(4, 110), (2, 102)]);
    assert_eq!(stored.name.as_deref(), Some("Cut 1"));
}

#[test]
fn an_item_whose_key_names_another_object_is_of_another_form() {
    let mut bytes = object(multi_part_body(&[20], &[]));
    // The occurrence identifier ends before the pair count, the counted name
    // and 12 bytes.
    let at = bytes.len() - (12 + 10 + 4 + 4 + 4);
    assert_eq!(bytes[at], 20);
    bytes[at] = 21;
    let stored = read(&bytes).unwrap();
    assert!(stored.occurrences.is_empty());
    assert_eq!(stored.other, [20]);
}

#[test]
fn an_object_that_ends_in_its_items_or_pairs_does_not_read() {
    let bytes = object(multi_part_body(&[20, 21], &[(4, 110), (2, 102)]));
    let name = 4 + 10 + 12;
    for end in 0..bytes.len() - name {
        assert_eq!(read(&bytes[..end]), None, "{end}");
    }
    assert_eq!(read(&bytes[..bytes.len() - name]).unwrap().name, None);
}
