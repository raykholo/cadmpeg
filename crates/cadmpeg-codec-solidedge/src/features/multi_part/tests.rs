// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{created_parts, pair, profile, read, EmbeddedKey, KEY_PROFILE};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::multi_part::{multi_part_body, part_list, EMBEDDED_FEATURE};
use crate::test_support::{cluster_and_map, part_body, type_table, Object};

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
    assert_eq!(
        stored.embedded,
        [EmbeddedKey {
            engine: 101,
            feature: EMBEDDED_FEATURE
        }]
    );
    assert!(stored.other.is_empty());
    assert_eq!(stored.pairs, [(4, 110), (2, 102)]);
    assert_eq!(stored.name.as_deref(), Some("Cut 1"));
    assert_eq!(profile(&bytes), Some(102));
}

#[test]
fn a_repeated_pair_key_names_no_object() {
    let bytes = object(multi_part_body(&[20], &[(2, 102), (2, 103)]));
    assert!(pair(&read(&bytes).unwrap(), KEY_PROFILE).is_err());
    assert_eq!(pair(&read(&bytes).unwrap(), 4), Ok(None));
    assert_eq!(profile(&bytes), None);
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

#[test]
fn the_part_list_ends_before_the_zero_bytes_of_the_embedded_feature() {
    let part = |id, form| Object {
        id,
        form,
        flags: 0,
        body: part_body("JMCutoutFunction"),
    };
    let (bytes, map) = cluster_and_map(&[part(2, 0), part(30, 0), part(31, 0), part(40, 1)]);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(&["CLSID_JMPart", "CLSID_JProfile"], &[])).unwrap();
    let ids = |bytes: &[u8]| {
        created_parts(&cluster, &types, bytes)
            .map(|parts| parts.iter().map(|part| part.id).collect::<Vec<_>>())
    };
    assert_eq!(ids(&part_list(&[30])), Some(vec![30]));
    assert_eq!(ids(&part_list(&[30, 31])), Some(vec![30, 31]));
    // No part, an object of another class, and one part named twice.
    for parts in [&[][..], &[40], &[30, 30]] {
        assert_eq!(ids(&part_list(parts)), None, "{parts:?}");
    }
    let mut nonzero = part_list(&[30]);
    *nonzero.last_mut().unwrap() = 1;
    assert_eq!(ids(&nonzero), None);
    // The count of the inner list is an identifier of the outer list.
    let mut nested = 3_u32.to_le_bytes().to_vec();
    nested.extend(&part_list(&[30, 31])[4..]);
    assert_eq!(ids(&nested), None);
}
