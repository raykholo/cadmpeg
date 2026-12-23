// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::collections::{BTreeMap, BTreeSet};

use super::{attribute, names, Attribute};
use crate::psm::{Cluster, SpaceMap};
use crate::test_support::{cluster_and_map, item_attribute, Object};

/// The names of `groups` that the attribute objects with these bodies state.
fn read(bodies: &[Vec<u8>], groups: &[u32]) -> BTreeMap<u32, (String, bool)> {
    let objects: Vec<Object> = (0x4000..)
        .zip(bodies)
        .map(|(id, body)| Object {
            id,
            form: 0,
            flags: 0,
            body: body.clone(),
        })
        .collect();
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    names(
        cluster.objects(),
        &groups.iter().copied().collect::<BTreeSet<_>>(),
    )
}

/// The bytes of an attribute object, with its frame.
fn framed(body: &[u8]) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend_from_slice(body);
    bytes
}

#[test]
fn an_attribute_states_its_owner_and_a_name_or_a_number() {
    // Name at 12, 7 bytes with the zero byte: number at 19, end at 23.
    let named = item_attribute(60, Some("Row_12"), 12);
    assert_eq!(named[10..20], [12, 0, 0, 0, 0, 0, 19, 0, 23, 0]);
    assert_eq!(
        attribute(&framed(&named)),
        Some((60, Attribute::Named("Row_12".into())))
    );
    let numbered = item_attribute(61, None, 4);
    assert_eq!(numbered[10..20], [0, 0, 0, 0, 0, 0, 12, 0, 16, 0]);
    assert_eq!(
        attribute(&framed(&numbered)),
        Some((61, Attribute::Numbered(4)))
    );
}

#[test]
fn an_attribute_with_another_form_states_nothing() {
    let named = framed(&item_attribute(60, Some("Row_12"), 12));
    // Each edit is an object offset and its new byte: the size, the name
    // offset, the zeros, the number offset, the end, the zero after it, the
    // first name byte and the zero byte of the name.
    for (at, value) in [
        (14, 1),
        (18, 13),
        (20, 1),
        (24, 18),
        (26, 24),
        (28, 1),
        (30, 7),
        (36, b'x'),
    ] {
        let mut edited = named.clone();
        edited[at] = value;
        assert_eq!(attribute(&edited), None, "{at}");
    }
    for length in [0, 11, 17, 29, named.len() - 1] {
        assert_eq!(attribute(&named[..length]), None, "{length}");
    }
}

#[test]
fn each_group_takes_the_name_of_its_own_attribute() {
    let found = read(
        &[
            item_attribute(60, Some("UserDefinedPattern_1"), 1),
            item_attribute(61, None, 2),
            item_attribute(7, Some("Other_1"), 1),
            item_attribute(9, None, 1),
        ],
        &[60, 61, 62],
    );
    assert_eq!(
        found,
        BTreeMap::from([
            (60, ("UserDefinedPattern_1".to_owned(), false)),
            (61, ("UserDefinedPattern_2".to_owned(), true)),
        ])
    );
}

#[test]
fn a_group_with_a_shared_name_or_two_attributes_has_no_name() {
    let shared = [
        item_attribute(60, Some("UserDefinedPattern_1"), 1),
        item_attribute(61, None, 1),
    ];
    assert!(read(&shared, &[60, 61]).is_empty());
    let of_another_object = [
        item_attribute(60, Some("Row_1"), 1),
        item_attribute(7, Some("Row_1"), 1),
    ];
    assert!(read(&of_another_object, &[60]).is_empty());
    let twice = [
        item_attribute(60, Some("Row_1"), 1),
        item_attribute(60, None, 2),
    ];
    assert!(read(&twice, &[60]).is_empty());
}
