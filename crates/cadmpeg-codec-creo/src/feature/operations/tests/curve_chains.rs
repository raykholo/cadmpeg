// SPDX-License-Identifier: Apache-2.0

use super::super::{curve_chain_references, reference_names};

const LIST: &[u8] = b"\xe3\x07\xf6\xf8\x02\xf7\x20\xfb\xe3\xf7\x21\
    \x05\x03\x05Path\0\x05\x05\x00\xf8\x02\x0b\x0c\xe3\
    \x06\x05\x06Plane\0\x06\x06\x40\x06\xe3";

#[test]
fn a_chain_entry_states_its_list_owner_and_curves() {
    let chains = curve_chain_references(LIST);
    let [chain] = chains.as_slice() else {
        panic!("one chain: {chains:?}");
    };
    assert_eq!(chain.referencing_feature_id, 7);
    assert_eq!(chain.feature_id, 5);
    assert_eq!(chain.reference_type, 3);
    assert_eq!(chain.name_bytes, b"Path");
    assert_eq!(chain.member_ids, [11, 12]);
}

#[test]
fn a_truncated_or_unheaded_chain_is_not_read() {
    for data in [&LIST[..24], &LIST[3..]] {
        assert_eq!(curve_chain_references(data), []);
    }
}

#[test]
fn a_reference_name_keeps_the_offset_of_its_header() {
    let names = reference_names(b"\x00\xf7\x71\x01\x05\x02Name\0\x01\x01");
    let [name] = names.as_slice() else {
        panic!("one name: {names:?}");
    };
    assert_eq!(name.offset, 1);
    assert_eq!(name.feature_id, 2);
    assert_eq!(name.reference_type, 5);
    assert_eq!(name.name_bytes, b"Name");
}
