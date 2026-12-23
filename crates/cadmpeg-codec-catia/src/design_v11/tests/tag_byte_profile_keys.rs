// SPDX-License-Identifier: Apache-2.0
//! Profile keys that one tag byte stores.

use super::*;

/// `payload` with its first field key as one tag byte.
fn tag_key(payload: &[u8]) -> Vec<u8> {
    let ordinal = u8::try_from(u32::from_le_bytes(payload[1..5].try_into().unwrap())).unwrap();
    let mut tagged = vec![0x33 + ordinal];
    tagged.extend(&payload[5..]);
    tagged
}

/// A tag byte and a wide field select the same key, in each of the two records.
#[test]
fn a_profile_key_that_is_one_tag_byte_reads_like_a_wide_key() {
    for (tag_profile, tag_list) in [(true, true), (true, false), (false, true)] {
        let mut keys = profile_keys(&[11]);
        let mut list = profile_list(&[9]);
        if tag_profile {
            keys = tag_key(&keys);
        }
        if tag_list {
            list = tag_key(&list);
        }
        let records = vec![feature(5, PAD, &keys), owned(11, 5, PROFILE_CLASS, &list)];
        assert_takes_whole_sketch(&profile_part(&[9, 5], PAD, &[0xfe], records));
    }
}

/// The member stores a paged persistent identity, and the value before the
/// `Profile` key is the byte `81`.
#[test]
fn a_profile_tag_reads_after_a_zero_value_and_before_a_paged_identity() {
    let tag = |ordinal: u32| 0x34 + u8::try_from(ordinal).unwrap();
    let records = vec![
        feature(
            5,
            PAD,
            &[tag(PAD_CLASS), 0x81, tag(PROFILE_CLASS), 0x81 + 11, 0xfe],
        ),
        owned(
            11,
            5,
            PROFILE_CLASS,
            &[
                tag(PROFILE_LIST_NAME),
                0x82,
                0x81,
                0x81 + 9,
                0xd6,
                0x4b,
                0xfe,
            ],
        ),
    ];
    assert_takes_whole_sketch(&profile_part(&[9, 5], PAD, &[0xfe], records));
}

#[test]
fn a_profile_tag_without_one_owned_profile_of_one_sketch_is_unread() {
    let keys = tag_key(&profile_keys(&[11]));
    let list = tag_key(&profile_list(&[9]));
    let mut followed = list.clone();
    followed.truncate(followed.len() - 1);
    followed.extend([0x85, 0x85, 0xfe]);
    let mut twice = keys.clone();
    twice.truncate(twice.len() - 1);
    twice.extend(tag_key(&profile_keys(&[13])));
    let profile = |entity, owner, list: &[u8]| owned(entity, owner, PROFILE_CLASS, list);
    for (case, records) in [
        (
            "a Profile another entity owns",
            vec![feature(5, PAD, &keys), profile(11, 3, &list)],
        ),
        (
            "two Profile keys",
            vec![
                feature(5, PAD, &twice),
                profile(11, 5, &list),
                profile(13, 5, &list),
            ],
        ),
        (
            "two members",
            vec![
                feature(5, PAD, &keys),
                profile(11, 5, &tag_key(&profile_list(&[9, 4]))),
            ],
        ),
        (
            "a selector after the list",
            vec![feature(5, PAD, &keys), profile(11, 5, &followed)],
        ),
    ] {
        let result = profile_part(&[9, 5], PAD, &[0xfe], records);
        assert_profiles_unread(&result, case);
    }
}
