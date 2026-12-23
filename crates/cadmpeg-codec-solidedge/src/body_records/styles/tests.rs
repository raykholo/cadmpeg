// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{body_styles, owner_styles, BodyStyle};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{
    body_record, cluster_and_map, copied_body_record, older_body_record, older_part_owner_bodies,
    owner_style, part_owner_bodies, short_body_record, type_table, Object,
};

const STYLE: u32 = 0x8000_0009;

/// Run `read` on the part owners of a document whose part class is `part`.
fn with_owners<T>(
    part: &str,
    owners: &[Vec<u8>],
    read: impl Fn(&Cluster<'_>, &TypeTable) -> T,
) -> T {
    let objects: Vec<Object> = (100_u32..)
        .zip(owners)
        .map(|(id, owner)| Object {
            id,
            form: 1,
            flags: 0,
            body: owner[8..].to_vec(),
        })
        .collect();
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(&[part, "JMPartOwner"], &[])).unwrap();
    read(&cluster, &types)
}

fn styled(body: u32, style: u32) -> BodyStyle {
    BodyStyle {
        body: Some(body),
        style,
    }
}

#[test]
fn each_record_form_states_the_body_and_its_style() {
    let mut long = body_record(1, 0x8000_000d, 10, &[10, 12], "Body_A");
    long[20..24].copy_from_slice(&STYLE.to_le_bytes());
    let owner = part_owner_bodies(
        3,
        &[
            long,
            short_body_record(5, STYLE, &[10, 11]),
            copied_body_record(6, 0, &[10]),
            body_record(2, 0x0c, 20, &[20], ""),
        ],
    );
    assert_eq!(
        with_owners("CLSID_JMPart", &[owner], body_styles),
        Some(vec![
            styled(1, STYLE),
            styled(5, STYLE),
            styled(6, 0),
            styled(1, 0)
        ])
    );
}

#[test]
fn a_record_that_does_not_reach_the_end_value_states_no_style() {
    for at in [3, 12] {
        let mut record = short_body_record(5, STYLE, &[10]);
        record[at] = 9;
        let owner = part_owner_bodies(1, &[record]);
        assert_eq!(with_owners("CLSID_JMPart", &[owner], body_styles), None);
    }
    let mut record = copied_body_record(5, STYLE, &[10]);
    record.pop();
    let owner = part_owner_bodies(1, &[record]);
    assert_eq!(with_owners("CLSID_JMPart", &[owner], body_styles), None);
}

#[test]
fn an_older_design_record_states_its_style_without_a_body() {
    let mut design = older_body_record(1, 10, &[10, 12]);
    design[8..12].copy_from_slice(&STYLE.to_le_bytes());
    let owner = older_part_owner_bodies(2, &[design, older_body_record(2, 20, &[20])]);
    let expected = vec![BodyStyle {
        body: None,
        style: STYLE,
    }];
    let owners = [owner];
    assert_eq!(
        with_owners("PartObject", &owners, body_styles),
        Some(expected)
    );
    assert_eq!(with_owners("CLSID_JMPart", &owners, body_styles), None);
}

#[test]
fn a_part_owner_states_its_own_style_after_one_guid() {
    let plain = part_owner_bodies(1, &[short_body_record(1, 0, &[10])]);
    let owner = owner_style(plain.clone(), STYLE);
    assert_eq!(
        with_owners("PartObject", &[plain, owner.clone()], owner_styles),
        [STYLE]
    );
    let mut twice = owner.clone();
    twice.extend_from_slice(&owner[100..124]);
    let mut nonzero = owner;
    nonzero[116] = 1;
    assert_eq!(
        with_owners("PartObject", &[twice, nonzero], owner_styles),
        Vec::<u32>::new()
    );
}
