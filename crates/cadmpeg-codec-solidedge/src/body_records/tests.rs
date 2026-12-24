// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{records, ConstructionBody, DesignBody};
use crate::test_support::{
    body_record, combined_body_record, named_creator_body_record, part_owner_bodies,
    short_body_record,
};

fn design_of(bytes: &[u8]) -> Option<Vec<DesignBody>> {
    records(bytes).map(|bodies| bodies.design)
}

fn design(creator: u32, features: &[u32]) -> DesignBody {
    DesignBody {
        creator: Some(creator),
        features: features.iter().copied().collect(),
    }
}

#[test]
fn both_record_forms_state_the_creator_and_the_listed_features() {
    for form in [0x0c, 0x8000_000c] {
        let bytes = part_owner_bodies(2, &[body_record(1, form, 10, &[10, 12], "")]);
        assert_eq!(design_of(&bytes), Some(vec![design(10, &[10, 12])]));
    }
}

#[test]
fn a_named_record_reads_after_a_long_entry_table() {
    let bytes = part_owner_bodies(
        18,
        &[
            body_record(1, 0x8000_000d, 10, &[10], "Body_A"),
            body_record(2, 0x8000_000c, 20, &[20], ""),
            body_record(1, 0x8000_000d, 30, &[30, 31], "Body_B"),
        ],
    );
    assert_eq!(
        design_of(&bytes),
        Some(vec![design(10, &[10]), design(30, &[30, 31])])
    );
}

#[test]
fn records_that_do_not_end_at_the_end_value_do_not_read() {
    let mut bytes = part_owner_bodies(1, &[body_record(1, 0x0c, 10, &[10], "")]);
    let at = bytes.len() - 4;
    bytes[at] = 0;
    assert_eq!(design_of(&bytes), None);
    bytes.truncate(at - 3);
    assert_eq!(design_of(&bytes), None);
}

#[test]
fn a_record_without_a_form_states_the_creator_and_the_listed_features() {
    let bytes = part_owner_bodies(
        6,
        &[
            short_body_record(1, 10, &[10, 12, 13]),
            short_body_record(2, 20, &[20]),
        ],
    );
    assert_eq!(design_of(&bytes), Some(vec![design(10, &[10, 12, 13])]));
}

#[test]
fn a_record_with_a_combined_body_keeps_the_place_of_the_next_record() {
    let bytes = part_owner_bodies(
        3,
        &[
            combined_body_record(10, &[10, 12], 12, 101),
            body_record(1, 0x8000_000d, 11, &[11], "Body_B"),
        ],
    );
    assert_eq!(
        design_of(&bytes),
        Some(vec![design(10, &[10, 12]), design(11, &[11])])
    );
}

#[test]
fn a_construction_record_with_a_named_creator_adds_no_design_body() {
    let bytes = part_owner_bodies(
        18,
        &[
            body_record(1, 0x0c, 10, &[10, 12], ""),
            named_creator_body_record(2, 20),
            named_creator_body_record(2, 21),
        ],
    );
    assert_eq!(design_of(&bytes), Some(vec![design(10, &[10, 12])]));
}

#[test]
fn construction_records_state_their_body_creator_and_listed_features() {
    let bytes = part_owner_bodies(
        3,
        &[
            body_record(2, 0x0c, 20, &[20, 21], ""),
            named_creator_body_record(2, 30),
        ],
    );
    let bodies = records(&bytes).unwrap();
    assert!(bodies.design.is_empty());
    assert_eq!(
        bodies.construction,
        [
            ConstructionBody {
                body: 1,
                creator: Some(20),
                features: [20, 21].into(),
            },
            ConstructionBody {
                body: 11,
                creator: None,
                features: [30].into(),
            },
        ]
    );
}

#[test]
fn a_design_record_with_a_named_creator_keeps_the_record_set() {
    let bytes = part_owner_bodies(
        3,
        &[
            body_record(1, 0x0c, 10, &[10, 12], ""),
            named_creator_body_record(1, 12),
        ],
    );
    let named = DesignBody {
        creator: None,
        features: [12].into(),
    };
    assert_eq!(design_of(&bytes), Some(vec![design(10, &[10, 12]), named]));
}

#[test]
fn a_record_with_another_marker_does_not_read() {
    let mut record = short_body_record(1, 10, &[10]);
    record[3] = 0x44;
    assert_eq!(design_of(&part_owner_bodies(1, &[record])), None);
}
