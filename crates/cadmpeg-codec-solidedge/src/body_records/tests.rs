// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{records, sole_design, DesignBody};
use crate::test_support::{body_record, part_owner_bodies};

fn design(creator: u32, features: &[u32]) -> DesignBody {
    DesignBody {
        body: Some(1),
        creator,
        features: features.iter().copied().collect(),
    }
}

#[test]
fn both_record_forms_state_the_creator_and_the_listed_features() {
    for form in [0x0c, 0x8000_000c] {
        let bytes = part_owner_bodies(2, &[body_record(1, form, 10, &[10, 12], "")]);
        assert_eq!(records(&bytes), Some(vec![design(10, &[10, 12])]));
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
        records(&bytes),
        Some(vec![design(10, &[10]), design(30, &[30, 31])])
    );
}

#[test]
fn records_that_do_not_end_at_the_end_value_do_not_read() {
    let mut bytes = part_owner_bodies(1, &[body_record(1, 0x0c, 10, &[10], "")]);
    let at = bytes.len() - 4;
    bytes[at] = 0;
    assert_eq!(records(&bytes), None);
    bytes.truncate(at - 3);
    assert_eq!(records(&bytes), None);
}

#[test]
fn only_one_design_record_is_the_sole_design_body() {
    let first = body_record(1, 0x0c, 10, &[10], "");
    let construction = body_record(2, 0x0c, 20, &[20], "");
    let second = body_record(1, 0x0d, 30, &[30], "Body_B");
    let one = records(&part_owner_bodies(2, &[first.clone(), construction])).unwrap();
    assert_eq!(sole_design(&one), Some(&design(10, &[10])));
    let two = records(&part_owner_bodies(2, &[first, second])).unwrap();
    assert_eq!(sole_design(&two), None);
}
