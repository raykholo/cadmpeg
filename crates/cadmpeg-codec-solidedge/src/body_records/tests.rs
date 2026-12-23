// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{records, CopiedBody, DesignBody};
use crate::test_support::{
    body_record, named_creator_body_record, part_copy_body_record, part_owner_bodies,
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
fn a_named_body_with_a_text_creator_keeps_the_place_of_the_next_record() {
    for form in [0x0d_u32, 0x8000_000d] {
        // Marker 0x9c, creator text, one listed feature, function text, then
        // the body name and ordinal.
        let mut record = vec![1, 0, 1, 0x9c];
        record.extend(form.to_le_bytes());
        if form & 0x8000_0000 != 0 {
            record.extend([0; 8]);
        }
        record.extend(1_u32.to_le_bytes());
        record.extend(0_u32.to_le_bytes());
        record.push(2);
        record.extend(4_u32.to_le_bytes());
        record.extend(b"10+2");
        record.extend(1_u32.to_le_bytes());
        record.extend(14_u32.to_le_bytes());
        record.extend(6_u32.to_le_bytes());
        record.extend(b"Source");
        record.extend(2_u32.to_le_bytes());
        record.extend("AB".encode_utf16().flat_map(u16::to_le_bytes));
        record.extend(3_u32.to_le_bytes());
        let bytes = part_owner_bodies(2, &[record, body_record(1, 0x0c, 10, &[10], "")]);
        let keyed = DesignBody {
            creator: None,
            features: [14].into(),
        };
        assert_eq!(design_of(&bytes), Some(vec![keyed, design(10, &[10])]));
    }
}

#[test]
fn a_record_with_another_marker_does_not_read() {
    for marker in [0x04, 0x44, 0x86] {
        let mut record = body_record(1, 0x0c, 10, &[10], "");
        record[3] = marker;
        assert_eq!(design_of(&part_owner_bodies(1, &[record])), None);
    }
}

#[test]
fn the_creator_text_of_a_part_copy_body_names_the_listed_copy() {
    for (text, creator) in [
        ("10+1", Some(10)),
        ("12+1", None),
        ("10", None),
        ("10+a", None),
    ] {
        let bytes = part_owner_bodies(2, &[part_copy_body_record(3, text, &[10, 14])]);
        let bodies = records(&bytes).unwrap();
        let design = DesignBody {
            creator,
            features: [10, 14].into(),
        };
        assert_eq!(bodies.design, [design], "{text}");
        let copied = creator.map(|copy| CopiedBody {
            body: 3,
            copy,
            features: [10, 14].into(),
        });
        assert_eq!(bodies.copied, Vec::from_iter(copied), "{text}");
    }
}
