// SPDX-License-Identifier: Apache-2.0
//! Fixed local occurrence frames that name their source record.

use super::{common, empty_attribute_frame, exact_component_occurrence, COMPONENT, OCCURRENCE};
use crate::records::feature::assembly_features::DesignComponentOccurrence;
use crate::test_support::indexed_header;
use cadmpeg_core::serde_erase::json;

const STREAM: &str = "f3d:Design/BulkStream.dat";
const SOURCE: u64 = 172;

/// The identity frame without an attribute list.
fn plain_frame() -> Vec<u8> {
    let mut frame = common(229, 1);
    frame[208] = 1;
    frame[218] = 1;
    indexed_header(&mut frame, *b"333", 21);
    frame
}

/// Replace the zero byte at `at` with a local reference to `source`.
fn with_source(mut frame: Vec<u8>, at: usize, source: u64) -> Vec<u8> {
    assert_eq!(frame[at], 0);
    let mut reference = vec![1];
    reference.extend_from_slice(&source.to_le_bytes());
    reference.extend_from_slice(&[0, 0]);
    frame.splice(at..=at, reference);
    frame
}

#[test]
fn a_fixed_frame_reads_its_source_record_and_moves_its_later_fields() {
    for (frame, null_at) in [
        (plain_frame(), 196),
        (empty_attribute_frame(false), 200),
        (empty_attribute_frame(true), 200),
    ] {
        let without = exact_component_occurrence(&frame, 0, STREAM).expect("null source");
        assert_eq!(without.source_record_index(), None);
        let named = with_source(frame, null_at, SOURCE);
        let record = exact_component_occurrence(&named, 0, STREAM).expect("named source");
        assert_eq!(record.source_record_index(), Some(SOURCE));
        assert_eq!(record.component_guid.as_str(), COMPONENT);
        assert_eq!(record.occurrence_guid.as_str(), OCCURRENCE);
        assert_eq!(record.component_record_index, 10);
        assert_eq!(record.owner_entity, without.owner_entity);
        assert_eq!(
            record.transform().map(|transform| transform.value),
            without.transform().map(|transform| transform.value)
        );
        assert_eq!(
            record.transform().map(|transform| transform.offset),
            without.transform().map(|transform| transform.offset + 10)
        );
        let wire = json::to_value(&record).unwrap();
        let decoded: DesignComponentOccurrence = json::from_value(wire).unwrap();
        assert_eq!(decoded, record);
    }
}

#[test]
fn a_fixed_frame_refuses_a_zero_source_and_a_disagreeing_component() {
    assert!(exact_component_occurrence(
        &with_source(empty_attribute_frame(false), 200, 0),
        0,
        STREAM
    )
    .is_none());
    let mut other = with_source(empty_attribute_frame(false), 200, SOURCE);
    other[212] = 11;
    assert!(exact_component_occurrence(&other, 0, STREAM).is_none());
}
