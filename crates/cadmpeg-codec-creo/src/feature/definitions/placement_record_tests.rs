// SPDX-License-Identifier: Apache-2.0

use super::{
    depdb_definitions, section_record_frame, FeatureDefinition, FeatureParameterFrameKind,
    FeatureParameterFrameOwner,
};

/// Section x is model -x, section y is model -y, and the origin is
/// `(-40, -80, -25)`.
const SECTION: &[u8] = b"\x10\x18\xe5\x10\x18\xe5\x0f\x48\x44\x00\x48\x54\x00\x48\x39\x00";
/// The section frame after a move of 60 along x.
const MOVED: &[u8] = b"\x10\x18\xe5\x10\x18\xe5\x0f\x2f\x34\x00\x48\x54\x00\x48\x39\x00";
/// The move of 60 along x.
const COPY: &[u8] = b"\x0f\x18\xe5\x0f\x18\xe5\x0f\x2f\x4e\x00\x18\xe4";
const NULL_FIELDS: &[u8] = b"\xe1\xe1\xe1\xe1";

/// A feature record whose placement record states `placement`, with the
/// transform rows `rows`.
fn record(placement: &[u8], rows: &[&[u8]]) -> Vec<u8> {
    let mut bytes = b"\xe3\x88\x3c\xf6\x02\xe1\xe3".to_vec();
    bytes.extend_from_slice(placement);
    bytes.extend_from_slice(b"\xf6\x00\xf8\x02\xf7\x0b\xfb\xe3\xf7\x0c");
    bytes.extend_from_slice(&rows.join(&b"\xf1\xf7\x0b\xe3"[..]));
    bytes.extend_from_slice(b"\xf2\xf7\x10\xe1\xe1");
    bytes
}

/// A transform row of `kind` with no key and the index zero.
fn row(kind: u8, body: &[u8]) -> Vec<u8> {
    [&[kind, 0xf6, 0x00][..], body].concat()
}

/// The definition of the one named section after `records`.
fn section_after(records: &[Vec<u8>], header: &[u8]) -> FeatureDefinition {
    let mut payload = b"feat_defs_911\0".to_vec();
    payload.extend_from_slice(&records.concat());
    payload.extend_from_slice(b"\xe3S2D0001\0");
    payload.extend_from_slice(header);
    payload.extend_from_slice(b"\xf7\x80\xd9");
    payload.extend_from_slice(SECTION);
    payload.extend_from_slice(NULL_FIELDS);
    let [_, section]: [FeatureDefinition; 2] = depdb_definitions(&payload)
        .expect("definitions")
        .try_into()
        .expect("the labelled definition and its section");
    section
}

fn placement_origin(section: &FeatureDefinition) -> Option<[f64; 3]> {
    let [frame] = section.parameter_frames.as_slice() else {
        assert!(section.parameter_frames.is_empty());
        return None;
    };
    assert_eq!(frame.kind, FeatureParameterFrameKind::FeaturePlacement);
    assert_eq!(frame.owner, FeatureParameterFrameOwner::PlacementRecord);
    let values = frame.decoded_values?.get();
    assert_eq!(values[..3], [-1.0, 0.0, 0.0]);
    assert_eq!(values[3..6], [0.0, -1.0, 0.0]);
    assert_eq!(values[6..9], [0.0, 0.0, 1.0]);
    Some([values[9], values[10], values[11]])
}

#[test]
fn the_placement_record_that_repeats_the_section_frame_places_the_section() {
    let section = section_after(&[record(SECTION, &[&row(12, SECTION)])], b"");
    assert_eq!(placement_origin(&section), Some([-40.0, -80.0, -25.0]));
}

#[test]
fn the_copy_row_moves_the_section_frame_of_a_copied_feature() {
    let copied = record(MOVED, &[&row(12, SECTION), &row(20, COPY)]);
    let section = section_after(&[copied], b"");
    assert_eq!(placement_origin(&section), Some([20.0, -80.0, -25.0]));
}

#[test]
fn the_last_feature_record_before_the_section_encloses_it() {
    let source = record(SECTION, &[&row(12, SECTION)]);
    let copied = record(MOVED, &[&row(12, SECTION), &row(20, COPY)]);
    let section = section_after(&[source, copied], b"");
    assert_eq!(placement_origin(&section), Some([20.0, -80.0, -25.0]));
}

#[test]
fn a_placement_record_that_does_not_agree_places_no_section() {
    for records in [
        // No record encloses the section.
        vec![],
        // The record does not repeat the section frame.
        vec![record(SECTION, &[&row(12, COPY)])],
        // The base row has another type.
        vec![record(SECTION, &[&row(1, SECTION)])],
        // The moved placement has no copy row.
        vec![record(MOVED, &[&row(12, SECTION)])],
        // The row after the base row has another type.
        vec![record(MOVED, &[&row(12, SECTION), &row(40, COPY)])],
        // The copy row gives another placement.
        vec![record(COPY, &[&row(12, SECTION), &row(20, COPY)])],
    ] {
        assert_eq!(placement_origin(&section_after(&records, b"")), None);
    }
}

#[test]
fn a_section_with_its_own_placement_record_takes_no_feature_placement() {
    let section = section_after(
        &[record(SECTION, &[&row(12, SECTION)])],
        b"\x07S2D0001\0\x01\xf6\xe1\xf6\x4d\xf6",
    );
    assert!(section
        .parameter_frames
        .iter()
        .all(|frame| frame.kind != FeatureParameterFrameKind::FeaturePlacement));
}

#[test]
fn null_successor_fields_close_the_frame_of_a_named_section_record() {
    for (close, read) in [
        (&b"\xe1\xe1\xe1\xe1"[..], true),
        (b"\xf7\x80\xdb\xe1\xe1\xe1\xe1", true),
        (b"\xe1\xe1\xe1\xe0", false),
    ] {
        let mut payload = b"\xe3S2D0001\0\x07S2D0001\0\x01\xf6\xe1\xf6\x4d\xf6".to_vec();
        payload.extend_from_slice(b"\xf7\x80\xd9");
        payload.extend_from_slice(SECTION);
        payload.extend_from_slice(close);
        let cache = crate::scalar::ScalarCache::from_section_checked(&payload);
        let frame = section_record_frame(&payload, 0, payload.len(), &cache);
        assert_eq!(
            frame.as_ref().map(|frame| frame.kind),
            read.then_some(FeatureParameterFrameKind::SectionRecord),
            "{close:02x?}"
        );
    }
}

/// The kind and owner of the one `local_sys` before `successor`.
fn labelled_frame(successor: &[u8]) -> (FeatureParameterFrameKind, FeatureParameterFrameOwner) {
    let mut payload = b"feat_defs_40\0local_sys\0\xf9\x04\x03".to_vec();
    payload.extend_from_slice(b"\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe5");
    payload.extend_from_slice(successor);
    let definitions = depdb_definitions(&payload).expect("definitions");
    let [frame] = definitions[0].parameter_frames.as_slice() else {
        panic!("one frame");
    };
    (frame.kind, frame.owner)
}

#[test]
fn a_hidden_entity_array_before_rigid_data_marks_a_section_record_frame() {
    let section = (
        FeatureParameterFrameKind::SectionRecord,
        FeatureParameterFrameOwner::SectionLocation,
    );
    let other = (
        FeatureParameterFrameKind::LocalSystem,
        FeatureParameterFrameOwner::Other,
    );
    for (array, successor, expected) in [
        (&b"\xf1\xf8\x02\x79\x7a"[..], &b"\xe0\x00rigid_data\0"[..], section),
        (b"\xe1", b"\xe0\x00rigid_data\0", section),
        // The array is shorter than its count.
        (b"\xf8\x03\x79\x7a", b"\xe0\x00rigid_data\0", other),
        (b"\xf8\x02\x79\x7a", b"\xe0\x00own_ref_id\0", other),
    ] {
        let tail = [&b"\xe0\x01entities_to_hide\0"[..], array, successor].concat();
        assert_eq!(labelled_frame(&tail), expected, "{array:02x?}");
    }
}
