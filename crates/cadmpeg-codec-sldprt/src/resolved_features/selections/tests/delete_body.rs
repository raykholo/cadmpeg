// SPDX-License-Identifier: Apache-2.0
//! Compact delete-body selection decode and native-store tests.

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};

use crate::test_support::container::make_block;
use crate::test_support::container::sldprt_with_body;
use crate::test_support::history::resolved_feature_classes_with_ids;
use crate::test_support::native::sldprt_native;
use crate::test_support::parasolid::triangle_body;
use crate::SldprtCodec;

/// A part whose Delete Body step counts `count` bodies and holds the entry of
/// one body, which carries the identity 287 and carried 115 before it.
fn delete_body(count: u16) -> cadmpeg_test_support::EditableDecodeResult {
    let mut source = sldprt_with_body(&triangle_body());
    source.extend(make_block(
        0x42,
        "swXmlContents/KeyWords",
        br#"<Keywords><Feature Name="Body-Delete/Keep 1" Type="Body-Delete/Keep " id="41"/></Keywords>"#,
    ));
    let mut payload =
        resolved_feature_classes_with_ids(&[("moDeleteBody_c", "Body-Delete/Keep 1", 41)]);
    payload.extend([0xff, 0xff, 0x01, 0x00]);
    payload.extend(18u16.to_le_bytes());
    payload.extend(b"moDeleteBodyData_c");
    payload.extend(count.to_le_bytes());
    let token = 0x89a4u16;
    let mut state = [0u8; 83];
    state[0..2].copy_from_slice(&token.to_le_bytes());
    state[2..11].copy_from_slice(&[0x2b, 0x80, 0x02, 0, 0, 0, 0, 0, 0]);
    state[11..15].copy_from_slice(&287u32.to_le_bytes());
    state[15..19].copy_from_slice(&287u32.to_le_bytes());
    state[47..63].fill(0xff);
    payload.extend(state);
    payload.extend([0x30, 0x80]);
    payload.extend(1u32.to_le_bytes());
    payload.extend([0; 4]);
    payload.extend(11000u32.to_le_bytes());
    payload.extend([0; 8]);
    payload.extend(2u32.to_le_bytes());
    payload.extend(287u32.to_le_bytes());
    payload.extend(115u32.to_le_bytes());
    payload.extend(u32::MAX.to_le_bytes());
    payload.extend([0; 12]);
    source.extend(make_block(
        0x45,
        "Contents/Config-0-ResolvedFeatures",
        &payload,
    ));

    let decoded = SldprtCodec
        .decode(
            &mut Cursor::new(crate::test_support::container::native_envelope_fixture(
                &(source),
            )),
            &DecodeOptions::default(),
        )
        .unwrap();
    cadmpeg_test_support::EditableDecodeResult::from(decoded)
}

/// The picks of the Delete Body step of `decoded`.
fn picked(
    decoded: &cadmpeg_test_support::EditableDecodeResult,
) -> &cadmpeg_ir::design::ops::body::DeleteBodies {
    let features = &decoded.ir().design.features;
    let step = features
        .iter()
        .find(|feature| feature.name.as_deref() == Some("Body-Delete/Keep 1"))
        .expect("delete-body feature");
    let cadmpeg_ir::design::feature::FeatureOperation::DeleteBodies(delete) =
        &step.definition.operation
    else {
        panic!("delete bodies")
    };
    delete
}

/// A count that differs from the entries states no body list.
#[test]
fn a_delete_body_count_without_its_entries_leaves_the_bodies_unread() {
    let decoded = delete_body(8);
    assert!(matches!(
        picked(&decoded).bodies.picks,
        cadmpeg_ir::design::selection::Picks::Unread
    ));
}

#[test]
fn decode_and_validate_compact_delete_body_selection() {
    let decoded = delete_body(1);
    assert!(!decoded
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains("body delete/keep feature(s)")));
    let native = sldprt_native(decoded.ir());
    let [selection] = native.feature_input_lanes[0].body_selections.as_slice() else {
        panic!("one compact body selection");
    };
    assert_eq!(selection.local_body_ids, [287, 115]);
    assert_eq!(selection.body_state_ids, [287]);
    assert_eq!(
        selection.mode,
        Some(crate::records::BodyRetention::DeleteSelected)
    );

    assert!(selection.feature_ref.starts_with("sldprt:history:feature#"));
    let delete = picked(&decoded);
    assert_eq!(
        delete.retain,
        Some(cadmpeg_ir::design::ops::body::Retention::DeleteSelected)
    );
    let cadmpeg_ir::design::selection::Picks::Named(bodies) = &delete.bodies.picks else {
        panic!("named bodies")
    };
    let [body] = bodies.as_slice() else {
        panic!("one body")
    };
    assert_eq!(
        body.native.as_ref().map(|native| &native.value),
        Some(&cadmpeg_ir::design::names::NativeNameValue::Integers(vec![
            287
        ]))
    );
    crate::test_support::plan_fixture_write_with_native_envelope(
        decoded.ir(),
        decoded.source_fidelity(),
        &mut Vec::new(),
    )
    .unwrap();
}
