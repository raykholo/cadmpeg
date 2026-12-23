// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};

use crate::test_support::legacy::open_extent_document;
use crate::test_support::{extent_document_with_profile_side, Member2d, ProfileFrame, Slot, Slots};
use crate::SolidEdgeCodec;

const EPS_MM: f64 = 1e-9;
const PROTRUSION: &str = "JMProtrusionFunction";
const CORNERS: [f64; 6] = [-0.01, -0.02, 0.0, 0.03, 0.02, 0.05];
const XY: ProfileFrame = ProfileFrame {
    origin: [0.0; 3],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};

fn framed(before: &[u8], corners: [f64; 6], after: &[u8]) -> Vec<u8> {
    let mut tail = before.to_vec();
    for value in corners {
        tail.extend_from_slice(&value.to_le_bytes());
    }
    tail.extend_from_slice(after);
    tail
}

/// The form with a word before the box and 24 zero bytes after it.
fn long(corners: [f64; 6]) -> Vec<u8> {
    framed(
        &[0, 0, 0, 0, 0x88, 0, 0, 0x0b, 0, 0, 0, 0],
        corners,
        &[0; 24],
    )
}

/// The form with zero bytes around the box.
fn short(corners: [f64; 6]) -> Vec<u8> {
    framed(&[0; 12], corners, &[0; 4])
}

fn line() -> Vec<Member2d> {
    vec![Member2d::Line([0.02, 0.0, 0.02, 0.01])]
}

fn finite(third: Slot, angle: Slot) -> Slots {
    Slots {
        kind: Slot::Double(13.0),
        side: Slot::Double(2.0),
        third,
        angle,
    }
}

fn decode(bytes: Vec<u8>) -> DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn extruded(function: &str, members: &[Member2d], tail: &[u8]) -> DecodeResult {
    let slots = finite(Slot::Dim(0.007), Slot::Empty);
    decode(open_extent_document(function, &XY, members, slots, tail))
}

fn options(result: &DecodeResult) -> &NativeOptions {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Extrude(extrude) => &extrude.native_options,
        FeatureOperation::Revolve(revolve) => &revolve.native_options,
        other => panic!("expected an extrude or a revolve, found {other:?}"),
    }
}

fn stated(result: &DecodeResult) -> Option<[[f64; 3]; 2]> {
    let corner = |name: &str| {
        options(result).iter().find_map(|(key, value)| {
            let NativeOption::Point(point) = value else {
                return None;
            };
            let point = point.get();
            key.to_string()
                .ends_with(name)
                .then_some([point.x, point.y, point.z])
        })
    };
    Some([corner("body-box-min")?, corner("body-box-max")?])
}

fn charges(result: &DecodeResult) -> usize {
    losses(result, "feature.body-box-assumed")
}

fn losses(result: &DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn assert_box(result: &DecodeResult) {
    let corners = stated(result).expect("the feature states its body box");
    for (stored, value) in CORNERS.iter().zip(corners.as_flattened()) {
        assert!((stored * 1000.0 - value).abs() <= EPS_MM);
    }
    assert_eq!(charges(result), 1);
}

/// A face list with the stored `count` and `records` plane records.
fn faces(count: u32, records: usize) -> Vec<u8> {
    let mut list = count.to_le_bytes().to_vec();
    list.extend_from_slice(&[0, 0, 0, 0, 2]);
    for _ in 0..records {
        list.extend_from_slice(&[0x76, 0xe3, 0xfe, 0x7c, 0x16, 0x3a]);
        list.extend_from_slice(&[0xce, 0x11, 0x9a, 0x5e, 0x08, 0, 0x36, 0x9b, 0x41, 2]);
        list.push(14);
        list.extend_from_slice(&[0; 72]);
    }
    list
}

fn closure(result: &DecodeResult) -> Option<&str> {
    let stated = options(result).iter().find_map(|(key, value)| match value {
        NativeOption::Text(Dimension::Literal(text))
            if key.to_string().ends_with("open-profile-closure") =>
        {
            Some(text.as_str())
        }
        _ => None,
    });
    let charged = losses(result, "feature.open-profile-closure-assumed");
    assert_eq!(charged, usize::from(stated.is_some()));
    stated
}

#[test]
fn a_face_for_each_curve_and_end_states_a_closure_by_earlier_faces() {
    let chain = [
        Member2d::Line([0.02, 0.0, 0.02, 0.01]),
        Member2d::Line([0.02, 0.01, 0.03, 0.01]),
    ];
    for (count, records, expected) in [
        (4, 4, Some("earlier-faces")),
        (5, 5, None),
        (3, 3, None),
        (4, 5, None),
    ] {
        let result = extruded(PROTRUSION, &chain, &faces(count, records));
        assert_eq!(closure(&result), expected);
    }
    let cut = extruded("JMCutoutFunction", &chain, &faces(4, 4));
    assert_eq!(closure(&cut), None);
}

#[test]
fn a_full_turn_has_no_end_face() {
    let full = std::f64::consts::TAU;
    for (angle, count, expected) in [
        (full, 1, Some("earlier-faces")),
        (full, 3, None),
        (1.0, 3, Some("earlier-faces")),
        (1.0, 1, None),
    ] {
        let axis = Slot::Axis {
            point: [0.0; 3],
            direction: [0.0, 1.0, 0.0],
        };
        let result = decode(open_extent_document(
            "JMRevolvedProtrusionFunction",
            &XY,
            &line(),
            finite(axis, Slot::Dim(angle)),
            &faces(count, usize::try_from(count).unwrap()),
        ));
        assert_eq!(closure(&result), expected);
    }
}

#[test]
fn an_older_open_protrusion_states_its_body_box_in_both_forms() {
    for tail in [long(CORNERS), short(CORNERS)] {
        let result = extruded(PROTRUSION, &line(), &tail);
        assert_box(&result);
        assert_eq!(options(&result).len(), 3);
    }
}

#[test]
fn an_older_open_revolved_protrusion_states_its_body_box() {
    let axis = Slot::Axis {
        point: [0.0; 3],
        direction: [0.0, 1.0, 0.0],
    };
    let result = decode(open_extent_document(
        "JMRevolvedProtrusionFunction",
        &XY,
        &line(),
        finite(axis, Slot::Dim(1.0)),
        &long(CORNERS),
    ));
    assert_box(&result);
}

#[test]
fn a_cutout_and_a_closed_protrusion_state_no_body_box() {
    let circle = [Member2d::Circle([0.0, 0.0, 0.01])];
    for (function, members) in [
        ("JMCutoutFunction", line()),
        (PROTRUSION, Vec::from(circle)),
    ] {
        let result = extruded(function, &members, &long(CORNERS));
        assert_eq!((stated(&result), charges(&result)), (None, 0));
    }
}

#[test]
fn a_tail_that_is_not_a_box_states_nothing() {
    let mut flat = CORNERS;
    flat[3] = flat[0];
    let mut reversed = CORNERS;
    reversed.swap(1, 4);
    let mut infinite = CORNERS;
    infinite[5] = f64::INFINITY;
    let mut marked = long(CORNERS);
    marked[4] = 0x89;
    let mut followed = short(CORNERS);
    *followed.last_mut().unwrap() = 1;
    for tail in [
        long(flat),
        short(reversed),
        long(infinite),
        marked,
        followed,
        Vec::new(),
    ] {
        let result = extruded(PROTRUSION, &line(), &tail);
        assert_eq!((stated(&result), charges(&result)), (None, 0));
        assert_eq!(options(&result).len(), 1);
    }
}

#[test]
fn a_document_with_current_classes_states_no_body_box() {
    let result = decode(extent_document_with_profile_side(
        PROTRUSION,
        &XY,
        200,
        &line(),
        finite(Slot::Dim(0.007), Slot::Empty),
        Slot::Double(1.0),
        &[],
    ));
    assert_eq!((stated(&result), charges(&result)), (None, 0));
}
