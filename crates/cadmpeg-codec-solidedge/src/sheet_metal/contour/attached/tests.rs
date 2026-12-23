// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::NativeOption;

use crate::test_support::{kind_document, Member2d, Operand, ProfileFrame, Slot};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;
const UNREAD: &str = "sheet-metal.contour-flange-unread";
const ASSUMED: &str = "sheet-metal.contour-relief-assumed";

const YZ: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [1.0, 0.0, 0.0],
    x_axis: [0.0, 1.0, 0.0],
};

/// A thickness of 2 mm, a bend radius of 1 mm, a neutral factor of 0.33, a
/// square relief 3 mm wide and 4 mm long, and a rip corner relief.
fn slots() -> Vec<(usize, Slot)> {
    vec![
        (152, Slot::Double(0.002)),
        (180, Slot::Double(14.0)),
        (264, Slot::Double(0.001)),
        (292, Slot::Double(0.33)),
        (348, Slot::Double(51.0)),
        (376, Slot::Double(0.003)),
        (404, Slot::Double(0.004)),
        (432, Slot::Double(56.0)),
    ]
}

fn decode(slots: &[(usize, Slot)]) -> DecodeResult {
    let members = [
        Member2d::Line([0.0, 0.0, 0.02, 0.0]),
        Member2d::Line([0.02, 0.0, 0.02, 0.01]),
    ];
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(kind_document(
                "JMContourFlangeFunction",
                &Operand::Profile(&YZ, &members),
                slots,
                &[],
            )),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn option<'a>(result: &'a DecodeResult, name: &str) -> Option<&'a NativeOption> {
    let FeatureOperation::Native { native_options, .. } =
        &result.ir().design.features[0].definition.operation
    else {
        panic!("expected a native operation");
    };
    native_options
        .iter()
        .find(|(key, _)| key.as_str() == format!("solidedge:{name}"))
        .map(|(_, value)| value)
}

fn length(result: &DecodeResult, name: &str) -> f64 {
    match option(result, name) {
        Some(NativeOption::Length(Dimension::Literal(length))) => length.get(),
        other => panic!("expected the length {name}, found {other:?}"),
    }
}

fn code(result: &DecodeResult, name: &str) -> i64 {
    match option(result, name) {
        Some(NativeOption::Integer(Dimension::Literal(code))) => *code,
        other => panic!("expected the code {name}, found {other:?}"),
    }
}

fn codes(result: &DecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .map(|loss| loss.code.local_code().to_owned())
        .filter(|code| code.starts_with("sheet-metal."))
        .collect()
}

#[test]
fn a_contour_flange_on_an_edge_keeps_its_bend_and_relief_as_native_options() {
    let result = decode(&slots());
    for (name, expected) in [
        ("thickness", 2.0),
        ("inside_bend_radius", 1.0),
        ("relief_width", 3.0),
        ("relief_length", 4.0),
    ] {
        assert!((length(&result, name) - expected).abs() <= EPS_VALUE);
    }
    assert_eq!(code(&result, "extent_kind"), 14);
    assert_eq!(code(&result, "relief_type"), 51);
    assert_eq!(code(&result, "corner_relief"), 56);
    assert_eq!(result.ir().design.sketches.len(), 1);
    assert_eq!(codes(&result), [ASSUMED, UNREAD]);
}

#[test]
fn a_zero_relief_length_stays_a_native_zero() {
    let mut slots = slots();
    slots.retain(|(after, _)| *after != 404);
    slots.push((404, Slot::Double(0.0)));
    let result = decode(&slots);
    assert!(length(&result, "relief_length").abs() <= EPS_VALUE);
    assert_eq!(codes(&result), [ASSUMED, UNREAD]);
}

#[test]
fn an_empty_or_negative_slot_is_unread_and_unstated() {
    for replacement in [None, Some(-0.001)] {
        let mut slots = slots();
        slots.retain(|(after, _)| *after != 376);
        slots.extend(replacement.map(|value| (376, Slot::Double(value))));
        let result = decode(&slots);
        assert!(option(&result, "relief_width").is_none());
        assert_eq!(codes(&result), [UNREAD, ASSUMED, UNREAD]);
    }
}
