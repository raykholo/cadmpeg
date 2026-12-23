// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sheet_metal::{
    CornerRelief, CornerSeamForm, SheetMetal, SheetMetalKind,
};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::topology::Unstated;

use crate::test_support::{kind_document, EdgeSpec, Operand, Slot};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const EDGE: EdgeSpec = EdgeSpec {
    start: [0.03, 0.02, 0.0015],
    direction: [0.0, 0.0, -1.0],
    length: 0.0015,
};

/// The slots of a round relief: 6 mm size, 0.8 mm gap, no offset, 45 degrees.
const COMPLETE: [(usize, Slot); 8] = [
    (124, Slot::Double(103.0)),
    (152, Slot::Double(107.0)),
    (180, Slot::Double(0.006)),
    (244, Slot::Dim(0.0008)),
    (272, Slot::Double(0.0)),
    (364, Slot::Double(0.0)),
    (392, Slot::Double(std::f64::consts::FRAC_PI_4)),
    (420, Slot::Double(0.006)),
];

/// The complete slots with other objects in the slots that `changes` names.
fn with(changes: &[(usize, Slot)]) -> Vec<(usize, Slot)> {
    COMPLETE
        .iter()
        .map(|kept| {
            *changes
                .iter()
                .find(|(after, _)| *after == kept.0)
                .unwrap_or(kept)
        })
        .collect()
}

fn decode_with(operand: &Operand<'_>, slots: &[(usize, Slot)]) -> DecodeResult {
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(kind_document(
                "JMCloseCornerAssocFunction",
                operand,
                slots,
                &[],
            )),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn decode(slots: &[(usize, Slot)]) -> DecodeResult {
    decode_with(&Operand::Edge(EDGE), slots)
}

fn sheet(result: &DecodeResult) -> &SheetMetal {
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected a sheet-metal operation");
    };
    sheet
}

fn relief(result: &DecodeResult) -> &CornerRelief {
    let SheetMetalKind::CornerSeam { relief, .. } = &sheet(result).kind else {
        panic!("expected a corner seam");
    };
    relief.as_ref().unwrap()
}

fn option<'a>(result: &'a DecodeResult, name: &str) -> Option<&'a NativeOption> {
    sheet(result)
        .native_options
        .iter()
        .find(|(key, _)| key.as_str() == format!("solidedge:{name}").as_str())
        .map(|(_, value)| value)
}

fn length(result: &DecodeResult, name: &str) -> f64 {
    let Some(NativeOption::Length(Dimension::Literal(value))) = option(result, name) else {
        panic!("expected the length {name}");
    };
    value.get()
}

fn messages<'a>(result: &'a DecodeResult, code: &str) -> Vec<&'a str> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .map(|loss| loss.message.as_str())
        .collect()
}

/// The losses of the fields that do not read. The last loss of a corner names
/// the edges and forms that are not stated.
fn unread(result: &DecodeResult) -> Vec<&str> {
    let mut found = messages(result, "sheet-metal.corner-field-unread");
    let last = found.pop().unwrap();
    assert!(
        last.contains("the two edges of the seam are unread"),
        "{last}"
    );
    found
}

#[test]
fn a_close_corner_is_a_corner_seam_with_unread_wall_edges_and_a_native_seam() {
    let result = decode(&COMPLETE);
    let SheetMetalKind::CornerSeam { corners, seam, .. } = &sheet(&result).kind else {
        panic!("expected a corner seam");
    };
    let [[first, second]] = corners.as_slice() else {
        panic!("expected one corner");
    };
    assert!(matches!(first.picks, Picks::Unread));
    assert!(matches!(second.picks, Picks::Unread));
    assert!(matches!(
        seam,
        CornerSeamForm::Native(name) if name.as_str() == "solidedge:corner-closed"
    ));
    assert!(unread(&result).is_empty());
    assert_eq!(result.ir().design.features[0].unstated, None);
    assert!(messages(&result, "feature.kind-unknown").is_empty());
}

#[test]
fn the_stored_corner_edge_is_a_native_option_in_millimetres() {
    let result = decode(&COMPLETE);
    let Some(NativeOption::Selection(edge)) = option(&result, "corner_edge") else {
        panic!("expected the corner edge");
    };
    let Picks::Named(picks) = &edge.picks else {
        panic!("expected a named edge");
    };
    let [pick] = picks.as_slice() else {
        panic!("expected one edge");
    };
    let ends = pick.witness.as_ref().unwrap().endpoints.as_ref().unwrap();
    for (end, expected) in ends.iter().zip([[30.0, 20.0, 1.5], [30.0, 20.0, 0.0]]) {
        let end = end.get();
        for (value, expected) in [end.x, end.y, end.z].into_iter().zip(expected) {
            assert!((value - expected).abs() <= EPS_VALUE);
        }
    }
}

#[test]
fn a_round_treatment_states_its_diameter() {
    let result = decode(&COMPLETE);
    let CornerRelief::Round {
        diameter: Some(Dimension::Literal(diameter)),
    } = relief(&result)
    else {
        panic!("expected a round relief");
    };
    assert!((diameter.get() - 6.0).abs() <= EPS_VALUE);
    let assumed = messages(&result, "sheet-metal.corner-assumed");
    let [message] = assumed.as_slice() else {
        panic!("expected one assumption loss, found {assumed:?}");
    };
    assert!(message.contains("round relief"), "{message}");
}

#[test]
fn a_square_treatment_is_a_square_relief_where_its_offset_centres_it() {
    // Half of the diagonal of a square with a side of 5 mm.
    let centred = 0.005 / std::f64::consts::SQRT_2;
    let square = |offset: f64| {
        decode(&with(&[
            (152, Slot::Double(222.0)),
            (364, Slot::Double(offset)),
            (420, Slot::Double(0.005)),
        ]))
    };
    let result = square(centred);
    let CornerRelief::Square {
        width: Some(Dimension::Literal(width)),
    } = relief(&result)
    else {
        panic!("expected a square relief");
    };
    assert!((width.get() - 5.0).abs() <= EPS_VALUE);
    for offset in [0.0, 0.002, 0.005] {
        let result = square(offset);
        assert!(matches!(
            relief(&result),
            CornerRelief::Native(name) if name.as_str() == "solidedge:corner-relief-square"
        ));
        assert!((length(&result, "corner_relief_offset") - offset * 1000.0).abs() <= EPS_VALUE);
        assert!((length(&result, "corner_square_side") - 5.0).abs() <= EPS_VALUE);
    }
}

#[test]
fn no_treatment_states_no_relief() {
    let result = decode(&with(&[(152, Slot::Double(105.0))]));
    assert!(matches!(relief(&result), CornerRelief::Absent));
}

#[test]
fn each_other_treatment_is_a_native_relief() {
    for (code, expected) in [
        (106.0, "solidedge:corner-relief-intersect"),
        (220.0, "solidedge:corner-relief-u"),
        (221.0, "solidedge:corner-relief-v"),
        (232.0, "solidedge:corner-relief-miter"),
        (300.0, "solidedge:corner-relief-300"),
    ] {
        let result = decode(&with(&[(152, Slot::Double(code))]));
        assert!(
            matches!(relief(&result), CornerRelief::Native(name) if name.as_str() == expected),
            "{expected}"
        );
    }
}

#[test]
fn the_closure_code_names_the_native_seam() {
    for (closure, expected) in [
        (103_i32, "solidedge:corner-closed"),
        (104, "solidedge:corner-overlapped"),
        (110, "solidedge:corner-closure-110"),
    ] {
        let result = decode(&with(&[(124, Slot::Double(f64::from(closure)))]));
        let SheetMetalKind::CornerSeam { seam, .. } = &sheet(&result).kind else {
            panic!("expected a corner seam");
        };
        assert!(matches!(
            seam,
            CornerSeamForm::Native(name) if name.as_str() == expected
        ));
        assert!(matches!(
            option(&result, "corner_closure_code"),
            Some(NativeOption::Integer(Dimension::Literal(code))) if *code == i64::from(closure)
        ));
    }
}

#[test]
fn the_sizes_the_gap_and_the_angle_are_native_options() {
    let result = decode(&with(&[
        (180, Slot::Double(0.007)),
        (244, Slot::Dim(0.0005)),
        (364, Slot::Double(0.003)),
        (392, Slot::Double(0.6)),
        (420, Slot::Double(0.004)),
    ]));
    for (name, expected) in [
        ("corner_relief_size", 7.0),
        ("corner_gap", 0.5),
        ("corner_relief_offset", 3.0),
        ("corner_square_side", 4.0),
    ] {
        assert!(
            (length(&result, name) - expected).abs() <= EPS_VALUE,
            "{name}"
        );
    }
    let Some(NativeOption::Angle(Dimension::Literal(angle))) = option(&result, "corner_cut_angle")
    else {
        panic!("expected the cut angle");
    };
    assert!((angle.get() - 0.6).abs() <= EPS_VALUE);
    assert!(matches!(
        option(&result, "corner_relief_code"),
        Some(NativeOption::Integer(Dimension::Literal(107)))
    ));
}

#[test]
fn overlap_ratios_remain_dimensionless() {
    for expected in [0.0, 0.2, 0.6, 0.9] {
        let result = decode(&with(&[(272, Slot::Double(expected))]));
        let Some(NativeOption::Real(Dimension::Literal(value))) =
            option(&result, "corner_overlap_ratio")
        else {
            panic!("expected an overlap ratio");
        };
        assert!((value.get() - expected).abs() <= EPS_VALUE);
    }
}

#[test]
fn each_unreadable_slot_is_left_out_and_adds_a_loss() {
    let result = decode_with(&Operand::None, &[]);
    assert!(sheet(&result).native_options.is_empty());
    // The edge, two codes, four lengths, the overlap ratio and the angle.
    assert_eq!(unread(&result).len(), 9);
    assert!(matches!(
        relief(&result),
        CornerRelief::Native(name) if name.as_str() == "solidedge:corner-relief"
    ));
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(Unstated::Members)
    );
    assert!(messages(&result, "sheet-metal.corner-assumed").is_empty());
}

#[test]
fn a_corner_object_without_an_edge_adds_a_loss_that_names_it() {
    let result = decode_with(&Operand::BlankEdge, &COMPLETE);
    let found = unread(&result);
    let [message] = found.as_slice() else {
        panic!("expected one loss, found {found:?}");
    };
    assert!(message.contains("corner_edge"), "{message}");
    assert!(option(&result, "corner_edge").is_none());
}

#[test]
fn a_negative_length_adds_a_loss_that_names_it() {
    for (after, slot, name) in [
        (180, Slot::Double(-0.006), "corner_relief_size"),
        (244, Slot::Dim(-0.0008), "corner_gap"),
        (364, Slot::Double(-0.002), "corner_relief_offset"),
        (420, Slot::Double(-0.006), "corner_square_side"),
    ] {
        let result = decode(&with(&[(after, slot)]));
        let found = unread(&result);
        let [message] = found.as_slice() else {
            panic!("expected one loss, found {found:?}");
        };
        assert!(message.contains(name), "{message}");
        assert!(option(&result, name).is_none());
    }
}

#[test]
fn a_round_treatment_without_a_size_states_no_diameter() {
    let result = decode(&with(&[(180, Slot::Empty)]));
    assert!(matches!(
        relief(&result),
        CornerRelief::Round { diameter: None }
    ));
    assert_eq!(unread(&result).len(), 1);
}

#[test]
fn corner_parameters_are_independent_of_the_edge_direction() {
    let reference = decode(&COMPLETE);
    for direction in [[0.6, 0.0, 0.8], [0.0, 0.8, -0.6]] {
        let result = decode_with(&Operand::Edge(EdgeSpec { direction, ..EDGE }), &COMPLETE);
        assert_eq!(sheet(&result).kind, sheet(&reference).kind);
        for name in [
            "corner_closure_code",
            "corner_relief_code",
            "corner_relief_size",
            "corner_relief_offset",
            "corner_square_side",
            "corner_cut_angle",
            "corner_gap",
            "corner_overlap_ratio",
        ] {
            assert_eq!(option(&result, name), option(&reference, name), "{name}");
        }
    }
}
