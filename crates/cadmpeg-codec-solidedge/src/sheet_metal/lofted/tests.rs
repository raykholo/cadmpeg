// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::ops::swept::{Loft, SectionForm};
use cadmpeg_ir::design::options::{
    BodyForm, Boolean, CornerRound, NativeOption, Thickness, ThinWall, WallSide,
};
use cadmpeg_ir::design::selection::{PickTarget, Picks};

use crate::sketches::sketch_id;
use crate::test_support::loft::LOFT_SET;
use crate::test_support::lofted_flange::lofted_flange_document;
use crate::test_support::{Member2d, ProfileFrame, Slot};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const VERTEX_MAP: usize = 124;
const THICKNESS: usize = 152;
const SIDE: usize = 180;
const RADIUS: usize = 208;
const NEUTRAL_FACTOR: usize = 236;
const OPTION_CODE: usize = 264;

fn frame(height: f64) -> ProfileFrame {
    ProfileFrame {
        origin: [0.0, 0.0, height],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    }
}

/// An open chain of two lines with the leg length `leg`, in metres.
fn corner(leg: f64) -> Vec<Member2d> {
    vec![
        Member2d::Line([0.0, 0.0, leg, 0.0]),
        Member2d::Line([leg, 0.0, leg, leg]),
    ]
}

fn full_slots() -> Vec<(usize, Slot)> {
    vec![
        (THICKNESS, Slot::Double(0.002)),
        (SIDE, Slot::Double(2.0)),
        (RADIUS, Slot::Double(0.003)),
        (NEUTRAL_FACTOR, Slot::Double(0.4)),
        (OPTION_CODE, Slot::Double(57.0)),
    ]
}

fn with(after: usize, slot: Slot) -> Vec<(usize, Slot)> {
    let mut slots = full_slots();
    slots.retain(|(at, _)| *at != after);
    slots.push((after, slot));
    slots
}

fn decode_sections(second: Vec<Member2d>, slots: &[(usize, Slot)]) -> DecodeResult {
    decode_bytes(lofted_flange_document(
        2,
        &[(frame(0.0), corner(0.03)), (frame(0.05), second)],
        slots,
    ))
}

fn decode_bytes(bytes: Vec<u8>) -> DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn decode(slots: &[(usize, Slot)]) -> DecodeResult {
    decode_sections(corner(0.02), slots)
}

fn loft(result: &DecodeResult) -> &Loft {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Loft(loft) => loft,
        other => panic!("expected a loft, found {other:?}"),
    }
}

fn wall(result: &DecodeResult) -> &ThinWall {
    match &loft(result).output.body {
        Some(BodyForm::Thin(wall)) => wall,
        other => panic!("expected a thin wall, found {other:?}"),
    }
}

fn side(result: &DecodeResult) -> Option<WallSide> {
    match &wall(result).thickness {
        Thickness::OneSide { side, .. } => side.clone(),
        other => panic!("expected a one-sided wall, found {other:?}"),
    }
}

fn option<'a>(result: &'a DecodeResult, name: &str) -> Option<&'a NativeOption> {
    let key = format!("solidedge:{name}");
    loft(result)
        .native_options
        .iter()
        .find(|(stored, _)| stored.as_str() == key)
        .map(|(_, option)| option)
}

/// The messages of the losses with the local code `code`.
fn messages(result: &DecodeResult, code: &str) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .map(|loss| loss.message.clone())
        .collect()
}

fn design_errors(result: &DecodeResult) -> Vec<String> {
    let mut ir = result.ir().clone();
    ir.source = None;
    cadmpeg_ir::validate::validate_neutral(&ir)
        .unwrap()
        .findings
        .into_iter()
        .filter(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error)
        .map(|finding| finding.message)
        .collect()
}

#[test]
fn a_lofted_flange_is_a_thin_loft_through_both_sections() {
    let result = decode(&full_slots());
    let targets: Vec<_> = loft(&result)
        .sections
        .iter()
        .map(|section| {
            let SectionForm::Profile(profile) = &section.form else {
                panic!("expected a profile section");
            };
            let Picks::Named(picks) = &profile.picks else {
                panic!("expected a named profile");
            };
            picks.as_slice()[0].target.clone()
        })
        .collect();
    assert_eq!(
        targets,
        [
            PickTarget::Sketch(sketch_id(LOFT_SET + 1)),
            PickTarget::Sketch(sketch_id(LOFT_SET + 11)),
        ]
    );
    let Thickness::OneSide {
        value: Some(Dimension::Literal(thickness)),
        ..
    } = &wall(&result).thickness
    else {
        panic!("expected a stated thickness");
    };
    assert!((thickness.get() - 2.0).abs() <= EPS_VALUE);
    let Some(CornerRound::Round(Dimension::Literal(radius))) = &wall(&result).corner_round else {
        panic!("expected a corner radius");
    };
    assert!((radius.get() - 3.0).abs() <= EPS_VALUE);
    assert!(matches!(
        loft(&result).output.boolean,
        Some(Boolean::NewBody)
    ));
    assert_eq!(result.ir().design.features[0].unstated, None);
    assert_eq!(design_errors(&result), Vec::<String>::new());
}

#[test]
fn the_side_code_selects_the_left_or_the_right_of_the_sections() {
    for (code, expected) in [(1.0, WallSide::Left), (2.0, WallSide::Right)] {
        let result = decode(&with(SIDE, Slot::Double(code)));
        assert_eq!(side(&result), Some(expected));
        assert_eq!(
            messages(&result, "sheet-metal.lofted-flange-assumed").len(),
            1
        );
        assert_eq!(design_errors(&result), Vec::<String>::new());
    }
}

#[test]
fn the_fields_a_loft_cannot_hold_are_native_options_with_a_loss() {
    let result = decode(&full_slots());
    let Some(NativeOption::Real(Dimension::Literal(factor))) = option(&result, "neutral_factor")
    else {
        panic!("expected the neutral factor");
    };
    assert!((factor.get() - 0.4).abs() <= EPS_VALUE);
    assert!(matches!(
        option(&result, "option_code"),
        Some(NativeOption::Integer(Dimension::Literal(57)))
    ));
    assert!(messages(&result, "sheet-metal.lofted-flange-unread").is_empty());
    let losses = messages(&result, "sheet-metal.lofted-flange-not-transferred");
    assert_eq!(losses.len(), 1);
    assert!(losses[0].contains("neutral factor") && losses[0].contains("option code"));
}

#[test]
fn a_field_that_does_not_read_marks_the_feature_incomplete() {
    for (after, slot, name) in [
        (SIDE, Slot::Double(3.0), "thickness side"),
        (RADIUS, Slot::Double(0.0), "bend radius"),
        (NEUTRAL_FACTOR, Slot::Empty, "neutral factor"),
        (OPTION_CODE, Slot::Empty, "option code"),
    ] {
        let result = decode(&with(after, slot));
        assert_eq!(
            result.ir().design.features[0].unstated,
            Some(cadmpeg_ir::topology::Unstated::Members),
            "{name}"
        );
        let losses = messages(&result, "sheet-metal.lofted-flange-unread");
        assert_eq!(losses.len(), 1, "{name}");
        assert!(losses[0].contains(name), "{losses:?}");
        for loss in messages(&result, "sheet-metal.lofted-flange-not-transferred") {
            assert!(!loss.contains(name), "{loss}");
        }
        assert_eq!(design_errors(&result), Vec::<String>::new());
    }
}

#[test]
fn a_vertex_map_is_named_as_not_transferred() {
    let result = decode(&with(VERTEX_MAP, Slot::Double(0.0)));
    assert!(loft(&result).correspondence.is_none());
    let losses = messages(&result, "sheet-metal.lofted-flange-not-transferred");
    assert_eq!(losses.len(), 2);
    assert!(losses.iter().any(|loss| loss.contains("vertex map")));
    assert_eq!(result.ir().design.features[0].unstated, None);
    assert_eq!(design_errors(&result), Vec::<String>::new());
}

#[test]
fn a_flange_without_factor_and_code_reports_no_value_as_kept() {
    let slots = full_slots()
        .into_iter()
        .filter(|(at, _)| !matches!(*at, NEUTRAL_FACTOR | OPTION_CODE))
        .collect::<Vec<_>>();
    let result = decode(&slots);
    assert!(messages(&result, "sheet-metal.lofted-flange-not-transferred").is_empty());
    assert_eq!(
        messages(&result, "sheet-metal.lofted-flange-unread").len(),
        2
    );
}

#[test]
fn sections_without_a_common_side_keep_the_side_and_radius_native() {
    let reversed = vec![
        Member2d::Line([0.02, 0.02, 0.02, 0.0]),
        Member2d::Line([0.02, 0.0, 0.0, 0.0]),
    ];
    let closed = vec![
        Member2d::Line([0.0, 0.0, 0.02, 0.0]),
        Member2d::Line([0.02, 0.0, 0.02, 0.02]),
        Member2d::Line([0.02, 0.02, 0.0, 0.0]),
    ];
    let curved = vec![Member2d::Arc([0.0, 0.0, 0.02, 0.0, 1.0])];
    let unordered = vec![
        Member2d::Line([0.02, 0.0, 0.02, 0.02]),
        Member2d::Line([0.0, 0.0, 0.02, 0.0]),
    ];
    for (second, reason) in [
        (reversed, "one direction"),
        (closed, "closed"),
        (curved, "not a line"),
        (unordered, "head to tail"),
    ] {
        let result = decode_sections(second, &full_slots());
        assert_eq!(side(&result), None);
        assert_eq!(wall(&result).corner_round, None);
        assert!(matches!(
            option(&result, "thickness_side"),
            Some(NativeOption::Integer(Dimension::Literal(2)))
        ));
        assert!(matches!(
            option(&result, "inside_bend_radius"),
            Some(NativeOption::Length(_))
        ));
        assert!(messages(&result, "sheet-metal.lofted-flange-unread").is_empty());
        let losses = messages(&result, "sheet-metal.lofted-flange-not-transferred");
        assert!(
            losses.iter().any(|loss| loss.contains(reason)),
            "{losses:?}"
        );
        assert_eq!(
            result.ir().design.features[0].unstated,
            Some(cadmpeg_ir::topology::Unstated::Members)
        );
        assert_eq!(design_errors(&result), Vec::<String>::new());
    }
}

#[test]
fn a_section_whose_first_line_has_a_higher_key_states_no_side() {
    let words = |ids: [u32; 3]| ids.map(u32::to_le_bytes).concat();
    // Member count, then the identifiers of the second section.
    let (stored, swapped) = (words([2, 510, 511]), words([2, 511, 510]));
    let mut bytes = lofted_flange_document(
        2,
        &[
            (frame(0.0), corner(0.03)),
            (
                frame(0.05),
                vec![
                    Member2d::Line([0.02, 0.0, 0.02, 0.02]),
                    Member2d::Line([0.0, 0.0, 0.02, 0.0]),
                ],
            ),
        ],
        &full_slots(),
    );
    let found = bytes
        .windows(stored.len())
        .enumerate()
        .filter(|(_, window)| *window == stored)
        .map(|(at, _)| at)
        .collect::<Vec<_>>();
    assert_eq!(found.len(), 1);
    bytes[found[0]..found[0] + swapped.len()].copy_from_slice(&swapped);
    let result = decode_bytes(bytes);
    assert_eq!(side(&result), None);
    assert!(
        messages(&result, "sheet-metal.lofted-flange-not-transferred")
            .iter()
            .any(|loss| loss.contains("lowest object key"))
    );
    assert_eq!(design_errors(&result), Vec::<String>::new());
}

#[test]
fn a_flange_without_two_sections_or_a_thickness_stays_an_unresolved_loft() {
    let sections = [(frame(0.0), corner(0.03)), (frame(0.05), corner(0.02))];
    for bytes in [
        lofted_flange_document(2, &sections[..1], &full_slots()),
        lofted_flange_document(3, &sections, &full_slots()),
        lofted_flange_document(2, &sections, &with(THICKNESS, Slot::Double(0.0))),
        lofted_flange_document(2, &sections, &with(THICKNESS, Slot::Empty)),
    ] {
        let result = decode_bytes(bytes);
        let FeatureOperation::Unresolved {
            family: OperationFamily::Loft,
            native_options,
            ..
        } = &result.ir().design.features[0].definition.operation
        else {
            panic!("expected an unresolved loft");
        };
        assert!(native_options
            .keys()
            .any(|key| key.as_str() == "solidedge:profile"));
        assert_eq!(
            messages(&result, "sheet-metal.lofted-flange-unread").len(),
            1
        );
        assert_eq!(design_errors(&result), Vec::<String>::new());
    }
}
