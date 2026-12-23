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

use crate::loss::SolidEdgeLossCode;
use crate::sketches::sketch_id;
use crate::test_support::loft::{lofted_flange_document, LOFT_SET};
use crate::test_support::{Member2d, ProfileFrame};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const UNREAD: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalLoftedFlangeUnread;
const ASSUMED: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalLoftedFlangeAssumed;
const NOT_TRANSFERRED: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalLoftedFlangeNotTransferred;

/// The slots of §15.8, without the section list.
const THICKNESS: (usize, f64) = (112, 0.002);
const RIGHT: (usize, f64) = (140, 2.0);
const RADIUS: (usize, f64) = (168, 0.003);
const NEUTRAL: (usize, f64) = (196, 0.33);
const OPTION: (usize, f64) = (224, 57.0);
const SLOTS: [(usize, f64); 5] = [THICKNESS, RIGHT, RADIUS, NEUTRAL, OPTION];

type Section = (ProfileFrame, Vec<Member2d>);

/// A section on the plane z = `height` metres, normal +Z.
fn frame(height: f64) -> ProfileFrame {
    ProfileFrame {
        origin: [0.0, 0.0, height],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    }
}

/// An open profile of two lines that starts at the origin.
fn corner(size: f64) -> Vec<Member2d> {
    vec![
        Member2d::Line([0.0, 0.0, size, 0.0]),
        Member2d::Line([size, 0.0, size, size]),
    ]
}

fn two_sections() -> Vec<Section> {
    vec![(frame(0.0), corner(0.05)), (frame(0.1), corner(0.03))]
}

fn decode_form(sections: &[Section], slots: &[(usize, f64)], legacy: bool) -> DecodeResult {
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(lofted_flange_document(sections, slots, legacy)),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn decode(sections: &[Section], slots: &[(usize, f64)]) -> DecodeResult {
    decode_form(sections, slots, false)
}

/// The slots with the one at `after` replaced, or left out for `None`.
fn with(after: usize, value: Option<f64>) -> Vec<(usize, f64)> {
    SLOTS
        .into_iter()
        .filter_map(|(at, stored)| {
            if at == after {
                value.map(|value| (at, value))
            } else {
                Some((at, stored))
            }
        })
        .collect()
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

fn local_codes(codes: &[SolidEdgeLossCode]) -> Vec<String> {
    codes
        .iter()
        .map(|code| code.note("").code.local_code().to_owned())
        .collect()
}

fn unread_message(result: &DecodeResult) -> String {
    result
        .report()
        .losses
        .iter()
        .find(|loss| loss.code == UNREAD.note("").code)
        .map(|loss| loss.message.clone())
        .unwrap()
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
        other => panic!("expected a one-sided thickness, found {other:?}"),
    }
}

fn option<'a>(result: &'a DecodeResult, name: &str) -> Option<&'a NativeOption> {
    let key = format!("solidedge:{name}");
    loft(result)
        .native_options
        .iter()
        .find_map(|(k, value)| (k.as_str() == key).then_some(value))
}

fn assert_unresolved(result: &DecodeResult, reason: &str) {
    assert!(matches!(
        result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved {
            family: OperationFamily::SheetMetal,
            ..
        }
    ));
    assert_eq!(codes(result), local_codes(&[UNREAD]));
    let message = unread_message(result);
    assert!(message.contains(reason), "{message}");
}

#[test]
fn a_lofted_flange_is_a_thin_loft_through_its_sections() {
    for legacy in [false, true] {
        let result = decode_form(&two_sections(), &SLOTS, legacy);
        let stated = loft(&result);
        let picks: Vec<_> = stated
            .sections
            .iter()
            .map(|section| {
                let SectionForm::Profile(profile) = &section.form else {
                    panic!("expected a profile section");
                };
                let Picks::Named(members) = &profile.picks else {
                    panic!("expected a named selection");
                };
                members.as_slice()[0].target.clone()
            })
            .collect();
        assert_eq!(
            picks,
            [
                PickTarget::Sketch(sketch_id(LOFT_SET + 1)),
                PickTarget::Sketch(sketch_id(LOFT_SET + 11)),
            ]
        );
        assert!(matches!(stated.output.boolean, Some(Boolean::NewBody)));
        let Thickness::OneSide {
            value: Some(Dimension::Literal(thickness)),
            side: Some(WallSide::Right),
        } = &wall(&result).thickness
        else {
            panic!("expected a thickness on the right");
        };
        assert!((thickness.get() - 2.0).abs() <= EPS_VALUE);
        let Some(CornerRound::Round(Dimension::Literal(radius))) = &wall(&result).corner_round
        else {
            panic!("expected round corners");
        };
        assert!((radius.get() - 3.0).abs() <= EPS_VALUE);
        assert_eq!(result.ir().design.features[0].unstated, None);
        assert_eq!(codes(&result), local_codes(&[NOT_TRANSFERRED]));
    }
}

#[test]
fn the_neutral_factor_and_the_option_code_are_native_options() {
    let result = decode(&two_sections(), &SLOTS);
    let Some(NativeOption::Real(Dimension::Literal(factor))) = option(&result, "neutral_factor")
    else {
        panic!("expected the neutral factor");
    };
    assert!((factor.get() - 0.33).abs() <= EPS_VALUE);
    assert_eq!(
        option(&result, "lofted_flange_option_code"),
        Some(&NativeOption::Integer(Dimension::Literal(57)))
    );
}

#[test]
fn a_third_section_moves_the_slots_by_one_entry() {
    let mut sections = two_sections();
    sections.push((frame(0.2), corner(0.04)));
    let result = decode(&sections, &SLOTS);
    assert_eq!(loft(&result).sections.len(), 3);
    assert_eq!(codes(&result), local_codes(&[NOT_TRANSFERRED]));
}

#[test]
fn side_one_is_the_left_of_the_walk() {
    let result = decode(&two_sections(), &with(140, Some(1.0)));
    assert_eq!(side(&result), Some(WallSide::Left));
    assert_eq!(option(&result, "thickness_side"), None);
}

#[test]
fn a_walk_that_the_section_lines_do_not_settle_is_an_assumption() {
    let line = |[a, b]: [[f64; 2]; 2]| Member2d::Line([a[0], a[1], b[0], b[1]]);
    let [a, b, c, d] = [[0.0, 0.0], [0.03, 0.0], [0.03, 0.03], [0.06, 0.03]];
    let arc = Member2d::Arc([0.03, 0.01, 0.01, -std::f64::consts::FRAC_PI_2, 0.0]);
    for (members, expected) in [
        // The first line is stored against the walk.
        (vec![line([b, a]), line([b, c])], WallSide::Left),
        // The first line lies inside the chain, and the walk goes towards its
        // stored start.
        (
            vec![line([b, c]), line([c, d]), line([a, b])],
            WallSide::Left,
        ),
        (
            vec![line([c, b]), line([c, d]), line([a, b])],
            WallSide::Left,
        ),
        // The only line gives the walk.
        (vec![line([a, b])], WallSide::Right),
        (vec![line([a, b]), arc], WallSide::Right),
    ] {
        let result = decode(
            &[(frame(0.0), members.clone()), (frame(0.1), members)],
            &SLOTS,
        );
        assert_eq!(side(&result), Some(expected));
        assert_eq!(codes(&result)[0], local_codes(&[ASSUMED])[0]);
    }
}

#[test]
fn a_loft_against_the_first_sketch_normal_assumes_its_side() {
    let result = decode(
        &[(frame(0.1), corner(0.05)), (frame(0.0), corner(0.03))],
        &SLOTS,
    );
    assert_eq!(side(&result), Some(WallSide::Right));
    assert_eq!(codes(&result), local_codes(&[ASSUMED, NOT_TRANSFERRED]));
}

#[test]
fn sections_that_state_opposite_sides_leave_the_side_unstated() {
    let reversed = vec![
        Member2d::Line([0.03, 0.0, 0.0, 0.0]),
        Member2d::Line([0.03, 0.0, 0.03, 0.03]),
    ];
    let result = decode(
        &[(frame(0.0), corner(0.05)), (frame(0.1), reversed)],
        &SLOTS,
    );
    assert_eq!(side(&result), None);
    assert!(result.ir().design.features[0].unstated.is_some());
    assert!(unread_message(&result).contains("opposite directions"));
}

#[test]
fn a_section_sketch_with_the_opposite_normal_leaves_the_side_unstated() {
    let below = ProfileFrame {
        normal: [0.0, 0.0, -1.0],
        ..frame(0.1)
    };
    // The local y axis of this frame is -Y, so these lines run as `corner`
    // runs in model space.
    let mirrored = vec![
        Member2d::Line([0.0, 0.0, 0.03, 0.0]),
        Member2d::Line([0.03, 0.0, 0.03, -0.03]),
    ];
    let result = decode(&[(frame(0.0), corner(0.05)), (below, mirrored)], &SLOTS);
    assert_eq!(side(&result), None);
    assert!(unread_message(&result).contains("sketch normals"));
    assert_eq!(
        option(&result, "thickness_side"),
        Some(&NativeOption::Integer(Dimension::Literal(2)))
    );
    assert_eq!(codes(&result), local_codes(&[NOT_TRANSFERRED, UNREAD]));
}

#[test]
fn sections_that_walk_opposite_ways_leave_the_side_unstated() {
    // Each first line is stored along its walk, so the side labels agree.
    let turned = vec![
        Member2d::Line([0.03, 0.03, 0.03, 0.0]),
        Member2d::Line([0.03, 0.0, 0.0, 0.0]),
    ];
    let result = decode(&[(frame(0.0), corner(0.05)), (frame(0.1), turned)], &SLOTS);
    assert_eq!(side(&result), None);
    assert!(unread_message(&result).contains("walks along the sections"));
}

#[test]
fn an_unknown_side_value_leaves_the_side_unstated() {
    let result = decode(&two_sections(), &with(140, Some(3.0)));
    assert_eq!(side(&result), None);
    assert_eq!(codes(&result), local_codes(&[NOT_TRANSFERRED, UNREAD]));
}

#[test]
fn a_section_with_an_arc_keeps_the_bend_radius_as_a_native_option() {
    let arc = vec![
        Member2d::Line([0.0, 0.0, 0.03, 0.0]),
        Member2d::Arc([0.03, 0.01, 0.01, -std::f64::consts::FRAC_PI_2, 0.0]),
    ];
    let result = decode(&[(frame(0.0), arc), (frame(0.1), corner(0.03))], &SLOTS);
    assert_eq!(wall(&result).corner_round, None);
    let Some(NativeOption::Length(Dimension::Literal(radius))) =
        option(&result, "inside_bend_radius")
    else {
        panic!("expected the bend radius");
    };
    assert!((radius.get() - 3.0).abs() <= EPS_VALUE);
    assert!(unread_message(&result).contains("open chain of lines"));
}

#[test]
fn a_closed_section_states_no_side_and_no_round_corners() {
    let closed = vec![
        Member2d::Line([0.0, 0.0, 0.03, 0.0]),
        Member2d::Line([0.03, 0.0, 0.03, 0.03]),
        Member2d::Line([0.03, 0.03, 0.0, 0.0]),
    ];
    let result = decode(&[(frame(0.0), closed), (frame(0.1), corner(0.03))], &SLOTS);
    assert_eq!(side(&result), None);
    assert_eq!(wall(&result).corner_round, None);
    assert_eq!(
        codes(&result),
        local_codes(&[NOT_TRANSFERRED, UNREAD, UNREAD])
    );
}

#[test]
fn a_radius_that_is_not_positive_leaves_the_corners_unstated() {
    let result = decode(&two_sections(), &with(168, Some(0.0)));
    assert_eq!(wall(&result).corner_round, None);
    assert!(unread_message(&result).contains("bend radius"));
}

#[test]
fn a_missing_native_field_adds_a_loss_that_names_it() {
    for (after, name) in [(196, "neutral factor"), (224, "option code")] {
        let result = decode(&two_sections(), &with(after, None));
        assert!(unread_message(&result).contains(name));
    }
}

#[test]
fn a_flange_without_a_readable_thickness_stays_unresolved() {
    for value in [None, Some(0.0), Some(-0.002), Some(f64::NAN)] {
        let result = decode(&two_sections(), &with(112, value));
        assert_unresolved(&result, "thickness");
    }
}

#[test]
fn a_flange_with_one_section_stays_unresolved() {
    let result = decode(&[(frame(0.0), corner(0.05))], &SLOTS);
    assert_unresolved(&result, "1 section profile(s)");
}
