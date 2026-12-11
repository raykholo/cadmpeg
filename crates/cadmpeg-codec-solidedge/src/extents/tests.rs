// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::f64::consts::{FRAC_PI_2, TAU};
use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection, Revolve};
use cadmpeg_ir::design::options::{Boolean, BooleanOp, SymmetricMeasure, Targets};
use cadmpeg_ir::design::selection::Picks;

use crate::test_support::{extent_document, Member2d, ProfileFrame, Slot, Slots};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre or radian value with the hand-computed
/// one.
const EPS_VALUE: f64 = 1e-9;

const EXTRUDE: &str = "JMProtrusionFunction";
const CUTOUT: &str = "JMCutoutFunction";
const REVOLVE: &str = "JMRevolvedProtrusionFunction";

/// A profile on the XY plane with normal +Z.
const XY: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};

/// A profile on the XZ plane with normal -Y; its local y axis is +Z.
const XZ: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, -1.0, 0.0],
    x_axis: [1.0, 0.0, 0.0],
};

fn decode(bytes: Vec<u8>) -> DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn codes(result: &DecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .map(|loss| loss.code.local_code().to_owned())
        .collect()
}

/// A square of side 10 mm on the profile plane.
fn square() -> Vec<Member2d> {
    vec![
        Member2d::Line([0.0, 0.0, 0.01, 0.0]),
        Member2d::Line([0.01, 0.0, 0.01, 0.01]),
        Member2d::Line([0.01, 0.01, 0.0, 0.01]),
        Member2d::Line([0.0, 0.01, 0.0, 0.0]),
    ]
}

/// A vertical segment 10 mm right of the local origin, 20 mm tall.
fn bar() -> Vec<Member2d> {
    vec![Member2d::Line([0.01, 0.0, 0.01, 0.02])]
}

fn extrusion(function: &str, kind: f64, side: f64, depth: Slot) -> DecodeResult {
    decode(extent_document(
        function,
        &XY,
        &square(),
        Slots {
            kind: Slot::Double(kind),
            side: Slot::Double(side),
            third: depth,
            angle: Slot::Empty,
        },
    ))
}

fn extrude_of(result: &DecodeResult) -> &Extrude {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Extrude(extrude) => extrude,
        other => panic!("expected an extrude, found {other:?}"),
    }
}

fn mm(limit: &Limit<cadmpeg_ir::scalar::Length>) -> f64 {
    match limit {
        Limit::Amount(Dimension::Literal(length)) => length.get(),
        other => panic!("expected a literal amount, found {other:?}"),
    }
}

fn reversed(extrude: &Extrude) -> bool {
    match &extrude.direction {
        Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(reversed)),
        }) => *reversed,
        other => panic!("expected a profile-normal direction, found {other:?}"),
    }
}

fn one_sided(extrude: &Extrude) -> &Limit<cadmpeg_ir::scalar::Length> {
    match extrude.span.as_ref().unwrap() {
        Span::Between { start, end } => {
            assert_eq!(**start, Limit::AtOrigin);
            end
        }
        other @ Span::Symmetric { .. } => panic!("expected a one-sided span, found {other:?}"),
    }
}

fn is_cut(extrude: &Extrude) -> bool {
    matches!(
        &extrude.output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets: Some(Targets::Selected(selection)),
        }) if selection.picks == Picks::Unread
    )
}

fn design_errors(result: &DecodeResult) -> Vec<String> {
    let mut ir = result.ir().clone();
    ir.source = None;
    cadmpeg_ir::validate::validate_neutral(&ir)
        .expect("validation runs")
        .findings
        .into_iter()
        .filter(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error)
        .map(|finding| finding.message)
        .collect()
}

#[test]
fn finite_extrusion_runs_along_the_normal() {
    let result = extrusion(EXTRUDE, 13.0, 2.0, Slot::Dim(0.01));
    let extrude = extrude_of(&result);
    assert!(!reversed(extrude));
    assert!((mm(one_sided(extrude)) - 10.0).abs() <= EPS_VALUE);
    assert_eq!(extrude.output.boolean, Some(Boolean::NewBody));
    let found = codes(&result);
    assert!(!found.contains(&"feature.operands-pending".to_owned()));
    assert!(!found.contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn decoded_extrusions_and_revolutions_pass_design_validation() {
    for function in [EXTRUDE, CUTOUT] {
        let result = extrusion(function, 13.0, 2.0, Slot::Dim(0.01));
        assert_eq!(design_errors(&result), Vec::<String>::new(), "{function}");
    }
    let result = revolution(2.0, Slot::Dim(TAU), [0.0; 3]);
    assert_eq!(design_errors(&result), Vec::<String>::new());
}

#[test]
fn depth_may_be_a_stored_number() {
    let result = extrusion(EXTRUDE, 13.0, 2.0, Slot::Double(0.02));
    assert!((mm(one_sided(extrude_of(&result))) - 20.0).abs() <= EPS_VALUE);
}

#[test]
fn side_one_reverses_the_extrusion() {
    let result = extrusion(EXTRUDE, 13.0, 1.0, Slot::Dim(0.01));
    let extrude = extrude_of(&result);
    assert!(reversed(extrude));
    assert!((mm(one_sided(extrude)) - 10.0).abs() <= EPS_VALUE);
}

#[test]
fn side_three_states_the_total_depth_symmetrically() {
    let result = extrusion(EXTRUDE, 13.0, 3.0, Slot::Dim(0.01));
    let extrude = extrude_of(&result);
    match extrude.span.as_ref().unwrap() {
        Span::Symmetric {
            amount: Some(Dimension::Literal(amount)),
            measure,
        } => {
            assert!((amount.get() - 10.0).abs() <= EPS_VALUE);
            assert_eq!(*measure, Some(SymmetricMeasure::Total));
        }
        other => panic!("expected a symmetric span, found {other:?}"),
    }
}

#[test]
fn through_all_cutout_cuts_through_all() {
    let result = extrusion(CUTOUT, 16.0, 2.0, Slot::Empty);
    let extrude = extrude_of(&result);
    assert_eq!(*one_sided(extrude), Limit::ThroughAll);
    assert!(is_cut(extrude));
}

#[test]
fn through_next_protrusion_ends_at_the_next_face() {
    let result = extrusion(EXTRUDE, 14.0, 2.0, Slot::Dim(0.005));
    let extrude = extrude_of(&result);
    assert_eq!(*one_sided(extrude), Limit::Next);
    assert!(!reversed(extrude));
}

#[test]
fn from_to_extent_stays_unresolved_with_its_kind() {
    let result = extrusion(EXTRUDE, 15.0, 2.0, Slot::Empty);
    let notes: Vec<_> = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == "feature.extent-unread")
        .collect();
    assert_eq!(notes.len(), 1);
    assert!(notes[0].message.contains("slot"), "{}", notes[0].message);
}

#[test]
fn finite_cutout_against_the_normal() {
    let result = extrusion(CUTOUT, 13.0, 1.0, Slot::Dim(0.004));
    let extrude = extrude_of(&result);
    assert!(reversed(extrude));
    assert!((mm(one_sided(extrude)) - 4.0).abs() <= EPS_VALUE);
    assert!(is_cut(extrude));
}

fn revolution(side: f64, angle: Slot, axis_point: [f64; 3]) -> DecodeResult {
    revolution_of(&bar(), side, angle, axis_point)
}

fn revolution_of(
    members: &[Member2d],
    side: f64,
    angle: Slot,
    axis_point: [f64; 3],
) -> DecodeResult {
    decode(extent_document(
        REVOLVE,
        &XZ,
        members,
        Slots {
            kind: Slot::Double(13.0),
            side: Slot::Double(side),
            third: Slot::Axis {
                point: axis_point,
                direction: [0.0, 0.0, 1.0],
            },
            angle,
        },
    ))
}

fn revolve_of(result: &DecodeResult) -> &Revolve {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Revolve(revolve) => revolve,
        other => panic!("expected a revolve, found {other:?}"),
    }
}

fn sweep(revolve: &Revolve) -> f64 {
    match revolve.span.as_ref().unwrap() {
        Span::Between { start, end } => {
            assert_eq!(**start, Limit::AtOrigin);
            match &**end {
                Limit::Amount(Dimension::Literal(angle)) => angle.get(),
                other => panic!("expected a literal angle, found {other:?}"),
            }
        }
        other @ Span::Symmetric { .. } => panic!("expected a span between limits, found {other:?}"),
    }
}

#[test]
fn full_turn_about_z_through_the_origin() {
    let result = revolution(2.0, Slot::Dim(TAU), [0.0; 3]);
    let revolve = revolve_of(&result);
    // The bar lies at +x of the axis. A positive turn about +Z moves it
    // towards +y, and the profile normal is -y, so the sweep is negative.
    assert!((sweep(revolve) + TAU).abs() <= EPS_VALUE);
    let axis = revolve.axis.as_ref().unwrap().resolved.as_ref().unwrap();
    assert!(axis.origin.get().x.abs() <= EPS_VALUE);
    assert!((cadmpeg_ir::math::Vector3::from(axis.direction).z - 1.0).abs() <= EPS_VALUE);
    assert!(!codes(&result).contains(&"feature.operands-pending".to_owned()));
}

#[test]
fn quarter_turn_sides_have_opposite_signs() {
    let towards = revolution(2.0, Slot::Dim(FRAC_PI_2), [0.0; 3]);
    let away = revolution(1.0, Slot::Double(FRAC_PI_2), [0.0; 3]);
    assert!((sweep(revolve_of(&towards)) + FRAC_PI_2).abs() <= EPS_VALUE);
    assert!((sweep(revolve_of(&away)) - FRAC_PI_2).abs() <= EPS_VALUE);
}

#[test]
fn axis_point_is_stated_in_millimetres_and_sets_the_sense() {
    // The axis stands at x = 20 mm, so the bar at x = 10 mm lies at -x of it
    // and the sense of a turn towards the normal reverses.
    let result = revolution(2.0, Slot::Dim(FRAC_PI_2), [0.02, 0.0, 0.0]);
    let revolve = revolve_of(&result);
    let axis = revolve.axis.as_ref().unwrap().resolved.as_ref().unwrap();
    assert!((axis.origin.get().x - 20.0).abs() <= EPS_VALUE);
    assert!((sweep(revolve) - FRAC_PI_2).abs() <= EPS_VALUE);
}

#[test]
fn symmetric_revolve_states_the_total_angle() {
    let result = revolution(3.0, Slot::Dim(FRAC_PI_2), [0.0; 3]);
    match revolve_of(&result).span.as_ref().unwrap() {
        Span::Symmetric {
            amount: Some(Dimension::Literal(amount)),
            measure,
        } => {
            assert!((amount.get() - FRAC_PI_2).abs() <= EPS_VALUE);
            assert_eq!(*measure, Some(SymmetricMeasure::Total));
        }
        other => panic!("expected a symmetric span, found {other:?}"),
    }
}

#[test]
fn profile_on_the_axis_stays_unresolved() {
    // The bar lies on the axis through x = 10 mm.
    let result = revolution(2.0, Slot::Dim(FRAC_PI_2), [0.01, 0.0, 0.0]);
    assert!(matches!(
        &result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved { native_options, .. }
            if native_options.keys().any(|key| key.as_str() == "solidedge:profile")
    ));
    assert!(codes(&result).contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn unknown_extent_kind_stays_unresolved_with_a_loss() {
    let result = extrusion(EXTRUDE, 99.0, 2.0, Slot::Dim(0.01));
    assert!(matches!(
        &result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved { native_options, .. }
            if native_options.keys().any(|key| key.as_str() == "solidedge:profile")
    ));
    let notes: Vec<_> = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == "feature.extent-unread")
        .collect();
    assert_eq!(notes.len(), 1);
    assert!(
        notes[0].message.contains("kind code is unsupported"),
        "{}",
        notes[0].message
    );
    assert!(codes(&result).contains(&"feature.operands-pending".to_owned()));
}

#[test]
fn unresolved_depth_slot_stays_unresolved() {
    let result = extrusion(EXTRUDE, 13.0, 2.0, Slot::Empty);
    assert!(matches!(
        &result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved { native_options, .. }
            if native_options.keys().any(|key| key.as_str() == "solidedge:profile")
    ));
    assert!(codes(&result).contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn arc_crossing_the_axis_between_its_ends_stays_unresolved() {
    // The arc is centred 10 mm right of the axis with radius 15 mm and runs
    // from 30 to 330 degrees. Both ends lie right of the axis; the arc
    // passes 5 mm left of it at 180 degrees.
    let arc = [Member2d::Arc([
        0.01,
        0.0,
        0.015,
        30_f64.to_radians(),
        330_f64.to_radians(),
    ])];
    let result = revolution_of(&arc, 2.0, Slot::Dim(FRAC_PI_2), [0.0; 3]);
    assert!(!matches!(
        &result.ir().design.features[0].definition.operation,
        FeatureOperation::Revolve(_)
    ));
    assert!(codes(&result).contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn arc_clear_of_the_axis_keeps_its_sense() {
    // The same arc 30 mm right of the axis stays right of it.
    let arc = [Member2d::Arc([
        0.03,
        0.0,
        0.015,
        30_f64.to_radians(),
        330_f64.to_radians(),
    ])];
    let result = revolution_of(&arc, 2.0, Slot::Dim(FRAC_PI_2), [0.0; 3]);
    assert!((sweep(revolve_of(&result)) + FRAC_PI_2).abs() <= EPS_VALUE);
}

#[test]
fn circle_crossing_the_axis_stays_unresolved() {
    // A 10 mm circle centred 9 mm right of the axis passes 1 mm left of it.
    let circle = [Member2d::Circle([0.009, 0.0, 0.01])];
    let result = revolution_of(&circle, 2.0, Slot::Dim(FRAC_PI_2), [0.0; 3]);
    assert!(codes(&result).contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn only_the_first_listed_feature_creates_a_body() {
    use crate::features::{Kind, Listed};
    let entry = |object, kind| Listed {
        object,
        kind,
        suppressed: None,
    };
    let listed = [
        entry(1, Kind::Other("CLSID_JMRefPlane".to_owned())),
        entry(2, Kind::Function(Some(EXTRUDE.to_owned()))),
        entry(3, Kind::Function(Some(EXTRUDE.to_owned()))),
    ];
    assert_eq!(super::first_feature(&listed), Some(2));
    assert_eq!(super::first_feature(&listed[..1]), None);
}

#[test]
fn a_first_cutout_keeps_its_cut() {
    let result = extrusion(CUTOUT, 13.0, 2.0, Slot::Dim(0.01));
    assert!(is_cut(extrude_of(&result)));
}

#[test]
fn through_all_cutout_side_six_assumes_both_sides() {
    let result = extrusion(CUTOUT, 16.0, 6.0, Slot::Empty);
    let extrude = extrude_of(&result);
    assert!(is_cut(extrude));
    assert!(!reversed(extrude));
    assert_eq!(
        extrude.span,
        Some(Span::Between {
            start: Box::new(Limit::ThroughAll),
            end: Box::new(Limit::ThroughAll),
        })
    );
    assert!(codes(&result).contains(&"feature.extent-side-assumed".to_owned()));
    assert!(!codes(&result).contains(&"feature.extent-unread".to_owned()));
}

#[test]
fn side_six_is_restricted_to_through_all_cutouts() {
    for (function, kind) in [(EXTRUDE, 16.0), (CUTOUT, 13.0), (CUTOUT, 14.0)] {
        let result = extrusion(function, kind, 6.0, Slot::Double(0.01));
        assert!(codes(&result).contains(&"feature.extent-unread".to_owned()));
        assert!(!codes(&result).contains(&"feature.extent-side-assumed".to_owned()));
    }
}

#[test]
fn keypoint_distance_reading() {
    for side in [2.0, 3.0] {
        let result = extrusion(EXTRUDE, 72.0, side, Slot::Keypoint(0.02));
        assert!(codes(&result)
            .iter()
            .any(|c| c == "feature.extent-keypoint-assumed"));
        match extrude_of(&result).span.as_ref().unwrap() {
            Span::Symmetric {
                amount: Some(Dimension::Literal(amount)),
                ..
            } => {
                assert_eq!(side, 3.0);
                assert!((amount.get() - 40.0).abs() < EPS_VALUE);
            }
            Span::Between { end, .. } => {
                assert_eq!(side, 2.0);
                assert!((mm(end) - 20.0).abs() < EPS_VALUE);
            }
            other => panic!("unexpected span {other:?}"),
        }
    }
    for (side, depth) in [(1.0, 0.02), (2.0, 0.0), (3.0, -0.02)] {
        let result = extrusion(CUTOUT, 72.0, side, Slot::Keypoint(depth));
        assert!(codes(&result).iter().any(|c| c == "feature.extent-unread"));
        assert!(!codes(&result)
            .iter()
            .any(|c| c == "feature.extent-keypoint-assumed"));
    }
}

#[test]
fn cutout_parameter_displacement() {
    use crate::psm::Object;
    for (count, expected) in [(1_u32, 0), (2, 20), (4, 60)] {
        let mut bytes = vec![0_u8; 100];
        bytes[64..68].copy_from_slice(&count.to_le_bytes());
        let object = Object {
            id: 1,
            bytes: &bytes,
            form: 0,
            flags: 0,
        };
        assert_eq!(
            super::extrude_slot_shift(&object, 0, true).unwrap(),
            expected
        );
        assert_eq!(
            super::extrude_slot_shift(&object, 0, false).unwrap(),
            expected
        );
    }
}

#[test]
fn displaced_cutout_depth() {
    for count in [2, 4] {
        let result = decode(crate::test_support::extrusion::displaced_extent_document(
            CUTOUT,
            &XY,
            &square(),
            Slots {
                kind: Slot::Double(13.0),
                side: Slot::Double(1.0),
                third: Slot::Dim(0.02),
                angle: Slot::Empty,
            },
            &[],
            count,
        ));
        let extrude = extrude_of(&result);
        assert!(reversed(extrude));
        let Some(Span::Between { end, .. }) = &extrude.span else {
            panic!("finite span required")
        };
        assert!((mm(end) - 20.0).abs() < EPS_VALUE);
        assert!(!codes(&result).iter().any(|c| c == "feature.extent-unread"));
    }
}

#[test]
fn limiting_planes_keep_slot_order_and_direction() {
    let result = decode(crate::test_support::extrusion::plane_extent_document(
        &XY,
        &square(),
    ));
    let extrude = extrude_of(&result);
    assert!(reversed(extrude));
    let Some(Span::Between { start, end }) = &extrude.span else {
        panic!("expected bounded span")
    };
    for (limit, expected) in [(start, 20.0), (end, -10.0)] {
        let Limit::ToPlane(plane) = limit.as_ref() else {
            panic!("expected plane target")
        };
        assert!((plane.resolved.as_ref().unwrap().origin.get().z - expected).abs() <= EPS_VALUE);
    }
}

#[test]
fn displaced_protrusion_depth() {
    let result = decode(crate::test_support::extrusion::displaced_extent_document(
        EXTRUDE,
        &XY,
        &square(),
        Slots {
            kind: Slot::Double(13.0),
            side: Slot::Double(2.0),
            third: Slot::Dim(0.02),
            angle: Slot::Empty,
        },
        &[],
        2,
    ));
    assert!((mm(one_sided(extrude_of(&result))) - 20.0).abs() <= EPS_VALUE);
}

#[test]
fn through_all_cutout_side_six_reads_both_sides_with_a_loss() {
    let result = extrusion(CUTOUT, 16.0, 6.0, Slot::Empty);
    assert!(matches!(
        extrude_of(&result).span.as_ref().unwrap(),
        Span::Between { start, end }
            if matches!(start.as_ref(), Limit::ThroughAll)
                && matches!(end.as_ref(), Limit::ThroughAll)
    ));
    assert_eq!(
        codes(&result)
            .iter()
            .filter(|code| code.as_str() == "feature.extent-side-assumed")
            .count(),
        1
    );
}

#[test]
fn construction_curves_do_not_precede_the_first_body_feature() {
    use crate::features::{Kind, Listed};
    let listed = [
        "JMSketch3DFeatureRecompute",
        "SEDerivedCurveAssocFunction",
        EXTRUDE,
    ]
    .into_iter()
    .enumerate()
    .map(|(i, function)| Listed {
        object: i as u32 + 1,
        kind: Kind::Function(Some(function.to_owned())),
        suppressed: None,
    })
    .collect::<Vec<_>>();
    assert_eq!(super::first_feature(&listed), Some(3));
}

#[test]
fn oblique_limiting_planes_keep_their_geometry_carriers() {
    use cadmpeg_ir::design::selection::Picks;
    use cadmpeg_ir::geometry::InlineSurface;
    let normal = [0.6, 0.0, 0.8];
    let result = decode(
        crate::test_support::extrusion::plane_extent_document_with_normal(&XY, &square(), normal),
    );
    let Some(Span::Between { start, end }) = &extrude_of(&result).span else {
        panic!("expected bounded span")
    };
    for (limit, expected) in [(start, -10.0), (end, 20.0)] {
        let Limit::ToGeometry { target, .. } = limit.as_ref() else {
            panic!("expected geometry target")
        };
        let Picks::Named(picks) = &target.picks else {
            panic!("expected plane pick")
        };
        let Some(InlineSurface::Plane(plane)) = picks.as_slice()[0]
            .witness
            .as_ref()
            .unwrap()
            .surface
            .as_ref()
        else {
            panic!("expected plane carrier")
        };
        assert!((plane.origin().get().z - expected).abs() <= EPS_VALUE);
    }
}

#[test]
fn revolved_cutout_cuts_with_the_stored_axis_and_angle() {
    let result = decode(extent_document(
        "JMRevolvedCutoutFunction",
        &XZ,
        &bar(),
        Slots {
            kind: Slot::Double(13.0),
            side: Slot::Double(2.0),
            third: Slot::Axis {
                point: [0.0; 3],
                direction: [0.0, 0.0, 1.0],
            },
            angle: Slot::Double(TAU),
        },
    ));
    let revolve = revolve_of(&result);
    assert!(matches!(
        &revolve.output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets: Some(cadmpeg_ir::design::options::Targets::Selected(selection)),
        }) if selection.picks == cadmpeg_ir::design::selection::Picks::Unread
    ));
    assert!((sweep(revolve).abs() - TAU).abs() <= EPS_VALUE);
}

#[test]
fn early_full_revolution_has_no_angle_operand() {
    use crate::psm::{Cluster, SpaceMap, TypeTable};
    use crate::test_support::{cluster_and_map, part_body, type_table, Object};
    let mut body = part_body(REVOLVE);
    let end = body.len();
    body.resize(end + 216, 0);
    for (at, id) in [(100, 400_u32), (128, 401), (184, 402)] {
        body[end + at..end + at + 4].copy_from_slice(&id.to_le_bytes());
    }
    let mut axis = vec![0; 61 - 8];
    axis[12 - 8] = 3;
    axis[53 - 8..61 - 8].copy_from_slice(&1_f64.to_le_bytes());
    let objects = [
        Object {
            id: 10,
            form: 0,
            flags: 0x2000,
            body,
        },
        Object {
            id: 400,
            form: 1,
            flags: 0x2000,
            body: 17_f64.to_le_bytes().to_vec(),
        },
        Object {
            id: 401,
            form: 1,
            flags: 0x2000,
            body: 2_f64.to_le_bytes().to_vec(),
        },
        Object {
            id: 402,
            form: 2,
            flags: 0x2000,
            body: axis,
        },
    ];
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let table = type_table(
        &["PartObject", "Double Value Object", "ReferenceAxisObject"],
        &[],
    );
    let types = TypeTable::parse(&table).unwrap();
    let base = revolution(2.0, Slot::Double(TAU), [0.0; 3]);
    let profile = super::profile_of(base.ir(), &crate::features::feature_id(10)).unwrap();
    let operation = super::revolve(
        &cluster,
        &types,
        &cluster.object(10).unwrap(),
        end + 8,
        Some(&profile),
        false,
    )
    .unwrap();
    let FeatureOperation::Revolve(revolve) = operation else {
        panic!("expected revolve")
    };
    assert!((sweep(&revolve) + TAU).abs() <= EPS_VALUE);
    let operation = super::revolve(
        &cluster,
        &types,
        &cluster.object(10).unwrap(),
        end + 8,
        None,
        true,
    )
    .unwrap();
    let FeatureOperation::Revolve(revolve) = operation else {
        panic!("expected revolve")
    };
    assert!(matches!(
        revolve.profile.picks,
        cadmpeg_ir::design::selection::Picks::Unread
    ));
    assert!((sweep(&revolve) - TAU).abs() <= EPS_VALUE);
    assert!(matches!(
        &revolve.output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets: Some(cadmpeg_ir::design::options::Targets::Selected(selection)),
        }) if selection.picks == cadmpeg_ir::design::selection::Picks::Unread
    ));
    assert_eq!(revolve.native_options.len(), 2);
    let mut partial = Vec::from(objects);
    partial[1].body = 13_f64.to_le_bytes().to_vec();
    partial[0].body[end + 212..end + 216].copy_from_slice(&403_u32.to_le_bytes());
    partial.push(Object {
        id: 403,
        form: 1,
        flags: 0x2000,
        body: FRAC_PI_2.to_le_bytes().to_vec(),
    });
    let (bytes, map) = cluster_and_map(&partial);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let operation = super::revolve(
        &cluster,
        &types,
        &cluster.object(10).unwrap(),
        end + 8,
        None,
        true,
    )
    .unwrap();
    let FeatureOperation::Revolve(revolve) = operation else {
        panic!("expected revolve")
    };
    assert!(revolve.span.is_none());
    assert!(revolve.native_options.iter().any(|(key, value)| key.as_str() == "solidedge:sweep-angle"
        && matches!(value, cadmpeg_ir::design::options::NativeOption::Angle(Dimension::Literal(angle)) if (angle.get() - FRAC_PI_2).abs() <= EPS_VALUE)));
}

#[test]
fn early_through_all_cut_retains_an_unmapped_side() {
    use crate::psm::{Cluster, SpaceMap, TypeTable};
    use crate::test_support::{cluster_and_map, part_body, type_table, Object};
    let mut body = part_body(CUTOUT);
    let end = body.len();
    body.resize(end + 132, 0);
    body[end + 100..end + 104].copy_from_slice(&400_u32.to_le_bytes());
    body[end + 128..end + 132].copy_from_slice(&401_u32.to_le_bytes());
    let objects = [
        Object {
            id: 10,
            form: 0,
            flags: 0x2000,
            body,
        },
        Object {
            id: 400,
            form: 1,
            flags: 0x2000,
            body: 16_f64.to_le_bytes().to_vec(),
        },
        Object {
            id: 401,
            form: 1,
            flags: 0x2000,
            body: 6_f64.to_le_bytes().to_vec(),
        },
    ];
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let table = type_table(&["PartObject", "Double Value Object"], &[]);
    let types = TypeTable::parse(&table).unwrap();
    let base = extrusion(EXTRUDE, 13.0, 2.0, Slot::Double(0.025));
    let profile = super::profile_of(base.ir(), &crate::features::feature_id(10)).unwrap();
    let operation = super::early_extrude(
        &cluster,
        &types,
        &cluster.object(10).unwrap(),
        end + 8,
        true,
        false,
        &profile,
    )
    .unwrap();
    let FeatureOperation::Extrude(extrude) = operation else {
        panic!("expected cutout")
    };
    assert!(extrude.span.is_none());
    assert!(matches!(
        extrude.direction,
        Some(ExtrudeDirection::ProfileNormal { reversed: None })
    ));
    assert!(is_cut(&extrude));
    assert!(extrude
        .native_options
        .iter()
        .any(|(key, value)| key.as_str() == "solidedge:side"
            && *value
                == cadmpeg_ir::design::options::NativeOption::Integer(Dimension::Literal(6))));
}
