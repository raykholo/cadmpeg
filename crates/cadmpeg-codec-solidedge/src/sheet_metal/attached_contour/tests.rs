// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sheet_metal::{
    BendSpec, FlangeWidth, RadiusSide, ReliefShape, SheetMetal, SheetMetalKind,
};
use cadmpeg_ir::design::options::{NativeOption, Thickness, WallSide};
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::topology::Unstated;

use crate::loss::SolidEdgeLossCode;
use crate::test_support::{
    attached_contour_document, related_contour_document, variable_table, AttachedContour, EdgeSpec,
    Member2d, ProfileFrame, Slot,
};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const UNREAD: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalContourFlangeUnread;
const NATIVE: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalBendValueUnstated;
const ASSUMED: SolidEdgeLossCode = SolidEdgeLossCode::SheetMetalContourFlangeAttachmentAssumed;

/// A profile plane whose normal is -Y and whose second axis is +Z.
const XZ: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, -1.0, 0.0],
    x_axis: [1.0, 0.0, 0.0],
};

/// The edge along +Y from the profile start.
const FIRST: EdgeSpec = EdgeSpec {
    start: [0.0, 0.0, 0.0],
    direction: [0.0, 1.0, 0.0],
    length: 0.05,
};
const SECOND: EdgeSpec = EdgeSpec {
    start: [0.04, 0.0, 0.0],
    direction: [-1.0, 0.0, 0.0],
    length: 0.04,
};
const THIRD: EdgeSpec = EdgeSpec {
    start: [0.0, 0.05, 0.0],
    direction: [1.0, 0.0, 0.0],
    length: 0.04,
};

fn upright() -> [Member2d; 1] {
    [Member2d::Line([0.0, 0.0, 0.0, 0.03])]
}

fn slots() -> Vec<(usize, Slot)> {
    vec![
        (124, Slot::Double(3.0)),
        (152, Slot::Double(0.002)),
        (180, Slot::Double(14.0)),
        (208, Slot::Double(2.0)),
        (264, Slot::Double(0.001)),
        (292, Slot::Double(0.33)),
        (348, Slot::Double(51.0)),
        (376, Slot::Double(0.004)),
        (404, Slot::Double(0.005)),
        (432, Slot::Double(56.0)),
        (460, Slot::Double(44.0)),
        (828, Slot::Double(175.0)),
        (912, Slot::Double(0.0)),
        (940, Slot::Double(0.0035)),
        (968, Slot::Double(0.006)),
    ]
}

#[test]
fn an_own_bend_method_selects_the_value_that_is_stated() {
    let names = ["neutral_factor", "bend_deduction", "bend_allowance"];
    for (method, stored) in [(0, 0.0), (1, 1.0), (2, 2.0)] {
        let result = decode_slots(&with(912, Slot::Double(stored)));
        assert_eq!(option(&result, "bend_method"), Some(&integer(method)));
        for (index, name) in (0..).zip(names) {
            assert_eq!(option(&result, name).is_some(), index == method, "{name}");
        }
        match option(&result, names[usize::try_from(method).unwrap()]).unwrap() {
            NativeOption::Real(Dimension::Literal(factor)) => {
                assert_eq!(method, 0);
                assert!((factor.get() - 0.33).abs() <= EPS_VALUE);
            }
            NativeOption::Length(Dimension::Literal(length)) => {
                let expected = if method == 1 { 3.5 } else { 6.0 };
                assert!((length.get() - expected).abs() <= EPS_VALUE);
            }
            other => panic!("expected a literal value, found {other:?}"),
        }
        assert_eq!(count(&result, NATIVE), 1);
        assert_eq!(result.ir().design.features[0].unstated, None);
    }
}

#[test]
fn an_unread_bend_method_keeps_the_neutral_factor() {
    let result = decode_slots(&with(912, Slot::Double(7.0)));
    assert!(option(&result, "bend_method").is_none());
    assert!(option(&result, "neutral_factor").is_some());
    assert_eq!(count(&result, UNREAD), 1);
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(Unstated::Members)
    );
}

#[test]
fn a_flange_that_names_no_bend_method_keeps_the_neutral_factor() {
    // Without a rule, the empty slot charges no loss.
    let result = decode_slots(&with(912, Slot::Empty));
    assert!(option(&result, "bend_method").is_none());
    assert!(option(&result, "neutral_factor").is_some());
    assert_eq!((count(&result, UNREAD), count(&result, NATIVE)), (0, 0));
    assert_eq!(result.ir().design.features[0].unstated, None);
}

#[test]
fn a_bend_method_and_value_that_follow_the_document_leave_the_rule_to_govern() {
    let relief = [(376, WIDTH_VARIABLE), (404, LENGTH_VARIABLE)];
    let related =
        |method: &[(usize, u32)]| decode_related(0.001, 0.0, &[&relief[..], method].concat());
    let result = related(&[(292, 1008), (912, 1013)]);
    assert!(option(&result, "bend_method").is_none());
    assert!(option(&result, "neutral_factor").is_none());
    assert_eq!((count(&result, UNREAD), count(&result, NATIVE)), (0, 0));

    // The method follows the document and the factor does not.
    let result = related(&[(912, 1013)]);
    assert_eq!(option(&result, "bend_method"), Some(&integer(0)));
    assert!(option(&result, "neutral_factor").is_some());
    assert_eq!((count(&result, UNREAD), count(&result, NATIVE)), (0, 1));
}

/// The native option `solidedge:{name}`.
fn option<'a>(result: &'a DecodeResult, name: &str) -> Option<&'a NativeOption> {
    let key = format!("solidedge:{name}");
    sheet(result)
        .native_options
        .iter()
        .find(|(k, _)| k.as_str() == key)
        .map(|(_, value)| value)
}

fn integer(value: i64) -> NativeOption {
    NativeOption::Integer(Dimension::Literal(value))
}

fn with(after: usize, slot: Slot) -> Vec<(usize, Slot)> {
    let mut slots = slots();
    slots.retain(|(at, _)| *at != after);
    slots.push((after, slot));
    slots
}

fn decode(spec: &AttachedContour<'_>) -> DecodeResult {
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(attached_contour_document(spec)),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn decode_slots(slots: &[(usize, Slot)]) -> DecodeResult {
    decode(&AttachedContour {
        frame: &XZ,
        members: &upright(),
        first: &[FIRST],
        on_plane: false,
        more: &[],
        slots,
    })
}

fn sheet(result: &DecodeResult) -> &SheetMetal {
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected a sheet-metal operation");
    };
    sheet
}

/// The edge count, the width, the thickness and the bend of the flange.
fn flange(result: &DecodeResult) -> (usize, Option<&FlangeWidth>, Option<&Thickness>, &BendSpec) {
    let SheetMetalKind::ContourFlange {
        edges: Some(edges),
        width,
        extent: None,
        thickness,
        bend,
        ..
    } = &sheet(result).kind
    else {
        panic!("expected an attached contour flange");
    };
    let Picks::Named(picks) = &edges.picks else {
        panic!("expected named edges");
    };
    (
        picks.as_slice().len(),
        width.as_ref(),
        thickness.as_ref(),
        bend,
    )
}

fn side(result: &DecodeResult) -> Option<&WallSide> {
    let Some(Thickness::OneSide {
        value: Some(Dimension::Literal(value)),
        side,
    }) = flange(result).2
    else {
        panic!("expected a one-sided thickness");
    };
    assert!((value.get() - 2.0).abs() <= EPS_VALUE);
    side.as_ref()
}

fn count(result: &DecodeResult, code: SolidEdgeLossCode) -> usize {
    let code = code.note(String::new()).code;
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == code)
        .count()
}

#[test]
fn an_attached_contour_flange_states_its_edges_thickness_bend_and_relief() {
    let members = upright();
    let slots = slots();
    let result = decode(&AttachedContour {
        frame: &XZ,
        members: &members,
        first: &[FIRST],
        on_plane: false,
        more: &[SECOND, THIRD],
        slots: &slots,
    });
    let (edges, width, _, bend) = flange(&result);
    assert_eq!(edges, 3);
    assert_eq!(width, Some(&FlangeWidth::Full));
    assert_eq!(side(&result), Some(&WallSide::Right));
    let Some(Dimension::Literal(radius)) = &bend.radius else {
        panic!("expected a literal bend radius");
    };
    assert!((radius.get() - 1.0).abs() <= EPS_VALUE);
    assert_eq!(bend.radius_side, Some(RadiusSide::Inside));
    let relief = bend.relief.as_ref().unwrap();
    assert!(matches!(&relief.shape, Some(ReliefShape::Native(name)) if name.as_str() == "square"));
    let Some(Dimension::Literal(relief_width)) = &relief.width else {
        panic!("expected a literal relief width");
    };
    let Some(Dimension::Literal(depth)) = &relief.depth else {
        panic!("expected a literal relief depth");
    };
    assert!((relief_width.get() - 4.0).abs() <= EPS_VALUE);
    assert!((depth.get() - 5.0).abs() <= EPS_VALUE);
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 2));
    assert_eq!(result.ir().design.features[0].unstated, None);
    let codes = &sheet(&result).native_options;
    for (name, expected) in [
        ("extent_kind", 14),
        ("thickness_side", 3),
        ("projection_side", 2),
    ] {
        let key = format!("solidedge:{name}");
        let option = codes.iter().find(|(k, _)| k.as_str() == key).unwrap().1;
        assert_eq!(
            option,
            &NativeOption::Integer(Dimension::Literal(expected)),
            "{name}"
        );
    }
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn another_extent_kind_states_no_width() {
    let mut slots = with(180, Slot::Double(13.0));
    slots.push((236, Slot::Dim(0.02)));
    let result = decode_slots(&slots);
    assert_eq!(flange(&result).1, None);
    assert_eq!(count(&result, UNREAD), 1);
    assert!(sheet(&result)
        .native_options
        .keys()
        .any(|key| key.as_str() == "solidedge:extent_distance"));
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(Unstated::Members)
    );
}

#[test]
fn another_side_code_states_no_sheet_side() {
    for slots in [with(124, Slot::Double(1.0)), with(208, Slot::Double(1.0))] {
        let result = decode_slots(&slots);
        assert_eq!(side(&result), None);
        assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (1, 1));
    }
}

#[test]
fn a_profile_that_ends_at_the_edge_states_no_sheet_side() {
    let result = decode(&AttachedContour {
        frame: &XZ,
        members: &[Member2d::Line([0.0, 0.03, 0.0, 0.0])],
        first: &[FIRST],
        on_plane: false,
        more: &[],
        slots: &slots(),
    });
    assert_eq!(side(&result), None);
    assert_eq!(flange(&result).1, Some(&FlangeWidth::Full));
}

#[test]
fn an_edge_that_is_not_normal_to_the_profile_states_no_width_and_no_side() {
    let away = EdgeSpec {
        start: [0.0, 0.01, 0.0],
        ..FIRST
    };
    for edge in [SECOND, away] {
        let result = decode(&AttachedContour {
            frame: &XZ,
            members: &upright(),
            first: &[edge],
            on_plane: false,
            more: &[],
            slots: &slots(),
        });
        assert_eq!(flange(&result).1, None);
        assert_eq!(side(&result), None);
        assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (2, 0));
    }
}

#[test]
fn relief_type_53_states_no_relief() {
    let result = decode_slots(&with(348, Slot::Double(53.0)));
    assert_eq!(flange(&result).3.relief, None);
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 2));
}

#[test]
fn a_missing_scalar_slot_is_unread_and_the_flange_is_still_stated() {
    for after in [152, 264, 292, 348, 376, 404, 432] {
        let result = decode_slots(&with(after, Slot::Empty));
        assert_eq!(flange(&result).0, 1, "{after}");
        assert_eq!(count(&result, UNREAD), 1, "{after}");
        let assumed = if after == 152 { 1 } else { 2 };
        assert_eq!(count(&result, ASSUMED), assumed, "{after}");
    }
}

#[test]
fn a_flange_without_a_first_edge_stays_unresolved() {
    let result = decode(&AttachedContour {
        frame: &XZ,
        members: &upright(),
        first: &[],
        on_plane: false,
        more: &[SECOND],
        slots: &slots(),
    });
    assert!(matches!(
        result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved {
            family: OperationFamily::SheetMetal,
            ..
        }
    ));
    assert_eq!(count(&result, UNREAD), 1);
}

/// The distance slot of a finite flange of 30 mm.
fn finite() -> Vec<(usize, Slot)> {
    let mut slots = with(180, Slot::Double(13.0));
    slots.push((236, Slot::Dim(0.03)));
    slots
}

fn decode_on_plane(more: &[EdgeSpec], slots: &[(usize, Slot)]) -> DecodeResult {
    decode(&AttachedContour {
        frame: &XZ,
        members: &upright(),
        first: &[],
        on_plane: true,
        more,
        slots,
    })
}

#[test]
fn the_side_of_the_sheet_follows_the_direction_that_the_edge_runs() {
    let along_normal = EdgeSpec {
        direction: [0.0, -1.0, 0.0],
        ..FIRST
    };
    let stored_towards_the_profile = EdgeSpec {
        start: [0.0, 0.05, 0.0],
        direction: [0.0, -1.0, 0.0],
        length: 0.05,
    };
    for (edge, expected) in [
        (FIRST, WallSide::Right),
        (along_normal, WallSide::Left),
        (stored_towards_the_profile, WallSide::Right),
    ] {
        let result = decode(&AttachedContour {
            frame: &XZ,
            members: &upright(),
            first: &[edge],
            on_plane: false,
            more: &[],
            slots: &slots(),
        });
        assert_eq!(side(&result), Some(&expected));
    }
}

#[test]
fn a_flange_on_a_reference_plane_states_its_extent_and_no_edge() {
    let result = decode_on_plane(&[], &finite());
    let SheetMetalKind::ContourFlange {
        edges: None,
        width: None,
        extent: Some(Span::Between { start, end }),
        thickness: Some(Thickness::OneSide { side, .. }),
        bend,
        ..
    } = &sheet(&result).kind
    else {
        panic!("expected a contour flange with an extent");
    };
    assert_eq!(**start, Limit::AtOrigin);
    let Limit::Amount(Dimension::Literal(amount)) = &**end else {
        panic!("expected a literal distance");
    };
    assert!((amount.get() - 30.0).abs() <= EPS_VALUE);
    assert_eq!(side.as_ref(), Some(&WallSide::Left));
    assert!(bend.relief.is_some());
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 1));
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn a_finite_flange_against_the_normal_starts_at_its_distance_and_states_no_side() {
    let mut slots = finite();
    slots.retain(|(at, _)| *at != 208);
    slots.push((208, Slot::Double(1.0)));
    let result = decode_on_plane(&[], &slots);
    let SheetMetalKind::ContourFlange {
        extent: Some(Span::Between { end, .. }),
        thickness: Some(Thickness::OneSide { side: None, .. }),
        ..
    } = &sheet(&result).kind
    else {
        panic!("expected a contour flange with an extent");
    };
    assert_eq!(**end, Limit::AtOrigin);
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (1, 1));
}

#[test]
fn a_chain_on_a_reference_plane_states_every_edge() {
    let opposite = EdgeSpec {
        start: [0.04, 0.0, 0.0],
        ..FIRST
    };
    let result = decode_on_plane(&[opposite, FIRST, SECOND, THIRD], &slots());
    let (edges, width, _, _) = flange(&result);
    assert_eq!(edges, 4);
    assert_eq!(width, Some(&FlangeWidth::Full));
    assert_eq!(side(&result), Some(&WallSide::Right));
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 2));
}

#[test]
fn a_flange_on_a_reference_plane_without_edges_or_distance_stays_unresolved() {
    let result = decode_on_plane(&[], &slots());
    assert!(matches!(
        result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved {
            family: OperationFamily::SheetMetal,
            ..
        }
    ));
    assert_eq!(count(&result, UNREAD), 1);
}

#[test]
fn a_flange_without_miter_or_corner_treatment_states_only_those_two_codes() {
    let result = decode_slots(&slots());
    assert_eq!(option(&result, "miter_position"), Some(&integer(44)));
    assert_eq!(option(&result, "corner_treatment"), Some(&integer(175)));
    for name in [
        "miter_type_1",
        "miter_side_1",
        "miter_angle_1",
        "corner_gap",
    ] {
        assert_eq!(option(&result, name), None, "{name}");
    }
    assert_eq!(count(&result, UNREAD), 0);
}

#[test]
fn a_miter_is_stated_as_native_options_and_marks_the_flange_incomplete() {
    for position in [6, 29] {
        let mut slots = with(460, Slot::Double(f64::from(position)));
        slots.extend([
            (488, Slot::Double(77.0)),
            (516, Slot::Double(77.0)),
            (544, Slot::Double(1.0)),
            (572, Slot::Double(2.0)),
            (656, Slot::Double(0.5)),
            (684, Slot::Double(0.25)),
        ]);
        let result = decode_slots(&slots);
        for (name, expected) in [
            ("miter_position", i64::from(position)),
            ("miter_type_1", 77),
            ("miter_type_2", 77),
            ("miter_side_1", 1),
            ("miter_side_2", 2),
        ] {
            assert_eq!(option(&result, name), Some(&integer(expected)), "{name}");
        }
        for (name, expected) in [("miter_angle_1", 0.5), ("miter_angle_2", 0.25)] {
            let Some(NativeOption::Angle(Dimension::Literal(angle))) = option(&result, name) else {
                panic!("expected an angle for {name}");
            };
            assert!((angle.get() - expected).abs() <= EPS_VALUE, "{name}");
        }
        assert_eq!(count(&result, UNREAD), 1);
        assert_eq!(
            result.ir().design.features[0].unstated,
            Some(Unstated::Members)
        );
    }
}

#[test]
fn a_corner_treatment_states_its_gap_and_marks_the_flange_incomplete() {
    for treatment in [176, 177] {
        let mut slots = with(828, Slot::Double(f64::from(treatment)));
        slots.push((884, Slot::Double(0.0015)));
        let result = decode_slots(&slots);
        assert_eq!(
            option(&result, "corner_treatment"),
            Some(&integer(i64::from(treatment)))
        );
        let Some(NativeOption::Length(Dimension::Literal(gap))) = option(&result, "corner_gap")
        else {
            panic!("expected a corner gap");
        };
        assert!((gap.get() - 1.5).abs() <= EPS_VALUE);
        assert_eq!(count(&result, UNREAD), 1);
        assert_eq!(
            result.ir().design.features[0].unstated,
            Some(Unstated::Members)
        );
    }
}

#[test]
fn another_corner_treatment_code_states_no_gap() {
    let mut slots = with(828, Slot::Double(178.0));
    slots.push((884, Slot::Double(0.0015)));
    let result = decode_slots(&slots);
    assert_eq!(option(&result, "corner_gap"), None);
    assert_eq!(count(&result, UNREAD), 1);
}

#[test]
fn a_missing_miter_position_slot_is_unread() {
    let result = decode_slots(&with(460, Slot::Empty));
    assert_eq!(option(&result, "miter_position"), None);
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (1, 2));
}

#[test]
fn a_flange_without_a_corner_treatment_slot_assumes_none() {
    let result = decode_slots(&with(828, Slot::Empty));
    assert_eq!(option(&result, "corner_treatment"), None);
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 3));
    assert_eq!(result.ir().design.features[0].unstated, None);
}

/// The objects that hold the relief width and the relief length of the document
/// in a [`variable_table`].
const WIDTH_VARIABLE: u32 = 1006;
const LENGTH_VARIABLE: u32 = 1007;

/// A flange with the relief dimensions `width` and `length`, in metres, in a
/// document whose rule states a relief width of 1 mm, a length of zero and the
/// neutral factor method.
fn decode_related(width: f64, length: f64, relations: &[(usize, u32)]) -> DecodeResult {
    let mut slots = slots();
    slots.retain(|(at, _)| ![376, 404].contains(at));
    slots.extend([(376, Slot::Double(width)), (404, Slot::Double(length))]);
    let records: Vec<(u32, f64)> = (2..=13)
        .map(|index| (index, if matches!(index, 7 | 13) { 0.0 } else { 0.001 }))
        .collect();
    let spec = AttachedContour {
        frame: &XZ,
        members: &upright(),
        first: &[FIRST],
        on_plane: false,
        more: &[],
        slots: &slots,
    };
    let bytes = related_contour_document(
        &spec,
        relations,
        &[("CustomPropertyVariableInfo", variable_table(12, &records))],
    );
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// The stated width and depth of the relief, in millimetres.
fn relief(result: &DecodeResult) -> (Option<f64>, Option<f64>) {
    let relief = flange(result).3.relief.as_ref().unwrap();
    [&relief.width, &relief.depth]
        .map(|dimension| {
            dimension.as_ref().map(|dimension| {
                let Dimension::Literal(value) = dimension else {
                    panic!("expected a literal length");
                };
                value.get()
            })
        })
        .into()
}

fn overrides() -> NativeOption {
    NativeOption::Bool(Dimension::Literal(true))
}

#[test]
fn a_relief_that_follows_the_document_is_stated_by_the_rule_without_a_loss() {
    let result = decode_related(0.001, 0.0, &[(376, WIDTH_VARIABLE), (404, LENGTH_VARIABLE)]);
    assert_eq!(relief(&result), (None, None));
    let rule = &result.ir().design.sheet_metal_rules[0];
    let Some(Dimension::Literal(width)) = &rule.bend.relief.as_ref().unwrap().width else {
        panic!("expected the relief width of the rule");
    };
    assert!((width.get() - 1.0).abs() <= EPS_VALUE);
    for name in [
        "relief_length",
        "relief_width_overrides_rule",
        "relief_length_overrides_rule",
    ] {
        assert_eq!(option(&result, name), None, "{name}");
    }
    assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 2));
    assert_eq!(result.ir().design.features[0].unstated, None);
}

#[test]
fn a_zero_relief_length_of_the_flange_stays_native_with_a_loss() {
    let result = decode_related(0.001, 0.0, &[(376, WIDTH_VARIABLE)]);
    assert_eq!(relief(&result), (None, None));
    let Some(NativeOption::Length(Dimension::Literal(length))) = option(&result, "relief_length")
    else {
        panic!("expected the stored relief length");
    };
    assert!(length.get().abs() <= EPS_VALUE);
    assert_eq!(option(&result, "relief_width_overrides_rule"), None);
    assert_eq!(
        option(&result, "relief_length_overrides_rule"),
        Some(&overrides())
    );
    assert_eq!(count(&result, UNREAD), 1);
    assert_eq!(result.ir().design.features[0].unstated, None);
}

#[test]
fn a_relation_to_another_object_is_not_the_document_value() {
    // 0.0015 m is 1.5 mm and 0.0025 m is 2.5 mm.
    let result = decode_related(0.0015, 0.0025, &[(376, LENGTH_VARIABLE), (404, 77)]);
    let (Some(width), Some(depth)) = relief(&result) else {
        panic!("expected the values of the flange");
    };
    assert!((width - 1.5).abs() <= EPS_VALUE);
    assert!((depth - 2.5).abs() <= EPS_VALUE);
    for name in [
        "relief_width_overrides_rule",
        "relief_length_overrides_rule",
    ] {
        assert_eq!(option(&result, name), Some(&overrides()), "{name}");
    }
    assert_eq!(count(&result, UNREAD), 0);
}

#[test]
fn a_negative_relief_length_marks_the_flange_incomplete() {
    let result = decode_slots(&with(404, Slot::Double(-0.001)));
    assert_eq!(count(&result, UNREAD), 1);
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(Unstated::Members)
    );
}

#[test]
fn a_corner_relief_of_a_flange_that_meets_no_other_flange_charges_no_loss() {
    for kind in [54, 55, 56, 142] {
        let result = decode_slots(&with(432, Slot::Double(f64::from(kind))));
        assert_eq!(
            option(&result, "corner_relief"),
            Some(&integer(i64::from(kind)))
        );
        assert_eq!((count(&result, UNREAD), count(&result, ASSUMED)), (0, 2));
        assert_eq!(result.ir().design.features[0].unstated, None);
    }
}

#[test]
fn a_corner_relief_of_a_flange_on_two_edges_is_reported_and_keeps_the_flange_complete() {
    for (kind, assumed) in [(54, 3), (55, 3), (56, 2), (142, 3)] {
        let result = decode(&AttachedContour {
            frame: &XZ,
            members: &upright(),
            first: &[FIRST],
            on_plane: false,
            more: &[SECOND],
            slots: &with(432, Slot::Double(f64::from(kind))),
        });
        assert_eq!(count(&result, ASSUMED), assumed, "{kind}");
        assert_eq!(count(&result, UNREAD), 0, "{kind}");
        assert_eq!(result.ir().design.features[0].unstated, None);
    }
}

#[test]
fn an_unlisted_corner_relief_kind_is_unread() {
    let result = decode_slots(&with(432, Slot::Double(57.0)));
    assert_eq!(option(&result, "corner_relief"), Some(&integer(57)));
    assert_eq!(count(&result, UNREAD), 1);
}
