// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::ops::sheet_metal::{FlangeWidth, Relief, SheetMetalKind};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions, Thickness, WallSide};

use crate::test_support::{
    kind_document, kind_document_with_relations, variable_table, Member2d, Operand, ProfileFrame,
    Slot,
};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const XZ: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, -1.0, 0.0],
    x_axis: [1.0, 0.0, 0.0],
};

fn decode_operand(operand: &Operand<'_>, slots: &[(usize, Slot)]) -> DecodeResult {
    decode_with(operand, slots, &[])
}

fn decode_with(
    operand: &Operand<'_>,
    slots: &[(usize, Slot)],
    streams: &[(&str, Vec<u8>)],
) -> DecodeResult {
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(kind_document(
                "JMBaseContourFlangeFunction",
                operand,
                slots,
                streams,
            )),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn decode(members: &[Member2d], slots: &[(usize, Slot)]) -> DecodeResult {
    decode_operand(&Operand::Profile(&XZ, members), slots)
}

fn open_profile() -> Vec<Member2d> {
    vec![
        Member2d::Line([0.0, 0.0, 0.05, 0.0]),
        Member2d::Line([0.05, 0.0, 0.05, 0.03]),
    ]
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

fn full_slots() -> Vec<(usize, Slot)> {
    vec![
        (124, Slot::Double(1.0)),
        (180, Slot::Double(1.0)),
        (152, Slot::Double(13.0)),
        (208, Slot::Dim(0.04)),
        (236, Slot::Double(0.001)),
        (264, Slot::Double(0.33)),
        (96, Slot::Double(0.002)),
        (292, Slot::Double(57.0)),
        (320, Slot::Double(44.0)),
        (460, Slot::Double(79.0)),
        (488, Slot::Double(79.0)),
        (572, Slot::Double(80.0)),
    ]
}

/// The complete slots with `value` in the slot at `after`.
fn slots_with(after: usize, value: f64) -> Vec<(usize, Slot)> {
    let mut slots = without(after);
    slots.push((after, Slot::Double(value)));
    slots
}

fn options(result: &DecodeResult) -> &NativeOptions {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Native { native_options, .. } => native_options,
        FeatureOperation::SheetMetal(sheet) => &sheet.native_options,
        _ => panic!("expected contour flange"),
    }
}

fn length(options: &NativeOptions, name: &str) -> Option<f64> {
    let key = format!("solidedge:{name}");
    let (_, option) = options.iter().find(|(k, _)| k.as_str() == key)?;
    let NativeOption::Length(Dimension::Literal(length)) = option else {
        panic!("expected a literal length");
    };
    Some(length.get())
}

#[test]
fn contour_flange_states_its_profile_radius_and_extent_distance_natively() {
    let result = decode(&open_profile(), &full_slots());
    let options = options(&result);
    assert!(options
        .iter()
        .any(|(key, option)| key.as_str() == "solidedge:profile"
            && matches!(option, NativeOption::OrderedSelection(_))));
    assert!((length(options, "inside_bend_radius").unwrap() - 1.0).abs() <= EPS_VALUE);
    assert!((length(options, "extent_distance").unwrap() - 40.0).abs() <= EPS_VALUE);
    let neutral = options
        .iter()
        .find(|(key, _)| key.as_str() == "solidedge:neutral_factor");
    let Some((_, NativeOption::Real(Dimension::Literal(factor)))) = neutral else {
        panic!("expected the neutral factor, found {neutral:?}");
    };
    assert!((factor.get() - 0.33).abs() <= EPS_VALUE);
    assert_eq!(integer(options, "miter_position"), Some(44));
    assert!(codes(&result).is_empty());
}

#[test]
fn a_missing_neutral_factor_adds_a_loss_that_names_it() {
    let mut slots = full_slots();
    slots.retain(|(after, _)| *after != 264);
    let result = decode(&open_profile(), &slots);
    assert!(!options(&result)
        .keys()
        .any(|key| key.as_str() == "solidedge:neutral_factor"));
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains("neutral factor")
            && loss.message.contains("does not state a field")));
}

#[test]
fn a_profile_that_is_not_a_sketch_leaves_the_feature_unresolved() {
    let result = decode_operand(&Operand::None, &full_slots());
    assert!(matches!(
        result.ir().design.features[0].definition.operation,
        FeatureOperation::Unresolved {
            family: OperationFamily::SheetMetal,
            ..
        }
    ));
    let FeatureOperation::Unresolved { native_options, .. } =
        &result.ir().design.features[0].definition.operation
    else {
        panic!("expected an unresolved operation");
    };
    assert!((length(native_options, "inside_bend_radius").unwrap() - 1.0).abs() <= EPS_VALUE);
    assert!((length(native_options, "extent_distance").unwrap() - 40.0).abs() <= EPS_VALUE);
    assert!((length(native_options, "thickness").unwrap() - 2.0).abs() <= EPS_VALUE);
    assert_eq!(integer(native_options, "thickness_side"), Some(1));
    assert_eq!(integer(native_options, "projection_side"), Some(1));
    assert!(!native_options
        .keys()
        .any(|key| key.as_str() == "solidedge:profile"));
    assert_eq!(codes(&result), ["sheet-metal.contour-flange-unread"]);
}

#[test]
fn an_unfinite_extent_kind_states_no_extent_distance() {
    let result = decode(&open_profile(), &slots_with(152, 16.0));
    assert!(length(options(&result), "extent_distance").is_none());
    assert_eq!(codes(&result), [UNREAD]);
}

#[test]
fn a_missing_radius_is_unread_and_the_extent_is_still_stated() {
    let result = decode(&open_profile(), &without(236));
    let options = options(&result);
    assert!(length(options, "inside_bend_radius").is_none());
    assert!(length(options, "extent_distance").is_some());
    assert_eq!(codes(&result), [UNREAD]);
}

fn integer(options: &NativeOptions, name: &str) -> Option<i64> {
    let key = format!("solidedge:{name}");
    let (_, option) = options.iter().find(|(k, _)| k.as_str() == key)?;
    let NativeOption::Integer(Dimension::Literal(value)) = option else {
        panic!("expected a literal integer");
    };
    Some(*value)
}

fn slots_with_sides(thickness: f64, projection: f64) -> Vec<(usize, Slot)> {
    let mut slots = full_slots();
    slots[0] = (124, Slot::Double(thickness));
    slots[1] = (180, Slot::Double(projection));
    slots
}

#[test]
fn the_thickness_side_and_the_projection_side_are_stated_independently() {
    for (thickness, projection) in [(1, 1), (1, 2), (2, 1), (2, 2), (1, 3), (2, 3)] {
        let result = decode(
            &open_profile(),
            &slots_with_sides(f64::from(thickness), f64::from(projection)),
        );
        let options = options(&result);
        assert_eq!(
            integer(options, "thickness_side"),
            Some(i64::from(thickness))
        );
        assert_eq!(
            integer(options, "projection_side"),
            Some(i64::from(projection))
        );
        assert!(codes(&result).is_empty());
        assert!(result.ir().design.features[0].unstated.is_none());
    }
}

#[test]
fn the_symmetric_extent_distance_is_the_stated_distance() {
    let result = decode(&open_profile(), &slots_with_sides(1.0, 3.0));
    assert!((length(options(&result), "extent_distance").unwrap() - 40.0).abs() <= EPS_VALUE);
}

#[test]
fn a_side_outside_its_values_is_unread_and_unstated() {
    for (thickness, projection) in [(3.0, 1.0), (1.0, 4.0), (0.0, 1.0)] {
        let result = decode(&open_profile(), &slots_with_sides(thickness, projection));
        let options = options(&result);
        assert_eq!(
            integer(options, "thickness_side").is_some(),
            thickness == 1.0
        );
        assert_eq!(
            integer(options, "projection_side").is_some(),
            projection == 1.0
        );
        assert_eq!(codes(&result), [UNREAD]);
    }
}

#[test]
fn unread_operands_mark_the_feature_incomplete() {
    let result = decode(&open_profile(), &[]);
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    assert!(!result.report().losses.is_empty());
}

#[test]
fn contour_flange_projects_typed_profile_bend_and_symmetric_extent() {
    use cadmpeg_ir::design::ops::{shared::Span, sheet_metal::RadiusSide};
    let mut slots = full_slots();
    slots.retain(|(after, _)| *after != 180);
    slots.push((180, Slot::Double(3.0)));
    let result = decode(&open_profile(), &slots);
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected sheet metal");
    };
    let SheetMetalKind::ContourFlange {
        bend,
        extent:
            Some(Span::Symmetric {
                amount: Some(Dimension::Literal(amount)),
                ..
            }),
        edges,
        ..
    } = &sheet.kind
    else {
        panic!("expected symmetric contour flange");
    };
    assert!(edges.is_none());
    assert_eq!(bend.radius_side, Some(RadiusSide::Inside));
    assert!((amount.get() - 40.0).abs() <= EPS_VALUE);
    let Some(Dimension::Literal(radius)) = &bend.radius else {
        panic!("expected radius");
    };
    assert!((radius.get() - 1.0).abs() <= EPS_VALUE);
}

#[test]
fn contour_flange_one_sided_extent_follows_the_projection_side() {
    use cadmpeg_ir::design::ops::shared::{Limit, Span};
    for side in [1.0, 2.0] {
        let result = decode(&open_profile(), &slots_with_sides(1.0, side));
        let FeatureOperation::SheetMetal(sheet) =
            &result.ir().design.features[0].definition.operation
        else {
            panic!("expected sheet metal");
        };
        let SheetMetalKind::ContourFlange {
            extent: Some(Span::Between { start, end }),
            ..
        } = &sheet.kind
        else {
            panic!("expected one-sided contour flange");
        };
        let (against, along) = (start.as_ref(), end.as_ref());
        let (origin, stated) = if side == 1.0 {
            (along, against)
        } else {
            (against, along)
        };
        assert!(matches!(origin, Limit::AtOrigin), "side {side}");
        let Limit::Amount(Dimension::Literal(amount)) = stated else {
            panic!("expected finite extent for side {side}");
        };
        assert!((amount.get() - 40.0).abs() <= EPS_VALUE);
    }
}

#[test]
fn contour_flange_validates_for_each_projection_side() {
    for side in [1.0, 2.0, 3.0] {
        let result = decode(&open_profile(), &slots_with_sides(1.0, side));
        assert!(matches!(
            result.ir().design.features[0].definition.operation,
            FeatureOperation::SheetMetal(_)
        ));
        let mut ir = result.ir().clone();
        ir.source = None;
        let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
        assert!(
            report
                .findings
                .iter()
                .all(|finding| finding.severity < cadmpeg_ir::report::Severity::Error),
            "side {side}: {:?}",
            report.findings
        );
    }
}

#[test]
fn contour_flange_uses_a_listed_standalone_profile() {
    let bytes = crate::test_support::standalone_profiles::standalone_profile_with_function(
        7,
        8,
        Some(("JMBaseContourFlangeFunction", 68)),
    );
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| {
            matches!(
                &feature.definition.operation,
                FeatureOperation::Native { .. }
            )
        })
        .unwrap();
    let FeatureOperation::Native { native_options, .. } = &feature.definition.operation else {
        panic!("expected contour flange options");
    };
    assert!(native_options.iter().any(|(key, value)| {
        key.as_str() == "solidedge:profile" && matches!(value, NativeOption::OrderedSelection(_))
    }));
    assert_eq!(result.ir().design.sketches.len(), 1);
}

fn thickness(result: &DecodeResult) -> (Option<f64>, Option<WallSide>) {
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected a contour flange");
    };
    let SheetMetalKind::ContourFlange { thickness, .. } = &sheet.kind else {
        panic!("expected a contour flange");
    };
    match thickness {
        None => (None, None),
        Some(Thickness::OneSide { value, side }) => {
            let value = value.as_ref().map(|value| {
                let Dimension::Literal(value) = value else {
                    panic!("expected a literal thickness");
                };
                value.get()
            });
            (value, side.clone())
        }
        Some(other) => panic!("expected a thickness on one side, found {other:?}"),
    }
}

fn without(after: usize) -> Vec<(usize, Slot)> {
    let mut slots = full_slots();
    slots.retain(|(at, _)| *at != after);
    slots
}

const ASSUMED: &str = "sheet-metal.contour-thickness-assumed";
const UNREAD: &str = "sheet-metal.contour-flange-unread";

#[test]
fn the_thickness_side_follows_the_walk_for_each_projection_side() {
    for projection in [1.0, 2.0, 3.0] {
        for (stored, expected) in [(1.0, WallSide::Left), (2.0, WallSide::Right)] {
            let result = decode(&open_profile(), &slots_with_sides(stored, projection));
            let (value, side) = thickness(&result);
            assert!((value.unwrap() - 2.0).abs() <= EPS_VALUE);
            assert_eq!(side, Some(expected));
            assert!(codes(&result).is_empty());
        }
    }
}

#[test]
fn the_member_list_and_not_the_identifiers_gives_the_walk() {
    let members = open_profile();
    for (stored, expected) in [(1.0, WallSide::Right), (2.0, WallSide::Left)] {
        let result = decode_operand(
            &Operand::ReversedProfile(&XZ, &members),
            &slots_with_sides(stored, 1.0),
        );
        assert_eq!(thickness(&result).1, Some(expected));
        assert!(codes(&result).is_empty());
    }
}

#[test]
fn a_chain_listed_from_its_last_line_has_the_other_side() {
    // The first member joins the second one at its stored start.
    let members = [
        Member2d::Line([0.05, 0.0, 0.05, 0.03]),
        Member2d::Line([0.0, 0.0, 0.05, 0.0]),
    ];
    let result = decode(&members, &full_slots());
    assert_eq!(thickness(&result).1, Some(WallSide::Right));
    assert!(codes(&result).is_empty());
}

#[test]
fn an_arc_joins_the_walk_in_its_stored_direction() {
    let quarter = std::f64::consts::FRAC_PI_2;
    let line = || Member2d::Line([0.0, 0.0, 0.05, 0.0]);
    let arc = [0.05, 0.01, 0.01, -quarter, 0.0];
    for (members, expected) in [
        ([line(), Member2d::Arc(arc)], WallSide::Left),
        // The walk runs from the end of the counterclockwise arc to its start.
        ([Member2d::Arc(arc), line()], WallSide::Right),
        // The sketch states this arc from the end of its stored travel, which
        // is the start of the walk.
        (
            [
                Member2d::DirectedArc([0.05, -0.01, 0.01, quarter, 0.0], 0),
                Member2d::Line([0.05, 0.0, 0.0, 0.0]),
            ],
            WallSide::Left,
        ),
    ] {
        let result = decode(&members, &full_slots());
        assert_eq!(thickness(&result).1, Some(expected));
        assert!(codes(&result).is_empty());
    }
}

#[test]
fn an_elliptical_arc_joins_the_walk_in_its_stored_direction() {
    let quarter = std::f64::consts::FRAC_PI_2;
    let line = || Member2d::Line([0.0, 0.0, 0.05, 0.0]);
    let arc = || Member2d::EllipticalArc([0.05, 0.01, 0.02, 0.0, 0.5, -quarter, 0.0], 1);
    for (members, expected) in [
        ([line(), arc()], WallSide::Left),
        // The walk runs from the end of the counterclockwise arc to its start.
        ([arc(), line()], WallSide::Right),
        // The sketch states this arc from the end of its stored travel, which
        // is the start of the walk.
        (
            [
                Member2d::EllipticalArc([0.05, -0.01, 0.02, 0.0, 0.5, quarter, 0.0], 0),
                Member2d::Line([0.05, 0.0, 0.0, 0.0]),
            ],
            WallSide::Left,
        ),
    ] {
        let result = decode(&members, &full_slots());
        assert_eq!(thickness(&result).1, Some(expected));
        assert_eq!(codes(&result), [ASSUMED]);
    }
}

#[test]
fn a_walk_without_a_free_first_end_states_a_side() {
    let single = vec![Member2d::Line([0.0, 0.0, 0.05, 0.0])];
    let inner = vec![
        Member2d::Line([0.05, 0.0, 0.05, 0.03]),
        Member2d::Line([0.05, 0.03, 0.08, 0.03]),
        Member2d::Line([0.0, 0.0, 0.05, 0.0]),
    ];
    // The inner first member is also the one drawn first, so the walk leaves
    // it at its start.
    for (members, expected) in [(single, WallSide::Left), (inner, WallSide::Right)] {
        let result = decode(&members, &full_slots());
        assert_eq!(thickness(&result).1, Some(expected));
        assert_eq!(codes(&result), [ASSUMED]);
        assert!(result.ir().design.features[0].unstated.is_none());
    }
}

/// The variables of a document with thickness 3 mm, neutral factor 0.33, bend
/// deduction 1.1 mm, bend allowance 2.2 mm and the neutral factor method.
const RECORDS: [(u32, f64); 12] = [
    (2, 7800.0),
    (3, 0.001),
    (4, 0.003),
    (5, 0.001),
    (6, 0.001),
    (7, 0.001),
    (8, 0.33),
    (9, 0.005),
    (10, 0.0001),
    (11, 0.0011),
    (12, 0.0022),
    (13, 0.0),
];

/// A flange beside a table of the first `count` variables. Each entry of
/// `bound` names a slot and the variable object that it follows.
fn decode_with_rule(slots: &[(usize, Slot)], bound: &[(usize, u32)], count: usize) -> DecodeResult {
    let table = variable_table(u32::try_from(count).unwrap(), &RECORDS[..count]);
    let members = open_profile();
    let bytes = kind_document_with_relations(
        "JMBaseContourFlangeFunction",
        &Operand::Profile(&XZ, &members),
        slots,
        bound,
        &[("CustomPropertyVariableInfo", table)],
    );
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// The slots of a flange with bend method `method`, neutral factor 0.44, bend
/// deduction 3.5 mm and bend allowance 6 mm.
fn method_slots(method: f64) -> Vec<(usize, Slot)> {
    let mut slots = without(264);
    slots.extend([
        (264, Slot::Double(0.44)),
        (628, Slot::Double(method)),
        (656, Slot::Double(0.0035)),
        (684, Slot::Double(0.006)),
    ]);
    slots
}

fn real(options: &NativeOptions, name: &str) -> Option<f64> {
    let key = format!("solidedge:{name}");
    let (_, option) = options.iter().find(|(k, _)| k.as_str() == key)?;
    let NativeOption::Real(Dimension::Literal(value)) = option else {
        panic!("expected a literal real");
    };
    Some(value.get())
}

fn names_the_rule(result: &DecodeResult) -> bool {
    let design = &result.ir().design;
    let FeatureOperation::SheetMetal(sheet) = &design.features[0].definition.operation else {
        panic!("expected a contour flange");
    };
    let SheetMetalKind::ContourFlange { rule, .. } = &sheet.kind else {
        panic!("expected a contour flange");
    };
    rule.as_ref() == Some(&design.sheet_metal_rules[0].id)
}

const NATIVE: &str = "sheet-metal.bend-value-unstated";

#[test]
fn an_own_bend_method_is_stated_with_the_value_it_selects() {
    for (method, factor, deduction, allowance) in [
        (0, Some(0.44), None, None),
        (1, None, Some(3.5), None),
        (2, None, None, Some(6.0)),
    ] {
        let result = decode_with_rule(&method_slots(f64::from(method)), &[], 12);
        let options = options(&result);
        assert_eq!(integer(options, "bend_method"), Some(i64::from(method)));
        for (found, expected) in [
            (real(options, "neutral_factor"), factor),
            (length(options, "bend_deduction"), deduction),
            (length(options, "bend_allowance"), allowance),
        ] {
            assert_eq!(found.is_some(), expected.is_some(), "method {method}");
            if let (Some(found), Some(expected)) = (found, expected) {
                assert!((found - expected).abs() <= EPS_VALUE);
            }
        }
        assert!(names_the_rule(&result));
        assert_eq!(codes(&result), [NATIVE]);
        assert!(result.ir().design.features[0].unstated.is_none());
    }
}

#[test]
fn a_bend_method_and_value_that_follow_the_document_leave_the_rule_to_govern() {
    let result = decode_with_rule(&method_slots(0.0), &[(264, 1008), (628, 1013)], 12);
    let stated = options(&result);
    assert!(integer(stated, "bend_method").is_none());
    assert!(real(stated, "neutral_factor").is_none());
    assert!(names_the_rule(&result));
    assert!(codes(&result).is_empty());

    // The method follows the document and the factor does not.
    let result = decode_with_rule(&method_slots(0.0), &[(628, 1013)], 12);
    let stated = options(&result);
    assert_eq!(integer(stated, "bend_method"), Some(0));
    assert!((real(stated, "neutral_factor").unwrap() - 0.44).abs() <= EPS_VALUE);
    assert_eq!(codes(&result), [NATIVE]);
}

#[test]
fn a_document_without_a_bend_method_leaves_the_neutral_factor_on_the_flange() {
    let result = decode_with_rule(&full_slots(), &[(264, 1008)], 9);
    let stated = options(&result);
    assert!(integer(stated, "bend_method").is_none());
    assert!((real(stated, "neutral_factor").unwrap() - 0.33).abs() <= EPS_VALUE);
    assert!(names_the_rule(&result));
    assert_eq!(codes(&result), ["sheet-metal.bend-method-assumed"]);
    assert!(result.ir().design.features[0].unstated.is_none());
    assert!(has_message(&result, "the document states no bend method"));
}

#[test]
fn a_bend_method_that_does_not_read_keeps_the_neutral_factor_and_a_loss() {
    let unlisted = method_slots(7.0);
    let mut missing = method_slots(0.0);
    missing.retain(|(after, _)| *after != 628);
    for slots in [unlisted, missing] {
        let result = decode_with_rule(&slots, &[(264, 1008)], 12);
        let stated = options(&result);
        assert!(integer(stated, "bend_method").is_none());
        assert!((real(stated, "neutral_factor").unwrap() - 0.44).abs() <= EPS_VALUE);
        assert_eq!(codes(&result), [UNREAD]);
        assert_eq!(
            result.ir().design.features[0].unstated,
            Some(cadmpeg_ir::topology::Unstated::Members)
        );
    }
}

#[test]
fn an_unread_thickness_takes_the_sheet_metal_rule_as_an_assumption() {
    let mut slots = without(96);
    slots.push((628, Slot::Double(0.0)));
    let result = decode_with_rule(&slots, &[(264, 1008), (628, 1013)], 12);
    let (value, side) = thickness(&result);
    assert!((value.unwrap() - 3.0).abs() <= EPS_VALUE);
    assert_eq!(side, Some(WallSide::Left));
    assert_eq!(codes(&result), [ASSUMED]);
    assert!(result.ir().design.features[0].unstated.is_none());
    assert!(length(options(&result), "thickness").is_none());
}

#[test]
fn an_unread_thickness_without_a_rule_marks_the_feature_incomplete() {
    let result = decode(&open_profile(), &without(96));
    assert_eq!(thickness(&result), (None, Some(WallSide::Left)));
    assert_eq!(
        result.ir().design.features[0].unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    assert_eq!(codes(&result), [UNREAD]);
}

#[test]
fn an_unread_thickness_side_keeps_the_thickness() {
    let result = decode(&open_profile(), &without(124));
    let (value, side) = thickness(&result);
    assert!((value.unwrap() - 2.0).abs() <= EPS_VALUE);
    assert_eq!(side, None);
    assert_eq!(codes(&result), [UNREAD]);
}

#[test]
fn an_untyped_flange_charges_no_thickness_assumption() {
    let members = [Member2d::Line([0.0, 0.0, 0.05, 0.0])];
    let result = decode(&members, &without(236));
    assert!(matches!(
        result.ir().design.features[0].definition.operation,
        FeatureOperation::Native { .. }
    ));
    assert!((length(options(&result), "thickness").unwrap() - 2.0).abs() <= EPS_VALUE);
    assert_eq!(codes(&result), [UNREAD]);
}

#[test]
fn a_branched_profile_states_no_thickness_side() {
    let mut members = open_profile();
    members.push(Member2d::Line([0.05, 0.0, 0.08, 0.0]));
    let result = decode(&members, &full_slots());
    assert_eq!(thickness(&result).1, None);
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains("branches at an end")));
}

/// The bend relief and the edge width of the typed operation.
fn relief_and_width(result: &DecodeResult) -> (Option<&Relief>, Option<&FlangeWidth>) {
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected a contour flange");
    };
    let SheetMetalKind::ContourFlange { bend, width, .. } = &sheet.kind else {
        panic!("expected a contour flange");
    };
    (bend.relief.as_ref(), width.as_ref())
}

#[test]
fn a_complete_flange_has_no_relief_and_no_width_and_charges_no_loss() {
    let result = decode(&open_profile(), &full_slots());
    assert_eq!(relief_and_width(&result), (None, None));
    assert!(codes(&result).is_empty());
    assert!(result.ir().design.features[0].unstated.is_none());
}

#[test]
fn the_slots_of_the_relief_of_an_attached_flange_are_not_a_relief_here() {
    // Offsets 348, 376 and 404 hold miter codes in a base contour flange.
    let mut slots = full_slots();
    slots.extend([
        (348, Slot::Double(51.0)),
        (376, Slot::Double(0.003)),
        (404, Slot::Double(0.004)),
    ]);
    let result = decode(&open_profile(), &slots);
    assert_eq!(relief_and_width(&result), (None, None));
    assert!(codes(&result).is_empty());
}

#[test]
fn an_unknown_code_keeps_the_loss_and_names_its_offset() {
    for after in [292, 460, 488, 572] {
        for slots in [slots_with(after, 90.0), without(after)] {
            let result = decode(&open_profile(), &slots);
            assert_eq!(codes(&result), [UNREAD]);
            assert!(result
                .report()
                .losses
                .iter()
                .any(|loss| loss.message.contains(&format!("at offset {after}:"))));
            assert!(result.ir().design.features[0].unstated.is_none());
        }
    }
}

/// The complete slots of a flange with a miter of 0.5 radians at `position`.
fn mitred(position: f64) -> Vec<(usize, Slot)> {
    let mut slots = slots_with(320, position);
    for (after, value) in [
        (348, 77.0),
        (376, 77.0),
        (404, 1.0),
        (432, 2.0),
        (516, 0.5),
        (544, 0.25),
    ] {
        slots.push((after, Slot::Double(value)));
    }
    slots
}

fn replace(mut slots: Vec<(usize, Slot)>, after: usize, value: f64) -> Vec<(usize, Slot)> {
    slots.retain(|(at, _)| *at != after);
    slots.push((after, Slot::Double(value)));
    slots
}

fn angle(options: &NativeOptions, name: &str) -> Option<f64> {
    let key = format!("solidedge:{name}");
    let (_, option) = options.iter().find(|(k, _)| k.as_str() == key)?;
    let NativeOption::Angle(Dimension::Literal(angle)) = option else {
        panic!("expected a literal angle");
    };
    Some(angle.get())
}

fn has_message(result: &DecodeResult, text: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains(text))
}

fn incomplete(result: &DecodeResult) -> bool {
    result.ir().design.features[0].unstated == Some(cadmpeg_ir::topology::Unstated::Members)
}

#[test]
fn a_miter_is_native_options_and_the_loss_names_its_ends() {
    for (position, stored, ends) in [
        (29.0, 29, "the start of the flange has a miter"),
        (30.0, 30, "the end of the flange has a miter"),
        (6.0, 6, "the start and the end of the flange have a miter"),
    ] {
        let result = decode(&open_profile(), &mitred(position));
        let options = options(&result);
        for (name, value) in [
            ("miter_position", stored),
            ("miter_type_1", 77),
            ("miter_type_2", 77),
            ("miter_side_1", 1),
            ("miter_side_2", 2),
            ("miter_value_kind_1", 79),
            ("miter_value_kind_2", 79),
            ("miter_cut_type", 80),
        ] {
            assert_eq!(integer(options, name), Some(value), "{name}");
        }
        assert!((angle(options, "miter_angle_1").unwrap() - 0.5).abs() <= EPS_VALUE);
        assert!((angle(options, "miter_angle_2").unwrap() - 0.25).abs() <= EPS_VALUE);
        assert_eq!(codes(&result), [UNREAD]);
        assert!(has_message(&result, ends));
        assert!(incomplete(&result));
    }
}

#[test]
fn each_known_miter_code_adds_no_further_loss() {
    for (after, name, values) in [
        (348, "miter_type_1", &[76_i32, 77][..]),
        (432, "miter_side_2", &[1, 2][..]),
        (460, "miter_value_kind_1", &[78, 79][..]),
        (572, "miter_cut_type", &[76, 77, 80, 81][..]),
    ] {
        for value in values {
            let slots = replace(mitred(6.0), after, f64::from(*value));
            let result = decode(&open_profile(), &slots);
            assert_eq!(integer(options(&result), name), Some(i64::from(*value)));
            assert!((angle(options(&result), "miter_angle_1").unwrap() - 0.5).abs() <= EPS_VALUE);
            assert_eq!(codes(&result), [UNREAD]);
        }
    }
}

#[test]
fn an_unknown_miter_code_adds_a_loss_that_names_it() {
    for (after, text) in [
        (348, "the first miter type 90"),
        (432, "the second miter side 90"),
        (460, "the kind 90 of the first miter angle"),
        (572, "the miter cut type 90"),
    ] {
        let result = decode(&open_profile(), &replace(mitred(6.0), after, 90.0));
        assert_eq!(codes(&result), [UNREAD, UNREAD]);
        assert!(has_message(&result, text));
        assert_eq!(
            angle(options(&result), "miter_angle_1").is_none(),
            after == 460
        );
    }
}

#[test]
fn an_unknown_or_unread_miter_position_marks_the_feature_incomplete() {
    let unknown = decode(&open_profile(), &mitred(7.0));
    assert_eq!(integer(options(&unknown), "miter_position"), Some(7));
    assert!(has_message(&unknown, "the miter position 7"));
    assert_eq!(codes(&unknown), [UNREAD]);
    assert!(incomplete(&unknown));
    for slots in [slots_with(320, 0.5), without(320)] {
        let result = decode(&open_profile(), &slots);
        assert_eq!(integer(options(&result), "miter_position"), None);
        assert_eq!(codes(&result), [UNREAD]);
        assert!(incomplete(&result));
    }
}

#[test]
fn a_flange_without_a_miter_reads_no_miter_code() {
    for (after, value) in [
        (460, 78.0),
        (488, 78.0),
        (572, 76.0),
        (572, 77.0),
        (572, 81.0),
    ] {
        let mut slots = slots_with(after, value);
        // The type, side and angle slots describe no end of this flange.
        slots.extend([
            (348, Slot::Double(77.0)),
            (404, Slot::Double(5.0)),
            (516, Slot::Double(0.5)),
        ]);
        let result = decode(&open_profile(), &slots);
        assert!(codes(&result).is_empty());
        assert!(result.ir().design.features[0].unstated.is_none());
        for name in ["miter_type_1", "miter_side_1", "miter_cut_type"] {
            assert_eq!(integer(options(&result), name), None);
        }
        assert_eq!(angle(options(&result), "miter_angle_1"), None);
    }
}

#[test]
fn the_bend_method_selects_the_bend_value() {
    // No rule states the method that the flange follows.
    for (method, stored, deduction, allowance) in [
        (0.0, 0, None, None),
        (1.0, 1, Some(3.0), None),
        (2.0, 2, None, Some(7.0)),
    ] {
        let mut slots = full_slots();
        slots.extend([
            (628, Slot::Double(method)),
            (656, Slot::Double(0.003)),
            (684, Slot::Double(0.007)),
        ]);
        let result = decode(&open_profile(), &slots);
        let options = options(&result);
        assert_eq!(integer(options, "bend_method"), Some(stored));
        for (name, expected) in [("bend_deduction", deduction), ("bend_allowance", allowance)] {
            let read = length(options, name);
            assert_eq!(read.is_some(), expected.is_some(), "{name}");
            if let (Some(read), Some(expected)) = (read, expected) {
                assert!((read - expected).abs() <= EPS_VALUE);
            }
        }
        assert_eq!(real(options, "neutral_factor").is_some(), stored == 0);
        assert_eq!(codes(&result), [NATIVE]);
        assert!(result.ir().design.features[0].unstated.is_none());
    }
}

#[test]
fn a_bend_method_that_does_not_read_marks_the_feature_incomplete() {
    // Method 1 names no bend deduction, and 3 is no method.
    for (method, losses) in [(1.0, &[UNREAD, NATIVE][..]), (3.0, &[UNREAD][..])] {
        let mut slots = full_slots();
        slots.push((628, Slot::Double(method)));
        let result = decode(&open_profile(), &slots);
        assert_eq!(codes(&result), losses);
        assert!(incomplete(&result));
    }
}
