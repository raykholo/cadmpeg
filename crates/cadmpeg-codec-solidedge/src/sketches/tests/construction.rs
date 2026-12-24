// SPDX-License-Identifier: Apache-2.0
//! Construction curves of a profile (`docs/formats/solidedge.md` §5.1).

use std::f64::consts::{FRAC_PI_2, TAU};

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::feature::FeatureOperation;

use super::{
    curves, decode, messages, with_marked_tables, with_members, with_tables, CURRENT, EXTRUDE, SET,
    TRIANGLE, XY,
};
use crate::test_support::loft::loft_document_with;
use crate::test_support::{
    dressup_document, extent_document, extent_document_with_profile_side, helix_document,
    kind_document, pattern_document, Dress, HelixSpec, HoleProps, Member2d, Operand, PatternSpec,
    ProfileFrame, Slot, Slots,
};

const EMPTY: &str = "sketch.empty-member-assumed";
/// The entry of the first member table at the place of a construction curve.
const NO_CURVE: u32 = 0xFFFF_FFFD;

/// The key and the construction flag of each stated entity.
fn flags(result: &DecodeResult) -> Vec<(String, Option<bool>)> {
    result
        .ir()
        .design
        .sketch_entities
        .iter()
        .map(|entity| {
            let key = entity.id.as_str().rsplit('#').next().unwrap().to_owned();
            (key, entity.construction)
        })
        .collect()
}

fn assert_flags(result: &DecodeResult, expected: &[(&str, Option<bool>)]) {
    let found = flags(result);
    let found: Vec<_> = found
        .iter()
        .map(|(key, flag)| (key.as_str(), *flag))
        .collect();
    assert_eq!(found, expected);
}

#[test]
fn a_curve_that_only_the_second_table_names_is_construction_geometry() {
    let result = with_tables(&TRIANGLE, &[200, 201, NO_CURVE], &[200, 201, 202]);
    assert_flags(
        &result,
        &[
            ("200", Some(false)),
            ("201", Some(false)),
            ("202", Some(true)),
        ],
    );
    for code in [EMPTY, CURRENT, "sketch.unread"] {
        assert!(messages(&result, code).is_empty(), "{code}");
    }
}

#[test]
fn circles_arcs_and_splines_can_be_construction_geometry() {
    const POLES: [[f64; 2]; 4] = [[0.0, 0.0], [0.01, 0.01], [0.02, 0.01], [0.03, 0.0]];
    for curve in [
        Member2d::Circle([0.0, 0.0, 0.01]),
        Member2d::Arc([0.0, 0.0, 0.01, 0.0, FRAC_PI_2]),
        Member2d::Spline(&POLES, &[(4, 0.0), (4, 1.0)]),
    ] {
        let result = with_tables(&[TRIANGLE[0], curve], &[200, NO_CURVE], &[200, 201]);
        assert_flags(&result, &[("200", Some(false)), ("201", Some(true))]);
        assert!(messages(&result, EMPTY).is_empty());
        assert!(messages(&result, CURRENT).is_empty());
    }
}

#[test]
fn an_elliptical_arc_as_construction_geometry_is_an_assumption() {
    const ARC: Member2d = Member2d::EllipticalArc([0.0, 0.0, 0.02, 0.0, 0.5, 0.0, 1.0], 1);
    let result = decode(extent_document(
        EXTRUDE,
        &XY,
        &[TRIANGLE[0], Member2d::Construction(&ARC)],
        extent(Slot::Dim(0.007)),
    ));
    assert_flags(&result, &[("200", Some(false)), ("201", Some(true))]);
    assert_eq!(messages(&result, CURRENT).len(), 1);
    assert!(messages(&result, EMPTY).is_empty());
}

#[test]
fn an_entry_without_a_curve_in_the_second_table_stays_empty() {
    // The entry is empty in both tables, names an object of another kind, or
    // is past the end of the second table.
    for second in [&[200, NO_CURVE][..], &[200, SET], &[200]] {
        let result = with_tables(&TRIANGLE, &[200, NO_CURVE], second);
        assert_flags(&result, &[("200", Some(false))]);
        assert_eq!(messages(&result, EMPTY).len(), 1);
    }
}

#[test]
fn the_flag_is_unstated_without_a_second_table_that_pairs() {
    let single = with_members(&XY, &TRIANGLE[..2]);
    // The marker differs, or an entry repeats another entry of the first table.
    let unmarked = with_marked_tables(&TRIANGLE, &[200, 201], &[200, 201], 0);
    let shifted = with_tables(&TRIANGLE, &[200, 201], &[201, 200]);
    for result in [single, unmarked, shifted] {
        assert_flags(&result, &[("200", None), ("201", None)]);
    }
}

#[test]
fn a_construction_line_does_not_close_the_profile_for_the_axis_line() {
    // The line of the null entry closes the two sides. The construction line
    // between the same points does not take its place.
    let members = [TRIANGLE[0], TRIANGLE[1], TRIANGLE[2], TRIANGLE[2]];
    let result = with_tables(
        &members,
        &[200, 201, NO_CURVE, u32::MAX],
        &[200, 201, 202, 203],
    );
    assert_flags(
        &result,
        &[
            ("200", Some(false)),
            ("201", Some(false)),
            ("202", Some(true)),
            ("203", Some(false)),
        ],
    );
    assert_eq!(curves(&result).len(), 4);
}

/// The slots of a finite extent along the profile normal.
fn extent(third: Slot) -> Slots {
    Slots {
        kind: Slot::Double(13.0),
        side: Slot::Double(2.0),
        third,
        angle: Slot::Empty,
    }
}

/// A line from the origin across the local y axis. Its identifier precedes
/// the identifiers of the other members.
const FROM_ORIGIN: Member2d = Member2d::KeyedLine(150, [0.0, 0.0, -0.02, 0.03]);
/// A line that crosses the local y axis far from the other members.
const ACROSS: Member2d = Member2d::KeyedLine(151, [0.05, 0.0, -0.05, 0.001]);
const CIRCLE: Member2d = Member2d::Circle([0.0, 0.0, 0.05]);

/// `members` after two construction lines and before a construction circle.
fn among_constructions(members: &[Member2d]) -> Vec<Member2d> {
    let mut all = vec![
        Member2d::Construction(&FROM_ORIGIN),
        Member2d::Construction(&ACROSS),
    ];
    all.extend(members);
    all.push(Member2d::Construction(&CIRCLE));
    all
}

/// The features and losses that `document` gives are the same with and without
/// construction curves in the profile.
fn assert_same_feature(members: &[Member2d], document: impl Fn(&[Member2d]) -> Vec<u8>) {
    let plain = decode(document(members));
    let with = decode(document(&among_constructions(members)));
    let operation = &plain.ir().design.features[0].definition.operation;
    assert!(
        !matches!(operation, FeatureOperation::Unresolved { .. }),
        "{operation:?}"
    );
    assert_eq!(plain.ir().design.features, with.ir().design.features);
    let losses = |result: &DecodeResult| {
        result
            .report()
            .losses
            .iter()
            .map(|loss| loss.code.local_code().to_owned())
            .collect::<Vec<_>>()
    };
    assert_eq!(losses(&plain), losses(&with));
    let constructions = with
        .ir()
        .design
        .sketch_entities
        .iter()
        .filter(|entity| entity.construction == Some(true))
        .count();
    assert_eq!(constructions, 3);
}

/// Two lines that join at (10, 0) mm.
const CHAIN: [Member2d; 2] = [
    Member2d::Line([0.0, 0.0, 0.01, 0.0]),
    Member2d::Line([0.01, 0.0, 0.01, 0.01]),
];

#[test]
fn a_construction_curve_does_not_change_an_extrusion() {
    assert_same_feature(&TRIANGLE[..3], |members| {
        extent_document(EXTRUDE, &XY, members, extent(Slot::Dim(0.007)))
    });
}

#[test]
fn a_construction_curve_does_not_change_the_side_of_an_open_cutout() {
    for side in [1.0, 2.0] {
        assert_same_feature(&CHAIN, |members| {
            extent_document_with_profile_side(
                "JMCutoutFunction",
                &XY,
                200,
                members,
                extent(Slot::Dim(0.007)),
                Slot::Double(side),
                &[],
            )
        });
    }
}

#[test]
fn a_construction_curve_does_not_change_a_revolution() {
    // The profile is at one side of the axis and the construction line crosses
    // the axis.
    let frame = ProfileFrame {
        origin: [0.0, 0.0, 0.0],
        normal: [0.0, -1.0, 0.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let axis = Slot::Axis {
        point: [0.0; 3],
        direction: [0.0, 0.0, 1.0],
    };
    assert_same_feature(&[Member2d::Circle([0.02, 0.0, 0.005])], |members| {
        let mut slots = extent(axis);
        slots.angle = Slot::Dim(FRAC_PI_2);
        extent_document("JMRevolvedProtrusionFunction", &frame, members, slots)
    });
}

#[test]
fn a_construction_curve_does_not_change_the_thickness_side_of_a_contour_flange() {
    for side in [1.0, 2.0] {
        assert_same_feature(&CHAIN, |members| {
            kind_document(
                "JMBaseContourFlangeFunction",
                &Operand::Profile(&XY, members),
                &[
                    (96, Slot::Double(0.002)),
                    (124, Slot::Double(side)),
                    (152, Slot::Double(13.0)),
                    (180, Slot::Double(1.0)),
                    (208, Slot::Dim(0.04)),
                    (236, Slot::Double(0.001)),
                    (264, Slot::Double(0.33)),
                ],
                &[],
            )
        });
    }
}

#[test]
fn a_construction_curve_does_not_change_the_positions_of_a_hole() {
    let props = HoleProps {
        kind: 0,
        diameter: 0.004,
        head_diameter: 0.0,
        head_depth: 0.0,
        sink_degrees: 0.0,
        depth: 0.0,
        thread_depth: 0.0,
        thread: None,
    };
    let slots = [
        (96, Dress::Props(props)),
        (208, Dress::Value(Slot::Double(16.0))),
        (236, Dress::Value(Slot::Double(1.0))),
    ];
    let positions = [Member2d::Hole([0.01, 0.02]), Member2d::Hole([0.03, 0.02])];
    assert_same_feature(&positions, |members| {
        dressup_document("JMHoleFunction", Some((&XY, members)), &slots)
    });
}

#[test]
fn a_construction_curve_does_not_change_a_helix() {
    assert_same_feature(&[Member2d::Circle([0.01, 0.0, 0.001])], |members| {
        helix_document(&XY, members, &HelixSpec::default())
    });
}

#[test]
fn a_pattern_can_name_a_construction_arc() {
    const ARC: Member2d = Member2d::Arc([0.0, 0.0, 0.01, 0.0, TAU]);
    let document = |geometry: &[Member2d]| {
        decode(pattern_document(&PatternSpec {
            frame: &XY,
            seed: 10,
            kind: 2,
            counts: [6, 0],
            steps: [TAU / 6.0, 0.0],
            geometry,
            guid: true,
        }))
    };
    let plain = document(&[ARC]);
    let with = document(&[Member2d::Construction(&ARC)]);
    assert!(plain
        .ir()
        .design
        .features
        .iter()
        .any(|feature| matches!(feature.definition.operation, FeatureOperation::Pattern(_))));
    assert_eq!(plain.ir().design.features, with.ir().design.features);
}

#[test]
fn a_construction_curve_does_not_change_a_loft_with_a_guide() {
    let at = |height| ProfileFrame {
        origin: [0.0, 0.0, height],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let guide = || ProfileFrame {
        origin: [0.0, 0.0, 0.0],
        normal: [0.0, 1.0, 0.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let document = |section: Vec<Member2d>, path: Vec<Member2d>| {
        decode(loft_document_with(
            &[
                (at(0.0), section),
                (at(0.02), vec![Member2d::Circle([0.0, 0.0, 0.005])]),
            ],
            &[(guide(), path)],
            None,
        ))
    };
    let circle = Member2d::Circle([0.0, 0.0, 0.008]);
    let arc = Member2d::Arc([0.0, 0.0, 0.009, 0.0, FRAC_PI_2]);
    let plain = document(vec![circle], vec![arc]);
    let with = document(
        vec![Member2d::Construction(&FROM_ORIGIN), circle],
        vec![Member2d::Construction(&ACROSS), arc],
    );
    let FeatureOperation::Loft(loft) = &plain.ir().design.features[0].definition.operation else {
        panic!("expected a loft");
    };
    assert_eq!(loft.guides.len(), 1);
    assert_eq!(plain.ir().design.features, with.ir().design.features);
}
