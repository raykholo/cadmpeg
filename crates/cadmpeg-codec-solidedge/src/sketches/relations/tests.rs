// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::f64::consts::{FRAC_PI_2, PI};

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::ops::sketch::{
    DefiningRole, EntityDefinition, Operand, Planar, PlanarCurve, SketchRelation,
};
use cadmpeg_ir::validate::validate_neutral;

use crate::test_support::{
    profile_group, sketch_document_with_classes, Member2d, ProfileFrame, SKETCH_CLASSES,
};

const EPS_MM: f64 = 1e-9;
const SET: u32 = 100;
/// The identifier of the first member; the others follow it.
const FIRST: u32 = 200;
const XY: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};
const UNREAD: &str = "sketch.relations-unread";
const DISAGREES: &str = "sketch.relation-disagrees";

/// A 40 mm by 20 mm rectangle from the origin, counterclockwise: the lines
/// 200 to 203.
const RECTANGLE: [Member2d; 4] = [
    Member2d::Line([0.0, 0.0, 0.04, 0.0]),
    Member2d::Line([0.04, 0.0, 0.04, 0.02]),
    Member2d::Line([0.04, 0.02, 0.0, 0.02]),
    Member2d::Line([0.0, 0.02, 0.0, 0.0]),
];

/// An object of `size` bytes with the words `words`, less its frame.
fn item(size: usize, words: &[(usize, u32)]) -> Vec<u8> {
    let mut bytes = vec![0_u8; size];
    for (at, word) in words {
        bytes[*at..*at + 4].copy_from_slice(&word.to_le_bytes());
    }
    bytes.split_off(8)
}

/// The four words of a relation: two operands and two point indices.
fn relation(words: [u32; 4]) -> Vec<u8> {
    item(
        46,
        &[
            (8, words[0]),
            (12, words[1]),
            (16, words[2]),
            (20, words[3]),
        ],
    )
}

/// The document of a profile with `curves` and then `items`, each with its
/// class and its bytes after the frame.
fn decode(curves: &[Member2d], items: &[(&'static str, Vec<u8>)]) -> DecodeResult {
    let mut members = curves.to_vec();
    members.extend(items.iter().map(|_| Member2d::Constraint));
    let mut group = profile_group(SET, &XY, 1, FIRST, &members);
    // The support builder gives a hole position the form 17.
    let mut classes = SKETCH_CLASSES.to_vec();
    classes.extend(["Unused First", "Unused Second", "CLSID_JHole2d"]);
    for (index, (class, body)) in items.iter().enumerate() {
        let id = FIRST + u32::try_from(curves.len() + index).unwrap();
        let object = group.iter_mut().find(|object| object.id == id).unwrap();
        object.form = u16::try_from(classes.len()).unwrap();
        object.body.clone_from(body);
        classes.push(class);
    }
    let bytes =
        sketch_document_with_classes("JMProtrusionFunction", 72, SET + 1, vec![group], &classes);
    crate::test_support::decode(bytes)
}

fn losses(result: &DecodeResult, code: &str) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .map(|loss| loss.message.clone())
        .collect()
}

fn stated(result: &DecodeResult) -> Vec<SketchRelation<Planar>> {
    result
        .ir()
        .design
        .sketch_constraints
        .iter()
        .map(|constraint| constraint.relation.clone())
        .collect()
}

/// The one relation that `item` states on `curves`, which charges no loss of
/// an unread or disagreeing relation and no sketch finding.
fn only(curves: &[Member2d], class: &'static str, body: Vec<u8>) -> SketchRelation<Planar> {
    let result = decode(curves, &[(class, body)]);
    assert!(losses(&result, UNREAD).is_empty(), "{class}");
    assert!(losses(&result, DISAGREES).is_empty(), "{class}");
    assert_no_sketch_findings(&result);
    let mut found = stated(&result);
    assert_eq!(found.len(), 1, "{class}");
    found.remove(0)
}

fn assert_no_sketch_findings(result: &DecodeResult) {
    let about: Vec<_> = validate_neutral(result.ir())
        .unwrap()
        .findings
        .into_iter()
        .filter(|finding| format!("{finding:?}").contains("sketch"))
        .collect();
    assert!(about.is_empty(), "{about:?}");
}

/// The key of an entity operand.
fn key(operand: &Operand<Planar>) -> String {
    let Operand::Entity(id) = operand else {
        panic!("{operand:?} is no entity");
    };
    id.as_str().split_once('#').unwrap().1.to_owned()
}

fn keys(a: &Operand<Planar>, b: &Operand<Planar>) -> [String; 2] {
    [key(a), key(b)]
}

#[test]
fn a_keypoint_joins_the_points_that_its_indices_name() {
    let result = decode(
        &RECTANGLE,
        &[("CLSID_JKeyPoint2d", relation([200, 201, 1, 0]))],
    );
    let found = stated(&result);
    let [SketchRelation::Coincident { a, b }] = found.as_slice() else {
        panic!("{found:?}");
    };
    assert_eq!(keys(a, b), ["200-end", "201-start"]);
    let point = result
        .ir()
        .design
        .sketch_entities
        .iter()
        .find(|entity| entity.id.as_str().ends_with("#200-end"))
        .unwrap();
    assert_eq!(point.roles.len(), 1);
    assert_eq!(point.roles[0].role, DefiningRole::End);
    assert!(point.roles[0].of.as_str().ends_with("#200"));
    let EntityDefinition::Free(PlanarCurve::Point(at)) = &point.definition else {
        panic!("{:?}", point.definition);
    };
    assert!((at.get().u - 40.0).abs() <= EPS_MM && at.get().v.abs() <= EPS_MM);
    assert!(result
        .ir()
        .design
        .sketch_entities
        .iter()
        .all(|entity| entity.construction.is_none()));
    assert_no_sketch_findings(&result);
}

#[test]
fn two_relations_at_one_point_state_one_point_entity() {
    let result = decode(
        &RECTANGLE,
        &[
            ("CLSID_JKeyPoint2d", relation([200, 201, 1, 0])),
            ("CLSID_JKeyPoint2d", relation([201, 202, 1, 0])),
            ("AlignHorizontal Constraint", relation([200, 200, 0, 1])),
        ],
    );
    assert_eq!(stated(&result).len(), 3);
    // Four lines, and the points 200-start, 200-end, 201-start, 201-end and
    // 202-start.
    assert_eq!(result.ir().design.sketch_entities.len(), 9);
    assert_no_sketch_findings(&result);
}

#[test]
fn a_keypoint_at_the_middle_of_a_line_is_a_midpoint() {
    let curves = [
        Member2d::Line([0.0, 0.0, 0.04, 0.0]),
        Member2d::Circle([0.02, 0.0, 0.005]),
    ];
    for words in [[200, 201, 2, 0], [201, 200, 0, 2]] {
        let found = only(&curves, "KeyPoint Constraint", relation(words));
        let SketchRelation::Midpoint { point, of } = found else {
            panic!("{found:?}");
        };
        assert!(point.as_str().ends_with("#201-center"));
        assert_eq!(key(&of), "200");
    }
}

#[test]
fn the_ends_of_a_clockwise_arc_are_exchanged() {
    // The stored start, at angle 0, is at (10, 0) mm.
    let line = Member2d::Line([0.01, 0.0, 0.03, 0.0]);
    let angles = [0.0, 0.0, 0.01, 0.0, FRAC_PI_2];
    for (direction, end) in [(1, "201-start"), (0, "201-end")] {
        let curves = [line, Member2d::DirectedArc(angles, direction)];
        let found = only(&curves, "CLSID_JKeyPoint2d", relation([200, 201, 0, 1]));
        let SketchRelation::Coincident { a, b } = &found else {
            panic!("{found:?}");
        };
        assert_eq!(keys(a, b), ["200-start", end]);
    }
}

#[test]
fn a_hole_position_is_its_own_point() {
    let curves = [
        Member2d::Line([0.0, 0.0, 0.04, 0.0]),
        Member2d::Hole([0.04, 0.0]),
    ];
    let found = only(&curves, "CLSID_JKeyPoint2d", relation([201, 200, 0, 1]));
    let SketchRelation::Coincident { a, b } = &found else {
        panic!("{found:?}");
    };
    assert_eq!(keys(a, b), ["201", "200-end"]);
}

#[test]
fn a_point_on_a_curve_is_coincident_with_the_curve() {
    let curves = [
        Member2d::Line([0.0, 0.0, 0.04, 0.0]),
        Member2d::Line([0.01, 0.0, 0.01, 0.02]),
        Member2d::Circle([0.0, 0.0, 0.04]),
    ];
    for (words, expected) in [
        ([201, 200, 0, 0], ["201-start", "200"]),
        ([200, 202, 1, 0], ["200-end", "202"]),
    ] {
        for class in ["CLSID_JPointOn2d", "OnElement Constraint"] {
            let found = only(&curves, class, relation(words));
            let SketchRelation::Coincident { a, b } = &found else {
                panic!("{found:?}");
            };
            assert_eq!(keys(a, b), expected);
        }
    }
}

#[test]
fn horizontal_and_vertical_name_one_line() {
    for class in ["CLSID_JHoriz2d", "Horizontal Constraint"] {
        let found = only(&RECTANGLE, class, item(14, &[(8, 200)]));
        assert!(
            matches!(&found, SketchRelation::Horizontal { a, b: None } if key(a) == "200"),
            "{found:?}"
        );
    }
    for class in ["CLSID_JVert2d", "Vertical Constraint"] {
        let found = only(&RECTANGLE, class, item(14, &[(8, 201)]));
        assert!(
            matches!(&found, SketchRelation::Vertical { a, b: None } if key(a) == "201"),
            "{found:?}"
        );
    }
}

#[test]
fn a_fix_locks_its_curve_as_a_whole() {
    let found = only(
        &RECTANGLE,
        "CLSID_JFix2d",
        item(30, &[(8, 201), (12, u32::MAX)]),
    );
    assert!(
        matches!(&found, SketchRelation::Fixed { of } if key(of) == "201"),
        "{found:?}"
    );
}

#[test]
fn a_fix_with_a_point_index_locks_that_point() {
    for (index, point) in [(0, "201-start"), (1, "201-end")] {
        let found = only(
            &RECTANGLE,
            "CLSID_JFix2d",
            item(30, &[(8, 201), (12, index)]),
        );
        assert!(
            matches!(&found, SketchRelation::Fixed { of } if key(of) == point),
            "{found:?}"
        );
    }
}

#[test]
fn a_fix_of_a_middle_or_of_a_point_of_another_curve_is_unread() {
    const POLES: [[f64; 2]; 4] = [[0.0, 0.0], [0.01, 0.01], [0.02, 0.01], [0.03, 0.0]];
    let spline = [Member2d::Spline(&POLES, &[(4, 0.0), (4, 1.0)])];
    let circle = [Member2d::Circle([0.0, 0.0, 0.01])];
    for (curves, operand, index) in [
        (&RECTANGLE[..], 201, 2),
        (&spline[..], 200, 1),
        (&circle[..], 200, 0),
    ] {
        let result = decode(
            curves,
            &[("CLSID_JFix2d", item(30, &[(8, operand), (12, index)]))],
        );
        assert!(stated(&result).is_empty());
        assert_eq!(losses(&result, UNREAD).len(), 1);
    }
}

#[test]
fn a_relation_can_name_a_construction_line() {
    // The construction line runs from the corner (40, 20) mm in the direction
    // of the lower side.
    const LINE: Member2d = Member2d::Line([0.04, 0.02, 0.07, 0.02]);
    let mut curves = RECTANGLE.to_vec();
    curves.push(Member2d::Construction(&LINE));
    let result = decode(
        &curves,
        &[
            ("CLSID_JParallel2d", relation([200, 204, 0, 0])),
            ("CLSID_JKeyPoint2d", relation([201, 204, 1, 0])),
            ("CLSID_JPerpendicular2d", relation([200, 204, 0, 0])),
        ],
    );
    assert!(losses(&result, UNREAD).is_empty());
    assert_eq!(losses(&result, DISAGREES).len(), 1);
    assert_no_sketch_findings(&result);
    let found = stated(&result);
    assert!(
        matches!(
            &found[..],
            [SketchRelation::Parallel { a, b }, SketchRelation::Coincident { a: c, b: d }]
                if keys(a, b) == ["200", "204"] && keys(c, d) == ["201-end", "204-start"]
        ),
        "{found:?}"
    );
    for (name, flag) in [("204", true), ("204-start", true), ("201-end", false)] {
        let entity = result
            .ir()
            .design
            .sketch_entities
            .iter()
            .find(|entity| entity.id.as_str().ends_with(&format!("#{name}")))
            .unwrap();
        assert_eq!(entity.construction, Some(flag), "{name}");
    }
}

#[test]
fn an_alignment_names_two_points() {
    let current = |words: [u32; 4]| {
        item(
            74,
            &[
                (12, words[0]),
                (16, words[1]),
                (20, words[2]),
                (24, words[3]),
            ],
        )
    };
    // Both ends of the lower side are at y = 0. The left side runs down from
    // (0, 20) mm, so its start is above the origin.
    let across = [200, 201, 0, 0];
    let up = [200, 203, 0, 0];
    for (class, body) in [
        ("CLSID_JAlignHz2d", current(across)),
        ("AlignHorizontal Constraint", relation(across)),
    ] {
        let found = only(&RECTANGLE, class, body);
        let SketchRelation::Horizontal { a, b: Some(b) } = &found else {
            panic!("{found:?}");
        };
        assert_eq!(keys(a, b), ["200-start", "201-start"]);
    }
    for (class, body) in [
        ("CLSID_JAlignVt2d", current(up)),
        ("AlignVertical Constraint", relation(up)),
    ] {
        let found = only(&RECTANGLE, class, body);
        let SketchRelation::Vertical { a, b: Some(b) } = &found else {
            panic!("{found:?}");
        };
        assert_eq!(keys(a, b), ["200-start", "203-start"]);
    }
}

#[test]
fn a_relation_of_two_curves_names_both() {
    let curves = [
        Member2d::Line([0.0, 0.0, 0.04, 0.0]),
        Member2d::Line([0.04, 0.02, 0.0, 0.02]),
        Member2d::Line([0.05, 0.0, 0.07, 0.0]),
        Member2d::Line([0.0, 0.0, 0.0, 0.02]),
        Member2d::Circle([0.02, 0.01, 0.01]),
        Member2d::Arc([0.02, 0.01, 0.005, 0.0, PI]),
        Member2d::Circle([0.04, 0.01, 0.01]),
    ];
    let pair = |a, b| item(22, &[(8, a), (12, b)]);
    let operands = |found: &SketchRelation<Planar>| match found {
        SketchRelation::Parallel { a, b } => ("parallel", keys(a, b)),
        SketchRelation::Perpendicular { a, b } => ("perpendicular", keys(a, b)),
        SketchRelation::Collinear { a, b } => ("collinear", keys(a, b)),
        SketchRelation::Concentric { a, b } => ("concentric", keys(a, b)),
        SketchRelation::Tangent {
            a,
            b,
            contact: None,
        } => ("tangent", keys(a, b)),
        SketchRelation::Equal { members } => ("equal", keys(&members[0], &members[1])),
        other => panic!("{other:?}"),
    };
    for (class, a, b, name) in [
        ("CLSID_JParallel2d", 200, 201, "parallel"),
        ("CLSID_JPerpendicular2d", 200, 203, "perpendicular"),
        ("CLSID_JColinear2d", 200, 202, "collinear"),
        ("CLSID_JConcentric2d", 204, 205, "concentric"),
        ("Concentric Constraint", 205, 204, "concentric"),
        ("CLSID_JTangent2d", 200, 204, "tangent"),
        ("Tangent Constraint", 204, 206, "tangent"),
        ("CLSID_JEqual2d", 200, 201, "equal"),
        ("Equal Constraint", 204, 206, "equal"),
    ] {
        let found = only(&curves, class, pair(a, b));
        assert_eq!(operands(&found), (name, [a.to_string(), b.to_string()]));
    }
}

#[test]
fn a_relation_that_the_curves_do_not_meet_is_not_stated() {
    for (class, body) in [
        // The lower side is horizontal.
        ("CLSID_JVert2d", item(38, &[(8, 200)])),
        ("CLSID_JKeyPoint2d", relation([200, 201, 0, 0])),
        ("CLSID_JParallel2d", item(22, &[(8, 200), (12, 201)])),
        ("CLSID_JEqual2d", item(22, &[(8, 200), (12, 201)])),
    ] {
        let result = decode(&RECTANGLE, &[(class, body)]);
        assert!(stated(&result).is_empty(), "{class}");
        assert_eq!(result.ir().design.sketch_entities.len(), 4);
        assert!(losses(&result, DISAGREES)[0].starts_with("1 "), "{class}");
        assert!(losses(&result, UNREAD).is_empty());
    }
}

#[test]
fn a_relation_with_an_operand_outside_the_profile_is_unread() {
    for (class, body) in [
        ("CLSID_JKeyPoint2d", relation([200, 1, 1, 0])),
        ("CLSID_JHoriz2d", item(38, &[(8, 1)])),
        // The index 3 names no point of a line.
        ("CLSID_JKeyPoint2d", relation([200, 201, 3, 0])),
        // The object ends before its second operand.
        ("CLSID_JEqual2d", item(14, &[(8, 200)])),
    ] {
        let result = decode(&RECTANGLE, &[(class, body)]);
        assert!(stated(&result).is_empty(), "{class}");
        assert!(losses(&result, UNREAD)[0].starts_with("1 "), "{class}");
        assert!(losses(&result, DISAGREES).is_empty());
    }
}

#[test]
fn a_spline_index_above_zero_names_the_end_only_where_the_points_agree() {
    let curves = [
        Member2d::Spline(
            &[[0.0, 0.0], [0.01, 0.02], [0.03, 0.02], [0.04, 0.0]],
            &[(4, 0.0), (4, 1.0)],
        ),
        Member2d::Line([0.04, 0.0, 0.0, 0.0]),
    ];
    for (index, end, joined) in [
        (0, 1, Some(["200-start", "201-end"])),
        (3, 0, Some(["200-end", "201-start"])),
        (3, 1, None),
        (2, 1, None),
    ] {
        let item = relation([FIRST, FIRST + 1, index, end]);
        let result = decode(&curves, &[("CLSID_JKeyPoint2d", item)]);
        let found: Vec<_> = stated(&result)
            .iter()
            .map(|relation| {
                let SketchRelation::Coincident { a, b } = relation else {
                    panic!("expected a coincidence, found {relation:?}");
                };
                keys(a, b)
            })
            .collect();
        let expected: Vec<[String; 2]> = joined
            .map(|names| names.map(str::to_owned))
            .into_iter()
            .collect();
        assert_eq!(found, expected, "index {index}");
        assert_eq!(losses(&result, UNREAD).len(), usize::from(joined.is_none()));
        assert!(losses(&result, DISAGREES).is_empty(), "index {index}");
    }
}
