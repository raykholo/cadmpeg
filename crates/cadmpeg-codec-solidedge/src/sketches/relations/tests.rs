// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::f64::consts::{FRAC_PI_2, PI};
use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::sketch::{
    AngleOperands, AngleSector, DefiningRole, DistanceAxis, EntityDefinition, Operand, Planar,
    PlanarCurve, RadialMeasure, SketchRelation,
};
use cadmpeg_ir::design::parameter::{ParameterDefinition, ParameterValue};
use cadmpeg_ir::design::selection::{Picks, PrincipalEntity};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::validate::validate_neutral;

use crate::test_support::{
    profile_group, sketch_document_with_classes, Member2d, Object, ProfileFrame, SKETCH_CLASSES,
};
use crate::SolidEdgeCodec;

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
const MODEL: &str = "sketch.model-operand-unresolved";
const DIMENSION: &str = "CLSID_JDim";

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

/// A synthetic dimension.
#[derive(Clone)]
struct Dim {
    kind: u8,
    /// The bytes at offsets 11 and 17.
    flags: [u8; 2],
    /// The byte at offset 15.
    state: u8,
    /// The offset of the operand count and the bytes of one operand.
    list: (usize, usize),
    /// The operands with their point index.
    operands: Vec<(u32, u32)>,
    reference: u32,
    value: f64,
}

impl Dim {
    fn linear(flags: [u8; 2], operands: [(u32, u32); 2], value: f64) -> Self {
        Self {
            kind: 1,
            flags,
            state: 0x81,
            list: (112, 38),
            operands: operands.to_vec(),
            reference: 0,
            value,
        }
    }

    fn body(&self) -> Vec<u8> {
        let (count_at, size) = self.list;
        let end = count_at + 4 + size * self.operands.len();
        let mut bytes = vec![0_u8; end + 200];
        bytes[8] = self.kind;
        bytes[11] = self.flags[0];
        bytes[15] = self.state;
        bytes[17] = self.flags[1];
        let mut put = |at: usize, word: u32| bytes[at..at + 4].copy_from_slice(&word.to_le_bytes());
        put(count_at, u32::try_from(self.operands.len()).unwrap());
        for (index, (object, point)) in self.operands.iter().enumerate() {
            let at = count_at + 4 + size * index;
            put(at, *object);
            put(at + 18, *point);
        }
        put(end + 8, self.reference);
        bytes[end + 16..end + 24].copy_from_slice(&self.value.to_le_bytes());
        bytes.split_off(8)
    }
}

/// The document of a profile with `curves` and then `items`, each with its
/// class and its bytes after the frame.
fn decode(curves: &[Member2d], items: &[(&'static str, Vec<u8>)]) -> DecodeResult {
    decode_beside(curves, items, &[])
}

/// The same document with the objects `beside`, which the profile does not
/// list. Their identifiers follow those of `items`.
fn decode_beside(
    curves: &[Member2d],
    items: &[(&'static str, Vec<u8>)],
    beside: &[(&'static str, Vec<u8>)],
) -> DecodeResult {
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
    for (index, (class, body)) in beside.iter().enumerate() {
        group.push(Object {
            id: FIRST + u32::try_from(members.len() + index).unwrap(),
            form: u16::try_from(classes.len()).unwrap(),
            flags: 0,
            body: body.clone(),
        });
        classes.push(class);
    }
    let bytes =
        sketch_document_with_classes("JMProtrusionFunction", 72, SET + 1, vec![group], &classes);
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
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
            (
                DIMENSION,
                Dim::linear([0, 1], [(200, 0), (200, 1)], 0.04).body(),
            ),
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
        (
            DIMENSION,
            Dim::linear([0, 1], [(200, 0), (200, 1)], 0.041).body(),
        ),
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
        (
            DIMENSION,
            Dim::linear([0, 1], [(200, 0), (1, 1)], 0.04).body(),
        ),
    ] {
        let result = decode(&RECTANGLE, &[(class, body)]);
        assert!(stated(&result).is_empty(), "{class}");
        assert!(losses(&result, UNREAD)[0].starts_with("1 "), "{class}");
        assert!(losses(&result, DISAGREES).is_empty());
    }
}

/// The operands, the axis and the value in millimetres of a distance.
fn measured(found: &SketchRelation<Planar>) -> ([String; 2], DistanceAxis<Planar>, f64) {
    let SketchRelation::Distance {
        a,
        b,
        along: Some(along),
        doubled: None,
        value: Dimension::Literal(value),
    } = found
    else {
        panic!("{found:?}");
    };
    (keys(a, b), along.clone(), value.get())
}

#[test]
fn the_flags_of_a_linear_dimension_select_its_axis() {
    // A 3-4-5 triangle: the diagonal runs from (0, 0) to (30, 40) mm.
    let curves = [Member2d::Line([0.0, 0.0, 0.03, 0.04])];
    for (flags, value, axis) in [
        ([0x01, 0x40], 0.05, DistanceAxis::Aligned),
        ([0x08, 0x41], 0.03, DistanceAxis::Horizontal),
        ([0x0c, 0x01], 0.04, DistanceAxis::Vertical),
    ] {
        for list in [(112, 38), (120, 38), (124, 38), (140, 38), (144, 38)] {
            let dim = Dim {
                list,
                ..Dim::linear(flags, [(200, 0), (200, 1)], value)
            };
            let (operands, along, stored) = measured(&only(&curves, DIMENSION, dim.body()));
            assert_eq!(operands, ["200-start", "200-end"]);
            assert_eq!(along, axis);
            assert!((stored - value * 1000.0).abs() <= EPS_MM);
        }
        // The shorter operands hold one line and no point index that reads.
        for list in [(92, 30), (88, 22)] {
            let dim = Dim {
                list,
                operands: vec![(200, 0)],
                ..Dim::linear(flags, [(200, 0), (200, 1)], value)
            };
            assert_eq!(measured(&only(&curves, DIMENSION, dim.body())).1, axis);
        }
    }
}

#[test]
fn a_distance_along_an_axis_runs_to_the_greater_coordinate() {
    let dim = Dim::linear([0, 1], [(200, 1), (200, 0)], 0.04);
    let (operands, along, _) = measured(&only(&RECTANGLE, DIMENSION, dim.body()));
    assert_eq!(operands, ["200-start", "200-end"]);
    assert_eq!(along, DistanceAxis::Horizontal);
}

#[test]
fn a_dimension_with_a_reference_line_measures_from_the_line() {
    for operands in [[(200, 1), (202, 1)], [(202, 1), (200, 1)]] {
        let dim = Dim {
            reference: 200,
            ..Dim::linear([0, 0], operands, 0.02)
        };
        let (operands, along, value) = measured(&only(&RECTANGLE, DIMENSION, dim.body()));
        assert_eq!(operands, ["200", "202-end"]);
        assert_eq!(along, DistanceAxis::Aligned);
        assert!((value - 20.0).abs() <= EPS_MM);
    }
    // A reference line that is no operand is not read.
    let dim = Dim {
        reference: 201,
        ..Dim::linear([0, 0], [(200, 1), (202, 1)], 0.02)
    };
    let result = decode(&RECTANGLE, &[(DIMENSION, dim.body())]);
    assert!(stated(&result).is_empty());
    assert_eq!(losses(&result, UNREAD).len(), 1);
}

#[test]
fn a_radius_and_a_diameter_dimension_store_the_radius() {
    let curves = [
        Member2d::Circle([0.0, 0.0, 0.0125]),
        Member2d::Arc([0.05, 0.0, 0.0125, 0.0, PI]),
    ];
    for kind in [2, 4] {
        for (operand, list) in [(200, (120, 38)), (201, (112, 38)), (201, (92, 30))] {
            let dim = Dim {
                kind,
                list,
                operands: vec![(operand, 0)],
                ..Dim::linear([0, 0], [(0, 0); 2], 0.0125)
            };
            let found = only(&curves, DIMENSION, dim.body());
            let SketchRelation::Radial {
                of,
                measure: RadialMeasure::Radius,
                value: Dimension::Literal(value),
            } = &found
            else {
                panic!("{found:?}");
            };
            assert!(of.as_str().ends_with(&format!("#{operand}")));
            assert!((value.get() - 12.5).abs() <= EPS_MM);
        }
    }
}

#[test]
fn a_dimension_of_another_kind_is_unread() {
    let dim = Dim {
        kind: 9,
        operands: vec![(200, 0)],
        ..Dim::linear([0, 0], [(0, 0); 2], FRAC_PI_2)
    };
    let result = decode(&RECTANGLE, &[(DIMENSION, dim.body())]);
    assert!(stated(&result).is_empty());
    assert_eq!(losses(&result, UNREAD).len(), 1);
}

#[test]
fn kind_5_stores_the_full_diameter() {
    let curves = [Member2d::Circle([0.0, 0.0, 0.0125])];
    let dim = Dim {
        kind: 5,
        operands: vec![(200, 0)],
        ..Dim::linear([0, 0], [(0, 0); 2], 0.025)
    };
    let found = only(&curves, DIMENSION, dim.body());
    let SketchRelation::Radial {
        measure: RadialMeasure::Diameter,
        value: Dimension::Literal(value),
        ..
    } = &found
    else {
        panic!("{found:?}");
    };
    assert!((value.get() - 25.0).abs() <= EPS_MM);
}

#[test]
fn a_dimension_with_the_driving_bit_clear_binds_a_driven_parameter() {
    let dim = Dim::linear([0, 1], [(200, 0), (200, 1)], 0.04);
    for state in [0x01, 0x81] {
        let result = decode(
            &RECTANGLE,
            &[(
                DIMENSION,
                Dim {
                    state,
                    ..dim.clone()
                }
                .body(),
            )],
        );
        measured(&stated(&result)[0]);
        assert!(result.ir().design.parameters.is_empty());
    }
    for state in [0x00, 0x80] {
        let result = decode(
            &RECTANGLE,
            &[(
                DIMENSION,
                Dim {
                    state,
                    ..dim.clone()
                }
                .body(),
            )],
        );
        let found = stated(&result);
        let [SketchRelation::Distance {
            value: Dimension::Parameter(id),
            ..
        }] = found.as_slice()
        else {
            panic!("{found:?}");
        };
        let [parameter] = result.ir().design.parameters.as_slice() else {
            panic!("one parameter");
        };
        assert_eq!(&parameter.id, id);
        assert_eq!(parameter.definition, ParameterDefinition::Driven);
        assert_eq!(parameter.kind, Some(ValueKind::Quantity(Quantity::LENGTH)));
        let Some(ParameterValue::Number(value)) = parameter.value else {
            panic!("{:?}", parameter.value);
        };
        assert!((value.get() - 40.0).abs() <= EPS_MM);
        let findings = validate_neutral(result.ir()).unwrap().findings;
        assert!(
            !format!("{findings:?}").contains("parameter"),
            "{findings:?}"
        );
        assert_no_sketch_findings(&result);
    }
}

/// The axis, the sector and the value in radians of an angle to line 200.
fn angle(found: &SketchRelation<Planar>) -> (PrincipalEntity, Option<AngleSector>, f64) {
    let SketchRelation::Angle {
        between: AngleOperands::Between([Operand::Frame(axis), line]),
        sector,
        value: Dimension::Literal(value),
    } = found
    else {
        panic!("{found:?}");
    };
    assert_eq!(key(line), "200");
    (*axis, sector.clone(), value.get())
}

#[test]
fn an_angle_runs_from_a_local_axis_to_the_line() {
    // The line runs at 30 degrees to the local x axis.
    let third = 3.0_f64.sqrt() / 2.0;
    let curves = [Member2d::Line([0.0, 0.0, 0.02 * third, 0.01])];
    let directed = |second_reversed, clockwise| {
        Some(AngleSector::Directed {
            second_reversed,
            clockwise,
        })
    };
    for (direction, value, axis, sector) in [
        (
            0x00,
            PI / 6.0,
            PrincipalEntity::XAxis,
            directed(false, false),
        ),
        (
            0x00,
            7.0 * PI / 6.0,
            PrincipalEntity::XAxis,
            directed(true, false),
        ),
        (
            0x00,
            5.0 * PI / 6.0,
            PrincipalEntity::XAxis,
            directed(true, true),
        ),
        (
            0x04,
            PI / 3.0,
            PrincipalEntity::YAxis,
            directed(false, true),
        ),
    ] {
        let dim = Dim {
            kind: 3,
            operands: vec![(200, 0)],
            ..Dim::linear([direction, 0], [(0, 0); 2], value)
        };
        let (found_axis, found_sector, found) = angle(&only(&curves, DIMENSION, dim.body()));
        assert_eq!(found_axis, axis);
        assert_eq!(found_sector, sector);
        assert!((found - value).abs() <= EPS_MM);
    }
    // At a right angle, two sectors have the value.
    let dim = Dim {
        kind: 3,
        operands: vec![(200, 0)],
        ..Dim::linear([0x04, 0], [(0, 0); 2], FRAC_PI_2)
    };
    assert_eq!(angle(&only(&RECTANGLE, DIMENSION, dim.body())).1, None);
    let wrong = Dim { value: 1.0, ..dim };
    let result = decode(&RECTANGLE, &[(DIMENSION, wrong.body())]);
    assert!(stated(&result).is_empty());
    assert_eq!(losses(&result, DISAGREES).len(), 1);
}

#[test]
fn the_size_of_a_hole_position_is_unread() {
    let dim = Dim {
        kind: 4,
        operands: vec![(200, 0)],
        ..Dim::linear([0, 0], [(0, 0); 2], 0.003)
    };
    let result = decode(&[Member2d::Hole([0.01, 0.01])], &[(DIMENSION, dim.body())]);
    assert!(stated(&result).is_empty());
    assert!(losses(&result, UNREAD)[0].ends_with("1 give the size of a hole position"));
}

#[test]
fn the_gap_between_concentric_curves_is_unread() {
    let curves = [
        Member2d::Circle([0.0, 0.0, 0.01]),
        Member2d::Circle([0.0, 0.0, 0.015]),
    ];
    let dim = Dim::linear([0x80, 0], [(200, 0), (201, 0)], 0.005);
    let result = decode(&curves, &[(DIMENSION, dim.body())]);
    assert!(stated(&result).is_empty());
    assert_eq!(losses(&result, UNREAD).len(), 1);
    assert!(losses(&result, DISAGREES).is_empty());
}

#[test]
fn a_fixed_relation_holds_a_curve_or_a_point_of_it() {
    for (index, expected) in [(0xFFFF_FFFF, "200"), (0, "200-start"), (1, "200-end")] {
        let found = only(
            &RECTANGLE,
            "CLSID_JFix2d",
            item(38, &[(8, 200), (12, index)]),
        );
        let SketchRelation::Fixed { of } = &found else {
            panic!("{found:?}");
        };
        assert_eq!(key(of), expected);
    }
}

/// An offset of `distance` metres with (source, result) pairs.
fn offset(distance: f64, pairs: &[[u32; 2]]) -> Vec<u8> {
    let mut words = vec![(8, u32::try_from(pairs.len()).unwrap())];
    for (index, [source, result]) in pairs.iter().enumerate() {
        words.push((40 + 12 * index, *source));
        words.push((44 + 12 * index, *result));
    }
    let mut body = item(42 + 12 * pairs.len(), &words);
    body[4..12].copy_from_slice(&distance.to_le_bytes());
    body
}

#[test]
fn an_offset_takes_its_side_from_the_curves() {
    let curves = [
        Member2d::Line([0.0, 0.0, 0.04, 0.0]),
        Member2d::Line([0.0, 0.005, 0.04, 0.005]),
        Member2d::Line([0.04, -0.005, 0.0, -0.005]),
        Member2d::Arc([0.0, 0.0, 0.01, 0.0, PI]),
        Member2d::Arc([0.0, 0.0, 0.015, 0.0, PI]),
        Member2d::Line([0.0, 0.001, 0.04, 0.005]),
    ];
    for (pairs, distance) in [
        (&[[200, 201]][..], 5.0),
        (&[[200, 202], [203, 204]][..], -5.0),
        (&[[204, 203]][..], 5.0),
    ] {
        let found = only(&curves, "CLSID_JOffsetCns2d", offset(0.005, pairs));
        let SketchRelation::Offset(found) = &found else {
            panic!("{found:?}");
        };
        assert_eq!(found.pairs.len(), pairs.len());
        assert!(found.pairs[0][0]
            .as_str()
            .ends_with(&format!("#{}", pairs[0][0])));
        let Dimension::Literal(value) = found.distance else {
            panic!("{:?}", found.distance);
        };
        assert!((value.get() - distance).abs() <= EPS_MM);
    }
    // Two sides, another distance, and a result that is not parallel.
    for (pairs, distance) in [
        (&[[200, 201], [200, 202]][..], 0.005),
        (&[[200, 201]][..], 0.004),
        (&[[200, 205]][..], 0.001),
    ] {
        let result = decode(&curves, &[("CLSID_JOffsetCns2d", offset(distance, pairs))]);
        assert!(stated(&result).is_empty());
        assert_eq!(losses(&result, DISAGREES).len(), 1);
    }
    // The count is more than the object holds.
    let mut short = offset(0.005, &[[200, 201]]);
    short[0] = 9;
    let result = decode(&curves, &[("CLSID_JOffsetCns2d", short)]);
    assert_eq!(losses(&result, UNREAD).len(), 1);
}

const PROXY: &str = "CLSID_JMTopologyProxy";
const LINE_ID: [u8; 16] = [
    0xc0, 0x13, 0x4e, 0x2d, 0xd1, 0xd3, 0xcd, 0x11, 0x8a, 0xea, 0x08, 0x00, 0x36, 0x01, 0xb4, 0x4a,
];
const ARC_ID: [u8; 16] = [
    0x00, 0x0a, 0x65, 0x9d, 0xe1, 0xd3, 0xcd, 0x11, 0x8a, 0xea, 0x08, 0x00, 0x36, 0x01, 0xb4, 0x4a,
];

/// A proxy whose projected curve has the class `id` and the bytes `fields`.
fn proxy(id: [u8; 16], fields: &[u8]) -> Vec<u8> {
    let mut body = vec![0_u8; 40];
    body.extend(id);
    body.extend([0; 2]);
    body.extend(fields);
    body.extend([0; 12]);
    body
}

fn reals(values: &[f64]) -> Vec<u8> {
    values
        .iter()
        .flat_map(|value| value.to_le_bytes())
        .collect()
}

fn model_line(ends: [f64; 4]) -> Vec<u8> {
    proxy(LINE_ID, &reals(&ends))
}

/// The integers of the native name of a model operand.
fn model_name(operand: &Operand<Planar>) -> Vec<i64> {
    let Operand::Model(selection) = operand else {
        panic!("{operand:?} is no model operand");
    };
    let Picks::Named(picks) = &selection.picks else {
        panic!("{:?}", selection.picks);
    };
    let [pick] = picks.as_slice() else {
        panic!("{picks:?}");
    };
    assert!(pick.witness.is_none());
    match &pick.native.as_ref().unwrap().value {
        NativeNameValue::Integers(name) => name.clone(),
        other => panic!("{other:?}"),
    }
}

/// The one relation of `class` between the rectangle and the proxy 205.
fn with_proxy(class: &'static str, body: Vec<u8>, proxy: Vec<u8>) -> SketchRelation<Planar> {
    let result = decode_beside(&RECTANGLE, &[(class, body)], &[(PROXY, proxy)]);
    assert!(losses(&result, UNREAD).is_empty(), "{class}");
    assert!(losses(&result, DISAGREES).is_empty(), "{class}");
    assert_eq!(losses(&result, MODEL).len(), 1);
    assert_no_sketch_findings(&result);
    let mut found = stated(&result);
    assert_eq!(found.len(), 1, "{class}");
    found.remove(0)
}

#[test]
fn a_model_curve_is_named_by_its_proxy() {
    let line = model_line([0.04, 0.0, 0.06, 0.0]);
    let found = with_proxy(
        "CLSID_JKeyPoint2d",
        relation([200, 205, 1, 0]),
        line.clone(),
    );
    let SketchRelation::Coincident { a, b } = &found else {
        panic!("{found:?}");
    };
    assert_eq!(key(a), "200-end");
    assert_eq!(model_name(b), [205, 0]);

    let found = with_proxy(
        "CLSID_JColinear2d",
        item(22, &[(8, 200), (12, 205)]),
        line.clone(),
    );
    let SketchRelation::Collinear { b, .. } = &found else {
        panic!("{found:?}");
    };
    assert_eq!(model_name(b), [205]);

    let dim = Dim {
        reference: 205,
        ..Dim::linear([0, 0], [(205, 0), (202, 0)], 0.02)
    };
    let found = with_proxy(DIMENSION, dim.body(), line);
    let SketchRelation::Distance { a, b, .. } = &found else {
        panic!("{found:?}");
    };
    assert_eq!(model_name(a), [205]);
    assert_eq!(key(b), "202-start");
}

#[test]
fn a_clockwise_model_arc_keeps_its_stored_ends() {
    // The stored start, at angle 0, is at (40, 0) mm.
    for direction in [0, 1] {
        let mut fields = reals(&[0.03, 0.0, 0.01]);
        fields.push(direction);
        fields.extend(reals(&[0.0, FRAC_PI_2]));
        let found = with_proxy(
            "CLSID_JKeyPoint2d",
            relation([200, 205, 1, 1]),
            proxy(ARC_ID, &fields),
        );
        let SketchRelation::Coincident { b, .. } = &found else {
            panic!("{found:?}");
        };
        assert_eq!(model_name(b), [205, 1]);
    }
}

#[test]
fn a_model_line_at_no_distance_is_collinear_with_its_projection() {
    let found = with_proxy(
        "CLSID_JOffsetCns2d",
        offset(0.0, &[[205, 200]]),
        model_line([-0.01, 0.0, 0.06, 0.0]),
    );
    let SketchRelation::Collinear { a, b } = &found else {
        panic!("{found:?}");
    };
    assert_eq!(key(a), "200");
    assert_eq!(model_name(b), [205]);
}

#[test]
fn a_model_operand_without_one_readable_projection_is_unread() {
    let mut double = model_line([0.04, 0.0, 0.06, 0.0]);
    double.extend(LINE_ID);
    for (class, body) in [
        (PROXY, vec![0; 80]),
        (PROXY, double),
        ("CLSID_JExtRefObject", model_line([0.04, 0.0, 0.06, 0.0])),
    ] {
        let result = decode_beside(
            &RECTANGLE,
            &[("CLSID_JKeyPoint2d", relation([200, 205, 1, 0]))],
            &[(class, body)],
        );
        assert!(stated(&result).is_empty());
        assert!(losses(&result, UNREAD)[0].contains("1 name model geometry"));
        assert!(losses(&result, MODEL).is_empty());
    }
}
