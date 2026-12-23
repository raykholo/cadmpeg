// SPDX-License-Identifier: Apache-2.0
//! The entity that the axis reference of a circular pattern or a revolve
//! names.

use cadmpeg_ir::design::construction::{
    kinds, AxisValue, Construction, InputReference, InputRole, Relation, Subject,
};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::Pattern;
use cadmpeg_ir::design::ops::shared::PatternLayout;
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::analytic::CylinderSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::ids::{FaceId, SurfaceId};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::units::FinitePoint3;

use super::super::pattern::copied_with;
use super::super::{noted, timeline_feature, typed_timeline_with_read};
use super::{
    about, about_y, entity, left_and_centreline, part, part_of, rectangle, stored_in_order,
    with_centreline, Line, Part, Turn, FULL,
};
use crate::brep::attrib::NativeIdentity;
use crate::loss::SldprtLossCode;
use crate::resolved_features::axis_references::{AxisReference, AxisTarget};
use crate::resolved_features::patterns::PatternOperands;

const COPIES: &str = r#"<Dimension Name="D1">4</Dimension><Dimension Name="D3">360°</Dimension>"#;

/// The sketch that the parts of [`part_of`] hold.
const SKETCH: u32 = 8;
/// The reference axis that the parts of [`part_of`] hold.
const AXIS: u32 = 5;

/// The circular pattern about `turn` after or before a sketch of `lines`.
fn patterned(lines: &[Line], turn: Turn, sketch_first: bool) -> Part {
    stored_in_order(part_of(
        COPIES,
        lines,
        vec![turn],
        sketch_first,
        "moCirPattern_c",
    ))
}

const fn line_at(line: u16) -> AxisTarget {
    AxisTarget::SketchLine {
        source: SKETCH,
        line,
    }
}

const fn datum(source: u32) -> AxisTarget {
    AxisTarget::Datum { source }
}

/// The axis of the feature of `part` whose references name `targets`, and why
/// a reference gives no pick. Each reference stores `stored`, else the axis of
/// the feature.
fn referenced(
    part: &Part,
    targets: &[AxisTarget],
    stored: Option<&AxisValue>,
) -> (Construction<kinds::Axis>, Option<String>) {
    let record = part
        .native
        .feature_histories
        .iter()
        .flat_map(|history| &history.features)
        .find(|record| record.name == "Revolve1")
        .unwrap();
    let mut objects = part.objects();
    let axis = objects.revolutions.inputs[&record.id].axis.clone().unwrap();
    let references = (700..)
        .zip(targets)
        .map(|(offset, target)| AxisReference {
            lane: "lane".into(),
            offset,
            axis: stored.unwrap_or(&axis).clone(),
            target: target.clone(),
        })
        .collect();
    objects
        .axis_references
        .insert(record.id.clone(), references);
    let mut operands = PatternOperands::default();
    operands.axes.push(axis);
    objects.patterns.insert(record.id.clone(), operands);
    let (timeline, _, typed) =
        typed_timeline_with_read(&part.ir, &part.native, None, objects, &part.read);
    let axis = match &timeline_feature(&timeline, "Revolve1").definition.operation {
        FeatureOperation::Pattern(pattern) => {
            let PatternLayout::Circular(layout) = &pattern.layout else {
                panic!("the layout is circular");
            };
            layout.axis.clone()
        }
        FeatureOperation::Revolve(revolve) => revolve.axis.clone().unwrap(),
        operation => panic!("no axis: {operation:?}"),
    };
    assert!(axis.resolved.is_some());
    let note = noted(&typed.operations, SldprtLossCode::DesignAxisReferenceUnread);
    (axis, note.map(|note| note.message.clone()))
}

/// What the one input of `axis` coincides with, and whether the axis runs
/// against it.
fn pick(axis: &Construction<kinds::Axis>) -> Option<(PickTarget, Option<bool>)> {
    let [input] = &axis.inputs[..] else {
        return None;
    };
    let Some(InputReference::Picks(selection)) = &input.reference else {
        return None;
    };
    let Picks::Named(picks) = &selection.picks else {
        return None;
    };
    assert!(matches!(
        input.role,
        Some(InputRole {
            subject: Subject::Whole,
            relation: Relation::Coincident
        })
    ));
    let [pick] = picks.as_slice() else {
        panic!("one pick: {picks:?}");
    };
    Some((pick.target.clone(), input.reversed))
}

/// The line that `axis` coincides with.
fn picked_line(axis: &Construction<kinds::Axis>) -> Option<(String, Option<bool>)> {
    match pick(axis)? {
        (PickTarget::SketchEntity(line), reversed) => Some((line.as_str().to_owned(), reversed)),
        (target, _) => panic!("no line: {target:?}"),
    }
}

#[test]
fn a_circular_axis_picks_the_sketch_line_its_reference_names() {
    let up = patterned(&with_centreline(), about_y(), true);
    let down = patterned(
        &with_centreline(),
        about([0.0, 4.0, 0.0], [0.0, -1.0, 0.0]),
        true,
    );
    for (part, reversed) in [(up, None), (down, Some(true))] {
        let (axis, note) = referenced(&part, &[line_at(4)], None);
        assert_eq!(picked_line(&axis), Some((entity("axis"), reversed)));
        assert_eq!(note, None);
    }
}

#[test]
fn two_references_to_one_line_give_one_pick_and_to_two_lines_give_none() {
    let part = patterned(&left_and_centreline(), about_y(), true);
    let (axis, note) = referenced(&part, &[line_at(4), line_at(4)], None);
    assert_eq!(picked_line(&axis), Some((entity("axis"), None)));
    assert_eq!(note, None);

    let (axis, note) = referenced(&part, &[line_at(4), line_at(3)], None);
    assert_eq!(pick(&axis), None);
    let note = note.expect("two entities are charged");
    assert!(
        note.contains("+701") && note.contains("another entity"),
        "{note}"
    );
}

/// A source that no record has, a position past the lines, the line beside the
/// axis line, and a component of no known form give no pick.
#[test]
fn a_reference_with_no_line_on_its_axis_gives_no_pick() {
    let part = patterned(&with_centreline(), about_y(), true);
    let absent = AxisTarget::SketchLine {
        source: 99,
        line: 4,
    };
    for (target, class) in [
        (absent, "sketch line"),
        (line_at(9), "sketch line"),
        (line_at(3), "sketch line"),
        (AxisTarget::Unread, "unread"),
    ] {
        let (axis, note) = referenced(&part, &[target], None);
        assert_eq!(pick(&axis), None);
        let note = note.expect("the reference is charged");
        assert!(note.contains("+700") && note.contains(class), "{note}");
    }
}

#[test]
fn a_reference_to_a_later_sketch_gives_no_pick() {
    let part = patterned(&with_centreline(), about_y(), false);
    let (axis, note) = referenced(&part, &[line_at(4)], None);
    assert_eq!(pick(&axis), None);
    assert!(note.is_some());
}

/// A reference that stores another axis belongs to another operand.
#[test]
fn a_reference_that_stores_another_axis_is_left_out() {
    let part = patterned(&with_centreline(), about_y(), true);
    let other = about([30.0, 0.0, 0.0], [0.0, 1.0, 0.0]).axis_value();
    let (axis, note) = referenced(&part, &[line_at(4)], Some(&other));
    assert_eq!(pick(&axis), None);
    assert_eq!(note, None);
}

#[test]
fn a_circular_axis_picks_the_reference_axis_its_reference_names() {
    let part = patterned(&rectangle(10.0), about_y(), true);
    let (axis, note) = referenced(&part, &[datum(AXIS)], None);
    let Some((PickTarget::Datum { part: None, .. }, None)) = pick(&axis) else {
        panic!("the axis picks a datum: {:?}", axis.inputs);
    };
    assert_eq!(note, None);
    // A reference plane and an absent record are no reference axis.
    for source in [2, 99] {
        let (axis, note) = referenced(&part, &[datum(source)], None);
        assert_eq!(pick(&axis), None);
        let note = note.expect("the reference is charged");
        assert!(note.contains("reference axis"), "{note}");
    }
}

#[test]
fn a_revolve_with_no_profile_line_on_its_axis_picks_what_its_reference_names() {
    let off = part(
        FULL,
        &rectangle(10.0),
        vec![about([-5.0, 0.0, 0.0], [0.0, 1.0, 0.0])],
    );
    let (axis, note) = referenced(&off, &[datum(AXIS)], None);
    assert!(matches!(
        pick(&axis),
        Some((PickTarget::Datum { .. }, None))
    ));
    assert_eq!(note, None);
    let (axis, note) = referenced(&off, &[datum(99)], None);
    assert!(axis.inputs.is_empty());
    assert!(note.is_some());

    let on = part(FULL, &with_centreline(), vec![about_y()]);
    let (axis, note) = referenced(&on, &[datum(AXIS)], None);
    assert_eq!(picked_line(&axis), Some((entity("axis"), None)));
    assert_eq!(note, None);
}

/// The stored identity of the cylinder that an axis reference names: a side
/// face of the sketch `8`.
const AXIS_FACE: [u32; 5] = [74, 8, 100, 0, 77];

/// The circular pattern whose four copies stand about `(0, 5)` and whose axis
/// reference, of the class `class`, names a cylinder about `at`.
fn copied_about_face(class: &str, at: [f64; 2]) -> (Pattern, Vec<LossNote>) {
    copied_with(
        [0.0, 5.0],
        false,
        |ir, identities| add_axis_face(ir, identities, at),
        |lane| store_axis_face(lane, class),
    )
}

/// Add to `ir` the cylinder about `at` whose stored identity is [`AXIS_FACE`].
fn add_axis_face(ir: &mut CadIr, identities: &mut Vec<NativeIdentity<FaceId>>, at: [f64; 2]) {
    let surface = SurfaceId::mint("sldprt:test:surface#hub").unwrap();
    let face = FaceId::mint("sldprt:test:face#hub").unwrap();
    let mut held = ir.geometry.surfaces.last().unwrap().clone();
    held.id = surface.clone();
    held.geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(
        CylinderSurface::try_new(
            Point3::new(at[0], at[1], 3.0),
            Vector3::new(0.0, 0.0, -1.0),
            Vector3::new(1.0, 0.0, 0.0),
            4.0,
        )
        .unwrap(),
    ));
    ir.geometry.surfaces.push(held);
    let mut held = ir.geometry.faces.last().unwrap().clone();
    held.id = face.clone();
    held.surface = surface;
    ir.geometry.faces.push(held);
    identities.push(NativeIdentity {
        target: face,
        values: AXIS_FACE.to_vec(),
    });
}

/// Append to the last object of `lane` an axis reference to the face
/// [`AXIS_FACE`] in an identity reference of the class `class`, whose tail
/// stores the axis through `(0, 5, 0)` along z.
fn store_axis_face(lane: &mut crate::records::FeatureInputLane, class: &str) {
    let mut object = crate::test_support::hops::EdgeLane::new();
    object.face_ref(
        class,
        "moFromSktEntSurfIdRep_c",
        [AXIS_FACE[1], AXIS_FACE[2]],
        &AXIS_FACE[4..],
    );
    object
        .append_bytes(&[0; 60])
        .append_bytes(&[0xc7, 0xcf, 0xff, 0xff, 0xc7, 0xcf, 0xff, 0xff])
        .append_words(&[0, 1]);
    for value in [0.01_f64, 0.0, 0.005, 0.0, 0.0, 0.0, 1.0] {
        object.append_bytes(&value.to_le_bytes());
    }
    object.append_bytes(&[0]).append_bytes(&[0x02, 0x80]);
    let object = object.lane();
    let mut payload = lane.native_payload.to_vec();
    let base = u64::try_from(payload.len()).unwrap();
    payload.extend_from_slice(&object.native_payload);
    lane.native_payload = payload.into();
    lane.classes
        .extend(object.classes.into_iter().map(|mut class| {
            class.offset += base;
            class
        }));
}

#[test]
fn a_circular_axis_picks_the_axis_of_the_face_its_reference_names() {
    let (pattern, notes) = copied_about_face("moFaceRef_c", [0.0, 5.0]);
    let PatternLayout::Circular(layout) = &pattern.layout else {
        panic!("the layout is circular");
    };
    let [input] = &layout.axis.inputs[..] else {
        panic!("one input: {:?}", layout.axis.inputs);
    };
    assert!(matches!(
        input.role,
        Some(InputRole {
            subject: Subject::Whole,
            relation: Relation::AxisOf
        })
    ));
    let Some(InputReference::Picks(selection)) = &input.reference else {
        panic!("the axis picks a face");
    };
    let Picks::Named(picks) = &selection.picks else {
        panic!("the face is named");
    };
    assert!(matches!(
        picks.as_slice(),
        [pick] if matches!(pick.target, PickTarget::Entity(_))
    ));
    assert_eq!(
        layout.axis.resolved.as_ref().map(|axis| axis.origin),
        Some(FinitePoint3::new(Point3::new(0.0, 5.0, 0.0)).unwrap())
    );
    assert!(noted(&notes, SldprtLossCode::DesignAxisReferenceUnread).is_none());
}

/// An edge reference has the form of a face reference and names no face, and
/// a face about another axis contradicts the axis that its reference stores.
#[test]
fn a_circular_axis_picks_no_face_for_an_edge_or_a_face_about_another_axis() {
    for (class, at, why) in [
        ("moEdgeRef_c", [0.0, 5.0], "belongs to a face"),
        ("moFaceRef_c", [3.0, 5.0], "not a surface of revolution"),
    ] {
        let (pattern, notes) = copied_about_face(class, at);
        let PatternLayout::Circular(layout) = &pattern.layout else {
            panic!("the layout is circular");
        };
        assert!(!matches!(
            &layout.axis.inputs[..],
            [input] if matches!(input.role, Some(InputRole { relation: Relation::AxisOf, .. }))
        ));
        let note = noted(&notes, SldprtLossCode::DesignAxisReferenceUnread)
            .unwrap_or_else(|| panic!("{class} is charged"));
        assert!(
            note.message.contains("face or edge") && note.message.contains(why),
            "{}",
            note.message
        );
    }
}
