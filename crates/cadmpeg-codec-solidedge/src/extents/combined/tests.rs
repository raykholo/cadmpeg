// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::{FRAC_PI_2, PI};
use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, Operand, PlanarCurve, SketchRelation};
use cadmpeg_ir::design::ops::swept::Extrude;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::regions::{Arrangement, Face};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::geometry::pcurve::PcurveNurbs;
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::scalar::{Angle, PositiveLength};
use cadmpeg_ir::units::{FinitePoint2, FinitePoint3, UnitVector2, UnitVector3};

use super::in_frame;
use crate::sketches::sketch_id;
use crate::test_support::{
    profile_group, profile_run_document, run_profile, sketch_document, Member2d, ProfileFrame, Slot,
};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre or radian value with the hand-computed
/// one.
const EPS_VALUE: f64 = 1e-9;

const EXTRUDE: &str = "JMProtrusionFunction";
const CUTOUT: &str = "JMCutoutFunction";

/// A profile on the XY plane with normal +Z.
const XY: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};

type Profiles = [(ProfileFrame, Vec<Member2d>)];

fn decode(function: &str, profiles: &Profiles) -> DecodeResult {
    let bytes = profile_run_document(function, profiles, false, Slot::Empty, Slot::Dim(0.007));
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn circle(x: f64, radius: f64) -> Vec<Member2d> {
    vec![Member2d::Circle([x, 0.0, radius])]
}

/// Three sides of a square of side 10 mm, open towards +X.
fn three_sides() -> Vec<Member2d> {
    vec![
        Member2d::Line([0.01, 0.0, 0.0, 0.0]),
        Member2d::Line([0.0, 0.0, 0.0, 0.01]),
        Member2d::Line([0.0, 0.01, 0.01, 0.01]),
    ]
}

fn extrude_of(result: &DecodeResult) -> &Extrude {
    match &result.ir().design.features[0].definition.operation {
        FeatureOperation::Extrude(extrude) => extrude,
        other => panic!("expected an extrude, found {other:?}"),
    }
}

fn picked(result: &DecodeResult) -> Vec<PickTarget> {
    let Picks::Named(picks) = &extrude_of(result).profile.picks else {
        panic!("expected named picks");
    };
    picks
        .as_slice()
        .iter()
        .map(|pick| pick.target.clone())
        .collect()
}

fn count(result: &DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn assert_valid(result: &DecodeResult) {
    let mut ir = result.ir().clone();
    ir.source = None;
    let errors = cadmpeg_ir::validate::validate_neutral(&ir)
        .expect("validation runs")
        .findings
        .into_iter()
        .filter(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error)
        .map(|finding| finding.message)
        .collect::<Vec<_>>();
    assert_eq!(errors, Vec::<String>::new());
}

/// The faces that the profile of a feature with one combined sketch takes,
/// after the checks that hold for each such feature.
fn taken_faces(result: &DecodeResult, profiles: usize) -> Vec<Face> {
    let design = &result.ir().design;
    let id = sketch_id(run_profile(0));
    assert_eq!(picked(result), vec![PickTarget::Sketch(id.clone())]);
    assert_eq!(design.sketches.len(), 1);
    assert_eq!(design.sketches[0].id, id);
    assert!(design.sketch_entities.iter().all(|e| e.sketch == id));
    let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "combined-profiles").unwrap();
    let listed = (0..profiles)
        .map(|index| NativeOption::Integer(Dimension::Literal(i64::from(run_profile(index)))))
        .collect();
    assert_eq!(
        design.sketches[0].native_options.get(&key),
        Some(&NativeOption::List(listed))
    );
    assert_eq!(count(result, "feature.profile-combination-assumed"), 1);
    assert_eq!(count(result, "feature.open-profile-side-assumed"), 0);
    assert_eq!(count(result, "feature.open-profile-side-unread"), 0);
    assert_eq!(count(result, "feature.extent-unread"), 0);
    assert_valid(result);
    let arrangement = Arrangement::new(&design.sketch_entities, &id).unwrap();
    let faces = arrangement.faces().unwrap().faces();
    arrangement
        .taken(&extrude_of(result).profile)
        .unwrap()
        .into_iter()
        .flatten()
        .map(|face| faces[face].clone())
        .collect()
}

fn assert_separate(result: &DecodeResult, profiles: usize) {
    let expected = (0..profiles)
        .map(|index| PickTarget::Sketch(sketch_id(run_profile(index))))
        .collect::<Vec<_>>();
    assert_eq!(picked(result), expected);
    assert_eq!(result.ir().design.sketches.len(), profiles);
    assert!(result
        .ir()
        .design
        .sketches
        .iter()
        .all(|sketch| sketch.native_options.is_empty()));
    assert_eq!(count(result, "feature.profile-combination-assumed"), 1);
    assert_valid(result);
}

#[test]
fn a_profile_inside_another_bounds_a_hole() {
    for function in [EXTRUDE, CUTOUT] {
        for radii in [[0.003, 0.001], [0.001, 0.003]] {
            let result = decode(function, &radii.map(|radius| (XY, circle(0.0, radius))));
            let taken = taken_faces(&result, 2);
            assert_eq!(taken.len(), 1);
            assert_eq!(taken[0].outer.len(), 1);
            assert_eq!(taken[0].holes.len(), 1);
            let outer = result
                .ir()
                .design
                .sketch_entities
                .iter()
                .find(|entity| entity.id == taken[0].outer[0].entity)
                .unwrap();
            let EntityDefinition::Free(PlanarCurve::Circle { radius, .. }) = &outer.definition
            else {
                panic!("expected a circle");
            };
            assert!((radius.get() - 3.0).abs() <= EPS_VALUE);
        }
    }
}

#[test]
fn construction_curves_do_not_change_the_regions_of_a_combined_sketch() {
    // The line crosses both circles, and the arc between them has free ends.
    const LINE: Member2d = Member2d::Line([-0.005, 0.0, 0.005, 0.0]);
    const ARC: Member2d = Member2d::Arc([0.0, 0.0, 0.002, 0.0, PI]);
    let mut outer = circle(0.0, 0.003);
    outer.push(Member2d::Construction(&LINE));
    let mut inner = circle(0.0, 0.001);
    inner.push(Member2d::Construction(&ARC));
    let result = decode(EXTRUDE, &[(XY, outer), (XY, inner)]);
    let taken = taken_faces(&result, 2);
    assert_eq!(result.ir().design.sketch_entities.len(), 4);
    assert_eq!(taken.len(), 1);
    assert_eq!(taken[0].outer.len(), 1);
    assert_eq!(taken[0].holes.len(), 1);
}

#[test]
fn a_spline_and_an_elliptical_arc_move_into_a_turned_frame() {
    // The x axis of the first frame is the y axis of the second one, so the
    // point (u, v) of the first is the point (-v, u) of the second.
    let frame = |first: [f64; 3], second: [f64; 3]| {
        let axis = |[x, y, z]: [f64; 3]| UnitVector3::normalized(Vector3::new(x, y, z)).unwrap();
        FrameValue {
            origin: FinitePoint3::new(Point3::new(0.0, 0.0, 0.0)).unwrap(),
            x_axis: axis(first),
            y_axis: axis(second),
            z_axis: axis([0.0, 0.0, 1.0]),
        }
    };
    let from = frame([0.0, 1.0, 0.0], [-1.0, 0.0, 0.0]);
    let to = frame([1.0, 0.0, 0.0], [0.0, 1.0, 0.0]);
    let near = |at: [f64; 2], expected: [f64; 2]| {
        for (a, b) in at.into_iter().zip(expected) {
            assert!((a - b).abs() <= EPS_VALUE, "{at:?} {expected:?}");
        }
    };
    let point = |u, v| FinitePoint2::new(Point2 { u, v }).unwrap();
    let spline = PcurveNurbs::from_lanes(
        1,
        vec![0.0, 0.0, 1.0, 1.0],
        vec![point(1.0, 2.0), point(3.0, -4.0)],
        None,
        false,
    )
    .unwrap();
    let Some(PlanarCurve::Nurbs(moved)) = in_frame(&PlanarCurve::Nurbs(spline), &from, &to) else {
        panic!("expected a spline");
    };
    for (pole, expected) in moved.control_points().iter().zip([[-2.0, 1.0], [4.0, 3.0]]) {
        near([pole.get().u, pole.get().v], expected);
    }
    let range = Some([0.0, FRAC_PI_2].map(|angle| Angle::new(angle).unwrap()));
    let radii = [2.0, 1.0].map(|radius| PositiveLength::new(radius).unwrap());
    let ellipse = PlanarCurve::Ellipse {
        center: point(5.0, 6.0),
        major: UnitVector2::new([0.6, 0.8]).unwrap(),
        radii,
        range,
    };
    let Some(PlanarCurve::Ellipse {
        center,
        major,
        radii: found,
        range: kept,
    }) = in_frame(&ellipse, &from, &to)
    else {
        panic!("expected an ellipse");
    };
    near([center.get().u, center.get().v], [-6.0, 5.0]);
    near(major.get(), [-0.8, 0.6]);
    assert_eq!((found, kept), (radii, range));
}

#[test]
fn a_profile_apart_from_nested_profiles_is_a_region_of_its_own() {
    let result = decode(
        EXTRUDE,
        &[
            (XY, circle(0.0, 0.003)),
            (XY, circle(0.0, 0.001)),
            (XY, circle(0.01, 0.002)),
        ],
    );
    let mut holes = taken_faces(&result, 3)
        .iter()
        .map(|face| face.holes.len())
        .collect::<Vec<_>>();
    holes.sort_unstable();
    assert_eq!(holes, vec![0, 1]);
}

#[test]
fn chains_that_close_only_together_bound_one_region() {
    // The second frame lies at (10, 5) mm and its x axis is the model y axis.
    // The model arc from -90 to 90 degrees runs from -180 to 0 degrees there.
    let turned = ProfileFrame {
        origin: [0.01, 0.005, 0.0],
        normal: [0.0, 0.0, 1.0],
        x_axis: [0.0, 1.0, 0.0],
    };
    let result = decode(
        EXTRUDE,
        &[
            (XY, three_sides()),
            (turned, vec![Member2d::Arc([0.0, 0.0, 0.005, -PI, 0.0])]),
        ],
    );
    let taken = taken_faces(&result, 2);
    assert_eq!(taken.len(), 1);
    assert_eq!(taken[0].outer.len(), 4);
    assert!(taken[0].holes.is_empty());
    let (center, start, end) = result
        .ir()
        .design
        .sketch_entities
        .iter()
        .find_map(|entity| match &entity.definition {
            EntityDefinition::Free(PlanarCurve::Arc {
                center, start, end, ..
            }) => Some((center.get(), start.get(), end.get())),
            _ => None,
        })
        .unwrap();
    assert!((center.u - 10.0).abs() <= EPS_VALUE);
    assert!((center.v - 5.0).abs() <= EPS_VALUE);
    assert!((start + FRAC_PI_2).abs() <= EPS_VALUE);
    assert!((end - FRAC_PI_2).abs() <= EPS_VALUE);
}

#[test]
fn profiles_that_are_apart_keep_their_sketches() {
    let result = decode(
        EXTRUDE,
        &[(XY, circle(0.0, 0.001)), (XY, circle(0.01, 0.001))],
    );
    assert_separate(&result, 2);
}

#[test]
fn profiles_on_two_planes_keep_their_sketches() {
    let raised = ProfileFrame {
        origin: [0.0, 0.0, 0.005],
        ..XY
    };
    let opposed = ProfileFrame {
        normal: [0.0, 0.0, -1.0],
        ..XY
    };
    for frame in [raised, opposed] {
        let result = decode(
            EXTRUDE,
            &[(XY, circle(0.0, 0.003)), (frame, circle(0.0, 0.001))],
        );
        assert_separate(&result, 2);
    }
}

#[test]
fn crossing_profiles_keep_their_sketches() {
    let result = decode(
        EXTRUDE,
        &[(XY, circle(0.0, 0.003)), (XY, circle(0.003, 0.003))],
    );
    assert_separate(&result, 2);
}

#[test]
fn an_open_chain_beside_nested_profiles_keeps_the_sketches() {
    let result = decode(
        EXTRUDE,
        &[
            (XY, three_sides()),
            (XY, circle(0.03, 0.003)),
            (XY, circle(0.03, 0.001)),
        ],
    );
    assert_separate(&result, 3);
}

#[test]
fn touching_profiles_keep_their_sketches() {
    // A circle inside, tangent to the first one.
    let inside = [(XY, circle(0.0, 0.003)), (XY, circle(0.002, 0.001))];
    assert_separate(&decode(EXTRUDE, &inside), 2);
    // A circle outside, tangent to one that holds a nested circle.
    let beside = [
        (XY, circle(0.0, 0.003)),
        (XY, circle(0.0, 0.001)),
        (XY, circle(0.005, 0.002)),
    ];
    assert_separate(&decode(EXTRUDE, &beside), 3);
    // Two squares that share one corner, one of them around a circle.
    let square = |low: f64, high: f64| {
        vec![
            Member2d::Line([low, low, high, low]),
            Member2d::Line([high, low, high, high]),
            Member2d::Line([high, high, low, high]),
            Member2d::Line([low, high, low, low]),
        ]
    };
    let corner = [
        (XY, square(-0.01, 0.01)),
        (XY, circle(0.0, 0.001)),
        (XY, square(0.01, 0.02)),
    ];
    assert_separate(&decode(EXTRUDE, &corner), 3);
}

#[test]
fn a_profile_that_is_partly_inside_another_keeps_the_sketches() {
    let two = |first: [f64; 2], second: [f64; 2]| {
        [circle(first[0], first[1]), circle(second[0], second[1])].concat()
    };
    // One loop of the second profile is inside the first, and one is apart.
    let apart = [
        (XY, circle(0.0, 0.003)),
        (XY, two([0.0, 0.001], [0.01, 0.001])),
    ];
    assert_separate(&decode(EXTRUDE, &apart), 2);
    // The second profile is between the two loops of the first.
    let between = [
        (XY, two([0.0, 0.003], [0.0, 0.001])),
        (XY, circle(0.0, 0.002)),
    ];
    assert_separate(&decode(EXTRUDE, &between), 2);
}

#[test]
fn a_profile_with_all_loops_inside_another_bounds_holes() {
    let holes = [circle(-0.002, 0.001), circle(0.002, 0.001)].concat();
    let result = decode(EXTRUDE, &[(XY, circle(0.0, 0.005)), (XY, holes)]);
    let taken = taken_faces(&result, 2);
    assert_eq!(taken.len(), 1);
    assert_eq!(taken[0].holes.len(), 2);
}

#[test]
fn the_native_options_of_a_later_profile_keep_its_position() {
    let result = decode(
        EXTRUDE,
        &[(XY, circle(0.0, 0.001)), (XY, circle(0.01, 0.001))],
    );
    let codec = cadmpeg_ir::codec_id!("solidedge");
    let key = |name: &str| CodecName::new(&codec, name).unwrap();
    let value = |value: i64| NativeOption::Integer(Dimension::Literal(value));
    let mut sketches = result.ir().design.sketches.clone();
    for (sketch, plane) in sketches.iter_mut().zip([7, 8]) {
        sketch
            .native_options
            .insert(key("profile-plane-object"), value(plane));
    }
    let options = super::native_options(&[101, 1101], &[&sketches[0], &sketches[1]]).unwrap();
    assert_eq!(
        options,
        BTreeMap::from([
            (
                key("combined-profiles"),
                NativeOption::List(vec![value(101), value(1101)]),
            ),
            (key("profile-plane-object"), value(7)),
            (key("profile-plane-object-2"), value(8)),
        ])
    );
}

#[test]
fn a_combined_sketch_takes_over_the_constraints_of_its_profiles() {
    // Two lines that meet at (10, 0) mm, and the keypoint of that point: the
    // two curve identifiers, then the end of the first line and the start of
    // the second.
    let lines = [
        Member2d::Line([0.0, 0.0, 0.01, 0.0]),
        Member2d::Line([0.01, 0.0, 0.01, 0.01]),
        Member2d::Keypoint,
    ];
    let mut group = profile_group(100, &XY, 1, 200, &lines);
    let keypoint = group.iter_mut().find(|object| object.id == 202).unwrap();
    keypoint.body = [200_u32, 201, 1, 0]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect();
    keypoint.body.resize(38, 0);
    let bytes = sketch_document(EXTRUDE, 72, 101, vec![group]);
    let decoded = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let mut ir = decoded.ir().clone();
    let (own, combined) = (sketch_id(101), sketch_id(1101));
    let holders = |ir: &cadmpeg_ir::document::CadIr| {
        ir.design
            .sketch_constraints
            .iter()
            .map(|constraint| constraint.sketch.clone())
            .collect::<Vec<_>>()
    };
    assert_eq!(holders(&ir), std::slice::from_ref(&own));

    // A sketch that is not combined keeps its constraint.
    let combine = |others| super::Combined {
        sketch: combined.clone(),
        turned: BTreeSet::new(),
        others,
        entities: BTreeMap::new(),
        native_options: BTreeMap::new(),
    };
    combine(BTreeSet::new()).state(&mut ir);
    assert_eq!(holders(&ir), std::slice::from_ref(&own));
    // A horizontal relation of turned axes is not stated; the coincidence is.
    let mut turned = ir.clone();
    let mut horizontal = turned.design.sketch_constraints[0].clone();
    horizontal.relation = SketchRelation::Horizontal {
        a: Operand::Entity(turned.design.sketch_entities[0].id.clone()),
        b: None,
    };
    turned.design.sketch_constraints.push(horizontal);
    let mut parallel = turned.clone();
    assert_eq!(
        combine(BTreeSet::from([own.clone()])).state(&mut parallel),
        0
    );
    assert_eq!(holders(&parallel), [combined.clone(), combined.clone()]);
    let mut across = combine(BTreeSet::from([own.clone()]));
    across.turned.insert(own.clone());
    assert_eq!(across.state(&mut turned), 1);
    assert_eq!(holders(&turned), std::slice::from_ref(&combined));

    combine(BTreeSet::from([own])).state(&mut ir);
    assert_eq!(holders(&ir), std::slice::from_ref(&combined));
}

#[test]
fn a_frame_is_turned_when_its_x_axis_leaves_the_base_axis() {
    let result = decode(EXTRUDE, &[(XY, three_sides())]);
    let base = result.ir().design.sketches[0].id.clone();
    let base = super::sketch_frame(result.ir(), &base).unwrap();
    assert!(!super::is_turned(&base, &base));
    let mut other = base.clone();
    other.x_axis = base.y_axis;
    assert!(super::is_turned(&base, &other));
}
