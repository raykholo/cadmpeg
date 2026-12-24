// SPDX-License-Identifier: Apache-2.0

use super::super::{closed_sketch_profiles, sketch_arrangement_faces, ProfileGeometryWork};
use crate::design::sketches::{Sketch, SketchEntity, SketchGeometry};
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::scalar::{Angle, PositiveLength};
use cadmpeg_ir::units::{FinitePoint2, UnitVector2};
use std::f64::consts::{PI, TAU};

const TOLERANCE: f64 = 1.0e-6;

fn sketch_id() -> SketchId {
    SketchId::mint("f3d:model:sketch#elliptical-arcs").unwrap()
}

fn sketch() -> Sketch {
    Sketch {
        id: sketch_id(),
        name: None,
        visible: None,
        frame: crate::design::sketches::SketchFrame::new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .unwrap(),
        origin: None,
        profiles: Vec::new(),
        native_ref: None,
    }
}

fn entity(name: &str, geometry: SketchGeometry) -> SketchEntity {
    SketchEntity::new(
        SketchEntityId::mint(format!("synthetic:test:id#{name}").as_str()).unwrap(),
        sketch_id(),
        geometry,
    )
}

fn arc(name: &str, radii: [f64; 2], range: [f64; 2]) -> SketchEntity {
    entity(
        name,
        SketchGeometry::Curve(PlanarCurve::Ellipse {
            center: FinitePoint2::new(Point2::new(0.0, 0.0)).unwrap(),
            major: UnitVector2::new([1.0, 0.0]).unwrap(),
            radii: radii.map(|radius| PositiveLength::new(radius).unwrap()),
            range: Some(range.map(|angle| Angle::new(angle).unwrap())),
        }),
    )
}

fn line(name: &str, start: [f64; 2], end: [f64; 2]) -> SketchEntity {
    entity(
        name,
        SketchGeometry::line(Point2::new(start[0], start[1]), Point2::new(end[0], end[1])).unwrap(),
    )
}

/// The number of profile loops and the number of arrangement faces.
fn loops_and_faces(entities: &[SketchEntity]) -> (usize, usize) {
    let work = ProfileGeometryWork::new();
    crate::test_support::with_decode_context(|ctx| {
        let loops = closed_sketch_profiles(ctx, &sketch_id(), entities, TOLERANCE)
            .unwrap()
            .len();
        let faces = sketch_arrangement_faces(&sketch(), entities, TOLERANCE, &work, ctx)
            .unwrap()
            .map_or(0, |faces| faces.len());
        (loops, faces)
    })
}

#[test]
fn half_ellipse_closed_by_its_axis_line_bounds_one_region() {
    let entities = [
        arc("half", [3.0, 2.0], [0.0, PI]),
        line("axis", [-3.0, 0.0], [3.0, 0.0]),
    ];
    assert_eq!(loops_and_faces(&entities), (1, 1));
}

#[test]
fn two_elliptical_arcs_that_meet_at_their_ends_bound_one_region() {
    let entities = [
        arc("upper", [3.0, 2.0], [0.0, PI]),
        arc("lower", [3.0, 1.0], [PI, TAU]),
    ];
    assert_eq!(loops_and_faces(&entities), (1, 1));
}

#[test]
fn line_cuts_an_elliptical_region_into_two_regions() {
    let entities = [
        arc("half", [3.0, 2.0], [0.0, PI]),
        line("axis", [-3.0, 0.0], [3.0, 0.0]),
        line("cut", [0.0, 0.0], [0.0, 2.0]),
    ];
    // The loop walk does not split the arc, so only the arrangement has them.
    assert_eq!(loops_and_faces(&entities), (0, 2));
}

#[test]
fn elliptical_arcs_and_a_divider_that_meet_at_their_ends_form_two_loops() {
    let entities = [
        arc("first", [3.0, 2.0], [0.0, PI / 2.0]),
        arc("second", [3.0, 2.0], [PI / 2.0, PI]),
        line("left", [-3.0, 0.0], [0.0, 0.0]),
        line("right", [0.0, 0.0], [3.0, 0.0]),
        line("divider", [0.0, 0.0], [0.0, 2.0]),
    ];
    assert_eq!(loops_and_faces(&entities), (2, 2));
}

#[test]
fn elliptical_arc_that_misses_the_next_curve_bounds_no_region() {
    let entities = [
        arc("half", [3.0, 2.0], [0.0, PI]),
        line("short", [-3.0, 0.0], [2.5, 0.0]),
    ];
    assert_eq!(loops_and_faces(&entities), (0, 0));
}
