// SPDX-License-Identifier: Apache-2.0

use super::super::{
    arrangement_region_matching_curve_program, atomic_sketch_regions, closed_sketch_profiles,
    sketch_arrangement_faces, ProfileGeometryWork,
};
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
    // The loop walk does not split a curve, so it has the uncut region only.
    assert_eq!(loops_and_faces(&entities), (1, 2));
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

fn arc_about(name: &str, center: [f64; 2], radii: [f64; 2], range: [f64; 2]) -> SketchEntity {
    let mut entity = arc(name, radii, range);
    if let SketchGeometry::Curve(PlanarCurve::Ellipse { center: stored, .. }) = &mut entity.geometry
    {
        *stored = FinitePoint2::new(Point2::new(center[0], center[1])).unwrap();
    }
    entity
}

fn rectangle() -> Vec<SketchEntity> {
    vec![
        line("bottom", [0.0, 0.0], [4.0, 0.0]),
        line("right", [4.0, 0.0], [4.0, 4.0]),
        line("top", [4.0, 4.0], [0.0, 4.0]),
        line("left", [0.0, 4.0], [0.0, 0.0]),
    ]
}

#[test]
fn elliptical_arc_that_crosses_a_side_keeps_the_rectangle_loop() {
    let mut entities = rectangle();
    // From above the rectangle, across its top side, to its first corner.
    entities.push(arc_about("stray", [4.0, 0.0], [4.0, 6.0], [PI / 2.0, PI]));
    crate::test_support::with_decode_context(|ctx| {
        let closed = closed_sketch_profiles(ctx, &sketch_id(), &entities, TOLERANCE).unwrap();
        assert_eq!(closed.profiles.len(), 1);
        assert_eq!(closed.profiles[0].len(), 4);
        assert!(closed
            .unprofiled
            .iter()
            .any(|(id, _)| id.as_str() == "synthetic:test:id#stray"));
    });
}

#[test]
fn arrangement_without_the_elliptical_arc_answers_only_picks_that_do_not_name_it() {
    let mut entities = rectangle();
    entities.push(arc_about("stray", [2.0, 0.0], [2.0, 3.0], [0.0, PI]));
    // A circular arc between the top corners that the elliptical arc crosses.
    let dip = (7.0_f64 / 12.0).atan2(2.0);
    entities.push(SketchEntity::new(
        SketchEntityId::mint("synthetic:test:id#dip").unwrap(),
        sketch_id(),
        SketchGeometry::Curve(PlanarCurve::Arc {
            center: FinitePoint2::new(Point2::new(2.0, 4.0 + 7.0 / 12.0)).unwrap(),
            radius: PositiveLength::new(25.0 / 12.0).unwrap(),
            start: Angle::new(PI + dip).unwrap(),
            end: Angle::new(TAU - dip).unwrap(),
        }),
    ));
    let work = ProfileGeometryWork::new();
    crate::test_support::with_decode_context(|ctx| {
        let regions = atomic_sketch_regions(&sketch(), &entities, TOLERANCE, &work, ctx)
            .unwrap()
            .expect("the arrangement without the elliptical arc");
        assert_eq!(regions.len(), 2);
        assert!(regions
            .iter()
            .flat_map(|region| &region.boundary)
            .all(|use_| use_.entity.as_str() != "synthetic:test:id#stray"));
        let program = ["stray", "bottom"].map(|name| {
            SketchEntityId::mint(format!("synthetic:test:id#{name}").as_str()).unwrap()
        });
        assert!(arrangement_region_matching_curve_program(
            &sketch(),
            &entities,
            &program,
            TOLERANCE,
            &work,
            ctx
        )
        .unwrap()
        .is_none());
    });
}

#[test]
fn spline_across_an_elliptical_arc_leaves_the_arc_out_of_the_arrangement() {
    let mut entities = rectangle();
    entities.push(arc_about("stray", [2.0, 0.0], [2.0, 2.0], [0.0, PI]));
    // A spline from a top corner to the right side that crosses the arc twice.
    entities.push(entity(
        "spline",
        SketchGeometry::Curve(PlanarCurve::Nurbs(
            cadmpeg_ir::geometry::pcurve::PcurveNurbs::from_lanes(
                1,
                vec![0.0, 0.0, 0.5, 1.0, 1.0],
                vec![
                    Point2::new(0.0, 4.0),
                    Point2::new(2.0, 1.0),
                    Point2::new(4.0, 3.0),
                ],
                None,
                false,
            )
            .unwrap(),
        )),
    ));
    let work = ProfileGeometryWork::new();
    crate::test_support::with_decode_context(|ctx| {
        let faces = sketch_arrangement_faces(&sketch(), &entities, TOLERANCE, &work, ctx)
            .unwrap()
            .expect("the arrangement without the elliptical arc");
        assert_eq!(faces.len(), 2);
    });
}
