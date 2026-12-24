// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;
use std::f64::consts::FRAC_PI_2;

use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::{boundary, state};
use crate::surface::{
    PositionalRuledArcZFrame, PositionalRuledArcZRail, PositionalRuledLineRail, PositionalRuledRail,
};

const TOLERANCE: f64 = 1.0e-12;

fn point(x: f64, y: f64, z: f64) -> FinitePoint3 {
    FinitePoint3::new(Point3::new(x, y, z)).expect("finite fixture point")
}

/// A line from (4, 0, 0) to (0, 4, 0) ruled to a quarter circle of radius two
/// about (0, 0, 6), from (2, 0, 6) to (0, 2, 6).
fn line_to_arc() -> PositionalRuledArcZFrame {
    PositionalRuledArcZFrame {
        height: 0.0,
        first: PositionalRuledRail::Line(PositionalRuledLineRail {
            start: point(4.0, 0.0, 0.0),
            end: point(0.0, 4.0, 0.0),
        }),
        second: PositionalRuledRail::ArcZ(PositionalRuledArcZRail {
            center: point(0.0, 0.0, 6.0),
            axis: UnitVector3::Z_AXIS,
            ref_direction: UnitVector3::X_AXIS,
            radius: PositiveLength::new(2.0).expect("positive radius"),
            t0: 0.0,
            t1: FRAC_PI_2,
        }),
    }
}

fn near(left: f64, right: f64) -> bool {
    (left - right).abs() <= TOLERANCE
}

#[test]
fn an_edge_on_the_arc_rail_is_its_circle_from_start_to_end() {
    let path: Vec<[f64; 2]> = (0..=4).map(|step| [f64::from(step) / 4.0, 1.0]).collect();
    let (from, to) = ([2.0, 0.0, 6.0], [0.0, 2.0, 6.0]);
    for (vertices, chart, axis_z) in [
        ([from, to], [[0.0, 1.0], [FRAC_PI_2, 1.0]], 1.0),
        ([to, from], [[FRAC_PI_2, 1.0], [0.0, 1.0]], -1.0),
    ] {
        let edge = boundary(&line_to_arc(), &path, vertices, 7).expect("arc boundary");
        let CurveGeometry::Solved(SolvedCurveGeometry::Circle(circle)) = &edge.geometry else {
            panic!("expected a circle, got {:?}", edge.geometry);
        };
        assert!(near(circle.radius().get(), 2.0));
        assert!(near(circle.frame().axis().as_raw().z, axis_z));
        let reference = *circle.frame().reference().as_raw();
        assert!(near(2.0 * reference.x, vertices[0][0]) && near(2.0 * reference.y, vertices[0][1]));
        assert!(near(edge.range[0], 0.0) && near(edge.range[1], FRAC_PI_2));
        assert!(edge
            .path
            .iter()
            .flatten()
            .zip(chart.iter().flatten())
            .all(|(stated, expected)| near(*stated, *expected)));
    }
}

#[test]
fn an_edge_at_constant_u_is_the_straight_ruling_between_the_rails() {
    let vertices = [[0.0, 2.0, 6.0], [0.0, 4.0, 0.0]];
    let edge =
        boundary(&line_to_arc(), &[[1.0, 0.0], [1.0, 1.0]], vertices, 7).expect("ruling boundary");
    let CurveGeometry::Solved(SolvedCurveGeometry::Line(line)) = &edge.geometry else {
        panic!("expected a line, got {:?}", edge.geometry);
    };
    let origin = line.origin().get();
    assert!(near(origin.y, 2.0) && near(origin.z, 6.0));
    assert!(near(edge.range[1], 40.0_f64.sqrt()));
    assert!(near(edge.path[0][1], 1.0) && near(edge.path[1][1], 0.0));
}

#[test]
fn an_edge_that_is_no_rail_and_no_ruling_stays_unread() {
    let frame = line_to_arc();
    let diagonal = [[0.0, 0.0], [1.0, 1.0]];
    assert_eq!(
        boundary(&frame, &diagonal, [[4.0, 0.0, 0.0], [0.0, 2.0, 6.0]], 7),
        None
    );
    let between_the_rails = [[0.0, 0.5], [1.0, 0.5]];
    assert_eq!(
        boundary(
            &frame,
            &between_the_rails,
            [[3.0, 0.0, 3.0], [0.0, 3.0, 3.0]],
            7
        ),
        None
    );
}

#[test]
fn an_edge_whose_vertices_leave_the_chart_path_stays_unread() {
    let on_the_line = [[0.0, 0.0], [1.0, 0.0]];
    let frame = line_to_arc();
    assert!(boundary(&frame, &on_the_line, [[4.0, 0.0, 0.0], [0.0, 4.0, 0.0]], 7).is_some());
    assert_eq!(
        boundary(&frame, &on_the_line, [[4.0, 0.0, 0.0], [0.0, 4.1, 0.0]], 7),
        None
    );
}

#[test]
fn a_ruling_stated_by_endpoints_and_by_samples_is_one_edge() {
    let frame = line_to_arc();
    let vertices = [[0.0, 4.0, 0.0], [0.0, 2.0, 6.0]];
    let endpoints = boundary(&frame, &[[1.0, 0.0], [1.0, 1.0]], vertices, 7);
    let samples = boundary(&frame, &[[1.0, 0.0], [1.0, 0.5], [1.0, 1.0]], vertices, 9);
    assert!(endpoints.is_some() && samples.is_some());
    let mut boundaries = BTreeMap::new();
    state(&mut boundaries, (3, 4), endpoints.clone());
    state(&mut boundaries, (3, 4), samples);
    assert_eq!(boundaries[&(3, 4)], endpoints);
}

#[test]
fn paths_that_state_different_edges_leave_the_use_unread() {
    let frame = line_to_arc();
    let ruling = boundary(
        &frame,
        &[[1.0, 0.0], [1.0, 1.0]],
        [[0.0, 4.0, 0.0], [0.0, 2.0, 6.0]],
        7,
    );
    let rail = boundary(
        &frame,
        &[[0.0, 0.0], [1.0, 0.0]],
        [[4.0, 0.0, 0.0], [0.0, 4.0, 0.0]],
        7,
    );
    assert!(ruling.is_some() && rail.is_some());
    for other in [rail, None] {
        for [first, second] in [[ruling.clone(), other.clone()], [other, ruling.clone()]] {
            let mut boundaries = BTreeMap::new();
            state(&mut boundaries, (3, 4), first);
            state(&mut boundaries, (3, 4), second);
            state(&mut boundaries, (3, 4), ruling.clone());
            assert_eq!(boundaries[&(3, 4)], None);
        }
    }
}
