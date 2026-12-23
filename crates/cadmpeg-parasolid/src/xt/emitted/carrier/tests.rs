// SPDX-License-Identifier: Apache-2.0
//! Unit tests of the emitted carrier wrappers.

use super::{chart_through_closure, closed_curve_range};
use cadmpeg_ir::geometry::nurbs::{NurbsCurve, NurbsPoles3};
use cadmpeg_ir::math::Point3;

/// The unit square walked once from the origin, one parameter unit per side.
fn square() -> NurbsCurve {
    NurbsCurve::from_lanes(
        1,
        vec![0.0, 0.0, 1.0, 2.0, 3.0, 4.0, 4.0],
        vec![
            Point3::new(0.0, 0.0, 0.0),
            Point3::new(1.0, 0.0, 0.0),
            Point3::new(1.0, 1.0, 0.0),
            Point3::new(0.0, 1.0, 0.0),
            Point3::new(0.0, 0.0, 0.0),
        ],
        None,
        false,
    )
    .unwrap()
}

fn poles(curve: &NurbsCurve) -> Vec<Point3> {
    let NurbsPoles3::Polynomial { points } = curve.pole_rows() else {
        panic!("a polynomial curve");
    };
    points
        .iter()
        .copied()
        .map(cadmpeg_ir::units::FinitePoint3::get)
        .collect()
}

#[test]
fn a_closed_curve_range_keeps_its_direction() {
    let domain = [0.0, 4.0];
    assert_eq!(closed_curve_range(domain, [0.5, 3.5]), Some([0.5, 3.5]));
    assert_eq!(closed_curve_range(domain, [3.5, 0.5]), Some([3.5, 4.5]));
    // The closure point is the low end of an edge that leaves it and the high
    // end of an edge that arrives at it.
    assert_eq!(closed_curve_range(domain, [4.0, 1.5]), Some([0.0, 1.5]));
    assert_eq!(closed_curve_range(domain, [1.5, 0.0]), Some([1.5, 4.0]));
    assert_eq!(closed_curve_range(domain, [1.5, 1.5]), None);
    assert_eq!(closed_curve_range(domain, [4.0, 0.0]), None);
}

#[test]
fn a_chart_through_its_closure_point_is_one_open_curve() {
    let ends = [Point3::new(0.0, 0.5, 0.0), Point3::new(0.5, 0.0, 0.0)];
    let crossing = chart_through_closure(&square(), [3.5, 4.5], ends, 0.0).unwrap();
    assert_eq!(crossing.knots().as_slice(), [3.5, 3.5, 4.0, 4.5, 4.5]);
    assert_eq!(
        poles(&crossing),
        [ends[0], Point3::new(0.0, 0.0, 0.0), ends[1]]
    );
}

#[test]
fn an_end_beyond_the_fit_tolerance_does_not_move_the_chart() {
    let near = Point3::new(0.01, 0.5, 0.0);
    let far = Point3::new(0.5, -0.2, 0.0);
    let crossing = chart_through_closure(&square(), [3.5, 4.5], [near, far], 0.05).unwrap();
    assert_eq!(
        poles(&crossing),
        [near, Point3::new(0.0, 0.0, 0.0), Point3::new(0.5, 0.0, 0.0)]
    );
}

#[test]
fn a_range_that_does_not_cross_the_closure_point_takes_no_sub_chart() {
    let ends = [Point3::new(0.5, 0.0, 0.0), Point3::new(0.0, 0.5, 0.0)];
    assert!(chart_through_closure(&square(), [0.5, 3.5], ends, 0.0).is_none());
    assert!(chart_through_closure(&square(), [0.5, 4.5], ends, 0.0).is_none());
    let open = NurbsCurve::from_lanes(
        1,
        vec![0.0, 0.0, 1.0, 2.0, 2.0],
        vec![
            Point3::new(0.0, 0.0, 0.0),
            Point3::new(1.0, 0.0, 0.0),
            Point3::new(1.0, 1.0, 0.0),
        ],
        None,
        false,
    )
    .unwrap();
    assert!(chart_through_closure(&open, [1.5, 2.5], ends, 0.0).is_none());
}
