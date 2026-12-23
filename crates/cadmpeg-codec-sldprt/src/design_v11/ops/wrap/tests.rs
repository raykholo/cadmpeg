// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface, SphereSurface};
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::Sense;

use super::surface_travel;

const ANGULAR: f64 = 1.0e-9;
const X: [f64; 3] = [1.0, 0.0, 0.0];
const Z: [f64; 3] = [0.0, 0.0, 1.0];

fn plane(origin: [f64; 3], normal: [f64; 3], first: [f64; 3]) -> SolvedSurfaceGeometry {
    let plane = PlaneSurface::try_new(
        Point3::from(origin),
        Vector3::from(normal),
        Vector3::from(first),
    );
    SolvedSurfaceGeometry::Plane(plane.unwrap())
}

fn cylinder(origin: [f64; 3], radius: f64) -> SolvedSurfaceGeometry {
    let cylinder = CylinderSurface::try_new(
        Point3::from(origin),
        Vector3::from(Z),
        Vector3::from(X),
        radius,
    );
    SolvedSurfaceGeometry::Cylinder(cylinder.unwrap())
}

fn sphere(center: [f64; 3], radius: f64) -> SolvedSurfaceGeometry {
    let sphere = SphereSurface::try_new(
        Point3::from(center),
        Vector3::from(Z),
        Vector3::from(X),
        radius,
    );
    SolvedSurfaceGeometry::Sphere(sphere.unwrap())
}

#[test]
fn a_cap_travels_along_the_normal_of_the_picked_face() {
    let origin = [0.0; 3];
    for (base, cap, expected) in [
        (plane(origin, Z, X), plane([4.0, 1.0, 2.0], Z, X), 2.0),
        (
            plane(origin, Z, X),
            plane([4.0, 1.0, -2.0], [0.0, 0.0, -1.0], X),
            -2.0,
        ),
        (cylinder(origin, 5.0), cylinder([0.0, 0.0, 9.0], 6.0), 1.0),
        (cylinder(origin, 5.0), cylinder(origin, 4.0), -1.0),
        (sphere(origin, 5.0), sphere(origin, 4.0), -1.0),
        (sphere(origin, -5.0), sphere(origin, 4.0), 1.0),
    ] {
        for (sense, expected) in [(Sense::Forward, expected), (Sense::Reversed, -expected)] {
            let travel = surface_travel(&base, sense, &cap, ANGULAR).unwrap();
            assert!((travel - expected).abs() < 1.0e-12, "{travel}: {expected}");
        }
    }
}

#[test]
fn a_surface_that_is_not_parallel_is_no_cap() {
    let origin = [0.0; 3];
    for (base, cap) in [
        (plane(origin, Z, X), plane([0.0, 0.0, 2.0], X, Z)),
        (cylinder(origin, 5.0), cylinder([1.0, 0.0, 0.0], 6.0)),
        (sphere(origin, 5.0), sphere([1.0, 0.0, 0.0], 6.0)),
        (plane(origin, Z, X), cylinder(origin, 5.0)),
    ] {
        assert_eq!(surface_travel(&base, Sense::Forward, &cap, ANGULAR), None);
    }
}
