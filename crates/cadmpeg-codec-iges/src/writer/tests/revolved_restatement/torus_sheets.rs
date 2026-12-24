// SPDX-License-Identifier: Apache-2.0
//! Faces on the two sheets of a torus that crosses itself, and on a torus of
//! negative tube radius, are written on a rational support that keeps their
//! place and their outward side.

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::eval::decode::surface_point_solved;
use cadmpeg_ir::geometry::analytic::{CircleCurve, TorusSurface};
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::{ProceduralSurface, SolvedCurveGeometry, SolvedSurfaceGeometry};
use cadmpeg_ir::ids::{ProceduralSurfaceId, SurfaceId};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::Sense;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::model::{push_edge, push_vertex};
use std::f64::consts::PI;

use super::{
    assert_parameter_loop_closes, azimuth, boundary, id, origin, rational_support, read_back,
    support_points, z_axis, Sheet, IDENTITY, ON_SURFACE,
};

const MAJOR: f64 = 1.0;
const TUBE: f64 = 3.0;
/// The azimuth sweep of each patch.
const SWEEP: f64 = 0.7;

fn torus(minor: f64) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Torus(
        TorusSurface::try_new(
            origin(),
            z_axis(),
            Vector3::new(1.0, 0.0, 0.0),
            MAJOR,
            minor,
        )
        .expect("a torus"),
    )
}

/// The patch of the torus of tube radius `minor` over `[0, SWEEP] × tube`,
/// bounded by two parallels and two meridians without parameter curves.
fn patch(minor: f64, tube: [f64; 2]) -> CadIr {
    let mut sheet = Sheet::new(torus(minor));
    let rho = |v: f64| minor.mul_add(v.cos(), MAJOR);
    for (key, u, v) in [
        ("00", 0.0, tube[0]),
        ("10", SWEEP, tube[0]),
        ("01", 0.0, tube[1]),
        ("11", SWEEP, tube[1]),
    ] {
        let radial = azimuth(u).scale(rho(v));
        push_vertex(
            &mut sheet.ir,
            key,
            Point3::new(radial.x, radial.y, minor * v.sin()),
        );
    }
    for (key, v, ends) in [
        ("low", tube[0], ["00", "10"]),
        ("high", tube[1], ["01", "11"]),
    ] {
        let parallel = CircleCurve::try_new(
            Point3::new(0.0, 0.0, minor * v.sin()),
            z_axis(),
            Vector3::new(rho(v).signum(), 0.0, 0.0),
            rho(v).abs(),
        )
        .expect("a parallel");
        push_edge(
            &mut sheet.ir,
            key,
            SolvedCurveGeometry::Circle(parallel),
            [0.0, SWEEP],
            ends,
        );
    }
    // A negative tube radius places tube angle `v` at angle `v ± π` of the
    // meridian circle.
    let turn = if minor > 0.0 {
        0.0
    } else if tube[0] < 0.0 {
        PI
    } else {
        -PI
    };
    for (key, u, ends) in [("start", 0.0, ["00", "01"]), ("end", SWEEP, ["10", "11"])] {
        let centre = azimuth(u).scale(MAJOR);
        let meridian = CircleCurve::try_new(
            Point3::new(centre.x, centre.y, 0.0),
            azimuth(u).cross(z_axis()),
            azimuth(u),
            minor.abs(),
        )
        .expect("a meridian");
        push_edge(
            &mut sheet.ir,
            key,
            SolvedCurveGeometry::Circle(meridian),
            [tube[0] + turn, tube[1] + turn],
            ends,
        );
    }
    sheet.finished(&[
        ("low", Sense::Forward),
        ("end", Sense::Forward),
        ("high", Sense::Reversed),
        ("start", Sense::Reversed),
    ])
}

/// The cosine between the normal `S_u × S_v` of the written support at the
/// middle of its domain and the direction from the tube centre.
fn normal_from_tube_centre(read: &CadIr, side: f64) -> f64 {
    let (support, [u, v]) = rational_support(read);
    let arena = DecodeArena::new();
    let (ctx, _) = DecodeContext::from_root_bytes(&[], &arena, &DecodePolicy::default())
        .expect("an evaluation context");
    let middle = [0.5 * (u[0] + u[1]), 0.5 * (v[0] + v[1])];
    let at = |du: f64, dv: f64| {
        surface_point_solved(&ctx, support, middle[0] + du, middle[1] + dv)
            .expect("a point on the support")
            .get()
    };
    let difference =
        |to: Point3, from: Point3| Vector3::new(to.x - from.x, to.y - from.y, to.z - from.z);
    let step = 1.0e-5;
    let normal =
        difference(at(step, 0.0), at(-step, 0.0)).cross(difference(at(0.0, step), at(0.0, -step)));
    let point = at(0.0, 0.0);
    let ring = side * MAJOR / point.x.hypot(point.y);
    let outward = difference(point, Point3::new(point.x * ring, point.y * ring, 0.0));
    normal.dot(outward) / (normal.norm() * outward.norm())
}

#[test]
fn a_patch_on_each_sheet_keeps_its_place_and_its_side_for_both_tube_signs() {
    // The outer sheet has its tube centre on the side of the point, and the
    // inner sheet has it across the axis.
    for (minor, tube, side) in [
        (TUBE, [0.2, 0.9], 1.0),
        (TUBE, [PI - 0.4, PI + 0.5], -1.0),
        (-TUBE, [PI + 0.2, PI + 0.9], 1.0),
        (-TUBE, [-0.4, 0.5], -1.0),
    ] {
        let read = read_back(patch(minor, tube), IDENTITY);
        assert_eq!(read.geometry.faces[0].sense, Sense::Forward);
        let (points, ends) = boundary(&read);
        assert_parameter_loop_closes(&ends);
        for point in points.into_iter().chain(support_points(&read)) {
            let distance = (point.x.hypot(point.y) - side * MAJOR).hypot(point.z);
            assert!(
                (distance - TUBE).abs() <= ON_SURFACE,
                "{point:?} lies off the sheet of tube radius {minor}"
            );
        }
        let cosine = normal_from_tube_centre(&read, side);
        assert!(
            (cosine - side).abs() <= 1.0e-6,
            "tube radius {minor}, side {side}: {cosine}"
        );
    }
}

#[test]
fn a_face_without_loops_covers_the_sheet_that_its_construction_states() {
    for minor in [TUBE, -TUBE] {
        for (select_outer, side) in [(true, 1.0), (false, -1.0)] {
            let mut ir = Sheet::new(torus(minor)).loopless();
            ir.geometry
                .add_procedural_surfaces(vec![(
                    id(SurfaceId::mint, "surface", "face"),
                    ProceduralSurface::new(
                        id(ProceduralSurfaceId::mint, "procedural_surface", "face"),
                        ProceduralSurfaceDefinition::DegenerateTorus { select_outer },
                        None,
                    ),
                )])
                .expect("within the limits")
                .expect("a sheet selection");
            ir.finalize();
            let points = support_points(&read_back(ir, IDENTITY));
            for point in &points {
                let distance = (point.x.hypot(point.y) - side * MAJOR).hypot(point.z);
                assert!(
                    (distance - TUBE).abs() <= ON_SURFACE,
                    "{point:?} lies off the sheet of tube radius {minor}"
                );
            }
            // The sheet meets the axis at `z = ±√(r² − R²)`.
            let pole = (TUBE * TUBE - MAJOR * MAJOR).sqrt();
            for height in [pole, -pole] {
                assert!(points.iter().any(|point| {
                    point.x.hypot(point.y) <= ON_SURFACE && (point.z - height).abs() <= ON_SURFACE
                }));
            }
        }
    }
}
