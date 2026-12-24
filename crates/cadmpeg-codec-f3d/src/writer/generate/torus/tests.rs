// SPDX-License-Identifier: Apache-2.0
//! The native record of a torus against the carrier it states.

use super::{NativeSupport, NativeTorus};
use cadmpeg_asm::nurbs::reader::LEN_TO_MM;
use cadmpeg_ir::eval::admission::EvaluationAdmission;
use cadmpeg_ir::eval::decode::surface_point_solved;
use cadmpeg_ir::geometry::analytic::TorusSurface;
use cadmpeg_ir::geometry::torus_sheet::Sheet;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::math::{Point2, Point3, Vector3};

const MAJOR: f64 = 1.0;
const MINOR: f64 = 3.0;

fn torus(minor: f64, reversed: bool) -> TorusSurface {
    let standard = TorusSurface::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        MAJOR,
        minor,
    )
    .expect("self-intersecting torus");
    TorusSurface::with_parameter_frame_reversed(
        standard.center(),
        *standard.frame(),
        standard.major_radius(),
        standard.minor_radius(),
        reversed,
    )
}

fn point(torus: &TorusSurface, u: f64, v: f64) -> Point3 {
    surface_point_solved(
        EvaluationAdmission::Decode(&cadmpeg_core::decode::test_support::service_decode_context()),
        &SolvedSurfaceGeometry::Torus(*torus),
        u,
        v,
    )
    .expect("torus point")
    .get()
}

/// `asm.md` §6.2: the native chart has its tube center at the signed major
/// radius along the longitude, its latitude is about the magnitude of the
/// minor radius, its points satisfy `major + |minor| cos α > 0`, and its normal
/// points away from the tube center for a positive minor radius.
#[test]
fn a_native_torus_states_the_points_and_the_normal_of_its_sheet() {
    for minor in [MINOR, -MINOR] {
        for reversed in [false, true] {
            let carrier = torus(minor, reversed);
            for sheet in [Sheet::Outer, Sheet::Inner] {
                let mut points = 0;
                for (i, j) in (0..8).flat_map(|i| (0..16).map(move |j| (i, j))) {
                    let u = 0.1 + std::f64::consts::FRAC_PI_4 * f64::from(i);
                    let v = 0.05 + std::f64::consts::FRAC_PI_8 * f64::from(j);
                    let at = point(&carrier, u, v);
                    let rho = at.x.hypot(at.y);
                    let on_inner = ((rho + MAJOR).hypot(at.z) - MINOR).abs() < 1e-9;
                    if on_inner != (sheet == Sheet::Inner) {
                        continue;
                    }
                    points += 1;
                    let case = format!("{minor} {reversed} {sheet:?} ({u}, {v})");
                    let native = NativeTorus::new(&carrier, Some(sheet));
                    let major = native.major_radius();
                    let frame = native.frame_point(Point2::new(u, v));
                    let radial = major + MINOR * frame.v.cos();
                    assert!(radial > 0.0, "{case}");
                    let stated = Point3::new(
                        radial * frame.u.cos(),
                        radial * frame.u.sin(),
                        MINOR * frame.v.sin(),
                    );
                    assert!(stated.distance(at) < 1e-9, "{case}: {stated:?} != {at:?}");

                    let step = 1e-6;
                    let along_u =
                        point(&carrier, u + step, v).vector_from(point(&carrier, u - step, v));
                    let along_v =
                        point(&carrier, u, v + step).vector_from(point(&carrier, u, v - step));
                    let tube = Point3::new(major * frame.u.cos(), major * frame.u.sin(), 0.0);
                    let outward = at.vector_from(tube);
                    let native_normal = if minor < 0.0 {
                        Vector3::new(-outward.x, -outward.y, -outward.z)
                    } else {
                        outward
                    };
                    assert_eq!(
                        along_u.cross(along_v).dot(native_normal) < 0.0,
                        native.normal_reversed(),
                        "{case}"
                    );
                }
                assert!(points > 0, "{minor} {reversed} {sheet:?}");
            }
        }
    }
}

/// A ring torus has one sheet, so a stated sheet changes nothing.
#[test]
fn a_ring_torus_keeps_its_positive_major_radius() {
    let ring = TorusSurface::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        6.0,
        2.0,
    )
    .expect("ring torus");
    let native = NativeTorus::new(&ring, Some(Sheet::Inner));
    assert_eq!(native.major_radius(), 6.0);
    assert!(!native.normal_reversed());
    let at = Point2::new(0.5, 0.25);
    assert_eq!(native.frame_point(at), at);
}

/// The record fields hold the signed radii in centimetres.
#[test]
fn an_inner_sheet_support_writes_a_negative_major_radius() {
    let geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Torus(torus(MINOR, false)));
    for (sheet, major) in [(Sheet::Outer, MAJOR), (Sheet::Inner, -MAJOR)] {
        let mut bytes = Vec::new();
        NativeSupport::on_sheet(&geometry, Some(sheet))
            .torus()
            .expect("torus support")
            .write_fields(&mut bytes, &[None; 4]);
        // A position and a direction are 25 bytes each, then a tagged double.
        let stated = f64::from_le_bytes(bytes[51..59].try_into().expect("eight bytes"));
        assert_eq!(stated, major / LEN_TO_MM, "{sheet:?}");
    }
}
