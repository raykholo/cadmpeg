// SPDX-License-Identifier: Apache-2.0
//! Cylinder and plane rows of the non-visible geometry namespace.

use super::{assert_valid, decode};
use crate::loss::CreoLossCode;
use crate::test_support::build_prt;
use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface};
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_test_support::EditableDecodeResult;

/// The point `(-7, -8, -2.5)`.
const POINT: [u8; 9] = [0x48, 0x1c, 0, 0x48, 0x20, 0, 0x48, 0x04, 0];
/// Columns `-X`, `-Z`, `-Y` and the origin `(8, -6, -2)`.
const FRAME: [u8; 16] = [
    0x10, 0x18, 0xe6, 0x10, 0x18, 0x10, 0x18, 0x2f, 0x20, 0, 0x48, 0x18, 0, 0x48, 0, 0,
];
/// The radius 4.
const RADIUS: [u8; 3] = [0x2f, 0x10, 0];

/// The two outline corners of each of the rows 9 and 11.
type Outlines = [[[u8; 9]; 2]; 2];

const COLLAPSED: Outlines = [[POINT, POINT], [POINT, POINT]];
/// The extents of the two half turns between the axial limits 2 and 6.
const AGREEING: Outlines = [
    [
        [0x2f, 0x10, 0, 0x48, 0x28, 0, 0x48, 0x18, 0],
        [0x2f, 0x28, 0, 0x48, 0x20, 0, 0x48, 0, 0],
    ],
    [
        [0x2f, 0x10, 0, 0x48, 0x28, 0, 0x48, 0, 0],
        [0x2f, 0x28, 0, 0x48, 0x20, 0, 0x2f, 0, 0],
    ],
];
/// The agreeing extents with the first axial coordinate moved to -16.
const CONFLICTING: Outlines = [
    [
        [0x2f, 0x10, 0, 0x48, 0x30, 0, 0x48, 0x18, 0],
        [0x2f, 0x28, 0, 0x48, 0x20, 0, 0x48, 0, 0],
    ],
    [
        [0x2f, 0x10, 0, 0x48, 0x30, 0, 0x48, 0, 0],
        [0x2f, 0x28, 0, 0x48, 0x20, 0, 0x2f, 0, 0],
    ],
];

/// Row 9 takes its frame from the named prototype and turns from 0 to pi. Row
/// 11 stores its frame inline and turns from -pi to 0.
fn payload([named, inline]: Outlines) -> Vec<u8> {
    let mut payload = b"srf_array\0\xf8\x02".to_vec();
    payload.extend([9, 0x24, 4, 0xf6, 0xf6, 11]);
    payload.extend([0x18, 0x2f, 0, 0, 0x11, 0x2f, 0x18, 0]);
    payload.extend(named.concat());
    payload.extend(b"\xe0\x00srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03");
    payload.extend(FRAME);
    payload.extend(b"\xe0\x02radius\0");
    payload.extend(RADIUS);
    payload.extend(b"\xf1\xf7\x0e\xe3");
    payload.extend([11, 0x24, 4, 0xf6, 0xf6, 0]);
    payload.extend([0x15, 0x2f, 0, 0, 0x18, 0x2f, 0x18, 0]);
    payload.extend(inline.concat());
    payload.push(0xe3);
    payload.extend(FRAME);
    payload.extend(RADIUS);
    payload.extend([0xe1, 0xe3]);
    payload
}

fn cylinder(result: &EditableDecodeResult, id: &str) -> Option<CylinderSurface> {
    result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == id)
        .and_then(|surface| match &surface.geometry {
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) => Some(*cylinder),
            _ => None,
        })
}

fn plane(result: &EditableDecodeResult, id: &str) -> Option<PlaneSurface> {
    result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == id)
        .and_then(|surface| match &surface.geometry {
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) => Some(*plane),
            _ => None,
        })
}

fn refuses_a_carrier(result: &EditableDecodeResult) -> bool {
    let kind = CreoLossCode::RevolutionCarrierUnresolved.kind();
    result.report().losses.iter().any(|loss| loss.code == kind)
}

#[test]
fn nonvisible_rotation_cylinders_transfer_their_stored_frames() {
    for outlines in [COLLAPSED, AGREEING] {
        let result = decode(build_prt("c", &[("ND:0:NovisGeom:0", payload(outlines))]));
        assert_valid(&result);
        assert!(!refuses_a_carrier(&result));
        for id in ["creo:novisgeom:surface#9", "creo:novisgeom:surface#11"] {
            let cylinder = cylinder(&result, id).expect("stored cylinder");
            assert_eq!(cylinder.origin().get(), [8.0, -6.0, -2.0].into());
            assert_eq!(*cylinder.frame().axis().as_raw(), [0.0, -1.0, 0.0].into());
            assert_eq!(cylinder.radius().get(), 4.0);
        }
    }
}

#[test]
fn nonvisible_rotation_cylinder_with_a_conflicting_outline_stays_unresolved() {
    let result = decode(build_prt("c", &[("ND:0:NovisGeom:0", payload(CONFLICTING))]));
    assert_valid(&result);
    assert!(refuses_a_carrier(&result));
    for id in ["creo:novisgeom:surface#9", "creo:novisgeom:surface#11"] {
        assert!(cylinder(&result, id).is_none());
    }
}

#[test]
fn nonvisible_rotation_cylinder_yields_to_a_visible_row_with_its_identifier() {
    let result = decode(build_prt(
        "c",
        &[
            ("ND:0:VisibGeom:0", payload(AGREEING)),
            ("ND:0:NovisGeom:0", payload(COLLAPSED)),
        ],
    ));
    assert_valid(&result);
    assert!(cylinder(&result, "creo:visibgeom:surface#11").is_some());
    assert!(cylinder(&result, "creo:novisgeom:surface#11").is_none());
}

#[test]
fn nonvisible_plane_with_a_point_as_its_outline_transfers_its_stored_frame() {
    let mut payload = b"srf_array\0\xf8\x01".to_vec();
    payload.extend([13, 0x22, 4, 0x01, 0xf6, 0]);
    payload.extend([0x48, 0x10, 0, 0x2f, 0, 0, 0x2f, 0x10, 0, 0x2f, 0x18, 0]);
    payload.extend(POINT);
    payload.extend(POINT);
    payload.push(0xe3);
    payload.extend(FRAME);
    payload.extend([0xe1, 0xe3]);
    let result = decode(build_prt("c", &[("ND:0:NovisGeom:0", payload)]));
    assert_valid(&result);
    let plane = plane(&result, "creo:novisgeom:surface#13").expect("stored plane");
    assert_eq!(plane.origin().get(), [8.0, -6.0, -2.0].into());
    assert_eq!(*plane.frame().axis().as_raw(), [0.0, -1.0, 0.0].into());
}

/// The part stores four hidden cylinders with a point as their outline. Each
/// is coaxial with the two bores of its feature.
pub(super) fn nist_ctc_01_hidden_bore_cylinders_share_the_bore_axes(result: &EditableDecodeResult) {
    for (hidden, bore, x) in [
        (2149, 2153, -30.0),
        (2167, 2171, -30.0),
        (2190, 2194, 30.0),
        (2208, 2212, 30.0),
    ] {
        let hidden = cylinder(result, &format!("creo:novisgeom:surface#{hidden}"))
            .expect("hidden cylinder");
        let bore =
            cylinder(result, &format!("creo:visibgeom:surface#{bore}")).expect("bore cylinder");
        let origin = hidden.origin().get();
        assert_eq!([origin.x, origin.z], [x, -25.0]);
        assert_eq!(origin, bore.origin().get());
        assert_eq!(*hidden.frame().axis().as_raw(), [0.0, -1.0, 0.0].into());
        assert_eq!(hidden.frame().axis(), bore.frame().axis());
        assert_eq!(hidden.radius().get(), 1.0e-5);
        assert_eq!(bore.radius().get(), 10.0);
    }
}

/// Each hidden bore cylinder ends on a cap plane at `y = -125`. The other
/// hidden planes of the bore contain its axis.
pub(super) fn nist_ctc_01_hidden_bore_planes_hold_the_bore_axes(result: &EditableDecodeResult) {
    for (id, origin, normal) in [
        (2087, [-30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2157, [-30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2162, [-30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2173, [-30.0, -125.0, -25.0], [0.0, -1.0, 0.0]),
        (2113, [30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2198, [30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2203, [30.0, -71.440_963_500_210_63, -25.0], [0.0, 0.0, 1.0]),
        (2214, [30.0, -125.0, -25.0], [0.0, -1.0, 0.0]),
    ] {
        let plane =
            plane(result, &format!("creo:novisgeom:surface#{id}")).expect("hidden bore plane");
        assert_eq!(plane.origin().get(), origin.into());
        assert_eq!(*plane.frame().axis().as_raw(), normal.into());
    }
}
