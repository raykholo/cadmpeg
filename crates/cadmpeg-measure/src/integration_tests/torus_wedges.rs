// SPDX-License-Identifier: Apache-2.0
//! The quarter wedge `0 ≤ z ≤ 2` of the solid of revolution about `+z` below
//! one sheet of the torus `R = 1`, `|r| = 3`. The only curved face is a patch
//! of that sheet. The profile is `√(9 − z²) − 1` on the inner sheet and
//! `√(9 − z²) + 1` on the outer sheet, so the wedge encloses
//! `(π/4)·∫₀² (√(9 − z²) ∓ 1)² dz`.

use std::f64::consts::{FRAC_PI_2, FRAC_PI_4};

use cadmpeg_ir::geometry::analytic::TorusSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::ids::EdgeId;
use cadmpeg_ir::topology::{BodyKind, Sense};
use cadmpeg_ir::CadIr;

use crate::select::Selection;
use crate::test_support::builders::{assert_measured, measure, Builder, Circle, Frame};

const MAJOR: f64 = 1.0;
const TUBE: f64 = 3.0;
const HEIGHT: f64 = 2.0;

/// The volume of the wedge: `side` is `1` on the outer sheet and `-1` on the
/// inner sheet.
fn volume(side: f64) -> f64 {
    let half_chord = 0.5
        * (HEIGHT * (TUBE * TUBE - HEIGHT * HEIGHT).sqrt() + TUBE * TUBE * (HEIGHT / TUBE).asin());
    FRAC_PI_4
        * ((TUBE * TUBE + MAJOR * MAJOR) * HEIGHT - HEIGHT.powi(3) / 3.0
            + 2.0 * side * MAJOR * half_chord)
}

/// A face on the plane of origin, normal and `u` axis `frame`, bounded by the
/// loop `ring`.
fn plane_face(
    builder: &mut Builder,
    [origin, normal, u_axis]: [[f64; 3]; 3],
    sense: Sense,
    ring: &[(&EdgeId, Sense)],
) {
    let surface = builder.plane(origin, normal, u_axis);
    let edges = ring
        .iter()
        .map(|(edge, edge_sense)| ((*edge).clone(), *edge_sense))
        .collect();
    builder.face(&surface, sense, &[edges], true);
}

/// The wedge below the outer (`outer`) or inner sheet of the torus of tube
/// radius `minor`, in the standard or the reversed parameter frame.
fn wedge(outer: bool, minor: f64, reversed: bool) -> CadIr {
    let side = if outer { 1.0 } else { -1.0 };
    let radius = |z: f64| side.mul_add(MAJOR, (TUBE * TUBE - z * z).sqrt());
    let mut builder = Builder::new();
    let mut sections = Vec::new();
    for z in [0.0, HEIGHT] {
        let centre = builder.vertex([0.0, 0.0, z]);
        let on_x = builder.vertex([radius(z), 0.0, z]);
        let on_y = builder.vertex([0.0, radius(z), z]);
        let arc = builder.arc(
            Circle {
                frame: Frame::z_up([0.0, 0.0, z]),
                radius: radius(z),
            },
            [0.0, FRAC_PI_2],
            &on_x,
            &on_y,
        );
        let along_x = builder.line(&centre, &on_x);
        let along_y = builder.line(&centre, &on_y);
        sections.push(([centre, on_x, on_y], [arc, along_x, along_y]));
    }
    let [(low, [low_arc, low_x, low_y]), (high, [high_arc, high_x, high_y])] = sections.as_slice()
    else {
        panic!("two sections");
    };
    let axis = builder.line(&low[0], &high[0]);
    let mut meridian = |[x, y]: [f64; 2], at: usize| {
        builder.arc(
            Circle {
                frame: Frame {
                    origin: [side * MAJOR * x, side * MAJOR * y, 0.0],
                    axis: [y, -x, 0.0],
                    reference: [x, y, 0.0],
                },
                radius: TUBE,
            },
            [0.0, (HEIGHT / TUBE).asin()],
            &low[at],
            &high[at],
        )
    };
    let on_x = meridian([1.0, 0.0], 1);
    let on_y = meridian([0.0, 1.0], 2);
    let (forward, backward) = (Sense::Forward, Sense::Reversed);
    let down = [[0.0; 3], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]];
    let up = [[0.0, 0.0, HEIGHT], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]];
    let front = [[0.0; 3], [0.0, -1.0, 0.0], [1.0, 0.0, 0.0]];
    let left = [[0.0; 3], [-1.0, 0.0, 0.0], [0.0, 1.0, 0.0]];
    plane_face(
        &mut builder,
        down,
        backward,
        &[(low_y, forward), (low_arc, backward), (low_x, backward)],
    );
    plane_face(
        &mut builder,
        up,
        forward,
        &[(high_x, forward), (high_arc, forward), (high_y, backward)],
    );
    plane_face(
        &mut builder,
        front,
        forward,
        &[
            (low_x, forward),
            (&on_x, forward),
            (high_x, backward),
            (&axis, backward),
        ],
    );
    plane_face(
        &mut builder,
        left,
        forward,
        &[
            (&axis, forward),
            (high_y, forward),
            (&on_y, backward),
            (low_y, backward),
        ],
    );
    // `S_u × S_v` points away from the tube centre, out of the wedge, on the
    // outer sheet of the standard frame, and into the wedge on the inner one.
    let sense = if outer == reversed { backward } else { forward };
    let torus = builder.degenerate_torus(Frame::z_up([0.0; 3]), MAJOR, minor, outer);
    builder.face(
        &torus,
        sense,
        &[vec![
            (low_arc.clone(), forward),
            (on_y, forward),
            (high_arc.clone(), backward),
            (on_x, backward),
        ]],
        true,
    );
    let mut ir = builder.finish(BodyKind::Solid);
    for surface in &mut ir.geometry.surfaces {
        if let SurfaceGeometry::Procedural {
            cache: Some(SolvedSurfaceGeometry::Torus(torus)),
            ..
        } = &mut surface.geometry
        {
            *torus = TorusSurface::with_parameter_frame_reversed(
                torus.center(),
                *torus.frame(),
                torus.major_radius(),
                torus.minor_radius(),
                reversed,
            );
        }
    }
    ir
}

#[test]
fn a_wedge_below_each_sheet_encloses_its_volume_for_both_tube_signs_and_frames() {
    assert!((volume(-1.0) - 4.943_020).abs() < 1.0e-6);
    assert!((volume(1.0) - 22.284_12).abs() < 1.0e-5);
    for (outer, side) in [(true, 1.0), (false, -1.0)] {
        for minor in [TUBE, -TUBE] {
            for reversed in [false, true] {
                let report = measure(&wedge(outer, minor, reversed), &Selection::default());
                let [body] = report.bodies().as_slice() else {
                    panic!("one body row");
                };
                assert_measured(
                    body.volume().as_ref().expect("volume"),
                    volume(side),
                    TUBE.powi(3),
                );
            }
        }
    }
}
