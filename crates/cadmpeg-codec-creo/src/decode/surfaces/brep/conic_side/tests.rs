// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;
use std::f64::consts::{FRAC_PI_2, PI};

use cadmpeg_ir::geometry::analytic::{CircleCurve, CylinderSurface, PlaneSurface};
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{CurveId, SurfaceId};
use cadmpeg_ir::math::{Point3, Vector3};

use super::{withhold_faces_without_stated_side, SideEvidence, SideSources};
use crate::decode::analytic::pcurves::ModelSurfaceIndex;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::uniqueness::NumberedIdentityPositions;
use crate::topology::{HalfEdgeId, Side};

const CENTER: [f64; 3] = [1.0, -2.0, 2.0];
const RADIUS: f64 = 4.0;

fn on_circle(angle: f64) -> [f64; 3] {
    [
        CENTER[0] + RADIUS * angle.cos(),
        CENTER[1] + RADIUS * angle.sin(),
        CENTER[2],
    ]
}

/// Curve 9 between cylinder 7 and plane 8, with one stored sample row through
/// `angles`.
fn scan(angles: Option<[f64; 3]>) -> crate::container::ContainerScan<'static> {
    let mut scan = crate::test_support::empty_container_scan();
    scan.curves
        .topology_rows
        .push(crate::curve::CurveTopologyRow {
            id: 9,
            type_byte: 0,
            feature_id: 3,
            directions: [0x01, 0xf6],
            faces: [7, 8].map(std::num::NonZeroU32::new),
            next_edges: [9, 9],
            offset: 11,
        });
    if let Some(angles) = angles {
        scan.curves
            .two_chart_pcurves
            .push(crate::curve::TwoChartPcurveSamples {
                curve_id: 9,
                faces: [7, 8],
                offset: 13,
                samples: angles
                    .map(|angle| [[angle, 2.0], [RADIUS * angle.cos(), RADIUS * angle.sin()]])
                    .to_vec(),
            });
    }
    scan
}

fn surfaces() -> [Surface; 2] {
    let axis = Vector3::new(0.0, 0.0, 1.0);
    let reference = Vector3::new(1.0, 0.0, 0.0);
    [
        Surface {
            id: SurfaceId::mint("creo:visibgeom:surface#7").expect("cylinder id"),
            geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(
                CylinderSurface::try_new(
                    Point3::new(CENTER[0], CENTER[1], 0.0),
                    axis,
                    reference,
                    RADIUS,
                )
                .expect("cylinder"),
            )),
            source_object: None,
        },
        Surface {
            id: SurfaceId::mint("creo:visibgeom:surface#8").expect("plane id"),
            geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(
                PlaneSurface::try_new(
                    Point3::new(CENTER[0], CENTER[1], CENTER[2]),
                    axis,
                    reference,
                )
                .expect("plane"),
            )),
            source_object: None,
        },
    ]
}

fn circle() -> CurveGeometry {
    CurveGeometry::Solved(SolvedCurveGeometry::Circle(
        CircleCurve::try_new(
            Point3::new(CENTER[0], CENTER[1], CENTER[2]),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            RADIUS,
        )
        .expect("circle"),
    ))
}

#[test]
fn a_stored_sample_states_the_arc_in_both_edge_directions() {
    let surfaces = surfaces();
    let positions = ModelSurfaceIndex::new(&surfaces).into_positions();
    let pcurves = BTreeMap::new();
    let carriers = SourceUnitCarriers::default();
    // The same two ends, once along the quarter arc and once the long way.
    for (interior, sweep) in [(PI / 4.0, FRAC_PI_2), (5.0 * PI / 4.0, 3.0 * FRAC_PI_2)] {
        let scan = scan(Some([0.0, interior, FRAC_PI_2]));
        let sources = SideSources {
            scan: &scan,
            surfaces: &surfaces,
            positions: &positions,
            pcurves: &pcurves,
            carriers: &carriers,
        };
        let ends = [on_circle(0.0), on_circle(FRAC_PI_2)];
        for points in [ends, [ends[1], ends[0]]] {
            crate::decode::with_service_context(|ctx| -> Result<(), cadmpeg_core::CodecError> {
                let mut geometry = circle();
                let mut losses = Vec::new();
                let (range, evidence) = sources
                    .stated_range(ctx, &mut geometry, (9, [7, 8]), points, false, &mut losses)?
                    .expect("the sample states the arc");
                assert_eq!(evidence, SideEvidence::Chart);
                assert!(losses.is_empty());
                assert!((range[1] - range[0] - sweep).abs() < 1.0e-9);
                let middle = f64::midpoint(range[0], range[1]);
                for (parameter, expected) in [
                    (range[0], points[0]),
                    (middle, on_circle(interior)),
                    (range[1], points[1]),
                ] {
                    let actual = cadmpeg_ir::eval::decode::outer_refusal(
                        cadmpeg_ir::eval::decode::curve_point(ctx, &geometry, parameter),
                    )?
                    .expect("finite circle point")
                    .get();
                    assert!(([actual.x, actual.y, actual.z].into_iter().zip(expected))
                        .all(|(a, b)| (a - b).abs() < 1.0e-9));
                }
                Ok(())
            })
            .expect("evaluate the stated arc");
        }
    }
}

#[test]
fn a_face_is_withheld_only_when_nothing_states_its_arc() {
    let surfaces = surfaces();
    let positions = ModelSurfaceIndex::new(&surfaces).into_positions();
    let pcurves = BTreeMap::new();
    let carriers = SourceUnitCarriers::default();
    let curves = [Curve {
        id: CurveId::mint("creo:visibgeom:curve#9").expect("curve id"),
        geometry: circle(),
        parameter_range: None,
        source_object: None,
    }];
    let curve_positions = NumberedIdentityPositions::new(
        curves.iter().map(|curve| curve.id.as_str()),
        "creo:visibgeom:curve#",
    );
    let boundary = |face, curve_id| {
        crate::test_support::closed_loop(
            std::num::NonZeroU32::new(face),
            vec![HalfEdgeId {
                curve_id,
                side: Side::Zero,
            }],
        )
    };
    let (bounded, other) = (boundary(8, 9), boundary(12, 20));
    let ends = Some([on_circle(0.0), on_circle(FRAC_PI_2)]);
    let sample = Some([0.0, PI / 4.0, FRAC_PI_2]);
    // Stored sample, open edge, separately proved interval, face 8 kept.
    for (sample, ends, proved, kept) in [
        (None, ends, false, false),
        (sample, ends, false, true),
        (None, None, false, true),
        (None, ends, true, true),
    ] {
        let scan = scan(sample);
        let mut faces = BTreeMap::from([(8, vec![&bounded]), (12, vec![&other])]);
        let mut losses = Vec::new();
        crate::decode::with_service_context(|ctx| {
            withhold_faces_without_stated_side(
                ctx,
                SideSources {
                    scan: &scan,
                    surfaces: &surfaces,
                    positions: &positions,
                    pcurves: &pcurves,
                    carriers: &carriers,
                },
                (&curves, &curve_positions),
                |_| ends,
                |_| proved,
                &mut faces,
                &mut losses,
            )
        })
        .expect("look for the stated arc");
        assert_eq!(faces.contains_key(&8), kept);
        assert!(faces.contains_key(&12));
        assert_eq!(losses.len(), usize::from(!kept));
        for loss in losses {
            assert_eq!(
                loss.code,
                crate::loss::CreoLossCode::RevolutionBoundaryIntervalUnresolved.kind()
            );
            assert!(loss.message.starts_with("Source face 8 remains native "));
            assert!(loss.message.contains("curve 9 "));
        }
    }
}
