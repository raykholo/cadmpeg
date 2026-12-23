// SPDX-License-Identifier: Apache-2.0
//! A straight round bar stored as two half tubes and two planar caps.

use std::collections::BTreeSet;
use std::f64::consts::{FRAC_1_SQRT_2, FRAC_PI_2, PI, TAU};
use std::num::NonZeroU32;

use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::{nurbs::NurbsSurface, SolvedSurfaceGeometry, Surface, SurfaceGeometry};
use cadmpeg_ir::ids::SurfaceId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::BodyKind;
use cadmpeg_ir::AnnotationBuilder;

use super::{transfer_native_brep, FaceAdmissionRejection, NativeBrepCurveEvidence};
use crate::decode::surfaces::transfer_curves::transfer_nurbs_boundary_curves;
use crate::topology::{HalfEdge, HalfEdgeId, HalfEdgeVertexIncidence, Side};

/// Faces 1 and 2 are the half tubes of radius 1 along `z` in `[0, 2]`; faces 3
/// and 4 are the caps. Curves 10 and 11 are the seams and 12 to 15 the cap
/// arcs.
fn round_bar() -> (crate::container::ContainerScan<'static>, CadIr) {
    let mut scan = crate::test_support::empty_container_scan();
    scan.framing.layout = crate::container::Layout::Nd;
    scan.surfaces.rows = [
        (1, crate::surface::SurfaceKind::Fillet, false),
        (2, crate::surface::SurfaceKind::Fillet, false),
        (3, crate::surface::SurfaceKind::Plane, true),
        (4, crate::surface::SurfaceKind::Plane, false),
    ]
    .map(|(id, kind, reversed)| crate::surface::SurfaceRow {
        id,
        kind,
        feature_id: 0,
        reversed,
        boundary_type: crate::surface::BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    })
    .to_vec();

    // Each curve: the faces of its two sides and the vertices side 0 runs between.
    let curves = [
        (10_u32, [1_u32, 2], [4_u32, 1], [0xf6, 0x01]),
        (11, [2, 1], [3, 2], [0xf6, 0x01]),
        (12, [1, 3], [1, 2], [0x01, 0xf6]),
        (13, [3, 2], [1, 2], [0x01, 0xf6]),
        (14, [1, 4], [3, 4], [0x01, 0xf6]),
        (15, [4, 2], [3, 4], [0x01, 0xf6]),
    ];
    let vertex = |id: u32| NonZeroU32::new(id).expect("one-based vertex fixture");
    for (curve_id, faces, [start, end], directions) in curves {
        scan.curves
            .topology_rows
            .push(crate::curve::CurveTopologyRow {
                id: curve_id,
                type_byte: 1,
                feature_id: 0,
                directions,
                faces: faces.map(NonZeroU32::new),
                next_edges: [curve_id, curve_id],
                offset: 0,
            });
        for (side, face, from, to) in [
            (Side::Zero, faces[0], start, end),
            (Side::One, faces[1], end, start),
        ] {
            let id = HalfEdgeId { curve_id, side };
            scan.topology.half_edges.push(HalfEdge {
                id,
                face_id: NonZeroU32::new(face),
                next: None,
            });
            scan.topology
                .half_edge_vertex_incidence
                .push(HalfEdgeVertexIncidence {
                    half_edge: id,
                    start_vertex_id: vertex(from),
                    end_vertex_id: Some(vertex(to)),
                });
        }
    }
    let half_edge = |(curve_id, side)| HalfEdgeId { curve_id, side };
    for (face, ring) in [
        (
            1,
            vec![
                (12, Side::Zero),
                (11, Side::One),
                (14, Side::Zero),
                (10, Side::Zero),
            ],
        ),
        (
            2,
            vec![
                (13, Side::One),
                (10, Side::One),
                (15, Side::One),
                (11, Side::Zero),
            ],
        ),
        (3, vec![(12, Side::One), (13, Side::Zero)]),
        (4, vec![(14, Side::One), (15, Side::Zero)]),
    ] {
        scan.topology.loops.push(crate::test_support::closed_loop(
            NonZeroU32::new(face),
            ring.into_iter().map(half_edge).collect(),
        ));
    }
    scan.topology.face_components.push(
        crate::topology::FaceComponent::new_for_test(
            vec![1, 2, 3, 4],
            vec![10, 11, 12, 13, 14, 15],
        )
        .expect("valid component fixture"),
    );
    scan.topology.vertices = [
        (1, [(10, Side::One), (12, Side::Zero), (13, Side::Zero)]),
        (2, [(11, Side::One), (12, Side::One), (13, Side::One)]),
        (3, [(11, Side::Zero), (14, Side::Zero), (15, Side::Zero)]),
        (4, [(10, Side::Zero), (14, Side::One), (15, Side::One)]),
    ]
    .map(|(id, starts)| {
        crate::topology::TopologicalVertex::new_for_test(id, starts.map(half_edge).to_vec())
            .expect("valid vertex fixture")
    })
    .to_vec();
    scan.curves.two_chart_pcurves = [(10, [0.0, TAU]), (11, [PI, PI])]
        .map(
            |(curve_id, [first, second])| crate::curve::TwoChartPcurveSamples {
                curve_id,
                faces: [1, 2],
                samples: vec![[[first, 0.0], [second, 0.0]], [[first, 2.0], [second, 2.0]]],
                offset: 0,
            },
        )
        .to_vec();

    let surface = |id: u32, geometry: SolvedSurfaceGeometry| Surface {
        id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("identity grammar"),
        geometry: SurfaceGeometry::Solved(geometry),
        source_object: None,
    };
    let mut ir = CadIr::empty();
    for (id, start, sign) in [(1, 0.0, 1.0), (2, PI, -1.0)] {
        let rows = [[1.0, 0.0], [1.0, 1.0], [0.0, 1.0], [-1.0, 1.0], [-1.0, 0.0]]
            .map(|[x, y]| {
                [0.0, 2.0]
                    .map(|z| Point3::new(sign * x, sign * y, z))
                    .to_vec()
            })
            .to_vec();
        let weights = [1.0, FRAC_1_SQRT_2, 1.0, FRAC_1_SQRT_2, 1.0]
            .map(|weight| vec![weight; 2])
            .to_vec();
        let middle = start + FRAC_PI_2;
        let end = start + PI;
        ir.geometry.surfaces.push(surface(
            id,
            SolvedSurfaceGeometry::Nurbs(
                NurbsSurface::from_lanes(
                    cadmpeg_ir::geometry::nurbs::NurbsSurfaceAxis::new(
                        2,
                        vec![start, start, start, middle, middle, end, end, end],
                        false,
                    ),
                    cadmpeg_ir::geometry::nurbs::NurbsSurfaceAxis::new(
                        1,
                        vec![0.0, 0.0, 2.0, 2.0],
                        false,
                    ),
                    cadmpeg_ir::geometry::nurbs::NurbsSurfaceLanes::new(rows, Some(weights)),
                    false,
                )
                .expect("valid half tube"),
            ),
        ));
    }
    for (id, z) in [(3, 0.0), (4, 2.0)] {
        ir.geometry.surfaces.push(surface(
            id,
            SolvedSurfaceGeometry::Plane(
                cadmpeg_ir::geometry::analytic::PlaneSurface::try_new(
                    Point3::new(0.0, 0.0, z),
                    Vector3::new(0.0, 0.0, 1.0),
                    Vector3::new(1.0, 0.0, 0.0),
                )
                .expect("valid PlaneSurface fixture"),
            ),
        ));
    }
    (scan, ir)
}

/// Transfer the boundary curves, drop `withheld`, and transfer the body.
/// Returns how many faces the two-edge loop proof rejected.
fn transfer(
    scan: &crate::container::ContainerScan<'_>,
    ir: &mut CadIr,
    withheld: Option<&str>,
) -> usize {
    let summary = crate::decode::with_service_context(|ctx| {
        let mut carriers = crate::decode::source_carriers::SourceUnitCarriers::default();
        let boundaries = transfer_nurbs_boundary_curves(
            ctx,
            scan,
            ir,
            &mut AnnotationBuilder::new(),
            &mut Vec::new(),
            &mut carriers,
        )?;
        ir.geometry
            .curves
            .retain(|curve| Some(curve.id.as_str()) != withheld);
        transfer_native_brep(
            ctx,
            scan,
            ir,
            &mut AnnotationBuilder::new(),
            NativeBrepCurveEvidence {
                derived_intersections: &BTreeSet::new(),
                nurbs_endpoints: &boundaries.endpoint_witnesses,
            },
            &mut Vec::new(),
            &mut carriers,
        )
    })
    .expect("transfer the round bar");
    let (rejected, _) = summary
        .diagnostics
        .evidence(FaceAdmissionRejection::TwoEdgeParameterProof);
    rejected
}

#[test]
fn two_half_tubes_and_two_caps_close_into_one_solid() {
    let (scan, mut ir) = round_bar();
    assert_eq!(transfer(&scan, &mut ir, None), 0);
    assert_eq!(ir.geometry.faces.len(), 4);
    assert_eq!(ir.geometry.edges.len(), 6);
    assert_eq!(ir.geometry.vertices.len(), 4);
    assert_eq!(ir.geometry.bodies.len(), 1);
    assert_eq!(ir.geometry.bodies[0].kind, BodyKind::Solid);
    for edge in &ir.geometry.edges {
        let senses = ir
            .geometry
            .coedges
            .iter()
            .filter(|coedge| coedge.edge == edge.id)
            .map(|coedge| coedge.sense)
            .collect::<Vec<_>>();
        assert_eq!(senses.len(), 2);
        assert_ne!(senses[0], senses[1]);
    }
}

#[test]
fn a_cap_with_an_arc_without_a_carrier_stays_out() {
    let (scan, mut ir) = round_bar();
    assert_eq!(transfer(&scan, &mut ir, Some("creo:visibgeom:curve#13")), 1);
    assert!(!ir
        .geometry
        .faces
        .iter()
        .any(|face| face.id.as_str() == "creo:visibgeom:face#3"));
    assert!(ir
        .geometry
        .bodies
        .iter()
        .all(|body| body.kind != BodyKind::Solid));
}
