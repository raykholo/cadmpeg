// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::curve::{CurveTopologyRow, PcurveEndpoints, TwoChartPcurveSamples};
use crate::decode::surfaces::transfer_curves::transfer_nurbs_boundary_curves;
use crate::loss::CreoLossCode;
use crate::surface::{
    BoundaryType, ExtrusionVariant, InlineType26MinorRadius, SurfaceKind, SurfaceParameterCarrier,
    SurfaceParameterRecord, SurfaceRow,
};
use cadmpeg_ir::geometry::analytic::PlaneSurface;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossKind;
use std::num::NonZeroU32;

const RULED: u32 = 1;
const FLOOR: u32 = 2;
const CUT: u32 = 3;
/// The edge on the rail `v = 0`, in the plane `z = 5`.
const RAIL_EDGE: u32 = 10;
/// The edge on the ruling `u = 0.5`, in the plane `x = 2`.
const RULING_EDGE: u32 = 11;
const EPS: f64 = 1.0e-9;

/// The cubic `(4u, u^3 + rise, z)`, which a clamped cubic spline reproduces.
fn rail(params: &[f64], rise: f64, z: f64) -> InterpolationSpline {
    InterpolationSpline {
        points: params
            .iter()
            .map(|u| [4.0 * u, u * u * u + rise, z])
            .collect(),
        end_tangents: [[4.0, 0.0, 0.0], [4.0, 3.0, 0.0]],
        params: params.to_vec(),
    }
}

fn carrier() -> RuledSplineCarrier {
    RuledSplineCarrier {
        first: rail(&[0.0, 0.5, 1.0], 0.0, 5.0),
        second: rail(&[0.0, 0.25, 0.75, 1.0], 1.0, 8.0),
    }
}

fn expected([u, v]: [f64; 2]) -> [f64; 3] {
    [4.0 * u, u * u * u + v, 5.0 + 3.0 * v]
}

fn near(left: [f64; 3], right: [f64; 3]) -> bool {
    sub(left, right)
        .into_iter()
        .all(|difference| difference.abs() <= EPS)
}

fn plane(id: u32, origin: [f64; 3], normal: [f64; 3], reference: [f64; 3]) -> Surface {
    Surface {
        id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("identity grammar"),
        geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(
            PlaneSurface::try_new(
                Point3::from(origin),
                Vector3::from(normal),
                Vector3::from(reference),
            )
            .expect("plane fixture"),
        )),
        source_object: None,
    }
}

/// The ruled surface with a rail edge of four samples and a ruling edge of
/// two ends, each beside a placed plane.
fn fixture(carrier: RuledSplineCarrier) -> (ContainerScan<'static>, CadIr) {
    let mut scan = crate::test_support::empty_container_scan();
    scan.surfaces.rows = [
        (RULED, SurfaceKind::Extrusion(ExtrusionVariant::Linear)),
        (FLOOR, SurfaceKind::Plane),
        (CUT, SurfaceKind::Plane),
    ]
    .map(|(id, kind)| SurfaceRow {
        id,
        kind,
        feature_id: 4,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    })
    .to_vec();
    scan.surfaces.parameters.push(SurfaceParameterRecord {
        surface_id: RULED,
        body: Vec::new(),
        scalar_tokens: Vec::new(),
        opaque_spans: Vec::new(),
        scalar_frames: Vec::new(),
        carrier: SurfaceParameterCarrier::ResolvedRuledSpline(Box::new(carrier)),
        type26_minor_radius: InlineType26MinorRadius::Absent,
        boundary: SurfaceBodyBoundary::CompoundClose,
        offset: 0,
        body_offset: 0,
    });
    scan.curves.topology_rows = [(RAIL_EDGE, [FLOOR, RULED]), (RULING_EDGE, [RULED, CUT])]
        .map(|(id, faces)| CurveTopologyRow {
            id,
            type_byte: 0,
            feature_id: 4,
            directions: [0x01, 0xf6],
            faces: faces.map(NonZeroU32::new),
            next_edges: [id, id],
            offset: 0,
        })
        .to_vec();
    scan.curves.two_chart_pcurves.push(TwoChartPcurveSamples {
        curve_id: RAIL_EDGE,
        faces: [FLOOR, RULED],
        samples: [0.75, 0.5, 0.25, 0.0]
            .map(|u| [[4.0 * u, u * u * u], [u, 0.0]])
            .to_vec(),
        offset: 0,
    });
    scan.curves.pcurves.push(PcurveEndpoints {
        curve_id: RULING_EDGE,
        faces: [NonZeroU32::new(RULED), NonZeroU32::new(CUT)],
        face_0_endpoints: [[0.5, 0.0], [0.5, 1.0]],
        face_1_endpoints: [[0.125, 5.0], [1.125, 8.0]],
        offset: 0,
    });
    let mut ir = CadIr::empty();
    ir.geometry.surfaces = vec![
        plane(FLOOR, [0.0, 0.0, 5.0], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        plane(CUT, [2.0, 0.0, 0.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
    ];
    (scan, ir)
}

/// The number of admitted ruled surfaces and the losses of the transfer.
fn transfer(scan: &ContainerScan, ir: &mut CadIr) -> (usize, Vec<LossKind>) {
    let mut losses = Vec::new();
    let count = crate::decode::with_service_context(|ctx| {
        transfer_ruled_spline_surfaces(
            ctx,
            scan,
            ir,
            &mut AnnotationBuilder::new(),
            &mut losses,
            &mut SourceUnitCarriers::default(),
        )
    })
    .expect("transfer");
    let codes = losses.iter().map(|loss| loss.code.clone()).collect();
    (count, codes)
}

fn boundary_curves(scan: &ContainerScan, ir: &mut CadIr) {
    crate::decode::with_service_context(|ctx| {
        transfer_nurbs_boundary_curves(
            ctx,
            scan,
            ir,
            &mut AnnotationBuilder::new(),
            &mut Vec::new(),
            &mut SourceUnitCarriers::default(),
        )
    })
    .expect("boundary curves");
}

fn curve_points(ir: &CadIr, id: u32, parameters: &[f64]) -> Option<Vec<[f64; 3]>> {
    let name = format!("creo:visibgeom:curve#{id}");
    let curve = ir
        .geometry
        .curves
        .iter()
        .find(|curve| curve.id.as_str() == name)?;
    crate::decode::with_service_context(|ctx| {
        parameters
            .iter()
            .map(|&parameter| {
                cadmpeg_ir::eval::decode::curve_point(ctx, &curve.geometry, parameter)
                    .ok()
                    .map(|point| [point.x, point.y, point.z])
            })
            .collect()
    })
}

#[test]
fn a_ruled_surface_reproduces_both_rails_at_the_stations_of_both() {
    let carrier = carrier();
    let ruled = Ruled::new(&carrier).expect("rails");
    let nurbs = crate::decode::with_service_context(|ctx| ruled.nurbs(ctx))
        .expect("evaluation")
        .expect("surface");
    assert_eq!(
        nurbs.u_knots().as_slice(),
        [0.0, 0.0, 0.0, 0.0, 0.25, 0.5, 0.75, 1.0, 1.0, 1.0, 1.0]
    );
    assert_eq!(nurbs.v_knots().as_slice(), [0.0, 0.0, 1.0, 1.0]);
    let geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Nurbs(nurbs));
    for uv in [[0.0, 0.0], [0.1, 1.0], [0.6, 0.3], [0.9, 0.0], [1.0, 1.0]] {
        let [point, along] = ruled.at(uv).expect("point");
        assert!(near(point, expected(uv)), "{uv:?}");
        assert!(near(along, [4.0, 3.0 * uv[0] * uv[0], 0.0]), "{uv:?}");
        let point = crate::decode::with_service_context(|ctx| chart_point(ctx, &geometry, uv))
            .expect("evaluation")
            .expect("point");
        assert!(near(point, expected(uv)), "{uv:?}");
    }
}

#[test]
fn stored_edges_confirm_the_surface_and_state_their_curves() {
    let (scan, mut ir) = fixture(carrier());
    assert_eq!(transfer(&scan, &mut ir), (1, Vec::new()));
    boundary_curves(&scan, &mut ir);
    // The rail edge runs along `u` from its lowest to its highest sample.
    let parameters = [0.0, 0.1, 0.6, 0.75];
    let rail = curve_points(&ir, RAIL_EDGE, &parameters).expect("rail edge");
    for (point, u) in rail.into_iter().zip(parameters) {
        assert!(near(point, expected([u, 0.0])), "{u}");
    }
    let ruling = curve_points(&ir, RULING_EDGE, &[0.0, 0.5, 1.0]).expect("ruling edge");
    for (point, v) in ruling.into_iter().zip([0.0, 0.5, 1.0]) {
        assert!(near(point, expected([0.5, v])), "{v}");
    }
}

#[test]
fn a_ruled_surface_without_a_confirming_edge_is_refused() {
    let refused = (0, vec![CreoLossCode::RuledSplineUnconfirmed.kind()]);

    // One sample is off the neighbour.
    let (mut scan, mut ir) = fixture(carrier());
    scan.curves.two_chart_pcurves[0].samples[1][0][1] += 0.001;
    assert_eq!(transfer(&scan, &mut ir), refused);

    // No neighbour is placed, or no edge has samples.
    let (scan, mut ir) = fixture(carrier());
    ir.geometry.surfaces.clear();
    assert_eq!(transfer(&scan, &mut ir), refused);
    let (mut scan, mut ir) = fixture(carrier());
    scan.curves.two_chart_pcurves.clear();
    scan.curves.pcurves.clear();
    assert_eq!(transfer(&scan, &mut ir), refused);

    // Two stations are too close for one knot vector.
    let mut close = carrier();
    close.second = rail(&[0.0, 0.5 + 1.0e-12, 1.0], 1.0, 8.0);
    let (scan, mut ir) = fixture(close);
    assert_eq!(transfer(&scan, &mut ir), refused);
}

#[test]
fn an_edge_that_follows_no_rail_and_no_ruling_states_no_curve() {
    let carrier = carrier();
    let ruled = Ruled::new(&carrier).expect("rails");
    for samples in [
        vec![[0.0, 0.5], [1.0, 0.5]],
        vec![[0.0, 0.0], [0.5, 0.2], [1.0, 0.0]],
        vec![[0.0, 0.0], [0.6, 0.0], [0.4, 0.0], [1.0, 0.0]],
        Vec::new(),
    ] {
        let curve = crate::decode::with_service_context(|ctx| ruled.edge(ctx, &samples))
            .expect("evaluation");
        assert_eq!(curve, None, "{samples:?}");
    }
}

#[test]
fn an_edge_needs_one_sample_record_of_its_two_faces() {
    let (mut scan, _) = fixture(carrier());
    let samples = edge_samples(&scan, RAIL_EDGE, [RULED, FLOOR]).expect("samples");
    assert_eq!(samples[0], [[0.75, 0.0], [3.0, 0.421_875]]);
    assert_eq!(edge_samples(&scan, RAIL_EDGE, [RULED, CUT]), None);

    let twice = scan.curves.two_chart_pcurves[0].clone();
    scan.curves.two_chart_pcurves.push(twice);
    assert_eq!(edge_samples(&scan, RAIL_EDGE, [RULED, FLOOR]), None);
}
