// SPDX-License-Identifier: Apache-2.0
//! Unit tests of the support and coedge pcurves on a blend that receives a
//! cache.

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::geometry::analytic::{CircleCurve, CylinderSurface};
use cadmpeg_ir::geometry::blends::{BlendCrossSection, BlendRadiusLaw, BlendSupport};
use cadmpeg_ir::geometry::intersection_curves::{IntcurveSupportContext, IntcurveSupportSide};
use cadmpeg_ir::geometry::legacy_cache::{CacheContract, LegacyCache};
use cadmpeg_ir::geometry::nurbs::{NurbsCurve, NurbsPoleGrid, NurbsSurface, NurbsSurfaceAxis};
use cadmpeg_ir::geometry::pcurve::{
    Pcurve, PcurveGeometry, PcurveMetadata, PcurveNurbs, PcurveNurbsPoles,
};
use cadmpeg_ir::geometry::procedural_curves::{ProceduralCurveDefinition, SupportPcurve};
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_curves::SurfaceCurveFamily;
use cadmpeg_ir::geometry::surface_payloads::BlendSurfacePayload;
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, ProceduralCurve, ProceduralSurface, SolvedCurveGeometry,
    SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{
    CoedgeId, CurveId, EdgeId, FaceId, LoopId, PcurveId, PointId, ProceduralCurveId,
    ProceduralSurfaceId, ShellId, SurfaceId, VertexId,
};
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::topology::{
    Coedge, Edge, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary, LoopRing, PcurveUse,
    Point, Sense, Vertex,
};
use cadmpeg_ir::units::{FinitePoint2, FinitePoint3};

use super::stored_spine_fit::{add_face_over, plane};
use super::with_test_context;
use crate::xt::emitted::project::site::{
    complete_blend_surface_caches, transfer_charted_blend_pcurves,
    turn_parametric_edges_onto_caches, DroppedBlendPcurves, StoredSpineCharts,
};
use crate::xt::emitted::project::ProjectedBrep;

const EPS_PARAMETER: f64 = 1.0e-9;

fn key(name: &str) -> String {
    format!("test:model:entity#synthetic:{name}")
}

/// A blend whose cache is the square `0 <= x, y <= 10` of the floor `z = 0`
/// at `(u, v) = (x / 10, y / 10)`, and an intersection charted along
/// `y = 5` at the chart's `x`, whose `z` at `x = 5` is `lift`. The support
/// pcurve on the blend states the blend's own parameters.
fn charted_blend(lift: f64) -> ProjectedBrep {
    let (brep, _) = charted_blend_with_native(lift);
    brep
}

/// [`charted_blend`] and the support pcurve it states in the blend's own
/// parameters.
fn charted_blend_with_native(lift: f64) -> (ProjectedBrep, PcurveNurbs) {
    let cache = NurbsSurface::new(
        NurbsSurfaceAxis::new(1, vec![0.0, 0.0, 1.0, 1.0], false),
        NurbsSurfaceAxis::new(1, vec![0.0, 0.0, 1.0, 1.0], false),
        NurbsPoleGrid::Polynomial {
            rows: vec![
                vec![Point3::new(0.0, 0.0, 0.0), Point3::new(0.0, 10.0, 0.0)],
                vec![Point3::new(10.0, 0.0, 0.0), Point3::new(10.0, 10.0, 0.0)],
            ],
        },
        false,
    )
    .unwrap();
    let blend = Surface {
        id: SurfaceId::mint(key("blend")).unwrap(),
        source_object: None,
        geometry: SurfaceGeometry::Procedural {
            construction: ProceduralSurfaceId::mint(key("blend-construction")).unwrap(),
            cache: Some(SolvedSurfaceGeometry::Nurbs(cache)),
        },
    };
    let chart = NurbsCurve::from_lanes(
        1,
        vec![0.0, 0.0, 5.0, 10.0, 10.0],
        vec![
            Point3::new(0.0, 5.0, 0.0),
            Point3::new(5.0, 5.0, lift),
            Point3::new(10.0, 5.0, 0.0),
        ],
        None,
        false,
    )
    .unwrap();
    let native = PcurveNurbs::new(
        1,
        vec![0.0, 0.0, 5.0, 10.0, 10.0],
        PcurveNurbsPoles::Polynomial {
            points: vec![
                Point2::new(7.0, 0.0),
                Point2::new(7.0, 1.0),
                Point2::new(7.0, 2.0),
            ],
        },
        false,
    )
    .unwrap();
    let context = IntcurveSupportContext::try_new(
        [
            IntcurveSupportSide {
                surface: Some(blend.id.clone()),
                pcurve: Some(SupportPcurve::from(PcurveGeometry::Nurbs {
                    nurbs: native.clone(),
                })),
            },
            IntcurveSupportSide {
                surface: None,
                pcurve: None,
            },
        ],
        [0.0, 10.0],
        [Vec::new(), Vec::new(), Vec::new()],
    )
    .unwrap();
    let construction = ProceduralCurveId::mint(key("meet")).unwrap();
    let mut brep = ProjectedBrep {
        surfaces: vec![blend],
        ..ProjectedBrep::default()
    };
    brep.procedural_curves.push(ProceduralCurve::new(
        construction.clone(),
        ProceduralCurveDefinition::Intersection {
            context,
            asm: None,
            cache: Some(LegacyCache::try_new(1.0e-6).unwrap()),
        },
    ));
    brep.curves.push(Curve {
        id: CurveId::mint(key("meet-curve")).unwrap(),
        parameter_range: None,
        source_object: None,
        geometry: CurveGeometry::Procedural {
            construction,
            cache: Some(SolvedCurveGeometry::Nurbs(chart)),
        },
    });
    (brep, native)
}

/// [`charted_blend`] with a face on the blend whose one coedge runs along the
/// intersection from `(0, 5, 0)` to `(10, 5, 0)` and holds the support
/// pcurve as its FIN pcurve.
fn charted_blend_face(lift: f64) -> ProjectedBrep {
    let (mut brep, native) = charted_blend_with_native(lift);
    let face = FaceId::mint(key("face")).unwrap();
    let lp = LoopId::mint(key("loop")).unwrap();
    let coedge = CoedgeId::mint(key("coedge")).unwrap();
    let edge = EdgeId::mint(key("edge")).unwrap();
    let pcurve = PcurveId::mint(key("fin-pcurve")).unwrap();
    let vertices = [0.0, 10.0].map(|x| {
        let point = PointId::mint(key(&format!("point-{x}"))).unwrap();
        brep.points.push(Point::new(
            point.clone(),
            FinitePoint3::new(Point3::new(x, 5.0, 0.0)).unwrap(),
            None,
        ));
        let vertex = VertexId::mint(key(&format!("vertex-{x}"))).unwrap();
        brep.vertices.push(Vertex {
            id: vertex.clone(),
            point,
            tolerance: None,
        });
        vertex
    });
    let [start, end] = vertices;
    brep.faces.push(Face {
        id: face.clone(),
        shell: ShellId::mint(key("shell")).unwrap(),
        surface: brep.surfaces[0].id.clone(),
        sense: Sense::Forward,
        loops: FaceLoops::unspecified(vec![lp.clone()]),
        name: None,
        color: None,
        tolerance: None,
    });
    brep.loops.push(Loop {
        id: lp.clone(),
        face,
        boundary: LoopBoundary::Ring(LoopRing::new(vec![coedge.clone()], Vec::new()).unwrap()),
    });
    brep.edges.push(Edge {
        id: edge.clone(),
        carrier: EdgeCarrier::new(Some(brep.curves[0].id.clone()), Some([0.0, 10.0])).unwrap(),
        ends: Some(EdgeEnds::new(start, end)),
        tolerance: None,
    });
    brep.coedges.push(Coedge {
        id: coedge.clone(),
        owner_loop: lp,
        edge,
        radial_next: coedge,
        sense: Sense::Forward,
        pcurves: vec![PcurveUse {
            pcurve: pcurve.clone(),
            isoparametric: None,
            parameter_range: None,
        }],
        use_curve: None,
    });
    brep.pcurves.push(Pcurve {
        id: pcurve,
        geometry: PcurveGeometry::Nurbs { nurbs: native },
        metadata: PcurveMetadata::general(None, None, None),
    });
    brep
}

fn transfer(brep: &mut ProjectedBrep) -> usize {
    transfer_all(brep).support
}

fn transfer_all(brep: &mut ProjectedBrep) -> DroppedBlendPcurves {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::service();
    let (ctx, _) = DecodeContext::from_root_bytes(&[], &arena, &policy).unwrap();
    let recharted = brep
        .surfaces
        .iter()
        .map(|surface| surface.id.clone())
        .collect();
    transfer_charted_blend_pcurves(&ctx, brep, &recharted).unwrap()
}

fn support_pcurve(brep: &ProjectedBrep) -> Option<PcurveGeometry> {
    let ProceduralCurveDefinition::Intersection { context, .. } =
        brep.procedural_curves[0].definition()
    else {
        panic!("an intersection");
    };
    context.sides()[0]
        .pcurve
        .as_ref()
        .map(|pcurve| pcurve.geometry.clone())
}

#[test]
fn a_support_pcurve_on_a_cached_blend_moves_to_the_cache_parameters() {
    let mut brep = charted_blend(0.0);
    assert_eq!(transfer(&mut brep), 0);
    let Some(PcurveGeometry::Nurbs { nurbs }) = support_pcurve(&brep) else {
        panic!("the support pcurve stays");
    };
    let PcurveNurbsPoles::Polynomial { points } = nurbs.pole_rows() else {
        panic!("a polynomial pcurve");
    };
    for (pole, expected) in points.iter().zip([[0.0, 0.5], [0.5, 0.5], [1.0, 0.5]]) {
        let pole = pole.get();
        assert!((pole.u - expected[0]).abs() <= EPS_PARAMETER, "{pole:?}");
        assert!((pole.v - expected[1]).abs() <= EPS_PARAMETER, "{pole:?}");
    }
    assert_eq!(nurbs.knots().as_slice(), &[0.0, 0.0, 5.0, 10.0, 10.0]);
}

#[test]
fn a_support_pcurve_whose_chart_leaves_the_cache_is_removed() {
    let mut brep = charted_blend(1.0);
    assert_eq!(transfer(&mut brep), 1);
    assert!(support_pcurve(&brep).is_none());
}

#[test]
fn a_coedge_pcurve_on_a_cached_blend_moves_to_the_cache_parameters() {
    let mut brep = charted_blend_face(0.0);
    assert_eq!(
        transfer_all(&mut brep),
        DroppedBlendPcurves {
            support: 0,
            coedges: 0
        }
    );
    assert_eq!(brep.coedges[0].pcurves.len(), 1);
    let used = &brep.coedges[0].pcurves[0].pcurve;
    let pcurve = brep
        .pcurves
        .iter()
        .find(|pcurve| &pcurve.id == used)
        .expect("the coedge pcurve stays");
    let PcurveGeometry::Nurbs { nurbs } = &pcurve.geometry else {
        panic!("a B-spline pcurve");
    };
    let PcurveNurbsPoles::Polynomial { points } = nurbs.pole_rows() else {
        panic!("a polynomial pcurve");
    };
    for (pole, expected) in points.iter().zip([[0.0, 0.5], [0.5, 0.5], [1.0, 0.5]]) {
        let pole = pole.get();
        assert!((pole.u - expected[0]).abs() <= EPS_PARAMETER, "{pole:?}");
        assert!((pole.v - expected[1]).abs() <= EPS_PARAMETER, "{pole:?}");
    }
    assert_eq!(nurbs.knots().as_slice(), &[0.0, 0.0, 5.0, 10.0, 10.0]);
}

#[test]
fn a_coedge_pcurve_whose_edge_curve_leaves_the_cache_is_counted_and_removed() {
    let mut brep = charted_blend_face(1.0);
    assert_eq!(
        transfer_all(&mut brep),
        DroppedBlendPcurves {
            support: 1,
            coedges: 1
        }
    );
    assert!(brep.coedges[0].pcurves.is_empty());
    assert!(brep.pcurves.is_empty());
}

/// A blend whose spine is a circle, with a cache over one unit of its second
/// turn, and an edge whose curve is the line at spine parameter `at` across it.
/// The edge ends at the images of the line at cache parameter `edge_at`.
fn parametric_edge_on_ring_blend(at: f64, edge_at: f64) -> ProjectedBrep {
    use std::f64::consts::TAU;
    let cache = NurbsSurface::new(
        NurbsSurfaceAxis::new(1, vec![TAU, TAU, TAU + 1.0, TAU + 1.0], false),
        NurbsSurfaceAxis::new(1, vec![0.0, 0.0, 1.0, 1.0], false),
        NurbsPoleGrid::Polynomial {
            rows: vec![
                vec![Point3::new(0.0, 0.0, 0.0), Point3::new(0.0, 10.0, 0.0)],
                vec![Point3::new(10.0, 0.0, 0.0), Point3::new(10.0, 10.0, 0.0)],
            ],
        },
        false,
    )
    .unwrap();
    let construction = ProceduralSurfaceId::mint(key("ring-construction")).unwrap();
    let blend = Surface {
        id: SurfaceId::mint(key("ring")).unwrap(),
        geometry: SurfaceGeometry::Procedural {
            construction: construction.clone(),
            cache: Some(SolvedSurfaceGeometry::Nurbs(cache)),
        },
        source_object: None,
    };
    let spine = Curve {
        id: CurveId::mint(key("ring-spine")).unwrap(),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(
                Point3::new(0.0, 0.0, 0.0),
                Vector3::new(0.0, 0.0, 1.0),
                Vector3::new(1.0, 0.0, 0.0),
                10.0,
            )
            .unwrap(),
        )),
        parameter_range: None,
        source_object: None,
    };
    let definition = ProceduralSurfaceDefinition::Blend(
        BlendSurfacePayload::try_new(
            [None, None],
            Some(spine.id.clone()),
            BlendRadiusLaw::Constant {
                signed_radius: Length::new(1.0).unwrap(),
            },
            BlendCrossSection::Circular,
            CacheContract::from_form(None),
        )
        .unwrap(),
    );
    let line = PcurveNurbs::new(
        1,
        vec![0.0, 0.0, 1.0, 1.0],
        PcurveNurbsPoles::Polynomial {
            points: [Point2::new(at, 1.0), Point2::new(at, 0.0)]
                .map(|pole| FinitePoint2::new(pole).unwrap())
                .to_vec(),
        },
        false,
    )
    .unwrap();
    let context = IntcurveSupportContext::try_new(
        [
            IntcurveSupportSide {
                surface: Some(blend.id.clone()),
                pcurve: Some(SupportPcurve::new(
                    PcurveGeometry::Nurbs { nurbs: line },
                    None,
                )),
            },
            IntcurveSupportSide {
                surface: None,
                pcurve: None,
            },
        ],
        [0.0, 1.0],
        [Vec::new(), Vec::new(), Vec::new()],
    )
    .unwrap();
    let across = ProceduralCurveId::mint(key("across")).unwrap();
    let curve = Curve {
        id: CurveId::mint(key("across-curve")).unwrap(),
        geometry: CurveGeometry::Procedural {
            construction: across.clone(),
            cache: None,
        },
        parameter_range: None,
        source_object: None,
    };
    let mut brep = ProjectedBrep {
        surfaces: vec![blend],
        ..ProjectedBrep::default()
    };
    brep.procedural_surfaces
        .push(ProceduralSurface::new(construction, definition, None));
    brep.procedural_curves.push(ProceduralCurve::new(
        across,
        ProceduralCurveDefinition::SurfaceCurve {
            family: SurfaceCurveFamily::Parametric {
                context,
                tail: None,
            },
            fit_tolerance: None,
        },
    ));
    let [start, end] = [10.0, 0.0].map(|y| {
        let point = PointId::mint(key(&format!("across-point-{y}"))).unwrap();
        let place = Point3::new(10.0 * (edge_at - TAU), y, 0.0);
        brep.points.push(Point::new(
            point.clone(),
            FinitePoint3::new(place).unwrap(),
            None,
        ));
        let vertex = VertexId::mint(key(&format!("across-vertex-{y}"))).unwrap();
        brep.vertices.push(Vertex {
            id: vertex.clone(),
            point,
            tolerance: None,
        });
        vertex
    });
    brep.edges.push(Edge {
        id: EdgeId::mint(key("across-edge")).unwrap(),
        carrier: EdgeCarrier::new(Some(curve.id.clone()), None).unwrap(),
        ends: Some(EdgeEnds::new(start, end)),
        tolerance: None,
    });
    brep.curves.extend([spine, curve]);
    brep
}

#[test]
fn a_parametric_edge_curve_moves_to_the_turn_of_the_spine_that_the_cache_covers() {
    use std::f64::consts::TAU;
    let half = TAU + 0.5;
    for (at, edge_at, expected) in [
        // One turn short, two turns short, and one turn past the cache.
        (0.5, half, half),
        (0.5 - TAU, half, half),
        (0.5 + 2.0 * TAU, half, half),
        // In the turn of the cache already.
        (half, half, half),
        // No whole turn reaches the cache.
        (2.0, half, 2.0),
        // The cache holds the line, but not where the edge ends.
        (0.5, TAU + 0.75, 0.5),
    ] {
        let mut brep = parametric_edge_on_ring_blend(at, edge_at);
        let cached = brep
            .surfaces
            .iter()
            .map(|surface| surface.id.clone())
            .collect();
        with_test_context(|ctx| {
            turn_parametric_edges_onto_caches(ctx, &mut brep, &cached).unwrap();
        });
        let poles = parametric_poles(&brep);
        for (pole, v) in poles.iter().zip([1.0, 0.0]) {
            assert!((pole.u - expected).abs() <= EPS_PARAMETER, "{at}: {pole:?}");
            assert_eq!(pole.v, v);
        }
        assert_eq!(poles[0].u, poles[1].u, "the line keeps one spine parameter");
    }
}

/// The poles of the first support pcurve of the parametric curve of `brep`.
fn parametric_poles(brep: &ProjectedBrep) -> Vec<Point2> {
    let ProceduralCurveDefinition::SurfaceCurve {
        family: SurfaceCurveFamily::Parametric { context, .. },
        ..
    } = brep.procedural_curves[0].definition()
    else {
        panic!("a parametric curve");
    };
    let Some(PcurveGeometry::Nurbs { nurbs }) = context.sides()[0]
        .pcurve
        .as_ref()
        .map(|used| &used.geometry)
    else {
        panic!("the pcurve stays");
    };
    nurbs.pole_rows().raw_points()
}

/// A fillet of radius 1 between a floor and a pipe of radius 5 that stands on
/// it, with a face from `low` to `high` around the pipe. The curve of the edge
/// at `high` is the line at spine parameter `at` across the fillet. No
/// intersection curve runs on the fillet.
fn pipe_foot_with_parametric_edge([low, high]: [f64; 2], at: f64) -> ProjectedBrep {
    let axis = Vector3::new(0.0, 0.0, 1.0);
    let toward = Vector3::new(1.0, 0.0, 0.0);
    let floor = plane("floor", axis);
    let pipe = Surface {
        id: SurfaceId::mint(key("pipe")).unwrap(),
        geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(
            CylinderSurface::try_new(Point3::new(0.0, 0.0, 0.0), axis, toward, 5.0).unwrap(),
        )),
        source_object: None,
    };
    let spine = Curve {
        id: CurveId::mint(key("foot-spine")).unwrap(),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(Point3::new(0.0, 0.0, 1.0), axis, toward, 6.0).unwrap(),
        )),
        parameter_range: None,
        source_object: None,
    };
    let construction = ProceduralSurfaceId::mint(key("foot-construction")).unwrap();
    let definition = ProceduralSurfaceDefinition::Blend(
        BlendSurfacePayload::try_new(
            [&floor.id, &pipe.id].map(|support| {
                Some(BlendSupport {
                    surface: support.clone(),
                    reversed: false,
                })
            }),
            Some(spine.id.clone()),
            BlendRadiusLaw::Constant {
                signed_radius: Length::new(1.0).unwrap(),
            },
            BlendCrossSection::Circular,
            CacheContract::from_form(None),
        )
        .unwrap(),
    );
    let foot = Surface {
        id: SurfaceId::mint(key("foot")).unwrap(),
        geometry: SurfaceGeometry::Procedural {
            construction: construction.clone(),
            cache: None,
        },
        source_object: None,
    };
    let line = PcurveNurbs::new(
        1,
        vec![0.0, 0.0, 1.0, 1.0],
        PcurveNurbsPoles::Polynomial {
            points: [Point2::new(at, 0.0), Point2::new(at, 1.0)]
                .map(|pole| FinitePoint2::new(pole).unwrap())
                .to_vec(),
        },
        false,
    )
    .unwrap();
    let context = IntcurveSupportContext::try_new(
        [
            IntcurveSupportSide {
                surface: Some(foot.id.clone()),
                pcurve: Some(SupportPcurve::new(
                    PcurveGeometry::Nurbs { nurbs: line },
                    None,
                )),
            },
            IntcurveSupportSide {
                surface: None,
                pcurve: None,
            },
        ],
        [0.0, 1.0],
        [Vec::new(), Vec::new(), Vec::new()],
    )
    .unwrap();
    let mut brep = ProjectedBrep {
        surfaces: vec![floor, pipe, foot],
        curves: vec![spine],
        ..ProjectedBrep::default()
    };
    brep.procedural_surfaces
        .push(ProceduralSurface::new(construction, definition, None));
    let on_floor = |angle: f64| Point3::new(6.0 * angle.cos(), 6.0 * angle.sin(), 0.0);
    let on_pipe = |angle: f64| Point3::new(5.0 * angle.cos(), 5.0 * angle.sin(), 1.0);
    add_face_over(
        &mut brep,
        "foot",
        [on_floor(low), on_floor(high), on_pipe(high), on_pipe(low)],
    );
    let across = ProceduralCurveId::mint(key("foot-across")).unwrap();
    let edge_curve = brep.edges[1].curve().unwrap().clone();
    let curve = brep
        .curves
        .iter_mut()
        .find(|curve| curve.id == edge_curve)
        .unwrap();
    curve.geometry = CurveGeometry::Procedural {
        construction: across.clone(),
        cache: None,
    };
    brep.procedural_curves.push(ProceduralCurve::new(
        across,
        ProceduralCurveDefinition::SurfaceCurve {
            family: SurfaceCurveFamily::Parametric {
                context,
                tail: None,
            },
            fit_tolerance: None,
        },
    ));
    brep
}

#[test]
fn a_parametric_edge_curve_moves_on_a_blend_without_an_intersection_chart() {
    use std::f64::consts::TAU;
    let high = 0.5;
    for at in [high - TAU, high, high + TAU, high + 2.0 * TAU] {
        let mut brep = pipe_foot_with_parametric_edge([0.3, high], at);
        with_test_context(|ctx| {
            complete_blend_surface_caches(ctx, None, &mut brep, &StoredSpineCharts::new()).unwrap();
        });
        let SurfaceGeometry::Procedural {
            cache: Some(SolvedSurfaceGeometry::Nurbs(cache)),
            ..
        } = &brep.surfaces[2].geometry
        else {
            panic!("the fillet receives a cache");
        };
        let knots = cache.u_knots().as_slice();
        let (first, last) = (knots[0], knots[knots.len() - 1]);
        for pole in parametric_poles(&brep) {
            assert!(
                first - EPS_PARAMETER <= pole.u && pole.u <= last + EPS_PARAMETER,
                "{at}: {pole:?} outside {first}..{last}"
            );
            let turns = (pole.u - high) / TAU;
            assert!((turns - turns.round()).abs() <= EPS_PARAMETER, "{at}");
        }
    }
}
