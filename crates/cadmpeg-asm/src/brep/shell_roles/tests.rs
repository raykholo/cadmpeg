// SPDX-License-Identifier: Apache-2.0
//! The exterior shell of solid regions built from boxes and spheres.

use cadmpeg_ir::geometry::analytic::{CircleCurve, ConeSurface, SphereSurface};
use cadmpeg_ir::geometry::nurbs::NurbsCurve;
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{
    CoedgeId, CurveId, EdgeId, FaceId, LoopId, PointId, ShellId, SurfaceId, VertexId,
};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::{
    Coedge, Edge, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary, LoopRing, Point,
    Sense, Vertex,
};
use cadmpeg_ir::units::FinitePoint3;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::box_voids::{box_shells, BoxShell};
use cadmpeg_test_support::solids::closed_edge;

use super::{include_arc, Carriers, Span};
use crate::brep::AsmBrep;
use crate::test_support::with_service_context;

fn order_exterior_shells(brep: &mut AsmBrep) {
    with_service_context(&[], |ctx| super::order_exterior_shells(ctx, brep))
        .expect("context")
        .expect("within the decode limits");
}

const OUTER: BoxShell = BoxShell {
    min: [0.0; 3],
    max: [10.0; 3],
    void: false,
};

const fn void(min: [f64; 3], max: [f64; 3]) -> BoxShell {
    BoxShell {
        min,
        max,
        void: true,
    }
}

fn brep(ir: CadIr) -> AsmBrep {
    let geometry = ir.geometry;
    AsmBrep {
        bodies: geometry.bodies,
        regions: geometry.regions,
        shells: geometry.shells,
        faces: geometry.faces,
        loops: geometry.loops,
        coedges: geometry.coedges,
        edges: geometry.edges,
        vertices: geometry.vertices,
        points: geometry.points,
        surfaces: geometry.surfaces,
        curves: geometry.curves,
        ..AsmBrep::default()
    }
}

fn listed(brep: &AsmBrep) -> Vec<ShellId> {
    brep.regions[0].stated_shells().cloned().collect()
}

/// The stored order of `shells`, the order the rule leaves, and the count of
/// regions that the rule does not settle.
fn ordered(shells: &[BoxShell]) -> (Vec<ShellId>, Vec<ShellId>, usize) {
    let mut brep = brep(box_shells(shells));
    let stored = listed(&brep);
    order_exterior_shells(&mut brep);
    (stored, listed(&brep), brep.stats.exterior_shells_assumed)
}

#[test]
fn a_void_stored_first_follows_the_exterior() {
    let (stored, after, assumed) = ordered(&[void([2.0; 3], [5.0; 3]), OUTER]);
    assert_eq!(after, [stored[1].clone(), stored[0].clone()]);
    assert_eq!(assumed, 0);
}

#[test]
fn an_exterior_stored_first_keeps_the_order() {
    let (stored, after, assumed) = ordered(&[OUTER, void([2.0; 3], [5.0; 3])]);
    assert_eq!(after, stored);
    assert_eq!(assumed, 0);
}

#[test]
fn the_voids_keep_their_order_after_the_exterior() {
    let (stored, after, assumed) =
        ordered(&[void([1.0; 3], [3.0; 3]), void([6.0; 3], [8.0; 3]), OUTER]);
    assert_eq!(
        after,
        [stored[2].clone(), stored[0].clone(), stored[1].clone()]
    );
    assert_eq!(assumed, 0);
}

#[test]
fn a_void_that_touches_the_exterior_follows_it() {
    let (stored, after, assumed) = ordered(&[void([0.0; 3], [5.0; 3]), OUTER]);
    assert_eq!(after, [stored[1].clone(), stored[0].clone()]);
    assert_eq!(assumed, 0);
}

#[test]
fn shells_apart_from_each_other_keep_the_stored_order() {
    let apart = void([20.0; 3], [25.0; 3]);
    let (stored, after, assumed) = ordered(&[apart, OUTER]);
    assert_eq!(after, stored);
    assert_eq!(assumed, 1);
}

#[test]
fn coincident_shells_keep_the_stored_order() {
    let (stored, after, assumed) = ordered(&[void([0.0; 3], [10.0; 3]), OUTER]);
    assert_eq!(after, stored);
    assert_eq!(assumed, 1);
}

#[test]
fn a_loopless_sphere_void_is_bounded_by_its_surface() {
    let mut brep = brep(box_shells(&[void([2.0; 3], [5.0; 3]), OUTER]));
    let stored = listed(&brep);
    // Replace the faces of the first shell with one whole sphere.
    let kept = brep
        .faces
        .iter()
        .position(|face| face.shell == stored[0])
        .expect("a face of the first shell");
    let mut sphere = brep.faces[kept].clone();
    sphere.loops = FaceLoops::unspecified(Vec::new());
    brep.faces.retain(|face| face.shell != stored[0]);
    let surface = brep
        .surfaces
        .iter_mut()
        .find(|surface| surface.id == sphere.surface)
        .expect("the face surface");
    surface.geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Sphere(
        SphereSurface::try_new(
            Point3::new(5.0, 5.0, 5.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            -2.0,
        )
        .expect("sphere"),
    ));
    brep.faces.push(sphere);
    order_exterior_shells(&mut brep);
    assert_eq!(listed(&brep), [stored[1].clone(), stored[0].clone()]);
    assert_eq!(brep.stats.exterior_shells_assumed, 0);
}

#[test]
fn an_arc_box_holds_the_arc_and_not_the_whole_circle() {
    let mut span = Span::EMPTY;
    include_arc(
        &mut span,
        Point3::new(0.0, 0.0, 0.0),
        [2.0, 0.0, 0.0],
        [0.0, 2.0, 0.0],
        [-std::f64::consts::FRAC_PI_4, std::f64::consts::FRAC_PI_4],
    );
    let half_chord = std::f64::consts::SQRT_2;
    let expected = [
        (span.min[0], half_chord),
        (span.max[0], 2.0),
        (span.min[1], -half_chord),
        (span.max[1], half_chord),
    ];
    for (computed, expected) in expected {
        assert!(
            (computed - expected).abs() < 1.0e-12,
            "{computed} != {expected}"
        );
    }
}

/// A ring of radius `radius` about `+z` at height `z`: one closed edge and the
/// loop that uses it on `face`.
fn ring(
    brep: &mut AsmBrep,
    key: &str,
    face: &FaceId,
    [radius, z]: [f64; 2],
    sense: Sense,
) -> LoopId {
    let point = PointId::mint(format!("test:model:point#{key}")).expect("point id");
    let position = FinitePoint3::new(Point3::new(radius, 0.0, z)).expect("finite");
    brep.points.push(Point::new(point.clone(), position, None));
    brep.vertices.push(Vertex {
        id: VertexId::mint(format!("test:model:vertex#{key}")).expect("vertex id"),
        point,
        tolerance: None,
    });
    brep.curves.push(Curve {
        parameter_range: None,
        id: CurveId::mint(format!("test:model:curve#{key}")).expect("curve id"),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(
                Point3::new(0.0, 0.0, z),
                Vector3::new(0.0, 0.0, 1.0),
                Vector3::new(1.0, 0.0, 0.0),
                radius,
            )
            .expect("circle"),
        )),
        source_object: None,
    });
    let edge = closed_edge(key, key, key);
    let loop_id = LoopId::mint(format!("test:model:loop#{key}")).expect("loop id");
    let coedge = CoedgeId::mint(format!("test:model:coedge#{key}")).expect("coedge id");
    brep.coedges.push(Coedge {
        id: coedge.clone(),
        owner_loop: loop_id.clone(),
        edge: edge.id.clone(),
        radial_next: coedge.clone(),
        sense,
        pcurves: Vec::new(),
        use_curve: None,
    });
    brep.edges.push(edge);
    brep.loops.push(Loop {
        id: loop_id.clone(),
        face: face.clone(),
        boundary: LoopBoundary::Ring(LoopRing::new(vec![coedge], Vec::new()).expect("ring")),
    });
    loop_id
}

/// The circle of [`ring`] as a rational spline on `[0, 4]`, one quarter turn
/// for each unit.
fn spline_circle([radius, z]: [f64; 2]) -> NurbsCurve {
    let point = |x: f64, y: f64| Point3::new(x * radius, y * radius, z);
    let corner = std::f64::consts::FRAC_1_SQRT_2;
    NurbsCurve::from_lanes(
        2,
        vec![0.0, 0.0, 0.0, 1.0, 1.0, 2.0, 2.0, 3.0, 3.0, 4.0, 4.0, 4.0],
        vec![
            point(1.0, 0.0),
            point(1.0, 1.0),
            point(0.0, 1.0),
            point(-1.0, 1.0),
            point(-1.0, 0.0),
            point(-1.0, -1.0),
            point(0.0, -1.0),
            point(1.0, -1.0),
            point(1.0, 0.0),
        ],
        Some(vec![
            1.0, corner, 1.0, corner, 1.0, corner, 1.0, corner, 1.0,
        ]),
        false,
    )
    .expect("circle spline")
}

/// The ring of [`ring`] as two edges that each use a part of a whole circle
/// spline: the first quarter forward, and the other three quarters on the
/// reversed spline with a reversed coedge.
fn spline_ring(brep: &mut AsmBrep, key: &str, face: &FaceId, at: [f64; 2], sense: Sense) -> LoopId {
    let [radius, z] = at;
    let vertices = [
        ("zero", Point3::new(radius, 0.0, z)),
        ("quarter", Point3::new(0.0, radius, z)),
    ]
    .map(|(name, position)| {
        let point = PointId::mint(format!("test:model:point#{key}-{name}")).expect("point id");
        let vertex = VertexId::mint(format!("test:model:vertex#{key}-{name}")).expect("vertex id");
        let position = FinitePoint3::new(position).expect("finite");
        brep.points.push(Point::new(point.clone(), position, None));
        brep.vertices.push(Vertex {
            id: vertex.clone(),
            point,
            tolerance: None,
        });
        vertex
    });
    let [zero, quarter] = vertices;
    let loop_id = LoopId::mint(format!("test:model:loop#{key}")).expect("loop id");
    let mut reversed = spline_circle(at);
    reversed.reverse_parameterization();
    let mut coedges = Vec::new();
    for (name, spline, ends, range, forward) in [
        (
            "first",
            spline_circle(at),
            [zero.clone(), quarter.clone()],
            [0.0, 1.0],
            true,
        ),
        ("rest", reversed, [zero, quarter], [-4.0, -1.0], false),
    ] {
        let curve = CurveId::mint(format!("test:model:curve#{key}-{name}")).expect("curve id");
        let edge = EdgeId::mint(format!("test:model:edge#{key}-{name}")).expect("edge id");
        let coedge = CoedgeId::mint(format!("test:model:coedge#{key}-{name}")).expect("coedge id");
        brep.curves.push(Curve {
            parameter_range: None,
            id: curve.clone(),
            geometry: CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(spline)),
            source_object: None,
        });
        let [start, end] = ends;
        brep.edges.push(Edge {
            id: edge.clone(),
            carrier: EdgeCarrier::new(Some(curve), Some(range)).expect("edge range"),
            ends: Some(EdgeEnds::new(start, end)),
            tolerance: None,
        });
        // A reversed ring takes each use the other way.
        let forward = forward == (sense == Sense::Forward);
        brep.coedges.push(Coedge {
            id: coedge.clone(),
            owner_loop: loop_id.clone(),
            edge,
            radial_next: coedge.clone(),
            sense: if forward {
                Sense::Forward
            } else {
                Sense::Reversed
            },
            pcurves: Vec::new(),
            use_curve: None,
        });
        coedges.push(coedge);
    }
    if sense == Sense::Reversed {
        coedges.reverse();
    }
    brep.loops.push(Loop {
        id: loop_id.clone(),
        face: face.clone(),
        boundary: LoopBoundary::Ring(LoopRing::new(coedges, Vec::new()).expect("ring")),
    });
    loop_id
}

type Ring = fn(&mut AsmBrep, &str, &FaceId, [f64; 2], Sense) -> LoopId;

/// Replace the faces of `shell` with one cone face about `-z`, of radius
/// `rings[0][0]` at the height of the first ring, with the apex `height` above
/// it.
fn cone_shell(brep: &mut AsmBrep, shell: &ShellId, ring: Ring, rings: &[[f64; 2]], height: f64) {
    brep.faces.retain(|face| face.shell != *shell);
    let face = FaceId::mint("test:model:face#cone".to_owned()).expect("face id");
    let surface = SurfaceId::mint("test:model:surface#cone".to_owned()).expect("surface id");
    let [radius, z] = rings[0];
    brep.surfaces.push(Surface {
        id: surface.clone(),
        geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(
            ConeSurface::try_new(
                Point3::new(0.0, 0.0, z),
                Vector3::new(0.0, 0.0, -1.0),
                Vector3::new(1.0, 0.0, 0.0),
                radius,
                1.0,
                (radius / height).atan(),
            )
            .expect("cone"),
        )),
        source_object: None,
    });
    let loops = rings
        .iter()
        .zip(["low", "high"])
        .zip([Sense::Forward, Sense::Reversed])
        .map(|((at, key), sense)| ring(brep, key, &face, *at, sense))
        .collect();
    brep.faces.push(Face {
        id: face,
        shell: shell.clone(),
        surface,
        sense: Sense::Forward,
        loops: FaceLoops::unspecified(loops),
        name: None,
        color: None,
        tolerance: None,
    });
}

/// The highest point of the box that encloses `shell`.
fn top(brep: &AsmBrep, shell: &ShellId) -> f64 {
    let faces: Vec<&Face> = brep
        .faces
        .iter()
        .filter(|face| face.shell == *shell)
        .collect();
    let spans = with_service_context(&[], |ctx| Carriers::new(brep).spans(ctx, &faces))
        .expect("context")
        .expect("within the decode limits");
    spans.enclosure.expect("a bounded shell").max[2]
}

#[test]
fn a_cone_with_one_ring_is_bounded_by_its_apex() {
    let cavity = void([-1.0, -1.0, 4.0], [1.0, 1.0, 5.0]);
    let mut brep = brep(box_shells(&[cavity, OUTER]));
    let stored = listed(&brep);
    cone_shell(&mut brep, &stored[1], ring, &[[10.0, 0.0]], 10.0);
    assert!((top(&brep, &stored[1]) - 10.0).abs() < 1.0e-9);
    order_exterior_shells(&mut brep);
    assert_eq!(listed(&brep), [stored[1].clone(), stored[0].clone()]);
    assert_eq!(brep.stats.exterior_shells_assumed, 0);
}

#[test]
fn a_cone_between_two_rings_does_not_reach_its_apex() {
    let mut brep = brep(box_shells(&[OUTER]));
    let stored = listed(&brep);
    cone_shell(&mut brep, &stored[0], ring, &[[5.0, 0.0], [4.0, 2.0]], 10.0);
    assert!((top(&brep, &stored[0]) - 2.0).abs() < 1.0e-9);
}

#[test]
fn a_face_with_unstated_loops_states_no_point_of_its_surface() {
    let mut brep = brep(box_shells(&[OUTER]));
    let stored = listed(&brep);
    let mut sphere = brep.faces[0].clone();
    sphere.loops = FaceLoops::PartialUnspecified { loops: Vec::new() };
    brep.faces.clear();
    let surface = brep
        .surfaces
        .iter_mut()
        .find(|surface| surface.id == sphere.surface)
        .expect("the face surface");
    surface.geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Sphere(
        SphereSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            2.0,
        )
        .expect("sphere"),
    ));
    brep.faces.push(sphere);
    let faces: Vec<&Face> = brep
        .faces
        .iter()
        .filter(|face| face.shell == stored[0])
        .collect();
    let spans = with_service_context(&[], |ctx| Carriers::new(&brep).spans(ctx, &faces))
        .expect("context")
        .expect("within the decode limits");
    assert!(spans.points.max[2] < spans.points.min[2]);
    assert!(spans.enclosure.is_some());
}

#[test]
fn a_ring_of_partial_splines_turns_once() {
    let cavity = void([-1.0, -1.0, 4.0], [1.0, 1.0, 5.0]);
    let mut brep = brep(box_shells(&[cavity, OUTER]));
    let stored = listed(&brep);
    cone_shell(&mut brep, &stored[1], spline_ring, &[[10.0, 0.0]], 10.0);
    assert!((top(&brep, &stored[1]) - 10.0).abs() < 1.0e-9);
    order_exterior_shells(&mut brep);
    assert_eq!(listed(&brep), [stored[1].clone(), stored[0].clone()]);
}

#[test]
fn a_frustum_with_spline_rings_does_not_reach_its_apex() {
    let mut brep = brep(box_shells(&[OUTER]));
    let stored = listed(&brep);
    cone_shell(
        &mut brep,
        &stored[0],
        spline_ring,
        &[[5.0, 0.0], [4.0, 2.0]],
        10.0,
    );
    assert!((top(&brep, &stored[0]) - 2.0).abs() < 1.0e-9);
}

#[test]
fn a_spline_with_a_non_positive_weight_leaves_its_shell_unbounded() {
    // The control polygon does not reach the cavity, so with positive weights
    // the cavity rules the exterior out.
    for (weight, assumed) in [(0.5, 1), (-0.5, 0)] {
        let cavity = void([-1.0, -1.0, 4.0], [1.0, 1.0, 5.0]);
        let mut brep = brep(box_shells(&[cavity, OUTER]));
        let stored = listed(&brep);
        let mut disc = brep
            .faces
            .iter()
            .find(|face| face.shell == stored[0])
            .expect("a plane face")
            .clone();
        brep.faces.retain(|face| face.shell != stored[1]);
        disc.id = FaceId::mint("test:model:face#disc".to_owned()).expect("face id");
        disc.shell = stored[1].clone();
        let loop_id = ring(&mut brep, "disc", &disc.id, [10.0, 0.0], Sense::Forward);
        disc.loops = FaceLoops::unspecified(vec![loop_id]);
        brep.faces.push(disc);
        brep.curves.last_mut().expect("the ring curve").geometry =
            CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(
                NurbsCurve::from_lanes(
                    2,
                    vec![0.0, 0.0, 0.0, 1.0, 1.0, 1.0],
                    vec![
                        Point3::new(10.0, 0.0, 0.0),
                        Point3::new(10.0, 1.0, 0.0),
                        Point3::new(10.0, 0.0, 0.0),
                    ],
                    Some(vec![1.0, weight, 1.0]),
                    false,
                )
                .expect("spline"),
            ));
        order_exterior_shells(&mut brep);
        let expected = if assumed == 0 {
            [stored[1].clone(), stored[0].clone()]
        } else {
            [stored[0].clone(), stored[1].clone()]
        };
        assert_eq!(listed(&brep), expected, "weight {weight}");
        assert_eq!(brep.stats.exterior_shells_assumed, assumed);
    }
}
