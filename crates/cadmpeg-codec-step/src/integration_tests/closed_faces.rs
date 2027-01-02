// SPDX-License-Identifier: Apache-2.0
//! Exact closed-face solid round trips.

use std::f64::consts::PI;
use std::io::Cursor;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::geometry::analytic::{
    CircleCurve, DegenerateCurve, EllipseCurve, SphereSurface, TorusSurface,
};
use cadmpeg_ir::geometry::nurbs::{NurbsPoleGrid, NurbsSurface, NurbsSurfaceAxis};
use cadmpeg_ir::geometry::pcurve::{
    Pcurve, PcurveGeometry, PcurveMetadata, PcurveNurbs, PcurveNurbsPoles,
};
use cadmpeg_ir::geometry::procedural_curves::DirectedParameterRange;
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_payloads::AxisRevolutionSurfaceConstruction;
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, ProceduralSurface, RecordBounds, SolvedCurveGeometry,
    SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{
    BodyId, CoedgeId, CurveId, EdgeId, FaceId, LoopId, PcurveId, PointId, ProceduralSurfaceId,
    RegionId, ShellId, SurfaceId, VertexId,
};
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::topology::{
    Body, BodyKind, Coedge, Edge, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary,
    LoopRing, PcurveUse, Point, Region, Sense, Shell, Vertex,
};
use cadmpeg_ir::units::FinitePoint3;
use cadmpeg_ir::CadIr;
use cadmpeg_measure::{MeasureInput, MeasureOptions, Measurer, Selection};

use crate::export::write_step;
use crate::{StepCodec, StepSchema, StepWriteOptions};

const EPS_VOLUME: f64 = 1.0e-8;

fn id<T>(
    mint: fn(String) -> Result<T, cadmpeg_ir::ids::IdentityError>,
    kind: &str,
    index: usize,
) -> T {
    mint(format!("test:closed:{kind}#{index}")).expect("identity")
}

fn solid(ir: &mut CadIr, surfaces: Vec<(SolvedSurfaceGeometry, Sense)>) {
    let b = ir.geometry.bodies.len();
    let body = id(BodyId::mint, "body", b);
    let region = id(RegionId::mint, "region", b);
    let mut shells = Vec::new();
    for (geometry, sense) in surfaces {
        let index = ir.geometry.faces.len();
        let shell = id(ShellId::mint, "shell", index);
        let surface = id(SurfaceId::mint, "surface", index);
        let face = id(FaceId::mint, "face", index);
        ir.geometry.surfaces.push(Surface {
            id: surface.clone(),
            geometry: SurfaceGeometry::Solved(geometry),
            source_object: None,
        });
        ir.geometry.faces.push(Face {
            id: face.clone(),
            shell: shell.clone(),
            surface,
            sense,
            loops: FaceLoops::unspecified(Vec::new()),
            name: None,
            color: None,
            tolerance: None,
        });
        ir.geometry
            .shells
            .push(Shell::new(shell.clone(), region.clone()));
        shells.push(shell);
    }
    ir.geometry
        .regions
        .push(Region::new(region.clone(), body.clone(), shells));
    ir.geometry.bodies.push(Body {
        id: body,
        kind: BodyKind::Solid,
        transform: None,
        name: None,
        color: None,
        visible: None,
        unstated: None,
    });
}

fn sphere(radius: f64) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Sphere(
        SphereSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            radius,
        )
        .expect("sphere"),
    )
}

fn torus(radius: f64) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Torus(
        TorusSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            4.0,
            radius,
        )
        .expect("torus"),
    )
}

fn nurbs(spheroid: bool, reversed: bool) -> SolvedSurfaceGeometry {
    let circle = [
        (1.0, 0.0),
        (1.0, 1.0),
        (0.0, 1.0),
        (-1.0, 1.0),
        (-1.0, 0.0),
        (-1.0, -1.0),
        (0.0, -1.0),
        (1.0, -1.0),
        (1.0, 0.0),
    ];
    let weights = [
        1.0,
        std::f64::consts::FRAC_1_SQRT_2,
        1.0,
        std::f64::consts::FRAC_1_SQRT_2,
        1.0,
        std::f64::consts::FRAC_1_SQRT_2,
        1.0,
        std::f64::consts::FRAC_1_SQRT_2,
        1.0,
    ];
    let knots = vec![0.0, 0.0, 0.0, 1.0, 1.0, 2.0, 2.0, 3.0, 3.0, 4.0, 4.0, 4.0];
    let profile = if spheroid {
        vec![(0.0, -3.0), (2.0, -3.0), (2.0, 0.0), (2.0, 3.0), (0.0, 3.0)]
    } else {
        circle.iter().map(|(r, z)| (4.0 + r, *z)).collect()
    };
    let mut grid = Vec::new();
    let mut grid_weights = Vec::new();
    for (i, (x, y)) in circle.into_iter().enumerate() {
        grid.push(
            profile
                .iter()
                .map(|(r, z)| Point3::new(r * x, r * y, *z))
                .collect(),
        );
        grid_weights.push(
            profile
                .iter()
                .enumerate()
                .map(|(j, _)| weights[i] * weights[j])
                .collect(),
        );
    }
    let u = NurbsSurfaceAxis::new(2, knots.clone(), true);
    let v = if spheroid {
        NurbsSurfaceAxis::new(2, vec![0.0, 0.0, 0.0, 1.0, 1.0, 2.0, 2.0, 2.0], false)
    } else {
        NurbsSurfaceAxis::new(2, knots, true)
    };
    SolvedSurfaceGeometry::Nurbs(
        NurbsSurface::new(
            u,
            v,
            NurbsPoleGrid::from_lanes(grid, Some(grid_weights)).expect("grid"),
            reversed,
        )
        .expect("NURBS"),
    )
}

fn poles(ir: &mut CadIr) {
    pole_pair(ir, 3.0);
}

fn pole_pair(ir: &mut CadIr, height: f64) {
    for (index, z) in [-height, height].into_iter().enumerate() {
        let point = id(PointId::mint, "point", index);
        let vertex = id(VertexId::mint, "vertex", index);
        let lp = id(LoopId::mint, "loop", index);
        ir.geometry.points.push(Point::new(
            point.clone(),
            FinitePoint3::new(Point3::new(0.0, 0.0, z)).expect("point"),
            None,
        ));
        ir.geometry.vertices.push(Vertex {
            id: vertex.clone(),
            point,
            tolerance: None,
        });
        ir.geometry.loops.push(Loop {
            id: lp.clone(),
            face: ir.geometry.faces[0].id.clone(),
            boundary: LoopBoundary::Vertex {
                vertex,
                pcurves: Vec::new(),
            },
        });
        let mut loops: Vec<_> = ir.geometry.faces[0].loops.stated().cloned().collect();
        loops.push(lp);
        ir.geometry.faces[0].loops = FaceLoops::unspecified(loops);
    }
}

fn round_trip(ir: &CadIr, volumes: &[f64]) {
    for schema in [StepSchema::Ap214, StepSchema::Ap242Edition3] {
        let mut bytes = Vec::new();
        let report = write_step(ir, &mut bytes, schema, &StepWriteOptions::default())
            .expect("write closed surfaces");
        assert!(
            !report
                .losses
                .iter()
                .any(|loss| loss.code.local_code().starts_with("topology.")),
            "{:?}",
            report.losses
        );
        let text = String::from_utf8(bytes.clone()).expect("text");
        assert_eq!(
            text.matches("= CLOSED_SHELL(").count(),
            ir.geometry.shells.len()
        );
        let decoded = StepCodec::default()
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("decode");
        let ir2 = decoded.ir();
        assert_eq!(ir2.geometry.faces.len(), ir.geometry.faces.len());
        assert_eq!(ir2.geometry.bodies.len(), volumes.len());
        assert!(ir2
            .geometry
            .bodies
            .iter()
            .all(|body| body.kind == BodyKind::Solid));
        let arena = DecodeArena::new();
        let policy = DecodePolicy::service();
        let ctx = DecodeContext::for_loaded_input(&arena, &policy, 0).expect("context");
        let measured = Measurer::new(
            MeasureInput {
                ir: ir2,
                fidelity: None,
                geometry_transferred: true,
            },
            MeasureOptions::default(),
        )
        .measure(&ctx, &Selection::default())
        .expect("measure");
        for (body, expected) in measured.bodies().iter().zip(volumes) {
            let volume = body
                .volume()
                .as_ref()
                .and_then(|v| v.measured())
                .unwrap_or_else(|| panic!("volume: {body:?}"));
            assert!(
                (volume.value().value.get() - expected).abs()
                    <= volume.numeric_error().get() + EPS_VOLUME * expected.abs(),
                "{body:?}"
            );
        }
    }
}

#[test]
fn full_sphere_round_trips_with_polarity() {
    for radius in [2.0, -2.0] {
        let mut ir = CadIr::empty();
        solid(
            &mut ir,
            vec![(
                sphere(radius),
                if radius > 0.0 {
                    Sense::Forward
                } else {
                    Sense::Reversed
                },
            )],
        );
        round_trip(&ir, &[4.0 * PI * 8.0 / 3.0]);
    }
}

#[test]
fn full_torus_round_trips_with_polarity() {
    for radius in [1.0, -1.0] {
        let mut ir = CadIr::empty();
        solid(&mut ir, vec![(torus(radius), Sense::Forward)]);
        round_trip(&ir, &[8.0 * PI * PI]);
    }
}

#[test]
fn spheroid_with_two_poles_round_trips_with_polarity() {
    for reversed in [false, true] {
        let mut ir = CadIr::empty();
        solid(
            &mut ir,
            vec![(
                nurbs(true, reversed),
                if reversed {
                    Sense::Reversed
                } else {
                    Sense::Forward
                },
            )],
        );
        poles(&mut ir);
        round_trip(&ir, &[16.0 * PI]);
    }
}

/// A solid of one face on `profile` turned about z, stated by its construction
/// alone.
fn turned(profile: SolvedCurveGeometry, limits: Option<[f64; 2]>, sense: Sense) -> CadIr {
    let mut ir = CadIr::empty();
    solid(
        &mut ir,
        vec![(SolvedSurfaceGeometry::Unknown { record: None }, sense)],
    );
    let directrix = id(CurveId::mint, "curve", 0);
    ir.geometry.curves.push(Curve {
        parameter_range: None,
        id: directrix.clone(),
        geometry: CurveGeometry::Solved(profile),
        source_object: None,
    });
    let revolution = AxisRevolutionSurfaceConstruction::try_new(
        directrix,
        Point3::new(0.0, 0.0, -7.0),
        Vector3::new(0.0, 0.0, 1.0),
    )
    .expect("axis");
    ir.geometry
        .add_procedural_surface(
            &id(SurfaceId::mint, "surface", 0),
            ProceduralSurface::new(
                id(ProceduralSurfaceId::mint, "procedural-surface", 0),
                ProceduralSurfaceDefinition::AxisRevolution(revolution),
                limits.map(|[start, end]| {
                    RecordBounds::try_new([None, Some(start), None, Some(end)]).expect("bounds")
                }),
            ),
        )
        .expect("construction");
    ir
}

/// An ellipse around (`x`, 0, 0) in the plane of x and z, with its radius 3
/// along z and 2 along x.
fn upright_ellipse(x: f64) -> SolvedCurveGeometry {
    SolvedCurveGeometry::Ellipse(
        EllipseCurve::try_new(
            Point3::new(x, 0.0, 0.0),
            Vector3::new(0.0, -1.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            3.0,
            2.0,
        )
        .expect("ellipse"),
    )
}

#[test]
fn a_whole_ellipsoid_of_revolution_round_trips() {
    for (limits, sense) in [
        ([0.0, PI], Sense::Reversed),
        ([PI, 2.0 * PI], Sense::Forward),
    ] {
        for stated in [false, true] {
            let mut ir = turned(upright_ellipse(0.0), Some(limits), sense);
            if stated {
                poles(&mut ir);
            }
            round_trip(&ir, &[16.0 * PI]);
        }
    }
}

#[test]
fn a_whole_ring_of_revolution_round_trips() {
    for limits in [None, Some([0.0, 2.0 * PI])] {
        let ir = turned(upright_ellipse(5.0), limits, Sense::Forward);
        round_trip(&ir, &[60.0 * PI * PI]);
    }
}

#[test]
fn a_whole_sphere_of_revolution_round_trips() {
    let circle = SolvedCurveGeometry::Circle(
        CircleCurve::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, -1.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            3.0,
        )
        .expect("circle"),
    );
    let mut ir = turned(circle, Some([PI, 2.0 * PI]), Sense::Forward);
    poles(&mut ir);
    round_trip(&ir, &[36.0 * PI]);
}

#[test]
fn doubly_periodic_nurbs_torus_round_trips_with_polarity() {
    for reversed in [false, true] {
        let mut ir = CadIr::empty();
        solid(
            &mut ir,
            vec![(
                nurbs(false, reversed),
                if reversed {
                    Sense::Reversed
                } else {
                    Sense::Forward
                },
            )],
        );
        round_trip(&ir, &[8.0 * PI * PI]);
    }
}

#[test]
fn hollow_sphere_and_inner_ball_round_trip() {
    let mut ir = CadIr::empty();
    solid(
        &mut ir,
        vec![
            (sphere(5.0), Sense::Forward),
            (sphere(4.0), Sense::Reversed),
        ],
    );
    solid(&mut ir, vec![(sphere(2.0), Sense::Forward)]);
    round_trip(
        &ir,
        &[4.0 * PI * (125.0 - 64.0) / 3.0, 4.0 * PI * 8.0 / 3.0],
    );
}

#[test]
fn a_hollow_sphere_names_its_solid_with_voids_after_its_body() {
    let mut ir = CadIr::empty();
    solid(
        &mut ir,
        vec![
            (sphere(5.0), Sense::Forward),
            (sphere(4.0), Sense::Reversed),
        ],
    );
    ir.geometry.bodies[0].name = Some("Shell".to_owned());
    let mut bytes = Vec::new();
    write_step(
        &ir,
        &mut bytes,
        StepSchema::Ap242Edition3,
        &StepWriteOptions::default(),
    )
    .expect("write the hollow sphere");
    let text = String::from_utf8(bytes).expect("Part 21 text");
    assert!(text.contains(" = BREP_WITH_VOIDS('Shell',"), "{text}");
    let decoded = StepCodec::default()
        .decode(
            &mut Cursor::new(text.into_bytes()),
            &DecodeOptions::default(),
        )
        .expect("decode the hollow sphere");
    assert_eq!(
        decoded.ir().geometry.bodies[0].name.as_deref(),
        Some("Shell")
    );
}

#[test]
fn closed_surface_sense_is_retained() {
    for geometry in [sphere(2.0), torus(1.0), nurbs(false, false)] {
        for sense in [Sense::Forward, Sense::Reversed] {
            let mut ir = CadIr::empty();
            solid(&mut ir, vec![(geometry.clone(), sense)]);
            let mut bytes = Vec::new();
            write_step(
                &ir,
                &mut bytes,
                StepSchema::Ap214,
                &StepWriteOptions::default(),
            )
            .expect("write either face sense");
            let decoded = StepCodec::default()
                .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
                .expect("decode either face sense");
            assert_eq!(decoded.ir().geometry.faces[0].sense, sense);
        }
    }
}

#[test]
fn self_intersecting_loopless_torus_keeps_its_loss() {
    for minor in [4.0, 5.0] {
        let mut ir = CadIr::empty();
        let surface = TorusSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            4.0,
            minor,
        )
        .expect("torus carrier");
        solid(
            &mut ir,
            vec![(SolvedSurfaceGeometry::Torus(surface), Sense::Forward)],
        );
        let mut bytes = Vec::new();
        let report = write_step(
            &ir,
            &mut bytes,
            StepSchema::Ap214,
            &StepWriteOptions::default(),
        )
        .expect("report the omitted face");
        assert!(report
            .losses
            .iter()
            .any(|loss| loss.code == crate::loss::StepLossCode::FaceNoWritableBounds.kind()));
        assert!(!String::from_utf8(bytes)
            .expect("text")
            .contains("= ADVANCED_FACE("));
    }
}

/// The solid of one whole sheet. The normal of a reversed parameter frame points outward on
/// the inner sheet and inward on the outer one.
fn spindle_pole_domain(sense: Sense, reversed_frame: bool) {
    let major: f64 = 2.0;
    let minor: f64 = 5.0;
    let height = (minor * minor - major * major).sqrt();
    let angle = (-major / minor).acos();
    let apple =
        2.0 * PI * (minor * minor * height - height.powi(3) / 3.0 + major * minor * minor * angle);
    let lemon = apple - 2.0 * PI * PI * major * minor * minor;
    let volume = if (sense == Sense::Forward) == reversed_frame {
        lemon
    } else {
        apple
    };
    let mut ir = CadIr::empty();
    let torus = TorusSurface::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        major,
        minor,
    )
    .expect("spun circle carrier");
    let torus = TorusSurface::with_parameter_frame_reversed(
        torus.center(),
        *torus.frame(),
        torus.major_radius(),
        torus.minor_radius(),
        reversed_frame,
    );
    solid(&mut ir, vec![(SolvedSurfaceGeometry::Torus(torus), sense)]);
    pole_pair(&mut ir, height);
    round_trip(&ir, &[volume]);
}

#[test]
fn spindle_apple_pole_domain_round_trips_as_an_exact_solid() {
    spindle_pole_domain(Sense::Forward, false);
    spindle_pole_domain(Sense::Reversed, true);
}

#[test]
fn spindle_lemon_pole_domain_round_trips_as_an_exact_solid() {
    spindle_pole_domain(Sense::Reversed, false);
    spindle_pole_domain(Sense::Forward, true);
}

#[test]
fn spindle_poles_require_a_resolved_outer_solid_shell() {
    for case in ["one-pole", "off-axis", "sheet", "signed-tube", "horn"] {
        let mut ir = CadIr::empty();
        let surface = TorusSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            2.0,
            if case == "signed-tube" {
                -5.0
            } else if case == "horn" {
                2.0
            } else {
                5.0
            },
        )
        .expect("spindle carrier");
        solid(
            &mut ir,
            vec![(SolvedSurfaceGeometry::Torus(surface), Sense::Forward)],
        );
        pole_pair(&mut ir, if case == "horn" { 0.0 } else { 21.0_f64.sqrt() });
        match case {
            "one-pole" => {
                ir.geometry.faces[0].loops =
                    FaceLoops::unspecified(vec![ir.geometry.loops[0].id.clone()]);
            }
            "off-axis" => {
                ir.geometry.points[0] = Point::new(
                    ir.geometry.points[0].id.clone(),
                    FinitePoint3::new(Point3::new(1.0, 0.0, -21.0_f64.sqrt())).expect("point"),
                    None,
                );
            }
            "sheet" => ir.geometry.bodies[0].kind = BodyKind::Sheet,
            _ => {}
        }
        let mut bytes = Vec::new();
        let report = write_step(
            &ir,
            &mut bytes,
            StepSchema::Ap214,
            &StepWriteOptions::default(),
        )
        .expect("retain the unresolved face");
        if case != "sheet" {
            assert!(
                report
                    .losses
                    .iter()
                    .any(|loss| loss.code
                        == crate::loss::StepLossCode::RegionSolidReducedToSheet.kind()),
                "{case}"
            );
        }
        let text = String::from_utf8(bytes).expect("text");
        assert_eq!(text.matches("= ADVANCED_FACE(").count(), 1, "{case}");
        assert!(!text.contains("= CLOSED_SHELL("), "{case}");
        assert!(!text.contains("= DEGENERATE_TOROIDAL_SURFACE("), "{case}");
    }
}

/// A loop of `face` over one edge from a vertex at `at` to the same vertex.
fn one_edge_loop(
    ir: &mut CadIr,
    face: usize,
    at: Point3,
    curve: Option<SolvedCurveGeometry>,
    pcurve: Option<[Point2; 2]>,
) {
    let index = ir.geometry.loops.len();
    let point = id(PointId::mint, "point", index);
    let vertex = id(VertexId::mint, "vertex", index);
    let edge = id(EdgeId::mint, "edge", index);
    let coedge = id(CoedgeId::mint, "coedge", index);
    let lp = id(LoopId::mint, "loop", index);
    let g = &mut ir.geometry;
    g.points.push(Point::new(
        point.clone(),
        FinitePoint3::new(at).expect("point"),
        None,
    ));
    g.vertices.push(Vertex {
        id: vertex.clone(),
        point,
        tolerance: None,
    });
    let curve = curve.map(|geometry| {
        let curve = id(CurveId::mint, "curve", index);
        g.curves.push(Curve {
            id: curve.clone(),
            parameter_range: None,
            source_object: None,
            geometry: CurveGeometry::Solved(geometry),
        });
        curve
    });
    g.edges.push(Edge {
        id: edge.clone(),
        carrier: EdgeCarrier::unbounded(curve),
        ends: Some(EdgeEnds::new(vertex.clone(), vertex)),
        tolerance: None,
    });
    let pcurves = pcurve.map(|points| {
        let pcurve = id(PcurveId::mint, "pcurve", index);
        g.pcurves.push(Pcurve {
            id: pcurve.clone(),
            geometry: PcurveGeometry::Nurbs {
                nurbs: PcurveNurbs::new(
                    1,
                    vec![0.0, 0.0, 1.0, 1.0],
                    PcurveNurbsPoles::Polynomial {
                        points: points.to_vec(),
                    },
                    false,
                )
                .expect("pcurve"),
            },
            metadata: PcurveMetadata::default(),
        });
        PcurveUse {
            pcurve,
            isoparametric: None,
            parameter_range: Some(DirectedParameterRange::new([0.0, 1.0]).expect("range")),
        }
    });
    g.coedges.push(Coedge {
        id: coedge.clone(),
        owner_loop: lp.clone(),
        edge,
        radial_next: coedge.clone(),
        sense: Sense::Forward,
        use_curve: None,
        pcurves: pcurves.into_iter().collect(),
    });
    g.loops.push(Loop {
        id: lp.clone(),
        face: g.faces[face].id.clone(),
        boundary: LoopBoundary::Ring(LoopRing::single(coedge)),
    });
    let mut loops: Vec<_> = g.faces[face].loops.stated().cloned().collect();
    loops.push(lp);
    g.faces[face].loops = FaceLoops::unspecified(loops);
}

fn point_curve(at: Point3) -> SolvedCurveGeometry {
    SolvedCurveGeometry::Degenerate(DegenerateCurve::try_new(at).expect("point curve"))
}

/// The two poles of `face` at `-height` and `height`, each as one edge.
/// `with` states whether the edges have a curve and a pcurve.
fn pole_edges(ir: &mut CadIr, face: usize, height: f64, with: (bool, bool)) {
    for side in [-1.0, 1.0] {
        let at = Point3::new(0.0, 0.0, side * height);
        let v = side * PI / 2.0;
        one_edge_loop(
            ir,
            face,
            at,
            with.0.then(|| point_curve(at)),
            with.1
                .then_some([Point2::new(0.0, v), Point2::new(2.0 * PI, v)]),
        );
    }
}

#[test]
fn a_sphere_over_the_edges_of_its_poles_round_trips_as_a_solid() {
    for with in [(true, false), (true, true), (false, true)] {
        let mut ir = CadIr::empty();
        solid(&mut ir, vec![(sphere(2.0), Sense::Forward)]);
        pole_edges(&mut ir, 0, 2.0, with);
        round_trip(&ir, &[4.0 * PI * 8.0 / 3.0]);
    }
}

#[test]
fn a_void_over_the_edges_of_its_poles_round_trips_in_its_solid() {
    for with in [(true, false), (true, true), (false, true)] {
        let mut ir = CadIr::empty();
        solid(
            &mut ir,
            vec![
                (sphere(5.0), Sense::Forward),
                (sphere(4.0), Sense::Reversed),
            ],
        );
        pole_edges(&mut ir, 1, 4.0, with);
        round_trip(&ir, &[4.0 * PI * (125.0 - 64.0) / 3.0]);
    }
}

#[test]
fn a_torus_over_an_edge_at_one_point_round_trips_as_a_solid() {
    let mut ir = CadIr::empty();
    solid(&mut ir, vec![(torus(1.0), Sense::Forward)]);
    let at = Point3::new(5.0, 0.0, 0.0);
    one_edge_loop(&mut ir, 0, at, Some(point_curve(at)), None);
    round_trip(&ir, &[8.0 * PI * PI]);
}

#[test]
fn a_spindle_sheet_over_the_edges_of_its_poles_round_trips_as_a_solid() {
    let (major, minor): (f64, f64) = (2.0, 5.0);
    let height = (minor * minor - major * major).sqrt();
    let angle = (-major / minor).acos();
    let volume =
        2.0 * PI * (minor * minor * height - height.powi(3) / 3.0 + major * minor * minor * angle);
    let mut ir = CadIr::empty();
    let surface = TorusSurface::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        major,
        minor,
    )
    .expect("spindle carrier");
    solid(
        &mut ir,
        vec![(SolvedSurfaceGeometry::Torus(surface), Sense::Forward)],
    );
    pole_edges(&mut ir, 0, height, (true, false));
    round_trip(&ir, &[volume]);
}

#[test]
fn a_sphere_with_an_unmatched_edge_stays_open() {
    let circle = SolvedCurveGeometry::Circle(
        CircleCurve::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            2.0,
        )
        .expect("equator"),
    );
    for pole in [false, true] {
        let mut ir = CadIr::empty();
        solid(&mut ir, vec![(sphere(2.0), Sense::Forward)]);
        let equator = Point3::new(2.0, 0.0, 0.0);
        one_edge_loop(&mut ir, 0, equator, Some(circle.clone()), None);
        if pole {
            let at = Point3::new(0.0, 0.0, 2.0);
            one_edge_loop(&mut ir, 0, at, Some(point_curve(at)), None);
        }
        let mut bytes = Vec::new();
        let report = write_step(
            &ir,
            &mut bytes,
            StepSchema::Ap214,
            &StepWriteOptions::default(),
        )
        .expect("write the open face");
        assert!(report
            .losses
            .iter()
            .any(|loss| loss.code == crate::loss::StepLossCode::RegionSolidReducedToSheet.kind()));
        let text = String::from_utf8(bytes).expect("text");
        assert_eq!(text.matches("= ADVANCED_FACE(").count(), 1);
        assert!(!text.contains("= CLOSED_SHELL("));
    }
}
