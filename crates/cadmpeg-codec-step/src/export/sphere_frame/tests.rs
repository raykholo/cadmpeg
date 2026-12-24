// SPDX-License-Identifier: Apache-2.0
//! The placement of a sphere record under a bounded face.

use cadmpeg_ir::geometry::analytic::{CircleCurve, EllipseCurve, SphereSurface};
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_payloads::AxisRevolutionSurfaceConstruction;
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, ProceduralSurface, RecordBounds, SolvedCurveGeometry,
    SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{
    BodyId, CoedgeId, CurveId, EdgeId, FaceId, LoopId, PointId, ProceduralSurfaceId, RegionId,
    ShellId, SurfaceId, VertexId,
};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::{
    Body, BodyKind, Coedge, Edge, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary,
    LoopRing, Point, Region, Sense, Shell, Vertex,
};
use cadmpeg_ir::units::FinitePoint3;
use cadmpeg_ir::CadIr;

use crate::export::write_step;
use crate::loss::StepLossCode;
use crate::{StepSchema, StepWriteOptions};

fn id<T>(mint: fn(String) -> Result<T, cadmpeg_ir::ids::IdentityError>, kind: &str) -> T {
    mint(format!("test:model:{kind}#cap")).expect("identity grammar")
}

/// A sheet of one face on the sphere of radius 5 about the origin with its
/// frame axis along y, bounded by the circle of latitude z = 4.
fn cap_sheet(sphere_axis: Vector3, sphere_reference: Vector3) -> CadIr {
    let mut ir = CadIr::empty();
    let start = FinitePoint3::new(Point3::new(3.0, 0.0, 4.0)).expect("finite position");
    ir.geometry
        .points
        .push(Point::new(id(PointId::mint, "point"), start, None));
    ir.geometry.vertices.push(Vertex {
        id: id(VertexId::mint, "vertex"),
        point: id(PointId::mint, "point"),
        tolerance: None,
    });
    ir.geometry.curves.push(Curve {
        parameter_range: None,
        id: id(CurveId::mint, "curve"),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(
                Point3::new(0.0, 0.0, 4.0),
                Vector3::new(0.0, 0.0, 1.0),
                Vector3::new(1.0, 0.0, 0.0),
                3.0,
            )
            .expect("circle"),
        )),
        source_object: None,
    });
    ir.geometry.edges.push(Edge {
        id: id(EdgeId::mint, "edge"),
        carrier: EdgeCarrier::new(
            Some(id(CurveId::mint, "curve")),
            Some([0.0, std::f64::consts::TAU]),
        )
        .expect("closed circle"),
        ends: Some(EdgeEnds::new(
            id(VertexId::mint, "vertex"),
            id(VertexId::mint, "vertex"),
        )),
        tolerance: None,
    });
    ir.geometry.coedges.push(Coedge {
        id: id(CoedgeId::mint, "coedge"),
        owner_loop: id(LoopId::mint, "loop"),
        edge: id(EdgeId::mint, "edge"),
        radial_next: id(CoedgeId::mint, "coedge"),
        sense: Sense::Forward,
        pcurves: Vec::new(),
        use_curve: None,
    });
    ir.geometry.surfaces.push(Surface {
        id: id(SurfaceId::mint, "surface"),
        geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Sphere(
            SphereSurface::try_new(
                Point3::new(0.0, 0.0, 0.0),
                sphere_axis,
                sphere_reference,
                5.0,
            )
            .expect("sphere"),
        )),
        source_object: None,
    });
    ir.geometry.loops.push(Loop {
        id: id(LoopId::mint, "loop"),
        face: id(FaceId::mint, "face"),
        boundary: LoopBoundary::Ring(
            LoopRing::new(vec![id(CoedgeId::mint, "coedge")], Vec::new()).expect("ring"),
        ),
    });
    ir.geometry.faces.push(Face {
        id: id(FaceId::mint, "face"),
        shell: id(ShellId::mint, "shell"),
        surface: id(SurfaceId::mint, "surface"),
        sense: Sense::Forward,
        loops: FaceLoops::unspecified(vec![id(LoopId::mint, "loop")]),
        name: None,
        color: None,
        tolerance: None,
    });
    ir.geometry.shells.push(Shell::new(
        id(ShellId::mint, "shell"),
        id(RegionId::mint, "region"),
    ));
    ir.geometry.regions.push(Region::new(
        id(RegionId::mint, "region"),
        id(BodyId::mint, "body"),
        vec![id(ShellId::mint, "shell")],
    ));
    ir.geometry.bodies.push(Body {
        id: id(BodyId::mint, "body"),
        kind: BodyKind::Sheet,
        transform: None,
        name: None,
        color: None,
        visible: None,
        unstated: None,
    });
    ir.finalize();
    ir
}

fn written(ir: &CadIr) -> String {
    let mut output = Vec::new();
    write_step(
        ir,
        &mut output,
        StepSchema::Ap214,
        &StepWriteOptions::default(),
    )
    .expect("report mode writes the document");
    String::from_utf8(output).expect("utf8")
}

/// The axis direction of the written sphere's placement.
fn sphere_axis(ir: &CadIr) -> [f64; 3] {
    let text = written(ir);
    let record = |name: &str| {
        let prefix = format!("{name} = ");
        text.lines()
            .find_map(|line| line.strip_prefix(&prefix))
            .expect("record")
    };
    let references = |body: &str| {
        body.split(['(', ',', ')', ';'])
            .filter(|field| field.starts_with('#'))
            .map(str::to_owned)
            .collect::<Vec<_>>()
    };
    let sphere = text
        .lines()
        .find(|line| line.contains("= SPHERICAL_SURFACE("))
        .expect("sphere record");
    let placement = references(sphere.split_once(" = ").expect("assignment").1);
    let direction = &references(record(&placement[0]))[1];
    let components = record(direction)
        .split(['(', ',', ')', ';'])
        .filter_map(|field| field.parse::<f64>().ok())
        .collect::<Vec<_>>();
    components.try_into().expect("three components")
}

#[test]
fn a_sphere_with_one_circle_loop_is_placed_on_the_circle_axis() {
    let ir = cap_sheet(Vector3::new(0.0, 1.0, 0.0), Vector3::new(1.0, 0.0, 0.0));
    assert_eq!(sphere_axis(&ir), [0.0, 0.0, 1.0]);
}

#[test]
fn a_sphere_already_on_the_circle_axis_keeps_its_frame() {
    let ir = cap_sheet(Vector3::new(0.0, 0.0, -1.0), Vector3::new(1.0, 0.0, 0.0));
    assert_eq!(sphere_axis(&ir), [0.0, 0.0, -1.0]);
}

/// The sheet of [`cap_sheet`] with one more loop on the circle of radius 3
/// that lies 4 along `opening`.
fn with_opening(mut ir: CadIr, opening: Vector3, reference: Vector3) -> CadIr {
    fn second<T>(mint: fn(String) -> Result<T, cadmpeg_ir::ids::IdentityError>, kind: &str) -> T {
        mint(format!("test:model:{kind}#second")).expect("identity grammar")
    }
    let center = Point3::new(4.0 * opening.x, 4.0 * opening.y, 4.0 * opening.z);
    let start = FinitePoint3::new(Point3::new(
        3.0f64.mul_add(reference.x, center.x),
        3.0f64.mul_add(reference.y, center.y),
        3.0f64.mul_add(reference.z, center.z),
    ))
    .expect("finite position");
    ir.geometry
        .points
        .push(Point::new(second(PointId::mint, "point"), start, None));
    ir.geometry.vertices.push(Vertex {
        id: second(VertexId::mint, "vertex"),
        point: second(PointId::mint, "point"),
        tolerance: None,
    });
    ir.geometry.curves.push(Curve {
        parameter_range: None,
        id: second(CurveId::mint, "curve"),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(center, opening, reference, 3.0).expect("circle"),
        )),
        source_object: None,
    });
    ir.geometry.edges.push(Edge {
        id: second(EdgeId::mint, "edge"),
        carrier: EdgeCarrier::new(
            Some(second(CurveId::mint, "curve")),
            Some([0.0, std::f64::consts::TAU]),
        )
        .expect("closed circle"),
        ends: Some(EdgeEnds::new(
            second(VertexId::mint, "vertex"),
            second(VertexId::mint, "vertex"),
        )),
        tolerance: None,
    });
    ir.geometry.coedges.push(Coedge {
        id: second(CoedgeId::mint, "coedge"),
        owner_loop: second(LoopId::mint, "loop"),
        edge: second(EdgeId::mint, "edge"),
        radial_next: second(CoedgeId::mint, "coedge"),
        sense: Sense::Reversed,
        pcurves: Vec::new(),
        use_curve: None,
    });
    ir.geometry.loops.push(Loop {
        id: second(LoopId::mint, "loop"),
        face: id(FaceId::mint, "face"),
        boundary: LoopBoundary::Ring(
            LoopRing::new(vec![second(CoedgeId::mint, "coedge")], Vec::new()).expect("ring"),
        ),
    });
    for coedge in &mut ir.geometry.coedges {
        coedge.sense = Sense::Reversed;
    }
    ir.geometry.faces[0].loops =
        FaceLoops::unspecified(vec![id(LoopId::mint, "loop"), second(LoopId::mint, "loop")]);
    ir.finalize();
    ir
}

const X: Vector3 = Vector3 {
    x: 1.0,
    y: 0.0,
    z: 0.0,
};
const Y: Vector3 = Vector3 {
    x: 0.0,
    y: 1.0,
    z: 0.0,
};
const Z: Vector3 = Vector3 {
    x: 0.0,
    y: 0.0,
    z: 1.0,
};

/// Whether `axis` is `direction` or its opposite.
fn along(axis: [f64; 3], direction: Vector3) -> bool {
    let axis = Vector3::new(axis[0], axis[1], axis[2]);
    axis.cross(direction).norm() < 1.0e-12
}

/// The two-opening sheet on the circle about `normal`, revolved about its
/// diameter along y between `limits`.
fn spun_sheet(normal: Vector3, limits: Option<[f64; 2]>) -> CadIr {
    let mut ir = with_opening(cap_sheet(Y, X), X, Y);
    let profile = CurveId::mint("test:model:curve#profile").expect("identity grammar");
    ir.geometry.curves.push(Curve {
        parameter_range: None,
        id: profile.clone(),
        geometry: CurveGeometry::Solved(SolvedCurveGeometry::Circle(
            CircleCurve::try_new(Point3::new(0.0, 0.0, 0.0), normal, Y, 5.0).expect("circle"),
        )),
        source_object: None,
    });
    ir.geometry.surfaces[0].geometry =
        SurfaceGeometry::Solved(SolvedSurfaceGeometry::Unknown { record: None });
    let revolution =
        AxisRevolutionSurfaceConstruction::try_new(profile, Point3::new(0.0, 2.0, 0.0), Y)
            .expect("an admitted axis");
    ir.geometry
        .add_procedural_surface(
            &id(SurfaceId::mint, "surface"),
            ProceduralSurface::new(
                ProceduralSurfaceId::mint("test:model:procedural-surface#spun")
                    .expect("identity grammar"),
                ProceduralSurfaceDefinition::AxisRevolution(revolution),
                limits.map(|[start, end]| {
                    RecordBounds::try_new([None, Some(start), None, Some(end)])
                        .expect("finite bounds")
                }),
            ),
        )
        .expect("an admitted construction");
    ir.finalize();
    ir
}

/// The sense flag of the one written face.
fn face_sense(text: &str) -> &str {
    let face = text
        .lines()
        .find(|line| line.contains("= ADVANCED_FACE("))
        .expect("face record");
    face.trim_end_matches(");")
        .rsplit(',')
        .next()
        .expect("flag")
}

#[test]
fn a_circle_revolved_about_its_diameter_is_written_as_its_sphere() {
    use std::f64::consts::{PI, TAU};
    // The profile runs from the +y pole over +x about -z, and over -x about
    // z. Either half meets the turn about y at a normal to the centre, and
    // the other half of the circle at an outward one.
    for (normal, limits, sense) in [
        (Z, [0.0, PI], ".F."),
        (Vector3::new(0.0, 0.0, -1.0), [0.0, PI], ".F."),
        (Z, [PI, TAU], ".T."),
    ] {
        let ir = spun_sheet(normal, Some(limits));
        let text = written(&ir);
        assert!(!text.contains("SURFACE_OF_REVOLUTION"));
        let axis = sphere_axis(&ir);
        assert!(along(axis, Z) || along(axis, X), "{axis:?}");
        assert_eq!(face_sense(&text), sense, "{normal:?} {limits:?}");
    }
}

fn loss_codes(ir: &CadIr) -> Vec<cadmpeg_ir::report::loss::LossKind> {
    let mut output = Vec::new();
    write_step(
        ir,
        &mut output,
        StepSchema::Ap214,
        &StepWriteOptions::default(),
    )
    .expect("report mode writes the document")
    .losses
    .into_iter()
    .map(|loss| loss.code)
    .collect()
}

#[test]
fn a_revolved_circle_without_pole_bounds_stays_a_revolution() {
    for (limits, lost) in [(None, false), (Some([0.0, 2.0]), true)] {
        let ir = spun_sheet(Z, limits);
        let text = written(&ir);
        assert!(text.contains("SURFACE_OF_REVOLUTION"));
        assert!(!text.contains("SPHERICAL_SURFACE"));
        assert_eq!(
            loss_codes(&ir).contains(&StepLossCode::RevolutionProfileBoundsOmitted.kind()),
            lost
        );
    }
}

/// `ir` with `geometry` as the profile of its revolution.
fn with_profile(mut ir: CadIr, geometry: SolvedCurveGeometry) -> CadIr {
    let profile = ir
        .geometry
        .curves
        .iter_mut()
        .find(|curve| curve.id.as_str().ends_with("#profile"))
        .expect("profile");
    profile.geometry = CurveGeometry::Solved(geometry);
    ir
}

#[test]
fn a_bounded_profile_that_makes_no_sphere_reports_its_bounds() {
    let half = Some([0.0, std::f64::consts::PI]);
    let ellipse = SolvedCurveGeometry::Ellipse(
        EllipseCurve::try_new(Point3::new(0.0, 0.0, 0.0), Z, Y, 5.0, 4.0).expect("ellipse"),
    );
    let beside = SolvedCurveGeometry::Circle(
        CircleCurve::try_new(Point3::new(3.0, 0.0, 0.0), Z, Y, 5.0).expect("circle"),
    );
    for profile in [ellipse, beside] {
        let ir = with_profile(spun_sheet(Z, half), profile);
        assert!(written(&ir).contains("SURFACE_OF_REVOLUTION"));
        assert!(loss_codes(&ir).contains(&StepLossCode::RevolutionProfileBoundsOmitted.kind()));
    }
}

#[test]
fn a_revolved_sphere_whose_openings_state_no_axis_reports_it() {
    let ir = spun_sheet(Z, Some([0.0, std::f64::consts::PI]));
    assert!(!loss_codes(&ir).contains(&StepLossCode::RevolvedSphereSideUnstated.kind()));
    // The second opening passes through the pole of the first one's axis.
    let across = Vector3::new(0.6, 0.0, 0.8);
    let mut ir = with_opening(cap_sheet(Y, X), across, Y);
    let spun = spun_sheet(Z, Some([0.0, std::f64::consts::PI]));
    let profile = spun
        .geometry
        .curves
        .iter()
        .find(|curve| curve.id.as_str().ends_with("#profile"))
        .expect("profile")
        .clone();
    ir.geometry.curves.push(profile);
    ir.geometry.surfaces[0].geometry =
        SurfaceGeometry::Solved(SolvedSurfaceGeometry::Unknown { record: None });
    ir.geometry
        .add_procedural_surface(
            &id(SurfaceId::mint, "surface"),
            spun.geometry.procedural_surfaces[0].clone(),
        )
        .expect("an admitted construction");
    ir.finalize();
    assert!(written(&ir).contains("SPHERICAL_SURFACE"));
    assert!(loss_codes(&ir).contains(&StepLossCode::RevolvedSphereSideUnstated.kind()));
}
