use super::{departure, model_supports, refine, MAX_TRACE_POINTS};
use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::document::procedural::ProceduralAdmission;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::analytic::{CircleCurve, CylinderSurface, LineCurve, PlaneSurface};
use cadmpeg_ir::geometry::blends::{BlendCrossSection, BlendRadiusLaw, BlendSupport};
use cadmpeg_ir::geometry::legacy_cache::CacheContract;
use cadmpeg_ir::geometry::nurbs::NurbsCurve;
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_payloads::{
    BlendSurfacePayload, LinearSweepSurfaceConstruction, OffsetSurfaceConstruction,
};
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, ProceduralSurface, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface,
    SurfaceGeometry,
};
use cadmpeg_ir::ids::{CurveId, ProceduralSurfaceId, SurfaceId};
use cadmpeg_ir::math::{Point3, Vector3};

const EPS_ON_SURFACE_MM: f64 = 1.0e-7;
const TARGET_MM: f64 = 5.0e-6;
const REACH_MM: f64 = 1.0;
const RADIUS_MM: f64 = 10.0;

fn plane(height: f64) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Plane(
        PlaneSurface::try_new(
            Point3::new(0.0, 0.0, height),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .expect("plane"),
    )
}

fn cylinder() -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Cylinder(
        CylinderSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            RADIUS_MM,
        )
        .expect("cylinder"),
    )
}

/// A chart polygon of three quarters of the circle section. Interior
/// points lie `offset` outside the cylinder and above the plane, end
/// points `end_offset`.
fn chart(count: u32, offset: f64, end_offset: f64) -> NurbsCurve {
    let mut points = Vec::new();
    for step in 0..=count {
        let angle = 0.75 * std::f64::consts::TAU * f64::from(step) / f64::from(count);
        let off = if step == 0 || step == count {
            end_offset
        } else {
            offset
        };
        let radius = RADIUS_MM + off;
        points.push(Point3::new(radius * angle.cos(), radius * angle.sin(), off));
    }
    let mut knots = vec![0.0];
    knots.extend((0..=count).map(f64::from));
    knots.push(f64::from(count));
    NurbsCurve::from_lanes(1, knots, points, None, false).expect("chart")
}

fn context(arena: &DecodeArena) -> DecodeContext<'_> {
    let policy = DecodePolicy::default();
    DecodeContext::from_root_bytes(&[0; 4], arena, &policy)
        .expect("context")
        .0
}

#[test]
fn coarse_chart_is_refined_onto_both_supports() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let coarse = chart(8, 1.0e-3, 0.0);
    let traced = refine(
        &ctx,
        [&plane, &cylinder],
        &coarse,
        None,
        TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    assert!(traced.curve.control_points().len() > 100);
    assert!(traced.departure <= TARGET_MM);
    for point in traced.curve.control_points() {
        let point = point.get();
        assert!(point.z.abs() < EPS_ON_SURFACE_MM);
        assert!((point.x.hypot(point.y) - RADIUS_MM).abs() < EPS_ON_SURFACE_MM);
    }
    let measured = departure(&ctx, [&plane, &cylinder], &traced.curve)
        .expect("evaluation")
        .expect("departure");
    assert!(measured <= TARGET_MM);
    let before = departure(&ctx, [&plane, &cylinder], &coarse)
        .expect("evaluation")
        .expect("departure");
    assert!(before > 100.0 * TARGET_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn end_points_keep_their_positions_and_state_their_distance() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let coarse = chart(8, 1.0e-3, 2.0e-3);
    let traced = refine(
        &ctx,
        [&plane, &cylinder],
        &coarse,
        None,
        TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    let before = coarse.control_points();
    let after = traced.curve.control_points();
    assert_eq!(after.first(), before.first());
    assert_eq!(after.last(), before.last());
    let interior = &after[1..after.len() - 1];
    assert!(interior.len() > 100);
    assert!(interior
        .iter()
        .all(|point| point.get().z.abs() < EPS_ON_SURFACE_MM));
    // An end point 2e-3 above the plane and outside the cylinder.
    assert!(traced.departure >= 2.0e-3);
    assert!(traced.departure <= 3.0e-3);
    ctx.finish_session().expect("session");
}

#[test]
fn chart_stopping_short_of_its_vertices_continues_to_them() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let coarse = chart(8, 0.0, 0.0);
    let arc = 0.75 * std::f64::consts::TAU;
    let at = |angle: f64| Point3::new(RADIUS_MM * angle.cos(), RADIUS_MM * angle.sin(), 0.0);
    let (first, second) = (at(-0.01), at(arc + 0.01));
    // The vertices arrive in the order opposite to the chart.
    let traced = refine(
        &ctx,
        [&plane, &cylinder],
        &coarse,
        Some([second, first]),
        TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    let points = traced.curve.control_points();
    assert_eq!(points.first().map(|point| point.get()), Some(first));
    assert_eq!(points.last().map(|point| point.get()), Some(second));
    assert!(traced.range[0] < 0.0);
    assert!(traced.range[1] > 8.0);
    assert!(traced.departure <= TARGET_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn vertex_inside_the_chart_becomes_a_point_of_the_curve() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let coarse = chart(8, 0.0, 0.0);
    let angle = 0.75 * std::f64::consts::TAU * 2.4 / 8.0;
    let vertex = Point3::new(RADIUS_MM * angle.cos(), RADIUS_MM * angle.sin(), 0.0);
    let traced = refine(
        &ctx,
        [&plane, &cylinder],
        &coarse,
        Some([vertex, vertex]),
        TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    assert!(traced
        .curve
        .control_points()
        .iter()
        .any(|point| point.get().distance(vertex) < EPS_ON_SURFACE_MM));
    assert!((traced.range[0]).abs() < EPS_ON_SURFACE_MM);
    assert!((traced.range[1] - 8.0).abs() < EPS_ON_SURFACE_MM);
    assert!(traced.departure <= TARGET_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn chart_beyond_reach_of_a_support_is_not_refined() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let far = chart(8, 2.0, 2.0);
    assert!(
        refine(&ctx, [&plane, &cylinder], &far, None, TARGET_MM, 0.5)
            .expect("evaluation")
            .is_none()
    );
    ctx.finish_session().expect("session");
}

#[test]
fn parallel_supports_do_not_trace() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (lower, upper) = (plane(0.0), plane(1.0));
    let coarse = chart(8, 0.0, 0.0);
    assert!(
        refine(&ctx, [&lower, &upper], &coarse, None, TARGET_MM, REACH_MM)
            .expect("evaluation")
            .is_none()
    );
    ctx.finish_session().expect("session");
}

/// Two planes through the origin whose normals differ by `angle` radians, and
/// a straight chart of three segments `offset` from their intersection line.
fn tilted_planes(angle: f64) -> [SolvedSurfaceGeometry; 2] {
    let tilted = SolvedSurfaceGeometry::Plane(
        PlaneSurface::try_new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(-angle.sin(), 0.0, angle.cos()),
            Vector3::new(angle.cos(), 0.0, angle.sin()),
        )
        .expect("plane"),
    );
    [plane(0.0), tilted]
}

fn line_chart(offset: f64) -> NurbsCurve {
    let points = (0..=3).map(|step| Point3::new(offset, f64::from(step), 0.0));
    let knots = vec![0.0, 0.0, 1.0, 2.0, 3.0, 3.0];
    NurbsCurve::from_lanes(1, knots, points.collect(), None, false).expect("chart")
}

#[test]
fn point_that_does_not_converge_within_the_iteration_limit_is_not_refined() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let chart = line_chart(0.5);
    // Alternating projection between nearly parallel planes closes the
    // distance to their line too slowly for the limit.
    let [lower, slow] = tilted_planes(0.01);
    assert!(refine(&ctx, [&lower, &slow], &chart, None, TARGET_MM, 10.0)
        .expect("evaluation")
        .is_none());
    let [lower, quick] = tilted_planes(1.0);
    let traced = refine(&ctx, [&lower, &quick], &chart, None, TARGET_MM, 10.0)
        .expect("evaluation")
        .expect("refined");
    // The interior points reach both planes; the end points keep their
    // stated positions.
    let points = traced.curve.control_points();
    assert!(points.len() >= 4);
    assert!(points[1..points.len() - 1]
        .iter()
        .all(|point| point.get().x.abs() < EPS_ON_SURFACE_MM
            && point.get().z.abs() < EPS_ON_SURFACE_MM));
    ctx.finish_session().expect("session");
}

#[test]
fn chart_already_at_the_point_limit_is_not_subdivided() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    // The chord midpoints of this many segments lie about 1.7e-8 mm off the
    // supports, which the tight target rejects.
    let count = u32::try_from(MAX_TRACE_POINTS + 1_000).expect("count");
    let dense = chart(count, 0.0, 0.0);
    let target = 1.0e-9;
    let traced = refine(&ctx, [&plane, &cylinder], &dense, None, target, REACH_MM)
        .expect("evaluation")
        .expect("refined");
    assert_eq!(
        traced.curve.control_points().len(),
        dense.control_points().len()
    );
    assert!(traced.departure > target);
    ctx.finish_session().expect("session");
}

#[test]
fn refinement_stops_at_the_point_limit_and_states_the_departure() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let (plane, cylinder) = (plane(0.0), cylinder());
    let coarse = chart(8, 0.0, 0.0);
    // The target needs millions of points.
    let target = 1.0e-12;
    let traced = refine(&ctx, [&plane, &cylinder], &coarse, None, target, REACH_MM)
        .expect("evaluation")
        .expect("refined");
    let points = traced.curve.control_points().len();
    assert!(points <= MAX_TRACE_POINTS);
    assert!(points > MAX_TRACE_POINTS / 2);
    assert!(traced.departure > target);
    ctx.finish_session().expect("session");
}

#[test]
fn short_cubic_section_yields_to_chart_continuation() {
    use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let supports = tilted_planes(std::f64::consts::FRAC_PI_2);
    let section = NurbsCurve::from_lanes(
        3,
        vec![0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 1.0],
        (0..4)
            .map(|i| Point3::new(0.0, f64::from(i) / 3.0, 0.0))
            .collect(),
        None,
        false,
    )
    .expect("section");
    let ends = [Point3::new(0.0, -1.0, 0.0), Point3::new(0.0, 4.0, 0.0)];
    let candidate = CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(section));
    assert!(crate::intersection::reaches_vertices(
        &ctx,
        &candidate,
        Some([Point3::new(0.0, 0.25, 0.0), Point3::new(0.0, 0.75, 0.0)]),
        TARGET_MM,
    )
    .expect("contained vertices"));
    assert!(
        !crate::intersection::reaches_vertices(&ctx, &candidate, Some(ends), TARGET_MM)
            .expect("admission")
    );
    let coarse = line_chart(0.0);
    let traced = refine(
        &ctx,
        [&supports[0], &supports[1]],
        &coarse,
        Some(ends),
        TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("continuation");
    assert!(traced.departure <= TARGET_MM);
    let continued = CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(traced.curve));
    assert!(
        crate::intersection::reaches_vertices(&ctx, &continued, Some(ends), TARGET_MM)
            .expect("admission")
    );
    ctx.finish_session().expect("session");
}

/// Radius of the circle that the offset wall sweeps.
const SECTION_RADIUS_MM: f64 = 10.0;
/// Offset of the swept circle wall, which makes its radius 12.
const WALL_OFFSET_MM: f64 = 2.0;
const SWEPT_TARGET_MM: f64 = 1.0e-4;

fn surface_id(number: u64) -> SurfaceId {
    SurfaceId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "brep", "surface"),
        number,
    )
}

fn push_surface(ir: &mut CadIr, number: u64, definition: ProceduralSurfaceDefinition) -> SurfaceId {
    let owner = surface_id(number);
    let construction = ProceduralSurfaceId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "brep", "surface-construction"),
        number,
    );
    ir.geometry.surfaces.push(Surface {
        id: owner.clone(),
        geometry: SurfaceGeometry::Procedural {
            construction: construction.clone(),
            cache: None,
        },
        source_object: None,
    });
    ProceduralAdmission::new(&ir.geometry)
        .add_surface(
            &mut ir.geometry,
            &owner,
            ProceduralSurface::new(construction, definition, None),
        )
        .expect("evaluation")
        .expect("admitted");
    owner
}

fn push_sweep(
    ir: &mut CadIr,
    number: u64,
    directrix: SolvedCurveGeometry,
    direction: Vector3,
) -> SurfaceId {
    let curve = CurveId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "brep", "curve"),
        number,
    );
    ir.geometry.curves.push(Curve {
        id: curve.clone(),
        geometry: CurveGeometry::Solved(directrix),
        parameter_range: None,
        source_object: None,
    });
    let definition =
        LinearSweepSurfaceConstruction::try_new(curve, direction).expect("linear sweep");
    push_surface(
        ir,
        number,
        ProceduralSurfaceDefinition::LinearSweep(definition),
    )
}

fn line(origin: Point3, direction: Vector3) -> SolvedCurveGeometry {
    SolvedCurveGeometry::Line(LineCurve::try_new(origin, direction).expect("line"))
}

/// The circle of radius 10 about the z axis swept along z and offset outward by
/// 2: the cylinder of radius 12.
fn offset_swept_wall(ir: &mut CadIr) -> SurfaceId {
    let circle = CircleCurve::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        SECTION_RADIUS_MM,
    )
    .expect("circle");
    let sweep = push_sweep(
        ir,
        1,
        SolvedCurveGeometry::Circle(circle),
        Vector3::new(0.0, 0.0, 1.0),
    );
    let offset = OffsetSurfaceConstruction::neutral(
        sweep,
        cadmpeg_ir::scalar::FiniteReal::new(WALL_OFFSET_MM).expect("offset"),
    );
    push_surface(ir, 2, ProceduralSurfaceDefinition::Offset(offset))
}

/// Eight chords of three quarters of the curve in which the cylinder of radius
/// 12 meets the plane `z = x`.
fn swept_chart() -> NurbsCurve {
    let radius = SECTION_RADIUS_MM + WALL_OFFSET_MM;
    let points: Vec<Point3> = (0..=8_u32)
        .map(|step| {
            let angle = 0.75 * std::f64::consts::TAU * f64::from(step) / 8.0;
            let x = radius * angle.cos();
            Point3::new(x, radius * angle.sin(), x)
        })
        .collect();
    let mut knots = vec![0.0];
    knots.extend((0..=8_u32).map(f64::from));
    knots.push(8.0);
    NurbsCurve::from_lanes(1, knots, points, None, false).expect("chart")
}

#[test]
fn chart_between_swept_walls_is_refined_onto_both() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let cylinder = offset_swept_wall(&mut ir);
    // The line along (1, 0, 1) swept along y: the plane z = x.
    let slope = std::f64::consts::FRAC_1_SQRT_2;
    let plane = push_sweep(
        &mut ir,
        3,
        line(Point3::new(0.0, 0.0, 0.0), Vector3::new(slope, 0.0, slope)),
        Vector3::new(0.0, 1.0, 0.0),
    );
    let supports = model_supports(&ctx, &ir, &[cylinder, plane])
        .expect("evaluation")
        .expect("supports");
    let traced = refine(&ctx, supports, &swept_chart(), None, SWEPT_TARGET_MM, 2.0)
        .expect("evaluation")
        .expect("refined");
    let points = traced.curve.control_points();
    assert!(points.len() > 100);
    for point in points {
        let point = point.get();
        let radial = point.x.hypot(point.y);
        assert!((radial - (SECTION_RADIUS_MM + WALL_OFFSET_MM)).abs() < EPS_ON_SURFACE_MM);
        assert!((point.z - point.x).abs() < EPS_ON_SURFACE_MM);
    }
    assert!(traced.departure <= SWEPT_TARGET_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn swept_walls_that_do_not_meet_keep_the_chart() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let cylinder = offset_swept_wall(&mut ir);
    // The line along y at x = 30 swept along z: the plane x = 30.
    let plane = push_sweep(
        &mut ir,
        3,
        line(Point3::new(30.0, 0.0, 0.0), Vector3::new(0.0, 1.0, 0.0)),
        Vector3::new(0.0, 0.0, 1.0),
    );
    let supports = model_supports(&ctx, &ir, &[cylinder, plane])
        .expect("evaluation")
        .expect("supports");
    assert!(
        refine(&ctx, supports, &swept_chart(), None, SWEPT_TARGET_MM, 2.0)
            .expect("evaluation")
            .is_none()
    );
    ctx.finish_session().expect("session");
}

/// Radius of the rolling ball of the blend charts.
const BALL_RADIUS_MM: f64 = 5.0;
/// Radius of the upright cylinder that a ball rolls around.
const POST_RADIUS_MM: f64 = 10.0;

fn push_solved(ir: &mut CadIr, number: u64, geometry: SolvedSurfaceGeometry) -> SurfaceId {
    let id = surface_id(number);
    ir.geometry.surfaces.push(Surface {
        id: id.clone(),
        geometry: SurfaceGeometry::Solved(geometry),
        source_object: None,
    });
    id
}

fn upright_plane(origin: Point3, normal: Vector3) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Plane(
        PlaneSurface::try_new(origin, normal, Vector3::new(0.0, 0.0, 1.0)).expect("plane"),
    )
}

fn push_blend(
    ir: &mut CadIr,
    number: u64,
    supports: [&SurfaceId; 2],
    spine: SolvedCurveGeometry,
) -> SurfaceId {
    let curve = CurveId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "brep", "curve"),
        number,
    );
    ir.geometry.curves.push(Curve {
        id: curve.clone(),
        geometry: CurveGeometry::Solved(spine),
        parameter_range: None,
        source_object: None,
    });
    let payload = BlendSurfacePayload::try_new(
        supports.map(|support| {
            Some(BlendSupport {
                surface: support.clone(),
                reversed: false,
            })
        }),
        Some(curve),
        BlendRadiusLaw::Constant {
            signed_radius: cadmpeg_ir::scalar::Length::new(BALL_RADIUS_MM).expect("radius"),
        },
        BlendCrossSection::Circular,
        CacheContract::from_form(None),
    )
    .expect("blend");
    push_surface(ir, number, ProceduralSurfaceDefinition::Blend(payload))
}

/// The floor `z = 0`, the wall `x = 0` with the normal `(wall_normal, 0, 0)`,
/// and the ball of radius 5 between them: a quarter of the cylinder of radius 5
/// about the line `x = 5, z = 5`.
fn corner_blend(ir: &mut CadIr, wall_normal: f64) -> SurfaceId {
    let floor = push_solved(ir, 1, plane(0.0));
    let wall = push_solved(
        ir,
        2,
        upright_plane(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(wall_normal, 0.0, 0.0),
        ),
    );
    let spine = line(
        Point3::new(BALL_RADIUS_MM, 0.0, BALL_RADIUS_MM),
        Vector3::new(0.0, 1.0, 0.0),
    );
    push_blend(ir, 3, [&floor, &wall], spine)
}

/// The degree-one chart through `points` with the parameters 0, 1, 2 and so on.
fn chart_through(points: Vec<Point3>) -> NurbsCurve {
    let last = f64::from(u32::try_from(points.len() - 1).expect("count"));
    let mut knots = vec![0.0];
    knots.extend((0..points.len()).map(|index| f64::from(u32::try_from(index).expect("index"))));
    knots.push(last);
    NurbsCurve::from_lanes(1, knots, points, None, false).expect("chart")
}

/// Four chords of the curve in which the corner blend meets the plane
/// `y = slope * x`, from its contact on the wall to its contact on the floor.
fn corner_section_points(slope: f64) -> Vec<Point3> {
    (0..=4_u32)
        .map(|step| {
            let angle = std::f64::consts::FRAC_PI_2 * f64::from(step) / 4.0;
            let x = BALL_RADIUS_MM * (1.0 - angle.cos());
            Point3::new(x, slope * x, BALL_RADIUS_MM * (1.0 - angle.sin()))
        })
        .collect()
}

/// Refines the corner section in the plane `y = slope * x` and checks it against
/// the exact curve.
fn check_corner_section(wall_normal: f64, slope: f64, blend_first: bool) {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let blend = corner_blend(&mut ir, wall_normal);
    let length = slope.hypot(1.0);
    let cap = push_solved(
        &mut ir,
        4,
        upright_plane(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(slope / length, -1.0 / length, 0.0),
        ),
    );
    let stored = corner_section_points(slope);
    let pair = if blend_first {
        [blend, cap]
    } else {
        [cap, blend]
    };
    let supports = model_supports(&ctx, &ir, &pair)
        .expect("evaluation")
        .expect("supports");
    let traced = refine(
        &ctx,
        supports,
        &chart_through(stored.clone()),
        None,
        SWEPT_TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    let points: Vec<Point3> = traced
        .curve
        .control_points()
        .into_iter()
        .map(cadmpeg_ir::units::FinitePoint3::get)
        .collect();
    // The curve is at least 7.8 long and its curvature radius at most 10, so a
    // chord that sags by at most 1e-4 is shorter than 0.09.
    assert!(points.len() > 64);
    for point in &points {
        let arm = (point.x - BALL_RADIUS_MM).hypot(point.z - BALL_RADIUS_MM);
        assert!((arm - BALL_RADIUS_MM).abs() < EPS_ON_SURFACE_MM);
        assert!((point.y - slope * point.x).abs() < EPS_ON_SURFACE_MM);
        assert!(point.x < BALL_RADIUS_MM + EPS_ON_SURFACE_MM);
        assert!(point.z < BALL_RADIUS_MM + EPS_ON_SURFACE_MM);
    }
    assert!(stored.iter().all(|point| points.contains(point)));
    assert!(traced.departure <= SWEPT_TARGET_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn chart_across_a_blend_of_two_planes_is_refined_between_its_stored_points() {
    for wall_normal in [1.0, -1.0] {
        for blend_first in [true, false] {
            check_corner_section(wall_normal, 1.0, blend_first);
        }
    }
}

/// Each contact of the ball lies on a plane normal to its path, and is not a
/// rail on that plane.
#[test]
fn chart_across_a_blend_in_a_plane_normal_to_its_path_follows_the_arc() {
    check_corner_section(1.0, 0.0, true);
}

#[test]
fn blend_rails_on_a_plane_and_a_cylinder_are_refined_onto_their_circles() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let floor = push_solved(&mut ir, 1, plane(0.0));
    let post = push_solved(&mut ir, 2, cylinder());
    // The ball rolls outside the post, so its center turns at 10 + 5 and at
    // height 5. It touches the floor at radius 15 and the post at height 5.
    let spine = CircleCurve::try_new(
        Point3::new(0.0, 0.0, BALL_RADIUS_MM),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        POST_RADIUS_MM + BALL_RADIUS_MM,
    )
    .expect("circle");
    let blend = push_blend(
        &mut ir,
        3,
        [&floor, &post],
        SolvedCurveGeometry::Circle(spine),
    );
    // A second record of the post is no support of the blend by its identity.
    let post_again = push_solved(&mut ir, 4, cylinder());
    for (support, radius, height) in [
        (post_again, POST_RADIUS_MM, BALL_RADIUS_MM),
        (floor, POST_RADIUS_MM + BALL_RADIUS_MM, 0.0),
        (post, POST_RADIUS_MM, BALL_RADIUS_MM),
    ] {
        let stored: Vec<Point3> = (0..=8_u32)
            .map(|step| {
                let angle = 0.75 * std::f64::consts::TAU * f64::from(step) / 8.0;
                Point3::new(radius * angle.cos(), radius * angle.sin(), height)
            })
            .collect();
        let supports = model_supports(&ctx, &ir, &[support, blend.clone()])
            .expect("evaluation")
            .expect("supports");
        let traced = refine(
            &ctx,
            supports,
            &chart_through(stored.clone()),
            None,
            SWEPT_TARGET_MM,
            REACH_MM,
        )
        .expect("evaluation")
        .expect("refined");
        let points: Vec<Point3> = traced
            .curve
            .control_points()
            .into_iter()
            .map(cadmpeg_ir::units::FinitePoint3::get)
            .collect();
        assert!(points.len() > 100);
        for point in &points {
            assert!((point.x.hypot(point.y) - radius).abs() < EPS_ON_SURFACE_MM);
            assert!((point.z - height).abs() < EPS_ON_SURFACE_MM);
        }
        assert!(stored.iter().all(|point| points.contains(point)));
        assert!(traced.departure <= SWEPT_TARGET_MM);
    }
    ctx.finish_session().expect("session");
}

/// The quarter circle of radius 10 about the z axis from `(10, 0, 0)` to
/// `(0, 10, 0)`. It ends there with the tangent `(-1, 0, 0)`.
fn quarter_circle() -> SolvedCurveGeometry {
    SolvedCurveGeometry::Nurbs(
        NurbsCurve::from_lanes(
            2,
            vec![0.0, 0.0, 0.0, 1.0, 1.0, 1.0],
            vec![
                Point3::new(SECTION_RADIUS_MM, 0.0, 0.0),
                Point3::new(SECTION_RADIUS_MM, SECTION_RADIUS_MM, 0.0),
                Point3::new(0.0, SECTION_RADIUS_MM, 0.0),
            ],
            Some(vec![1.0, std::f64::consts::FRAC_1_SQRT_2, 1.0]),
            false,
        )
        .expect("quarter circle"),
    )
}

/// The path at `radius` about the z axis for `x >= 0` and its tangent line
/// `y = radius` for `x < 0`, at `height`: five points, with the third at the
/// end of the quarter circle.
fn arc_and_tangent_points(radius: f64, height: f64) -> Vec<Point3> {
    let mut points: Vec<Point3> = [30.0_f64, 60.0]
        .into_iter()
        .map(|angle| {
            let angle = angle.to_radians();
            Point3::new(radius * angle.cos(), radius * angle.sin(), height)
        })
        .collect();
    points.extend([0.0, -6.0, -12.0].map(|x| Point3::new(x, radius, height)));
    points
}

/// A ball rolls on the floor and on a wall whose section ends at `x = 0`. The
/// wall continues by its tangent plane, so both rails do.
#[test]
fn blend_rails_past_the_end_of_a_swept_section_follow_its_tangent_plane() {
    for wall_offset in [0.0, WALL_OFFSET_MM] {
        let arena = DecodeArena::new();
        let ctx = context(&arena);
        let mut ir = CadIr::empty();
        let floor = push_solved(&mut ir, 1, plane(0.0));
        let mut wall = push_sweep(&mut ir, 2, quarter_circle(), Vector3::new(0.0, 0.0, 1.0));
        if wall_offset != 0.0 {
            let offset = OffsetSurfaceConstruction::neutral(
                wall,
                cadmpeg_ir::scalar::FiniteReal::new(wall_offset).expect("offset"),
            );
            wall = push_surface(&mut ir, 3, ProceduralSurfaceDefinition::Offset(offset));
        }
        let wall_radius = SECTION_RADIUS_MM + wall_offset;
        let floor_radius = wall_radius + BALL_RADIUS_MM;
        let spine = line(
            Point3::new(0.0, floor_radius, BALL_RADIUS_MM),
            Vector3::new(-1.0, 0.0, 0.0),
        );
        let blend = push_blend(&mut ir, 4, [&floor, &wall], spine);
        for (support, radius, height) in [
            (floor, floor_radius, 0.0),
            (wall, wall_radius, BALL_RADIUS_MM),
        ] {
            let stored = arc_and_tangent_points(radius, height);
            let supports = model_supports(&ctx, &ir, &[support, blend.clone()])
                .expect("evaluation")
                .expect("supports");
            let traced = refine(
                &ctx,
                supports,
                &chart_through(stored.clone()),
                None,
                SWEPT_TARGET_MM,
                REACH_MM,
            )
            .expect("evaluation")
            .expect("refined");
            let points: Vec<Point3> = traced
                .curve
                .control_points()
                .into_iter()
                .map(cadmpeg_ir::units::FinitePoint3::get)
                .collect();
            // The arc of 60 degrees needs chords shorter than 0.12.
            assert!(points.len() > 64);
            for point in &points {
                let reached = if point.x >= 0.0 {
                    point.x.hypot(point.y)
                } else {
                    point.y
                };
                assert!((reached - radius).abs() < EPS_ON_SURFACE_MM);
                assert!((point.z - height).abs() < EPS_ON_SURFACE_MM);
            }
            assert!(stored.iter().all(|point| points.contains(point)));
            assert!(traced.departure <= SWEPT_TARGET_MM);
        }
        ctx.finish_session().expect("session");
    }
}

#[test]
fn stored_point_off_a_blend_stays_and_widens_the_departure() {
    const GAP_MM: f64 = 0.01;
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let blend = corner_blend(&mut ir, 1.0);
    let floor = surface_id(1);
    // The rail on the floor is the line x = 5, z = 0.
    let stored = vec![
        Point3::new(BALL_RADIUS_MM, 0.0, 0.0),
        Point3::new(BALL_RADIUS_MM + GAP_MM, 4.0, 0.0),
        Point3::new(BALL_RADIUS_MM, 8.0, 0.0),
    ];
    let supports = model_supports(&ctx, &ir, &[floor, blend])
        .expect("evaluation")
        .expect("supports");
    let traced = refine(
        &ctx,
        supports,
        &chart_through(stored.clone()),
        None,
        SWEPT_TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .expect("refined");
    let points = traced.curve.control_points();
    assert!(points.iter().any(|point| point.get() == stored[1]));
    assert!((traced.departure - GAP_MM).abs() < EPS_ON_SURFACE_MM);
    ctx.finish_session().expect("session");
}

#[test]
fn blend_that_the_other_support_does_not_meet_keeps_the_chart() {
    let arena = DecodeArena::new();
    let ctx = context(&arena);
    let mut ir = CadIr::empty();
    let blend = corner_blend(&mut ir, 1.0);
    // The plane x = 30 is parallel to the ball's axis and 20 beyond its reach.
    let cap = push_solved(
        &mut ir,
        4,
        upright_plane(Point3::new(30.0, 0.0, 0.0), Vector3::new(1.0, 0.0, 0.0)),
    );
    let supports = model_supports(&ctx, &ir, &[blend, cap])
        .expect("evaluation")
        .expect("supports");
    assert!(refine(
        &ctx,
        supports,
        &chart_through(corner_section_points(0.0)),
        None,
        SWEPT_TARGET_MM,
        REACH_MM,
    )
    .expect("evaluation")
    .is_none());
    ctx.finish_session().expect("session");
}
