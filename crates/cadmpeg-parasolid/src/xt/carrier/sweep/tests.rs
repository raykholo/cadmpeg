// SPDX-License-Identifier: Apache-2.0

use super::linear_sweep_surface_parameters_with_index_and_budget;
use crate::xt::carrier::geometry_work::{GeometryWorkBudget, MAX_ADAPTIVE_GEOMETRY_WORK};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::eval::admission::EvaluationAdmission;
use cadmpeg_ir::eval::model_surface_point_by_id;
use cadmpeg_ir::geometry::analytic::EllipseCurve;
use cadmpeg_ir::geometry::nurbs::NurbsCurve;
use cadmpeg_ir::geometry::surface_payloads::{
    LinearSweepSurfaceConstruction, OffsetSurfaceConstruction,
};
use cadmpeg_ir::geometry::{
    procedural_surfaces::ProceduralSurfaceDefinition, Curve, CurveGeometry, ProceduralSurface,
    SolvedCurveGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::{CurveId, ProceduralSurfaceId, SurfaceId};
use cadmpeg_ir::math::{Point2, Point3, Vector3};

const FIT_TOLERANCE: f64 = 1.0e-7;

/// An offset distance above the minor radius of the ellipse directrix.
const OFFSET_DISTANCE: f64 = 0.9;

fn push_surface(ir: &mut CadIr, name: &str, definition: ProceduralSurfaceDefinition) -> SurfaceId {
    let id = SurfaceId::mint(format!("test:nx:surface#{name}")).expect("identity grammar");
    let construction =
        ProceduralSurfaceId::mint(format!("test:nx:procedural#{name}")).expect("identity grammar");
    ir.geometry.surfaces.push(Surface {
        id: id.clone(),
        geometry: SurfaceGeometry::Procedural {
            construction: construction.clone(),
            cache: None,
        },
        source_object: None,
    });
    ir.geometry
        .procedural_surfaces
        .push(ProceduralSurface::new(construction, definition, None));
    id
}

/// The sweep of `directrix` along a direction oblique to its plane, and
/// the offset of that sweep by [`OFFSET_DISTANCE`].
fn sweep_model(directrix: SolvedCurveGeometry) -> (CadIr, SurfaceId, SurfaceId) {
    let curve = CurveId::mint("test:nx:curve#directrix").expect("identity grammar");
    let mut ir = CadIr::empty();
    ir.geometry.curves.push(Curve {
        id: curve.clone(),
        geometry: CurveGeometry::Solved(directrix),
        parameter_range: None,
        source_object: None,
    });
    let sweep = push_surface(
        &mut ir,
        "sweep",
        ProceduralSurfaceDefinition::LinearSweep(
            LinearSweepSurfaceConstruction::try_new(curve, Vector3::new(0.2, 0.0, 1.0))
                .expect("an admitted direction"),
        ),
    );
    let offset = push_surface(
        &mut ir,
        "sweep-offset",
        ProceduralSurfaceDefinition::Offset(
            OffsetSurfaceConstruction::neutral(
                sweep.clone(),
                cadmpeg_ir::scalar::FiniteReal::new(OFFSET_DISTANCE).unwrap(),
            )
            .with_linear_support_extension(true),
        ),
    );
    (ir, sweep, offset)
}

fn ellipse() -> SolvedCurveGeometry {
    SolvedCurveGeometry::Ellipse(
        EllipseCurve::try_new(
            Point3::new(1.0, 0.5, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            0.5,
            0.3,
        )
        .expect("an admitted ellipse"),
    )
}

fn cubic() -> SolvedCurveGeometry {
    SolvedCurveGeometry::Nurbs(
        NurbsCurve::from_lanes(
            3,
            vec![0.0, 0.0, 0.0, 0.0, 0.5, 1.0, 1.0, 1.0, 1.0],
            vec![
                Point3::new(0.0, 0.0, 0.0),
                Point3::new(1.0, 0.5, 0.0),
                Point3::new(2.0, -0.3, 0.0),
                Point3::new(3.0, 0.4, 0.0),
                Point3::new(4.0, 0.0, 0.0),
            ],
            None,
            false,
        )
        .expect("valid directrix"),
    )
}

fn invert(ir: &CadIr, surface: &SurfaceId, uv: Point2, seed: Option<Point2>) -> Option<Point2> {
    crate::test_support::with_decode_context(|ctx| {
        let index = cadmpeg_ir::index::ModelIndex::new_model_only(ir);
        let point =
            model_surface_point_by_id(EvaluationAdmission::Standard, &index, surface, uv.u, uv.v)
                .expect("the surface evaluates")
                .get();
        let budget = GeometryWorkBudget::from_context(ctx, MAX_ADAPTIVE_GEOMETRY_WORK);
        let found = linear_sweep_surface_parameters_with_index_and_budget(
            &index,
            surface,
            point,
            seed,
            FIT_TOLERANCE,
            &budget,
        )
        .expect("evaluation stays within session limits")?;
        let image = model_surface_point_by_id(
            EvaluationAdmission::Standard,
            &index,
            surface,
            found.u,
            found.v,
        )
        .expect("the found parameters evaluate")
        .get();
        assert!(Point3::distance(image, point) <= FIT_TOLERANCE);
        Some(found)
    })
}

fn assert_parameters(found: Point2, expected: Point2) {
    assert!((found.u - expected.u).abs() <= 1.0e-6, "{found:?}");
    assert!((found.v - expected.v).abs() <= 1.0e-6, "{found:?}");
}

#[test]
fn an_unseeded_point_on_an_ellipse_sweep_inverts_to_its_angle_and_sweep_distance() {
    let (ir, sweep, _) = sweep_model(ellipse());
    let uv = Point2::new(2.2, -1.5);
    assert_parameters(
        invert(&ir, &sweep, uv, None).expect("the point inverts"),
        uv,
    );
}

#[test]
fn an_unseeded_point_on_an_offset_of_an_ellipse_sweep_inverts() {
    let (ir, _, offset) = sweep_model(ellipse());
    let uv = Point2::new(4.0, 0.7);
    assert_parameters(
        invert(&ir, &offset, uv, None).expect("the point inverts"),
        uv,
    );
}

#[test]
fn an_unseeded_point_on_an_offset_of_a_nurbs_sweep_inverts() {
    let (ir, _, offset) = sweep_model(cubic());
    let uv = Point2::new(0.35, 2.5);
    assert_parameters(
        invert(&ir, &offset, uv, None).expect("the point inverts"),
        uv,
    );
}

#[test]
fn a_seed_selects_the_angular_turn_of_an_ellipse_sweep() {
    let (ir, _, offset) = sweep_model(ellipse());
    let uv = Point2::new(1.0, 0.4);
    let turned = Point2::new(uv.u - std::f64::consts::TAU, uv.v);
    let seed = Point2::new(turned.u + 0.05, 0.45);
    assert_parameters(
        invert(&ir, &offset, uv, Some(seed)).expect("the point inverts"),
        turned,
    );
}

#[test]
fn another_surface_returns_no_parameters_without_work() {
    let (mut ir, sweep, _) = sweep_model(ellipse());
    ir.geometry.procedural_surfaces.remove(0);
    crate::test_support::with_decode_context(|ctx| {
        let index = cadmpeg_ir::index::ModelIndex::new_model_only(&ir);
        let budget = GeometryWorkBudget::from_context(ctx, MAX_ADAPTIVE_GEOMETRY_WORK);
        let found = linear_sweep_surface_parameters_with_index_and_budget(
            &index,
            &sweep,
            Point3::new(1.5, 2.0, 0.0),
            None,
            FIT_TOLERANCE,
            &budget,
        )
        .expect("evaluation stays within session limits");
        assert!(found.is_none());
        assert_eq!(budget.consumed(), 0);
    });
}

/// A blend of radius 3 between the sweeps of two circles whose sweeps, or
/// the offsets of them, are cylinders of radius 2 at x = 0 and x = 6. The
/// ball centre at (3, 4) is 5 from both axes.
fn cylinder_blend(circle_radius: f64, offset: f64) -> (CadIr, SurfaceId) {
    use cadmpeg_ir::geometry::analytic::{CircleCurve, LineCurve};
    use cadmpeg_ir::geometry::blends::{BlendCrossSection, BlendRadiusLaw, BlendSupport};
    use cadmpeg_ir::geometry::surface_payloads::BlendSurfacePayload;

    let axis = Vector3::new(0.0, 0.0, 1.0);
    let mut ir = CadIr::empty();
    let push_curve = |ir: &mut CadIr, name: &str, geometry: SolvedCurveGeometry| {
        let id = CurveId::mint(format!("test:nx:curve#{name}")).expect("identity grammar");
        ir.geometry.curves.push(Curve {
            id: id.clone(),
            geometry: CurveGeometry::Solved(geometry),
            parameter_range: None,
            source_object: None,
        });
        id
    };
    let supports = [("first", 0.0), ("second", 6.0)].map(|(name, x)| {
        let circle = CircleCurve::try_new(
            Point3::new(x, 0.0, 0.0),
            axis,
            Vector3::new(1.0, 0.0, 0.0),
            circle_radius,
        )
        .expect("an admitted circle");
        let directrix = push_curve(&mut ir, name, SolvedCurveGeometry::Circle(circle));
        let sweep = push_surface(
            &mut ir,
            name,
            ProceduralSurfaceDefinition::LinearSweep(
                LinearSweepSurfaceConstruction::try_new(directrix, axis)
                    .expect("an admitted direction"),
            ),
        );
        if offset == 0.0 {
            return sweep;
        }
        push_surface(
            &mut ir,
            &format!("{name}-offset"),
            ProceduralSurfaceDefinition::Offset(
                OffsetSurfaceConstruction::neutral(
                    sweep,
                    cadmpeg_ir::scalar::FiniteReal::new(offset).unwrap(),
                )
                .with_linear_support_extension(true),
            ),
        )
    });
    let spine = push_curve(
        &mut ir,
        "spine",
        SolvedCurveGeometry::Line(
            LineCurve::try_new(Point3::new(3.0, 4.0, 0.0), axis).expect("an admitted line"),
        ),
    );
    let blend = push_surface(
        &mut ir,
        "blend",
        ProceduralSurfaceDefinition::Blend(
            BlendSurfacePayload::try_new(
                supports.map(|surface| {
                    Some(BlendSupport {
                        surface,
                        reversed: false,
                    })
                }),
                Some(spine),
                BlendRadiusLaw::constant(3.0).expect("a positive radius"),
                BlendCrossSection::Circular,
                None,
            )
            .expect("an admitted blend"),
        ),
    );
    (ir, blend)
}

fn blend_point(ir: &CadIr, blend: &SurfaceId, v: f64) -> Option<Point3> {
    crate::test_support::with_decode_context(|ctx| {
        crate::xt::carrier::blend::decoded_surface_point(ctx, ir, blend, 1.5, v)
            .expect("evaluation stays within session limits")
    })
}

#[test]
fn a_blend_touches_the_linear_sweeps_that_support_it() {
    for (circle_radius, offset) in [(2.0, 0.0), (1.0, 1.0)] {
        let (ir, blend) = cylinder_blend(circle_radius, offset);
        let tolerance = 2.0 * ir.tolerances.linear.get();
        let middle = blend_point(&ir, &blend, 0.5).expect("a section midpoint");
        assert!(Point3::distance(middle, Point3::new(3.0, 1.0, 1.5)) <= tolerance);
        let mut contacts = [0.0, 1.0].map(|v| blend_point(&ir, &blend, v).expect("a contact"));
        contacts.sort_by(|a, b| a.x.total_cmp(&b.x));
        for (contact, x) in contacts.into_iter().zip([1.2, 4.8]) {
            assert!(Point3::distance(contact, Point3::new(x, 1.6, 1.5)) <= tolerance);
        }
    }
}

#[test]
fn a_blend_whose_ball_misses_its_linear_sweeps_has_no_point() {
    let (ir, blend) = cylinder_blend(1.5, 0.0);
    assert!(blend_point(&ir, &blend, 0.5).is_none());
}
