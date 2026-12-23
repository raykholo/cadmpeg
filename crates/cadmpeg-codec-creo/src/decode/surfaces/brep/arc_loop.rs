// SPDX-License-Identifier: Apache-2.0
//! Planar loops of two NURBS arcs.

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::geometry::{
    nurbs::NurbsPoles3, SolvedCurveGeometry, SolvedSurfaceGeometry, SurfaceGeometry,
};
use cadmpeg_ir::math::Point3;

use super::{parameter_points_agree, ProvedChordArcLoop, EPS_GEOMETRY_AGREE};

struct PlanarArc {
    poles: Vec<[f64; 2]>,
    middle: [f64; 2],
}

/// A disk bounded by two NURBS arcs in one plane, proved from their control
/// polygons.
///
/// Each arc runs from one end of the common chord to the other with every
/// interior pole on its own side of the chord, and the two control polygons
/// together are convex. The arcs then meet only at the chord ends and enclose
/// the region, as positive-weight curves stay inside their control polygons
/// and do not turn more often than them.
///
/// `world` holds each half-edge's start and end vertex positions.
pub(super) fn proved_nurbs_arc_pair_loop(
    ctx: &DecodeContext<'_>,
    arcs: [&SolvedCurveGeometry; 2],
    surface: &SurfaceGeometry,
    world: &[[[f64; 3]; 2]],
) -> Result<Option<ProvedChordArcLoop>, CodecError> {
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) = surface else {
        return Ok(None);
    };
    let [first_world, second_world] = world else {
        return Ok(None);
    };
    let origin = plane.origin().get();
    let normal = *plane.frame().axis().as_raw();
    let project = |point: Point3| -> Option<[f64; 2]> {
        let delta = point.vector_from(origin);
        let tolerance = EPS_GEOMETRY_AGREE * delta.norm().max(1.0) * normal.norm();
        (delta.dot(normal).abs() <= tolerance).then_some(())?;
        let uv = cadmpeg_ir::eval::analytic_surface_parameters(surface, point)?.get();
        Some([uv.u, uv.v])
    };
    let ends = |segment: &[[f64; 3]; 2]| -> Option<[[f64; 2]; 2]> {
        let [start, end] = *segment;
        Some([project(Point3::from(start))?, project(Point3::from(end))?])
    };
    let (Some([start, end]), Some([second_start, second_end])) =
        (ends(first_world), ends(second_world))
    else {
        return Ok(None);
    };
    if !parameter_points_agree(end, second_start) || !parameter_points_agree(second_end, start) {
        return Ok(None);
    }
    let [first, second] = arcs;
    let Some(first) = planar_arc(ctx, first, [start, end], project)? else {
        return Ok(None);
    };
    let Some(second) = planar_arc(ctx, second, [end, start], project)? else {
        return Ok(None);
    };

    let chord = [end[0] - start[0], end[1] - start[1]];
    let length = chord[0].hypot(chord[1]);
    let scale = [start, end]
        .into_iter()
        .flatten()
        .map(f64::abs)
        .fold(1.0, f64::max);
    let tolerance = EPS_GEOMETRY_AGREE * scale;
    if !length.is_finite() || length <= tolerance {
        return Ok(None);
    }
    let along = |point: &[f64; 2]| {
        ((point[0] - start[0]) * chord[0] + (point[1] - start[1]) * chord[1]) / length
    };
    let across = |point: &[f64; 2]| {
        (chord[0] * (point[1] - start[1]) - chord[1] * (point[0] - start[0])) / length
    };
    // Which side of the chord every interior pole of an arc lies on.
    let side = |arc: &PlanarArc| -> Option<bool> {
        let [_, interior @ .., _] = arc.poles.as_slice() else {
            return None;
        };
        if interior.is_empty() {
            return None;
        }
        if interior.iter().all(|point| across(point) > tolerance) {
            Some(true)
        } else if interior.iter().all(|point| across(point) < -tolerance) {
            Some(false)
        } else {
            None
        }
    };
    let (Some(first_side), Some(second_side)) = (side(&first), side(&second)) else {
        return Ok(None);
    };
    let advances = first
        .poles
        .iter()
        .zip(first.poles.iter().skip(1))
        .all(|(from, to)| along(to) >= along(from) - tolerance);
    let returns = second
        .poles
        .iter()
        .zip(second.poles.iter().skip(1))
        .all(|(from, to)| along(to) <= along(from) + tolerance);
    if first_side == second_side || !advances || !returns {
        return Ok(None);
    }

    // The closed control polygon, without repeated points.
    let ([first_run @ .., _], [second_run @ .., _]) =
        (first.poles.as_slice(), second.poles.as_slice())
    else {
        return Ok(None);
    };
    let mut polygon: Vec<[f64; 2]> = Vec::new();
    for point in first_run.iter().chain(second_run) {
        if polygon
            .last()
            .is_none_or(|last| !parameter_points_agree(*last, *point))
        {
            polygon.push(*point);
        }
    }
    let mut turns = [false; 2];
    for ((from, corner), to) in polygon
        .iter()
        .zip(polygon.iter().cycle().skip(1))
        .zip(polygon.iter().cycle().skip(2))
        .take(polygon.len())
    {
        let incoming = [corner[0] - from[0], corner[1] - from[1]];
        let outgoing = [to[0] - corner[0], to[1] - corner[1]];
        let turn = incoming[0] * outgoing[1] - incoming[1] * outgoing[0];
        let flat =
            EPS_GEOMETRY_AGREE * incoming[0].hypot(incoming[1]) * outgoing[0].hypot(outgoing[1]);
        turns[0] |= turn > flat;
        turns[1] |= turn < -flat;
    }
    if turns[0] == turns[1] {
        return Ok(None);
    }
    Ok(Some(ProvedChordArcLoop {
        inscribed: vec![start, first.middle, end, second.middle],
        circumscribed: polygon,
    }))
}

/// One arc in plane parameters, running from `ends[0]` to `ends[1]`.
fn planar_arc(
    ctx: &DecodeContext<'_>,
    geometry: &SolvedCurveGeometry,
    ends: [[f64; 2]; 2],
    project: impl Fn(Point3) -> Option<[f64; 2]>,
) -> Result<Option<PlanarArc>, CodecError> {
    let SolvedCurveGeometry::Nurbs(curve) = geometry else {
        return Ok(None);
    };
    let positive = match curve.pole_rows() {
        NurbsPoles3::Polynomial { .. } => true,
        NurbsPoles3::Rational { points } => points.iter().all(|pole| pole.weight.get() > 0.0),
    };
    if curve.periodic() || !positive {
        return Ok(None);
    }
    let Some(mut poles) = curve
        .control_points()
        .into_iter()
        .map(|point| project(point.get()))
        .collect::<Option<Vec<_>>>()
    else {
        return Ok(None);
    };
    let (Some(&head), Some(&tail)) = (poles.first(), poles.last()) else {
        return Ok(None);
    };
    let [from, to] = ends;
    if parameter_points_agree(head, to) && parameter_points_agree(tail, from) {
        poles.reverse();
    } else if !parameter_points_agree(head, from) || !parameter_points_agree(tail, to) {
        return Ok(None);
    }
    let knots: &[f64] = curve.knots();
    let (Some(&low), Some(&high)) = (knots.first(), knots.last()) else {
        return Ok(None);
    };
    let Some(point) =
        cadmpeg_ir::eval::finite_or_refusal(cadmpeg_ir::eval::decode::outer_refusal(
            cadmpeg_ir::eval::decode::curve_point_solved(ctx, geometry, f64::midpoint(low, high)),
        )?)?
    else {
        return Ok(None);
    };
    Ok(project(point.get()).map(|middle| PlanarArc { poles, middle }))
}

#[cfg(test)]
mod tests {
    use super::proved_nurbs_arc_pair_loop;
    use cadmpeg_ir::geometry::{
        nurbs::NurbsCurve, SolvedCurveGeometry, SolvedSurfaceGeometry, SurfaceGeometry,
    };
    use cadmpeg_ir::math::{Point3, Vector3};

    /// A two-segment quadratic arc through the given five `(x, y)` poles.
    fn arc(poles: [[f64; 2]; 5]) -> SolvedCurveGeometry {
        let weight = std::f64::consts::FRAC_1_SQRT_2;
        SolvedCurveGeometry::Nurbs(
            NurbsCurve::from_lanes(
                2,
                vec![0.0, 0.0, 0.0, 0.5, 0.5, 1.0, 1.0, 1.0],
                poles.map(|[x, y]| Point3::new(x, y, 0.0)).to_vec(),
                Some(vec![1.0, weight, 1.0, weight, 1.0]),
                false,
            )
            .expect("valid arc"),
        )
    }

    fn plane() -> SurfaceGeometry {
        SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(
            cadmpeg_ir::geometry::analytic::PlaneSurface::try_new(
                Point3::new(0.0, 0.0, 0.0),
                Vector3::new(0.0, 0.0, 1.0),
                Vector3::new(1.0, 0.0, 0.0),
            )
            .expect("valid plane"),
        ))
    }

    const WORLD: [[[f64; 3]; 2]; 2] = [
        [[-1.0, 0.0, 0.0], [1.0, 0.0, 0.0]],
        [[1.0, 0.0, 0.0], [-1.0, 0.0, 0.0]],
    ];
    const UPPER: [[f64; 2]; 5] = [[-1., 0.], [-1., 1.], [0., 1.], [1., 1.], [1., 0.]];
    const LOWER: [[f64; 2]; 5] = [[1., 0.], [1., -1.], [0., -1.], [-1., -1.], [-1., 0.]];

    fn proves(arcs: [&SolvedCurveGeometry; 2]) -> bool {
        crate::decode::with_service_context(|ctx| {
            proved_nurbs_arc_pair_loop(ctx, arcs, &plane(), &WORLD)
        })
        .expect("bounded evaluation")
        .is_some()
    }

    #[test]
    fn two_half_circles_enclose_a_disk() {
        let upper = arc(UPPER);
        let lower = arc(LOWER);
        assert!(proves([&upper, &lower]));
        // Either stored direction of an arc serves.
        let mut reversed = LOWER;
        reversed.reverse();
        assert!(proves([&upper, &arc(reversed)]));
    }

    #[test]
    fn arcs_that_do_not_enclose_a_convex_disk_are_refused() {
        let upper = arc(UPPER);
        // Both arcs on one side of the chord.
        assert!(!proves([&upper, &upper]));
        // An arc that crosses the chord.
        let crossing = arc([[1., 0.], [1., -1.], [0., 1.], [-1., -1.], [-1., 0.]]);
        assert!(!proves([&upper, &crossing]));
        // A dented arc.
        let dented = arc([[1., 0.], [1., -1.], [0., -0.1], [-1., -1.], [-1., 0.]]);
        assert!(!proves([&upper, &dented]));
        // An arc that misses the chord ends.
        let apart = arc([[2., 0.], [2., -1.], [0., -1.], [-2., -1.], [-2., 0.]]);
        assert!(!proves([&upper, &apart]));
    }
}
