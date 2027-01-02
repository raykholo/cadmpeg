// SPDX-License-Identifier: Apache-2.0
//! A sketch spline through listed points.
//!
//! The curve is the cubic spline through the points with two continuous derivatives and the
//! listed end derivatives. The parameter runs from 0 to 1, and its step between two points is
//! proportional to the square root of their distance. Each listed handle lies a third of the
//! first or the last step along the end derivative, which proves the steps.

use serde_json::Value;

use super::super::{boolean_field, rows, Mapping};
use super::{coordinate, point, SolvedGeometry};

/// How far a listed handle may lie from its computed place, in metres.
const HANDLE: f64 = 1e-9;
/// How far the listed end parameters may lie from 0 and 1.
const DOMAIN: f64 = 1e-9;

type V2 = [f64; 2];

fn at([x, y]: V2, factor: f64, [dx, dy]: V2) -> V2 {
    [x + factor * dx, y + factor * dy]
}

fn distance([a, b]: V2, [c, d]: V2) -> f64 {
    (a - c).hypot(b - d)
}

/// The derivatives of the spline at its points, from the points, the parameter steps between
/// them and the derivatives at the ends.
fn tangents(points: &[V2], steps: &[f64], [first, last]: [V2; 2]) -> Vec<V2> {
    // Forward elimination of the tridiagonal system that equal second derivatives give.
    let mut rows = vec![(0.0, first)];
    let (mut above, mut known) = (0.0, first);
    for (run, step) in points.windows(3).zip(steps.windows(2)) {
        let ([a, b, c], [before, after]) = (run, step) else {
            continue;
        };
        let pivot = 2.0 * (before + after) - after * above;
        let right = [0, 1].map(|axis: usize| {
            let of = |v: &V2| if axis == 0 { v[0] } else { v[1] };
            let slopes = after * (of(b) - of(a)) / before + before * (of(c) - of(b)) / after;
            (3.0 * slopes - after * of(&known)) / pivot
        });
        above = before / pivot;
        known = right;
        rows.push((above, known));
    }
    let mut next = last;
    let mut found = vec![last];
    for (above, known) in rows.into_iter().rev() {
        next = at(known, -above, next);
        found.push(next);
    }
    found.reverse();
    found
}

/// The curve of a `BTCurveGeometryInterpolatedSpline-116`, in millimetres.
pub(super) fn curve(entity: &Value, geometry: &Value) -> Mapping<SolvedGeometry> {
    if boolean_field(geometry, "isPeriodic")? {
        return Err("periodic interpolated sketch splines are not supported yet".into());
    }
    if geometry
        .get("derivatives")
        .and_then(Value::as_object)
        .is_some_and(|inner| !inner.is_empty())
    {
        return Err(
            "interpolated sketch splines with derivatives at inner points are not supported yet"
                .into(),
        );
    }
    if coordinate(entity, "startParam")?.abs() > DOMAIN
        || (coordinate(entity, "endParam")? - 1.0).abs() > DOMAIN
    {
        return Err("trimmed sketch splines are not supported yet".into());
    }
    let listed = rows(geometry, "interpolationPoints")?
        .iter()
        .map(|value| value.as_f64().ok_or("a spline point is not a number"))
        .collect::<Result<Vec<_>, _>>()?;
    let (points, rest) = listed.as_chunks::<2>();
    if !rest.is_empty() {
        return Err("the spline points have an odd number of coordinates".into());
    }
    let pair = |name: &str| -> Mapping<V2> {
        Ok([
            coordinate(geometry, &format!("{name}X"))?,
            coordinate(geometry, &format!("{name}Y"))?,
        ])
    };
    let ends = [pair("startDerivative")?, pair("endDerivative")?];
    let roots: Vec<f64> = points
        .windows(2)
        .filter_map(|run| match run {
            [a, b] => Some(distance(*a, *b).sqrt()),
            _ => None,
        })
        .collect();
    let total: f64 = roots.iter().sum();
    if roots.iter().any(|root| root * root <= HANDLE) {
        return Err("two neighbouring spline points are one".into());
    }
    let steps: Vec<f64> = roots.iter().map(|root| root / total).collect();
    let ([first, .., last], [lead, ..], [.., trail]) = (points, steps.as_slice(), steps.as_slice())
    else {
        return Err("the spline has fewer than two points".into());
    };
    for (end, derivative, step, handle) in [
        (*first, ends[0], *lead, pair("startHandle")?),
        (*last, ends[1], -*trail, pair("endHandle")?),
    ] {
        let place = at(end, step / 3.0, derivative);
        if distance(place, handle) > HANDLE {
            return Err("the spline handles do not confirm the parameters of its points".into());
        }
        if steps.len() > 1 && distance(place, end) <= HANDLE {
            return Err("the spline has no end derivative that confirms its parameters".into());
        }
    }
    let tangents = tangents(points, &steps, ends);
    // The Bezier controls next to the two ends of each step.
    let inner: Vec<[V2; 2]> = points
        .windows(2)
        .zip(tangents.windows(2))
        .zip(&steps)
        .filter_map(|((points, tangents), step)| match (points, tangents) {
            ([a, b], [from, to]) => Some([at(*a, step / 3.0, *from), at(*b, -step / 3.0, *to)]),
            _ => None,
        })
        .collect();
    let mut controls = vec![*first];
    controls.extend(inner.first().map(|[near, _]| *near));
    for (step, next) in steps.windows(2).zip(inner.iter().skip(1)) {
        if let ([before, after], [near, far]) = (step, next) {
            let along = [far[0] - near[0], far[1] - near[1]];
            controls.push(at(*near, -before / after, along));
        }
    }
    controls.extend(inner.last().map(|[_, far]| *far));
    controls.push(*last);
    let mut knots = vec![0.0; 4];
    let mut sum = 0.0;
    for step in steps.split_last().map_or(&[][..], |(_, before)| before) {
        sum += step;
        knots.push(sum);
    }
    knots.extend([1.0; 4]);
    Ok(SolvedGeometry::Nurbs {
        degree: Value::from(3),
        knots: knots.into_iter().map(Value::from).collect(),
        points: controls
            .into_iter()
            .map(|[x, y]| point(x * 1000.0, y * 1000.0))
            .collect(),
    })
}

#[cfg(test)]
mod tests {
    #![allow(clippy::indexing_slicing)]
    use super::*;
    use cadmpeg_core::json;

    /// The record of a spline through `points` with the derivatives `ends`.
    fn listed(points: &[V2], ends: [V2; 2]) -> Value {
        let roots: Vec<f64> = points
            .windows(2)
            .map(|run| distance(run[0], run[1]).sqrt())
            .collect();
        let total: f64 = roots.iter().sum();
        let handle = [
            at(points[0], roots[0] / total / 3.0, ends[0]),
            at(
                points[points.len() - 1],
                -roots[roots.len() - 1] / total / 3.0,
                ends[1],
            ),
        ];
        json!({
            "btType":"BTCurveGeometryInterpolatedSpline-116","isPeriodic":false,"derivatives":{},
            "interpolationPoints":points.concat(),
            "startDerivativeX":ends[0][0],"startDerivativeY":ends[0][1],
            "endDerivativeX":ends[1][0],"endDerivativeY":ends[1][1],
            "startHandleX":handle[0][0],"startHandleY":handle[0][1],
            "endHandleX":handle[1][0],"endHandleY":handle[1][1]
        })
    }

    fn whole() -> Value {
        json!({"startParam":0.0,"endParam":1.0})
    }

    const POINTS: [V2; 4] = [[0.0, 0.0], [0.004, 0.003], [0.005, 0.003], [0.009, 0.0]];
    const ENDS: [V2; 2] = [[0.02, 0.01], [0.015, -0.02]];

    fn value(knots: &[f64], points: &[V2], t: f64) -> [V2; 2] {
        // The point, and the derivative by differences of the controls.
        fn de_boor(degree: usize, knots: &[f64], points: &[V2], t: f64) -> V2 {
            let span = (degree..points.len())
                .rev()
                .find(|&at| knots[at] <= t)
                .unwrap();
            let mut d: Vec<V2> = (0..=degree).map(|j| points[j + span - degree]).collect();
            for r in 1..=degree {
                for j in (r..=degree).rev() {
                    let low = knots[j + span - degree];
                    let blend = (t - low) / (knots[j + 1 + span - r] - low);
                    d[j] = [0, 1].map(|c: usize| (1.0 - blend) * d[j - 1][c] + blend * d[j][c]);
                }
            }
            d[degree]
        }
        let slope = |degree: usize, knots: &[f64], points: &[V2]| -> Vec<V2> {
            (0..points.len() - 1)
                .map(|i| {
                    let over = knots[i + degree + 1] - knots[i + 1];
                    [0, 1].map(|c: usize| {
                        f64::from(u32::try_from(degree).unwrap())
                            * (points[i + 1][c] - points[i][c])
                            / over
                    })
                })
                .collect()
        };
        let first = slope(3, knots, points);
        let inner = &knots[1..knots.len() - 1];
        [de_boor(3, knots, points, t), de_boor(2, inner, &first, t)]
    }

    #[test]
    fn a_spline_passes_its_points_with_its_end_derivatives_and_smooth_joints() {
        let SolvedGeometry::Nurbs { knots, points, .. } =
            curve(&whole(), &listed(&POINTS, ENDS)).unwrap()
        else {
            panic!("no spline");
        };
        let knots: Vec<f64> = knots.iter().map(|knot| knot.as_f64().unwrap()).collect();
        let points: Vec<V2> = points
            .iter()
            .map(|at| [at.u / 1000.0, at.v / 1000.0])
            .collect();
        assert_eq!(points.len(), POINTS.len() + 2);
        // Simple inner knots, so a cubic has two continuous derivatives.
        let inner = &knots[4..knots.len() - 4];
        assert_eq!(inner.len(), POINTS.len() - 2);
        // The distances are 5, 1 and 5.
        let side = 5f64.sqrt() / (2.0 * 5f64.sqrt() + 1.0);
        assert!((inner[0] - side).abs() < 1e-12 && (inner[1] - (1.0 - side)).abs() < 1e-12);
        let stops = [0.0, inner[0], inner[1], 1.0];
        for (at, expected) in stops.into_iter().zip(POINTS) {
            assert!(
                distance(value(&knots, &points, at)[0], expected) < 1e-12,
                "{at}"
            );
        }
        for (at, expected) in [0.0, 1.0].into_iter().zip(ENDS) {
            assert!(
                distance(value(&knots, &points, at)[1], expected) < 1e-9,
                "{at}"
            );
        }
    }

    #[test]
    fn a_spline_that_its_record_does_not_settle_stays_refused() {
        let changed = |key: &str, value: Value| {
            let mut geometry = listed(&POINTS, ENDS);
            geometry[key] = value;
            geometry
        };
        for (geometry, reason) in [
            (changed("isPeriodic", json!(true)), "periodic"),
            (
                changed("derivatives", json!({"1":[0.0, 1.0]})),
                "inner points",
            ),
            (changed("startHandleX", json!(0.01)), "do not confirm"),
            (
                changed("interpolationPoints", json!([0.0, 0.0, 1.0])),
                "odd number",
            ),
            (listed(&POINTS, [[0.0, 0.0], ENDS[1]]), "no end derivative"),
        ] {
            let error = curve(&whole(), &geometry).unwrap_err();
            assert!(error.contains(reason), "{error}");
        }
        let trimmed = json!({"startParam":0.0,"endParam":0.5});
        assert!(curve(&trimmed, &listed(&POINTS, ENDS))
            .unwrap_err()
            .contains("trimmed"));
    }
}
