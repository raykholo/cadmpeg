// SPDX-License-Identifier: Apache-2.0
//! The parameter interval of a circle or ellipse edge of a stored state.

use serde_json::Value;

use super::super::{cross, dot, point, sub, vector};

/// How far, in millimetres, a stored point may lie from the point that it states.
const STORED_POINT_MM: f64 = 1e-4;

/// The interval of `edge` on the carrier `curve`, from its first vertex to its second one, where
/// the stored start, middle and end points lie on the carrier and agree with the `ends`. An edge
/// that runs against the carrier turns the axis of the carrier, so the interval always increases.
/// It starts in the first turn.
pub(super) fn interval(
    edge: &Value,
    curve: &mut Value,
    [first, last]: [[f64; 3]; 2],
) -> Option<[f64; 2]> {
    let geometry = edge.get("geometry")?;
    let stored = |key| vector(geometry.get(key)?, 1000.0).ok();
    let points = [
        stored("startPoint")?,
        stored("midPoint")?,
        stored("endPoint")?,
    ];
    let near = |a: [f64; 3], b: [f64; 3]| {
        let gap = sub(a, b);
        dot(gap, gap).sqrt() <= STORED_POINT_MM
    };
    let [start, _, end] = points;
    if !near(start, first) || !near(end, last) || near(start, end) {
        return None;
    }
    let field = |key| vector(curve.get(key)?, 1.0).ok();
    let number = |key| curve.get(key)?.as_f64();
    let (reference, radii) = match curve.get("kind")?.as_str()? {
        "circle" => ("ref_direction", [number("radius")?; 2]),
        "ellipse" => (
            "major_direction",
            [number("major_radius")?, number("minor_radius")?],
        ),
        _ => return None,
    };
    let (center, axis, along) = (field("center")?, field("axis")?, field(reference)?);
    let across = cross(axis, along);
    let [major, minor] = radii;
    let mut angles = [0.0; 3];
    for (angle, stored) in angles.iter_mut().zip(points) {
        let offset = sub(stored, center);
        *angle = (dot(offset, across) / minor).atan2(dot(offset, along) / major);
        let (sine, cosine) = angle.sin_cos();
        let carried = std::array::from_fn(|i| major * cosine * along[i] + minor * sine * across[i]);
        if !near(offset, carried) {
            return None;
        }
    }
    let [start, middle, end] = angles;
    let turn = |to: f64, from: f64| {
        let turn = (to - from).rem_euclid(std::f64::consts::TAU);
        // The remainder of a tiny negative angle rounds up to the whole turn.
        if turn < std::f64::consts::TAU {
            turn
        } else {
            0.0
        }
    };
    let (first, sweep) = if turn(middle, start) < turn(end, start) {
        (turn(start, 0.0), turn(end, start))
    } else {
        curve["axis"] = point(axis.map(|value| 0.0 - value));
        (turn(0.0, start), turn(start, end))
    };
    Some([first, first + sweep])
}
