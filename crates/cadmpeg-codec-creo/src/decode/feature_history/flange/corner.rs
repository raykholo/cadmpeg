// SPDX-License-Identifier: Apache-2.0
//! The gap and the relief at the corner between two walls of one flange.

use super::body::{line_distance, parallel, perpendicular, CoaxialCylinders, FlangeBody};
use crate::decode::operation::{FlangeCorner, FlangeCornerRelief};
use crate::vecmath::{add, cross, dot, scale, sub};

/// The corner sizes that the finished faces measure and stored lengths state.
///
/// The flange must have two bends of one inner and one outer radius whose axes
/// cross at a right angle. Beyond the crossing, each axis passes the end of its
/// own wall and then the two sides of the other wall. The gap is the distance
/// between the inner edges of the two wall ends. A relief is a cylinder around
/// the crossing, or a plane before the crossing at one distance on both axes.
/// Any other cylinder or plane station, and a size that no stored length or
/// two stored lengths fit, states no size.
pub(super) fn corner(body: &FlangeBody) -> Option<FlangeCorner> {
    let (bends, others): (Vec<_>, Vec<_>) = body
        .cylinders
        .iter()
        .partition(|cylinder| cylinder.radii.len() == 2);
    let [first, second] = bends.as_slice() else {
        return None;
    };
    let (&[inner, outer], &[other_inner, other_outer]) =
        (first.radii.as_slice(), second.radii.as_slice())
    else {
        return None;
    };
    if !body.same(inner, other_inner)
        || !body.same(outer, other_outer)
        || !perpendicular(first.axis, second.axis)
    {
        return None;
    }
    let crossing = add(
        first.point,
        scale(first.axis, dot(sub(second.point, first.point), first.axis)),
    );
    if !body.same(line_distance(crossing, second.point, second.axis), 0.0) {
        return None;
    }
    let ends = [
        wall_end(body, crossing, first.axis, inner, outer)?,
        wall_end(body, crossing, second.axis, inner, outer)?,
    ];
    let round = match others.as_slice() {
        [] => None,
        [cylinder] => Some(round_diameter(body, cylinder, crossing, first, second)?),
        _ => return None,
    };
    let square = match ends.each_ref().map(|end| end.relief) {
        [None, None] => None,
        [Some(left), Some(right)] if body.same(left, right) => Some(2.0 * left),
        _ => return None,
    };
    let gap = (inner - ends[0].station).hypot(inner - ends[1].station);
    let size = round.or(square);
    if round.is_some() && square.is_some() {
        return None;
    }
    let elements = if size.is_some_and(|size| body.same(size, gap)) {
        2
    } else {
        1
    };
    let relief = match size {
        None => None,
        Some(size) => {
            let size = body.stored(size, elements)?;
            Some(if round.is_some() {
                FlangeCornerRelief::Round { diameter: size }
            } else {
                FlangeCornerRelief::Square { width: size }
            })
        }
    };
    Some(FlangeCorner {
        gap: body.stored(gap, elements)?,
        relief,
    })
}

/// The stations of one wall along its own bend axis from the crossing.
struct WallEnd {
    /// The end of the wall, before the inner side of the other wall.
    station: f64,
    /// The distance of a relief plane before the crossing.
    relief: Option<f64>,
}

fn wall_end(
    body: &FlangeBody,
    crossing: [f64; 3],
    axis: [f64; 3],
    inner: f64,
    outer: f64,
) -> Option<WallEnd> {
    let read = |outward: [f64; 3]| {
        let stations = body.stations(&body.planes, crossing, outward);
        let split = stations.partition_point(|&station| station < 0.0);
        let (before, beyond) = stations.split_at_checked(split)?;
        let &[station, near, far] = beyond else {
            return None;
        };
        if body.same(station, 0.0) || !body.same(near, inner) || !body.same(far, outer) {
            return None;
        }
        let relief = match before {
            [_] => None,
            [_, relief] if !body.same(*relief, 0.0) => Some(-relief),
            _ => return None,
        };
        Some(WallEnd { station, relief })
    };
    match (read(axis), read(scale(axis, -1.0))) {
        (Some(end), None) | (None, Some(end)) => Some(end),
        _ => None,
    }
}

/// The diameter of a cylinder around the crossing, normal to both bend axes.
fn round_diameter(
    body: &FlangeBody,
    cylinder: &CoaxialCylinders,
    crossing: [f64; 3],
    first: &CoaxialCylinders,
    second: &CoaxialCylinders,
) -> Option<f64> {
    let &[radius] = cylinder.radii.as_slice() else {
        return None;
    };
    (parallel(cylinder.axis, cross(first.axis, second.axis))
        && body.same(line_distance(crossing, cylinder.point, cylinder.axis), 0.0))
    .then_some(2.0 * radius)
}
