// SPDX-License-Identifier: Apache-2.0
//! Agreement of the points of a linear dimension with its axis and its
//! parameter (`alibre.md` §4.2).

use crate::history::Vec2;

/// The distance, in millimetres, within which the points hold a relation: the
/// linear tolerance that the header of the body states.
const HOLDS_WITHIN_MM: f64 = 1e-5;

/// What the first two points, the feet, state against the direction of the
/// dimension axis and the length that the dimension measures.
fn feet(points: &[Vec2; 3], direction: Option<Vec2>, length: Option<f64>) -> &'static str {
    let Some([x, y]) = direction else {
        return "the dimension axis is not read";
    };
    let Some(length) = length else {
        return "the parameter is no length, so the two feet are not compared";
    };
    let [[ax, ay], [bx, by], _] = *points;
    let along = (bx - ax) * x + (by - ay) * y;
    let across = (bx - ax) * y - (by - ay) * x;
    if across.abs() <= HOLDS_WITHIN_MM && (along.abs() - length.abs()).abs() <= HOLDS_WITHIN_MM {
        "the two feet lie the value of the parameter apart along the dimension axis"
    } else {
        "the two feet do not lie the value of the parameter apart along the dimension axis"
    }
}

/// What the third point states against the feet.
fn third(points: &[Vec2; 3], direction: Option<Vec2>) -> &'static str {
    let Some([x, y]) = direction else {
        return "the place of the third point is not compared";
    };
    let [[ax, ay], [bx, by], [cx, cy]] = *points;
    let off = (cx - f64::midpoint(ax, bx)) * x + (cy - f64::midpoint(ay, by)) * y;
    if off.abs() <= HOLDS_WITHIN_MM {
        "the third point lies over the middle of the feet"
    } else {
        "the third point does not lie over the middle of the feet"
    }
}

/// The relations of the points, in millimetres, of a dimension along the unit
/// `direction` of its axis. `length` is the value of a length parameter.
pub(crate) fn describe(points: &[Vec2; 3], direction: Option<Vec2>, length: Option<f64>) -> String {
    format!(
        "{}, and {}",
        feet(points, direction, length),
        third(points, direction)
    )
}

#[cfg(test)]
mod tests;
