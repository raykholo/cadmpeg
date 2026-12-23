// SPDX-License-Identifier: Apache-2.0
//! Minimum distances to round sketch curves (§6.1).

use cadmpeg_ir::math::Point2;

use super::{locus_position, Locus, SolvedEntity, SolvedGeometry};

/// How far the solved curves can lie from a stated distance, in millimetres.
const DISTANCE_TOLERANCE_MM: f64 = 1e-6;

/// A point, or a circle with the angles of an arc of it.
enum Round {
    Point(Point2),
    Circle {
        center: Point2,
        radius: f64,
        arc: Option<[f64; 2]>,
    },
}

fn round(locus: &Locus, entities: &[SolvedEntity]) -> Option<Round> {
    if let Ok(point) = locus_position(locus, entities) {
        return Some(Round::Point(point));
    }
    match entities
        .iter()
        .find(|entity| entity.id == locus.entity)?
        .geometry
    {
        SolvedGeometry::Circle { center, radius } => Some(Round::Circle {
            center,
            radius,
            arc: None,
        }),
        SolvedGeometry::Arc {
            center,
            radius,
            start_angle,
            end_angle,
        } => Some(Round::Circle {
            center,
            radius,
            arc: Some([start_angle, end_angle]),
        }),
        _ => None,
    }
}

/// Whether `stated` is the minimum distance between a point and a circle, a
/// point and an arc whose nearest point lies on the arc, or two circles.
pub(super) fn measures(
    first: &Locus,
    second: &Locus,
    stated: Option<f64>,
    entities: &[SolvedEntity],
) -> bool {
    let (Some(stated), Some(first), Some(second)) =
        (stated, round(first, entities), round(second, entities))
    else {
        return false;
    };
    let apart = |a: Point2, b: Point2| (a.u - b.u).hypot(a.v - b.v);
    let measured = match (first, second) {
        (
            Round::Point(point),
            Round::Circle {
                center,
                radius,
                arc,
            },
        )
        | (
            Round::Circle {
                center,
                radius,
                arc,
            },
            Round::Point(point),
        ) => {
            let from_center = apart(point, center);
            // Each point of the circle is nearest to its center.
            if from_center <= DISTANCE_TOLERANCE_MM {
                return false;
            }
            let outside_arc = arc.is_some_and(|[start, end]| {
                let angle = (point.v - center.v).atan2(point.u - center.u);
                (angle - start).rem_euclid(std::f64::consts::TAU) > end - start
            });
            if outside_arc {
                return false;
            }
            (from_center - radius).abs()
        }
        (
            Round::Circle {
                center,
                radius,
                arc: None,
            },
            Round::Circle {
                center: other,
                radius: size,
                arc: None,
            },
        ) => {
            let between = apart(center, other);
            (between - radius - size).max((radius - size).abs() - between)
        }
        _ => return false,
    };
    measured > DISTANCE_TOLERANCE_MM && (measured - stated).abs() <= DISTANCE_TOLERANCE_MM
}
