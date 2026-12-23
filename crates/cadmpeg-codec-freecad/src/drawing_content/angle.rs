// SPDX-License-Identifier: Apache-2.0
//! The angle that two saved lines, or three saved points, state.

use super::reference::{near, POINT_TOLERANCE};

/// Unit directions whose cross or dot product is within this of zero are
/// parallel or perpendicular (`Precision::Angular`).
const ANGULAR_TOLERANCE: f64 = 1.0e-12;

/// An angle in radians, its vertex, and a point on each of its two arms.
#[derive(Debug, Clone, Copy)]
pub(super) struct Angle {
    pub(super) value: f64,
    pub(super) apex: [f64; 2],
    pub(super) arms: [[f64; 2]; 2],
}

fn difference(to: [f64; 2], from: [f64; 2]) -> [f64; 2] {
    [to[0] - from[0], to[1] - from[1]]
}

fn cross(first: [f64; 2], second: [f64; 2]) -> f64 {
    first[0] * second[1] - first[1] * second[0]
}

fn dot(first: [f64; 2], second: [f64; 2]) -> f64 {
    first[0] * second[0] + first[1] * second[1]
}

fn unit(vector: [f64; 2]) -> Option<[f64; 2]> {
    let length = vector[0].hypot(vector[1]);
    (length.is_finite() && length > POINT_TOLERANCE)
        .then(|| [vector[0] / length, vector[1] / length])
}

/// A segment's ends are equally far from where the lines meet, so either side
/// of it could be the arm of the angle.
#[derive(Debug, PartialEq, Eq)]
pub(super) struct EquallyFar;

/// The angle between two segments, at the point where their lines meet. Each
/// arm runs from that point to the end of its segment that is farther from it,
/// which the arm's anchor is. A segment whose ends are equally far states no
/// arm, except where the lines are perpendicular and either end gives the same
/// angle. Parallel lines and a segment of no length give no angle.
pub(super) fn between_lines(
    first: [[f64; 2]; 2],
    second: [[f64; 2]; 2],
) -> Result<Option<Angle>, EquallyFar> {
    let (Some(first_direction), Some(second_direction)) = (
        unit(difference(first[1], first[0])),
        unit(difference(second[1], second[0])),
    ) else {
        return Ok(None);
    };
    let directions = [first_direction, second_direction];
    let sine = cross(directions[0], directions[1]);
    if !sine.is_finite() || sine.abs() <= ANGULAR_TOLERANCE {
        return Ok(None);
    }
    let along = cross(difference(second[0], first[0]), directions[1]) / sine;
    let apex = [
        first[0][0] + directions[0][0] * along,
        first[0][1] + directions[0][1] * along,
    ];
    let perpendicular = dot(directions[0], directions[1]).abs() <= ANGULAR_TOLERANCE;
    let arm = |ends: [[f64; 2]; 2], direction: [f64; 2]| {
        let [start, end] = ends.map(|point| {
            let [x, y] = difference(point, apex);
            x.hypot(y)
        });
        if (start - end).abs() <= POINT_TOLERANCE && !perpendicular {
            return Err(EquallyFar);
        }
        let far = if start > end { ends[0] } else { ends[1] };
        let sense = dot(difference(far, apex), direction).signum();
        Ok((far, [direction[0] * sense, direction[1] * sense]))
    };
    let (first_end, first_arm) = arm(first, directions[0])?;
    let (second_end, second_arm) = arm(second, directions[1])?;
    Ok(Some(Angle {
        value: cross(first_arm, second_arm)
            .abs()
            .atan2(dot(first_arm, second_arm)),
        apex,
        arms: [first_end, second_end],
    }))
}

/// The angle at the second of three points, between the first and the third.
pub(super) fn at_point([first, apex, third]: [[f64; 2]; 3]) -> Option<Angle> {
    if near(first, apex) || near(third, apex) {
        return None;
    }
    let first_arm = unit(difference(first, apex))?;
    let second_arm = unit(difference(third, apex))?;
    Some(Angle {
        value: cross(first_arm, second_arm)
            .abs()
            .atan2(dot(first_arm, second_arm)),
        apex,
        arms: [first, third],
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    // The segments and the values that `FreeCAD` 26.3 states for them.
    fn degrees(first: [[f64; 2]; 2], second: [[f64; 2]; 2]) -> Option<f64> {
        between_lines(first, second)
            .unwrap()
            .map(|angle| angle.value.to_degrees())
    }

    fn assert_degrees(first: [[f64; 2]; 2], second: [[f64; 2]; 2], expected: f64) {
        let reversed = |[start, end]: [[f64; 2]; 2]| [end, start];
        for (first, second) in [
            (first, second),
            (second, first),
            (reversed(first), second),
            (first, reversed(second)),
        ] {
            let value = degrees(first, second).unwrap();
            assert!((value - expected).abs() < 1.0e-9, "{value} {expected}");
        }
    }

    #[test]
    fn each_arm_runs_to_the_far_end_of_its_segment() {
        let level = [[0.0, 0.0], [10.0, 0.0]];
        // The lines meet between the two segments.
        assert_degrees(level, [[20.0, 5.0], [30.0, 15.0]], 135.0);
        // The lines meet to the left of both segments.
        assert_degrees(
            [[20.0, 0.0], [30.0, 0.0]],
            [[20.0, 5.0], [30.0, 15.0]],
            45.0,
        );
        // Segments that cross take the longer side of each.
        let rising = [[-1.0, -1.0], [8.0, 8.0]];
        assert_degrees([[-2.0, 0.0], [20.0, 0.0]], rising, 45.0);
        assert_degrees([[-20.0, 0.0], [2.0, 0.0]], rising, 135.0);
    }

    #[test]
    fn the_anchors_and_the_vertex_follow_the_arms() {
        let angle = between_lines([[0.0, 0.0], [10.0, 0.0]], [[20.0, 5.0], [30.0, 15.0]])
            .unwrap()
            .unwrap();
        assert_eq!(angle.apex, [15.0, 0.0]);
        assert_eq!(angle.arms, [[0.0, 0.0], [30.0, 15.0]]);
    }

    #[test]
    fn segments_that_state_no_one_angle_give_none() {
        let level = [[-10.0, 0.0], [10.0, 0.0]];
        assert_eq!(degrees(level, [[0.0, 5.0], [10.0, 5.0]]), None);
        assert_eq!(degrees(level, [[0.0, 5.0], [0.0, 5.0]]), None);
        // The lines meet at the middle of `level`, so either side is as long.
        assert_eq!(
            between_lines(level, [[0.0, 0.0], [8.0, 8.0]]).unwrap_err(),
            EquallyFar
        );
        // At a right angle both sides give the same value.
        assert_eq!(degrees(level, [[0.0, 0.0], [0.0, 8.0]]), Some(90.0));
    }

    #[test]
    fn three_points_give_the_angle_at_the_second() {
        let angle = at_point([[10.0, 0.0], [0.0, 0.0], [-10.0, 10.0]]).unwrap();
        assert!((angle.value.to_degrees() - 135.0).abs() < 1.0e-9);
        assert_eq!(angle.apex, [0.0, 0.0]);
        assert_eq!(angle.arms, [[10.0, 0.0], [-10.0, 10.0]]);
        assert!(at_point([[0.0, 0.0], [0.0, 0.0], [1.0, 0.0]]).is_none());
    }
}
