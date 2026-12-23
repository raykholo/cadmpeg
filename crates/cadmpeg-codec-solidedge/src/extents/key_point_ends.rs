// SPDX-License-Identifier: Apache-2.0
//! The position of a key point from the profile plane, and the ends of a
//! key-point extent to both sides on the stored walls
//! (`docs/formats/solidedge.md` §6.2).

use std::collections::BTreeMap;

use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::units::FinitePoint3;

use super::{real_at, vector, ModelArc, ProfileRun, MM_PER_M};
use crate::layout::key_point_extent;
use crate::psm::Object;

/// Agreement of a stored point with a computed one, in millimetres.
const EPS_STORED_POINT: f64 = 1e-5;
/// Agreement of a stored unit direction with the profile normal.
const EPS_DIRECTION: f64 = 1e-6;

/// The signed distance of `point` from the plane of `frame`, along its normal.
pub(super) fn distance(frame: &FrameValue, point: FinitePoint3) -> f64 {
    let (origin, point) = (frame.origin.get(), point.get());
    Vector3::from(frame.z_axis).dot(Vector3::new(
        point.x - origin.x,
        point.y - origin.y,
        point.z - origin.z,
    ))
}

/// Whether the depth and the direction of the key-point object `extent` state
/// a point at the signed `distance` from the plane of `frame`.
pub(super) fn is_repeated(extent: &Object<'_>, frame: &FrameValue, distance: f64) -> bool {
    let (Ok(depth), Ok(direction)) = (
        real_at(extent, key_point_extent::DEPTH, "key point depth"),
        vector(extent, key_point_extent::DIRECTION),
    ) else {
        return false;
    };
    let towards = Vector3::from(frame.z_axis).scale(distance.signum());
    (depth * MM_PER_M - distance.abs()).abs() <= EPS_STORED_POINT
        && (direction - towards).norm() <= EPS_DIRECTION
}

/// The ends of the profile sweep at which each swept wall has a stored
/// vertex.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum StoredEnds {
    /// The end at the key point and the opposite end at the same distance.
    Both,
    /// Only the end at the key point.
    KeyPoint,
    /// Only the opposite end.
    Opposite,
    /// Neither end, or the test has no wall or no distance to use.
    Neither,
}

impl StoredEnds {
    /// What the stored vertices show, as text of a loss.
    pub(super) fn finding(self) -> &'static str {
        match self {
            Self::Both => {
                "each profile wall has a stored vertex at the key point distance on both sides"
            }
            Self::KeyPoint => {
                "each profile wall has a stored vertex at the key point distance only on the side of the key point"
            }
            Self::Opposite => {
                "each profile wall has a stored vertex at the key point distance only on the side opposite to the key point"
            }
            Self::Neither => "the stored vertices do not show either end of the extent",
        }
    }
}

/// Whether `at` lies on the segment from `start` to `end`.
fn on_line(start: Vector3, end: Vector3, at: Vector3) -> bool {
    let along = end - start;
    let length = along.norm();
    if length <= EPS_STORED_POINT {
        return false;
    }
    let unit = along.scale(1.0 / length);
    let run = (at - start).dot(unit);
    (-EPS_STORED_POINT..=length + EPS_STORED_POINT).contains(&run)
        && (at - start - unit.scale(run)).norm() <= EPS_STORED_POINT
}

/// Whether `at` lies on `arc`.
fn on_arc(arc: &ModelArc, at: Vector3) -> bool {
    let radial = at - arc.centre;
    let angle = radial.dot(arc.v).atan2(radial.dot(arc.u));
    let turned = (angle - arc.start).rem_euclid(std::f64::consts::TAU);
    let near = |t: f64| (arc.at(t) - at).norm() <= EPS_STORED_POINT;
    (turned <= arc.sweep && near(angle)) || near(arc.start) || near(arc.start + arc.sweep)
}

/// The line ends, two for each line, and the arcs of one profile.
type Walls<'a> = (&'a [Vector3], &'a [ModelArc]);

/// Test the walls that `profiles` sweep along the unit vector `normal`: each
/// line and arc needs one of `vertices` at `distance`, or at `-distance`.
fn ends(
    profiles: &[Walls<'_>],
    normal: Vector3,
    distance: f64,
    vertices: &[Vector3],
) -> StoredEnds {
    let empty = profiles
        .iter()
        .all(|(lines, arcs)| lines.is_empty() && arcs.is_empty());
    if empty || distance.abs() <= EPS_STORED_POINT {
        return StoredEnds::Neither;
    }
    let held = |offset: f64| {
        let foot = vertices
            .iter()
            .map(|vertex| *vertex - normal.scale(offset))
            .collect::<Vec<_>>();
        profiles.iter().all(|(lines, arcs)| {
            lines
                .chunks_exact(2)
                .all(|line| foot.iter().any(|at| on_line(line[0], line[1], *at)))
                && arcs
                    .iter()
                    .all(|arc| foot.iter().any(|at| on_arc(arc, *at)))
        })
    };
    match (held(distance), held(-distance)) {
        (true, true) => StoredEnds::Both,
        (true, false) => StoredEnds::KeyPoint,
        (false, true) => StoredEnds::Opposite,
        (false, false) => StoredEnds::Neither,
    }
}

/// The ends of the sweep of the profiles of `run` to `point` and to the same
/// distance on the other side that the stored vertices hold.
pub(super) fn stored_ends(ir: &CadIr, run: &ProfileRun<'_>, point: FinitePoint3) -> StoredEnds {
    let Some(first) = run
        .geometry
        .first()
        .filter(|_| run.geometry.len() == run.stored)
    else {
        return StoredEnds::Neither;
    };
    let positions = ir
        .geometry
        .points
        .iter()
        .map(|point| (&point.id, point.position()))
        .collect::<BTreeMap<_, _>>();
    let height = distance(&first.frame, point);
    let vertices = ir
        .geometry
        .vertices
        .iter()
        .filter_map(|vertex| positions.get(&vertex.point))
        .filter(|at| (distance(&first.frame, **at).abs() - height.abs()).abs() <= EPS_STORED_POINT)
        .map(|at| {
            let at = at.get();
            Vector3::new(at.x, at.y, at.z)
        })
        .collect::<Vec<_>>();
    let walls = run
        .geometry
        .iter()
        .map(|profile| (profile.points.as_slice(), profile.arcs.as_slice()))
        .collect::<Vec<_>>();
    ends(&walls, Vector3::from(first.frame.z_axis), height, &vertices)
}

#[cfg(test)]
mod tests {
    use super::{ends, on_arc, on_line, ModelArc, StoredEnds};
    use cadmpeg_ir::math::Vector3;
    use std::f64::consts::{FRAC_PI_2, PI, TAU};

    const NO_ARC: &[ModelArc] = &[];

    /// The line ends of a square of side 10 mm on the plane `x` = 2 mm.
    fn square() -> Vec<Vector3> {
        let corners =
            [(0.0, 0.0), (10.0, 0.0), (10.0, 10.0), (0.0, 10.0)].map(|(y, z)| at(2.0, y, z));
        (0..4)
            .flat_map(|index| [corners[index], corners[(index + 1) % 4]])
            .collect()
    }

    fn at(x: f64, y: f64, z: f64) -> Vector3 {
        Vector3::new(x, y, z)
    }

    #[test]
    fn an_end_is_held_when_each_wall_has_a_vertex_there() {
        // Two opposite corners lie on all four walls.
        let end = |x: f64| [at(x, 0.0, 0.0), at(x, 10.0, 10.0)];
        let (near, far) = (end(-3.0), end(7.0));
        let square = square();
        let test = |vertices: &[Vector3]| {
            ends(
                &[(square.as_slice(), NO_ARC)],
                at(1.0, 0.0, 0.0),
                -5.0,
                vertices,
            )
        };
        assert_eq!(test(&[near, far].concat()), StoredEnds::Both);
        assert_eq!(test(&near), StoredEnds::KeyPoint);
        assert_eq!(test(&far), StoredEnds::Opposite);
        assert_eq!(test(&near[..1]), StoredEnds::Neither);
        assert_eq!(test(&end(6.0)), StoredEnds::Neither);
    }

    #[test]
    fn a_profile_without_walls_or_distance_shows_no_end() {
        let normal = at(1.0, 0.0, 0.0);
        let square = square();
        assert_eq!(
            ends(&[(&square[..0], NO_ARC)], normal, 5.0, &square),
            StoredEnds::Neither
        );
        assert_eq!(
            ends(&[(square.as_slice(), NO_ARC)], normal, 0.0, &square),
            StoredEnds::Neither
        );
    }

    #[test]
    fn a_line_holds_only_the_points_between_its_ends() {
        let start = Vector3::new(2.0, 0.0, 0.0);
        let end = Vector3::new(2.0, 10.0, 0.0);
        for y in [0.0, 4.0, 10.0] {
            assert!(on_line(start, end, Vector3::new(2.0, y, 0.0)));
        }
        for at in [
            Vector3::new(2.0, 11.0, 0.0),
            Vector3::new(2.0, -1.0, 0.0),
            Vector3::new(2.1, 4.0, 0.0),
            Vector3::new(2.0, 4.0, 1.0),
        ] {
            assert!(!on_line(start, end, at));
        }
    }

    #[test]
    fn an_arc_holds_only_the_points_in_its_sweep() {
        let arc = |start: f64, sweep: f64| ModelArc {
            centre: Vector3::new(1.0, 0.0, 0.0),
            u: Vector3::new(5.0, 0.0, 0.0),
            v: Vector3::new(0.0, 5.0, 0.0),
            start,
            sweep,
        };
        let (top, bottom) = (Vector3::new(1.0, 5.0, 0.0), Vector3::new(1.0, -5.0, 0.0));
        assert!(on_arc(&arc(0.0, PI), top));
        assert!(!on_arc(&arc(0.0, PI), bottom));
        assert!(on_arc(&arc(0.0, TAU), bottom));
        assert!(on_arc(&arc(FRAC_PI_2, PI), top));
        assert!(!on_arc(&arc(0.0, TAU), Vector3::new(1.0, 4.0, 0.0)));
    }
}
