// SPDX-License-Identifier: Apache-2.0
//! The proof that a hole depth measured from the sketch plane equals a depth
//! measured from the part (§6.4).

use serde_json::Value;

use super::{cross, sub, unit, vector, State, PROFILE_NORMAL_PARALLEL_TOLERANCE};
use super::{PROFILE_PLANE_OFFSET_TOLERANCE_MM, ROWS_PER_FACE};
use crate::reader::sketch::SketchFrame;
use crate::reader::{number, rows, text, Mapping};

/// The distance within which two stored boundary ends are one vertex, and a
/// point lies on a boundary, in millimetres.
const BOUNDARY_TOLERANCE_MM: f64 = 1e-5;

/// Ray angles in radians. A ray that meets a vertex or touches a circle gives
/// no crossing count, so the next angle is tried.
const RAY_ANGLES: [f64; 4] = [0.5, 1.7, 2.9, 4.3];

/// The reason that the stored state does not show a hole point on a face.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(in crate::reader) enum StartGap {
    NoFace,
    Outside,
    Boundary,
    Facing,
}

/// A point of a face chart.
type Chart = [f64; 2];

#[derive(Debug, Clone, Copy)]
enum Boundary {
    Line(Chart, Chart),
    Circle {
        center: Chart,
        radius: f64,
        /// The two ends and an interior point; absent for a full circle.
        arc: Option<(Chart, Chart, Chart)>,
    },
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a[0] * b[0] + a[1] * b[1] + a[2] * b[2]
}

fn length([x, y]: Chart) -> f64 {
    x.hypot(y)
}

fn minus([ax, ay]: Chart, [bx, by]: Chart) -> Chart {
    [ax - bx, ay - by]
}

/// The side of the chord from `start` to `end` on which `point` lies.
fn side(start: Chart, end: Chart, point: Chart) -> f64 {
    let [cx, cy] = minus(end, start);
    let [px, py] = minus(point, start);
    cx * py - cy * px
}

impl Boundary {
    /// This piece in the chart whose origin is `at`.
    fn seen_from(self, at: Chart) -> Self {
        match self {
            Self::Line(start, end) => Self::Line(minus(start, at), minus(end, at)),
            Self::Circle {
                center,
                radius,
                arc,
            } => Self::Circle {
                center: minus(center, at),
                radius,
                arc: arc
                    .map(|(start, mid, end)| (minus(start, at), minus(mid, at), minus(end, at))),
            },
        }
    }

    fn ends(self) -> Option<(Chart, Chart)> {
        match self {
            Self::Line(start, end) => Some((start, end)),
            Self::Circle { arc, .. } => arc.map(|(start, _, end)| (start, end)),
        }
    }

    /// Whether the chart origin lies on this boundary piece.
    fn holds_origin(self) -> bool {
        match self {
            Self::Line(start, end) => {
                let chord = minus(end, start);
                let square = chord[0] * chord[0] + chord[1] * chord[1];
                let t = if square > 0.0 {
                    (-(start[0] * chord[0] + start[1] * chord[1]) / square).clamp(0.0, 1.0)
                } else {
                    0.0
                };
                length([start[0] + t * chord[0], start[1] + t * chord[1]]) <= BOUNDARY_TOLERANCE_MM
            }
            Self::Circle {
                center,
                radius,
                arc,
            } => {
                if (length(center) - radius).abs() > BOUNDARY_TOLERANCE_MM {
                    return false;
                }
                arc.is_none_or(|(start, mid, end)| {
                    length(start) <= BOUNDARY_TOLERANCE_MM
                        || length(end) <= BOUNDARY_TOLERANCE_MM
                        || side(start, end, [0.0, 0.0]) * side(start, end, mid) > 0.0
                })
            }
        }
    }

    /// The crossings of this piece with the ray from the origin along `angle`,
    /// or `None` where the ray gives no count.
    fn crossings(self, angle: f64) -> Option<usize> {
        let (sin, cos) = angle.sin_cos();
        let turn = |[x, y]: Chart| [x * cos + y * sin, y * cos - x * sin];
        if let Some((start, end)) = self.ends() {
            if [start, end]
                .into_iter()
                .any(|point| turn(point)[1].abs() <= BOUNDARY_TOLERANCE_MM)
            {
                return None;
            }
        }
        match self {
            Self::Line(start, end) => {
                let (a, b) = (turn(start), turn(end));
                if (a[1] > 0.0) == (b[1] > 0.0) {
                    return Some(0);
                }
                let x = a[0] - a[1] * (b[0] - a[0]) / (b[1] - a[1]);
                Some(usize::from(x > 0.0))
            }
            Self::Circle {
                center,
                radius,
                arc,
            } => {
                let [cx, cy] = turn(center);
                if (cy.abs() - radius).abs() <= BOUNDARY_TOLERANCE_MM {
                    return None;
                }
                if cy.abs() > radius {
                    return Some(0);
                }
                let half = (radius * radius - cy * cy).sqrt();
                Some(
                    [cx - half, cx + half]
                        .into_iter()
                        .filter(|x| *x > 0.0)
                        .filter(|x| {
                            arc.is_none_or(|(start, mid, end)| {
                                let (start, end) = (turn(start), turn(end));
                                side(start, end, [*x, 0.0]) * side(start, end, turn(mid)) > 0.0
                            })
                        })
                        .count(),
                )
            }
        }
    }
}

/// Whether each loop end meets an even number of ends of its loop.
fn closed(pieces: &[Boundary]) -> bool {
    let mut ends: Vec<Chart> = pieces
        .iter()
        .filter_map(|piece| piece.ends())
        .flat_map(|(start, end)| [start, end])
        .collect();
    ends.sort_by(|[a, _], [b, _]| a.total_cmp(b));
    let mut first = 0;
    ends.iter().all(|end| {
        let passed = ends
            .iter()
            .skip(first)
            .take_while(|other| end[0] - other[0] > BOUNDARY_TOLERANCE_MM)
            .count();
        let Some(next) = first.checked_add(passed) else {
            return false;
        };
        first = next;
        ends.iter()
            .skip(first)
            .take_while(|other| other[0] - end[0] <= BOUNDARY_TOLERANCE_MM)
            .filter(|other| length(minus(**other, *end)) <= BOUNDARY_TOLERANCE_MM)
            .count()
            % 2
            == 0
    })
}

/// Whether the chart point `at` lies strictly inside the loops `pieces`.
fn holds(pieces: &[Boundary], at: Chart) -> Mapping<bool> {
    let pieces: Vec<_> = pieces.iter().map(|piece| piece.seen_from(at)).collect();
    if pieces.iter().any(|piece| piece.holds_origin()) {
        return Ok(false);
    }
    RAY_ANGLES
        .into_iter()
        .find_map(|angle| {
            pieces.iter().try_fold(0usize, |count, piece| {
                count.checked_add(piece.crossings(angle)?)
            })
        })
        .map(|count| count % 2 == 1)
        .ok_or_else(|| "no ray gives a crossing count".into())
}

impl State {
    /// One boundary edge of a planar face in the chart with origin `origin`.
    fn boundary_piece(
        &self,
        edge: &str,
        origin: [f64; 3],
        normal: [f64; 3],
        axes: [[f64; 3]; 2],
    ) -> Mapping<Boundary> {
        let edge = self.edges.get(edge).ok_or("a boundary edge is missing")?;
        let curve = edge.get("curve").ok_or("a boundary curve is missing")?;
        let geometry = edge
            .get("geometry")
            .ok_or("a boundary interval is missing")?;
        let chart = |position: [f64; 3]| -> Mapping<Chart> {
            let offset = sub(position, origin);
            if dot(offset, normal).abs() > BOUNDARY_TOLERANCE_MM {
                return Err("a boundary edge leaves the face plane".into());
            }
            Ok([dot(offset, axes[0]), dot(offset, axes[1])])
        };
        let stored = |key: &str| -> Mapping<Chart> {
            chart(vector(
                geometry.get(key).ok_or("a boundary point is missing")?,
                1000.0,
            )?)
        };
        let (start, end) = (stored("startPoint")?, stored("endPoint")?);
        match text(curve, "type")? {
            "LINE" => Ok(Boundary::Line(start, end)),
            "CIRCLE" => {
                let center = chart(vector(
                    curve.get("origin").ok_or("a circle center is missing")?,
                    1000.0,
                )?)?;
                let radius = number(curve, "radius")? * 1000.0;
                let arc = if length(minus(start, end)) <= BOUNDARY_TOLERANCE_MM {
                    None
                } else {
                    Some((start, stored("midPoint")?, end))
                };
                let off_circle = [start, end]
                    .into_iter()
                    .chain(arc.map(|(_, mid, _)| mid))
                    .any(|p| (length(minus(p, center)) - radius).abs() > BOUNDARY_TOLERANCE_MM);
                if off_circle {
                    return Err("a boundary arc leaves its circle".into());
                }
                Ok(Boundary::Circle {
                    center,
                    radius,
                    arc,
                })
            }
            _ => Err("a boundary curve is neither a line nor a circle".into()),
        }
    }

    /// The closed loops of the planar face `face` in the chart with origin `origin`.
    fn face_boundary(
        &self,
        face: &Value,
        origin: [f64; 3],
        normal: [f64; 3],
        axes: [[f64; 3]; 2],
    ) -> Mapping<Vec<Boundary>> {
        let mut pieces = Vec::new();
        for lp in rows(face, "loops")? {
            let coedges = rows(lp, "coedges")?;
            if pieces
                .len()
                .checked_add(coedges.len())
                .is_none_or(|count| count > ROWS_PER_FACE)
            {
                return Err("a face boundary exceeds the edge limit".into());
            }
            let ring = coedges
                .iter()
                .map(|coedge| self.boundary_piece(text(coedge, "edgeId")?, origin, normal, axes))
                .collect::<Mapping<Vec<_>>>()?;
            if ring.is_empty() || !closed(&ring) {
                return Err("a face loop is not closed".into());
            }
            pieces.extend(ring);
        }
        if pieces.is_empty() {
            return Err("the face states no boundary".into());
        }
        Ok(pieces)
    }

    /// Proves that every point lies inside a planar face of a live solid body
    /// that lies in the plane of `frame` and faces against `drill`. `scope`
    /// names the bodies the hole cuts; an empty scope admits every body.
    pub(in crate::reader) fn holds_sketch_start(
        &self,
        frame: SketchFrame,
        points: &[[f64; 3]],
        drill: [f64; 3],
        scope: &[&str],
    ) -> Result<(), StartGap> {
        let (Ok(normal), Ok(u)) = (unit(frame.normal), unit(frame.u_axis)) else {
            return Err(StartGap::NoFace);
        };
        let axes = [u, cross(normal, u)];
        let coplanar: Vec<_> = self
            .input
            .faces
            .iter()
            .filter(|sample| {
                sample.planar
                    && self
                        .solid_faces
                        .get(&sample.face)
                        .is_some_and(|body| scope.is_empty() || scope.contains(&body.as_str()))
                    && cross(sample.direction, normal)
                        .into_iter()
                        .all(|v| v.abs() <= PROFILE_NORMAL_PARALLEL_TOLERANCE)
                    && dot(sub(sample.origin, frame.origin), normal).abs()
                        <= PROFILE_PLANE_OFFSET_TOLERANCE_MM
            })
            .filter_map(|sample| {
                let face = self.faces.get(&sample.face)?;
                let boundary = self.face_boundary(face, frame.origin, normal, axes);
                Some((sample, boundary))
            })
            .collect();
        if coplanar.is_empty() {
            return Err(StartGap::NoFace);
        }
        for &point in points {
            let offset = sub(point, frame.origin);
            let at = axes.map(|axis| dot(offset, axis));
            let mut gap = StartGap::Outside;
            let proven = coplanar.iter().any(|(sample, boundary)| {
                let inside = boundary
                    .as_ref()
                    .map_err(Clone::clone)
                    .and_then(|pieces| holds(pieces, at));
                match inside {
                    Ok(false) => false,
                    Ok(true) => {
                        let against = self.face_sense(&sample.face).is_some_and(|forward| {
                            let sense = if forward { 1.0 } else { -1.0 };
                            sense * dot(sample.direction, drill) < 0.0
                        });
                        if !against {
                            gap = StartGap::Facing;
                        }
                        against
                    }
                    Err(_) => {
                        if gap == StartGap::Outside {
                            gap = StartGap::Boundary;
                        }
                        false
                    }
                }
            });
            if !proven {
                return Err(gap);
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use cadmpeg_core::json;
    use serde_json::Value;

    use super::State;

    fn metres(x: f64, y: f64) -> Value {
        json!({"x":x / 1000.0,"y":y / 1000.0,"z":0.0})
    }

    /// The upper half of the disk of radius 10 about the origin.
    fn half_disk() -> (State, Value) {
        let ends = |start: Value, mid: Value, end: Value| json!({"startPoint":start,"midPoint":mid,"endPoint":end});
        let edges = vec![
            json!({"id":"arc",
                "curve":{"type":"CIRCLE","origin":metres(0.0, 0.0),"radius":0.01},
                "geometry":ends(metres(10.0, 0.0), metres(0.0, 10.0), metres(-10.0, 0.0))}),
            json!({"id":"chord","curve":{"type":"LINE"},
                "geometry":ends(metres(-10.0, 0.0), metres(0.0, 0.0), metres(10.0, 0.0))}),
        ];
        let face = json!({"id":"face","loops":[{"coedges":[{"edgeId":"arc"},{"edgeId":"chord"}]}]});
        (State::testing_faces(vec![face.clone()], edges), face)
    }

    #[test]
    fn a_point_is_inside_only_on_the_arc_side_of_the_chord() {
        let (state, face) = half_disk();
        let boundary = state
            .face_boundary(
                &face,
                [1.0, 2.0, 0.0],
                [0.0, 0.0, 1.0],
                [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0]],
            )
            .unwrap();
        let holds = |x: f64, y: f64| super::holds(&boundary, [x - 1.0, y - 2.0]);
        assert_eq!(holds(0.0, 5.0), Ok(true));
        assert_eq!(holds(-6.0, 2.0), Ok(true));
        assert_eq!(holds(0.0, -5.0), Ok(false));
        assert_eq!(holds(0.0, 11.0), Ok(false));
        assert_eq!(holds(20.0, 2.0), Ok(false));
        // A point on the boundary is not strictly inside.
        assert_eq!(holds(0.0, 0.0), Ok(false));
        assert_eq!(holds(0.0, 10.0), Ok(false));
    }

    #[test]
    fn an_open_loop_is_not_tested() {
        let (state, mut face) = half_disk();
        face["loops"] = json!([{"coedges":[{"edgeId":"arc"}]}]);
        assert!(state
            .face_boundary(
                &face,
                [0.0, 5.0, 0.0],
                [0.0, 0.0, 1.0],
                [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0]],
            )
            .is_err());
    }
}
