// SPDX-License-Identifier: Apache-2.0
//! Where a line meets a stored cylinder face whose axis does not run along the line.

use std::collections::BTreeMap;
use std::f64::consts::{PI, TAU};

use serde_json::Value;

use super::super::{dot, gap, Plane, NEAR, SQUARE};
use super::{Line, CLEAR};
use crate::reader::topology::{cross, sub, unit, vector};
use crate::reader::{number, rows, text, Mapping};

/// The pieces of a full turn that stand for a circle or a crossing edge.
const PIECES: f64 = 256.0;
/// The most points that one edge takes.
const MOST: usize = 8192;
/// How close, in millimetres, a traced point comes to both surfaces.
const TRACED: f64 = 1e-9;
/// Surfaces whose normals have a product this close to one touch and give no crossing.
const TOUCHING: f64 = 1e-6;
/// The paths along which a face counts its edges: how far each turns, in millimetres, for each
/// millimetre along the axis. Another path serves where one runs through the end of an edge.
const PATHS: [f64; 4] = [0.0, 0.31, -0.23, 0.47];
/// Past this many turns about the axis, roundoff hides where a path meets an edge.
const MOST_TURNS: f64 = 1e6;
/// A path this close to the end of an edge, in radians, runs through it. The stored ends of the
/// edges at one corner can lie this far apart.
const THROUGH: f64 = 1e-4;
const UNTRACED: &str = "an edge of a stored cylinder cannot be followed";

/// A surface that a cylinder face can meet at an edge.
enum Surface {
    Plane(Plane),
    Cylinder(Plane, f64),
}

impl Surface {
    fn new(surface: &Value) -> Mapping<Self> {
        let across = |key: &str| -> Mapping<Plane> {
            let stored = |key: &str| {
                surface
                    .get(key)
                    .ok_or("a stored surface is incomplete".to_owned())
            };
            Plane::across(
                vector(stored("origin")?, 1000.0)?,
                unit(vector(stored(key)?, 1.0)?)?,
            )
        };
        match text(surface, "type")? {
            "PLANE" => across("normal").map(Self::Plane),
            "CYLINDER" => Ok(Self::Cylinder(
                across("axis")?,
                number(surface, "radius")? * 1000.0,
            )),
            kind => Err(format!("a {kind} face has no region reading")),
        }
    }

    /// The distance of `point` from the surface, and the normal there.
    fn off(&self, point: [f64; 3]) -> Mapping<(f64, [f64; 3])> {
        match self {
            Self::Plane(plane) => Ok((plane.height(point), plane.normal)),
            Self::Cylinder(across, radius) => {
                let [x, y] = across.flat(point);
                let out = gap([x, y], [0.0, 0.0]);
                if out <= NEAR {
                    return Err(UNTRACED.into());
                }
                let normal =
                    std::array::from_fn(|axis| (x * across.u[axis] + y * across.v[axis]) / out);
                Ok((out - radius, normal))
            }
        }
    }

    /// The length of a step along an edge of the surface.
    fn step(&self) -> f64 {
        match self {
            Self::Plane(_) => f64::INFINITY,
            Self::Cylinder(_, radius) => radius * TAU / PIECES,
        }
    }
}

fn apart(a: [f64; 3], b: [f64; 3]) -> f64 {
    let way = sub(a, b);
    dot(way, way).sqrt()
}

/// The point of both surfaces beside `point`, and the direction of their crossing there.
fn settle(surfaces: [&Surface; 2], mut point: [f64; 3]) -> Mapping<([f64; 3], [f64; 3])> {
    for _ in 0..16 {
        let [(first, m), (second, n)] = [surfaces[0].off(point)?, surfaces[1].off(point)?];
        let across = dot(m, n);
        let rest = 1.0 - across * across;
        if rest <= TOUCHING {
            return Err(UNTRACED.into());
        }
        if first.abs().max(second.abs()) <= TRACED {
            return Ok((point, unit(cross(m, n))?));
        }
        let a = (across * second - first) / rest;
        let b = (across * first - second) / rest;
        point = std::array::from_fn(|axis| point[axis] + a * m[axis] + b * n[axis]);
    }
    Err(UNTRACED.into())
}

/// Points along the crossing of two surfaces from `start` through `middle` to `end`. The surfaces
/// can touch at the ends, so the way starts in the middle.
fn trace(surfaces: [&Surface; 2], [start, middle, end]: [[f64; 3]; 3]) -> Mapping<Vec<[f64; 3]>> {
    for point in [start, middle, end] {
        for surface in surfaces {
            if surface.off(point)?.0.abs() > NEAR {
                return Err(UNTRACED.into());
            }
        }
    }
    let step = surfaces[0].step().min(surfaces[1].step());
    let near = [start, end].map(|point| apart(point, middle) <= step);
    if near == [true, true] {
        return Ok(vec![start, middle, end]);
    }
    let closed = apart(start, end) <= NEAR;
    if near != [false, false] || !closed && apart(start, end) <= 2.0 * step {
        return Err(UNTRACED.into());
    }
    let leg = |sense: f64| -> Mapping<(bool, Vec<[f64; 3]>)> {
        let mut points = Vec::new();
        let (mut at, mut run) = settle(surfaces, middle)?;
        while points.len() < MOST {
            let ahead = std::array::from_fn(|axis| at[axis] + sense * step * run[axis]);
            (at, run) = settle(surfaces, ahead)?;
            points.push(at);
            if apart(at, start) <= step {
                return Ok((true, points));
            }
            if apart(at, end) <= step {
                return Ok((false, points));
            }
        }
        Err(UNTRACED.into())
    };
    let [(first, back), (second, ahead)] = [leg(-1.0)?, leg(1.0)?];
    if first == second && !closed {
        return Err(UNTRACED.into());
    }
    let [from, to] = if first { [start, end] } else { [end, start] };
    Ok(std::iter::once(from)
        .chain(back.into_iter().rev())
        .chain(std::iter::once(middle))
        .chain(ahead)
        .chain(std::iter::once(to))
        .collect())
}

/// The middle and the half length of the part of a line inside a cylinder; none where it misses.
fn chord(across: &Plane, radius: f64, start: [f64; 3], run: [f64; 3]) -> Option<(f64, f64)> {
    let [x, y] = across.flat(start);
    let [dx, dy] = [dot(run, across.u), dot(run, across.v)];
    let rate = dx * dx + dy * dy;
    if rate <= SQUARE {
        return None;
    }
    let middle = -(x * dx + y * dy) / rate;
    let off = gap([x + middle * dx, y + middle * dy], [0.0, 0.0]);
    (off <= radius).then(|| (middle, ((radius * radius - off * off) / rate).sqrt()))
}

/// An angle between minus half a turn and half a turn.
fn short(angle: f64) -> f64 {
    (angle + PI).rem_euclid(TAU) - PI
}

/// A cylinder face.
pub(super) struct Round {
    across: Plane,
    radius: f64,
    /// Points along each edge: the angle about the axis and the place along it.
    edges: Vec<Vec<[f64; 2]>>,
}

impl Round {
    /// Reads `face`. `beside` gives the surfaces of the faces at each edge.
    pub(super) fn new(
        face: &Value,
        edges: &BTreeMap<&str, &Value>,
        beside: &BTreeMap<&str, Vec<&Value>>,
    ) -> Mapping<Self> {
        let surface = face.get("surface").ok_or("a face states no surface")?;
        let own = Surface::new(surface)?;
        let mut chains = Vec::new();
        for ring in rows(face, "loops")? {
            for coedge in rows(ring, "coedges")? {
                let id = text(coedge, "edgeId")?;
                let edge = edges
                    .get(id)
                    .ok_or("a face lists an edge that its body does not hold")?;
                let others = beside.get(id).map_or(&[][..], Vec::as_slice);
                let mut others = others.iter().filter(|other| **other != surface);
                let other = match (others.next(), others.next()) {
                    (Some(other), None) => Some(*other),
                    _ => None,
                };
                chains.push(chain(edge, &own, other)?);
            }
        }
        let Surface::Cylinder(across, radius) = own else {
            return Err("the face is no cylinder".into());
        };
        Ok(Self {
            across,
            radius,
            edges: chains,
        })
    }

    /// Whether the face holds the point of its cylinder at `angle` and `height`; none where the
    /// point lies too near to an edge.
    fn holds(&self, angle: f64, height: f64) -> Option<bool> {
        for [from, to] in self.pieces() {
            let a = [short(from[0] - angle) * self.radius, from[1] - height];
            let run = [short(to[0] - from[0]) * self.radius, to[1] - from[1]];
            let length = run[0] * run[0] + run[1] * run[1];
            let at = if length > 0.0 {
                (-(a[0] * run[0] + a[1] * run[1]) / length).clamp(0.0, 1.0)
            } else {
                0.0
            };
            if gap([a[0] + at * run[0], a[1] + at * run[1]], [0.0, 0.0]) <= CLEAR {
                return None;
            }
        }
        PATHS
            .into_iter()
            .find_map(|path| self.count(angle, height, path / self.radius))
    }

    fn pieces(&self) -> impl Iterator<Item = [[f64; 2]; 2]> + '_ {
        self.edges.iter().flat_map(|edge| {
            edge.iter()
                .zip(edge.iter().skip(1))
                .map(|(from, to)| [*from, *to])
        })
    }

    /// Whether the path from a point up the axis meets the edges an odd number of times; none where
    /// it runs through the end of one.
    fn count(&self, angle: f64, height: f64, turn: f64) -> Option<bool> {
        let mut odd = false;
        for [from, to] in self.pieces() {
            let start = short(from[0] - angle - turn * (from[1] - height));
            let run = short(to[0] - from[0]) - turn * (to[1] - from[1]);
            if [start, short(start + run)]
                .iter()
                .any(|end| end.abs() <= THROUGH)
            {
                return None;
            }
            // The part of the edge above the point, as the turns about the axis at its ends.
            let [low, high] = [from[1] - height, to[1] - height];
            let turns = |at: f64| (start + at * run) / TAU;
            let level = low / (low - high);
            let above = match (low > 0.0, high > 0.0) {
                (true, true) => [turns(0.0), turns(1.0)],
                (true, false) => [turns(0.0), turns(level)],
                (false, true) => [turns(level), turns(1.0)],
                (false, false) => continue,
            };
            if !above.iter().all(|turn| turn.abs() <= MOST_TURNS) {
                return None;
            }
            // The path meets the edge once at each whole turn between them.
            let met = above[0].max(above[1]).ceil() - above[0].min(above[1]).ceil();
            odd ^= met % 2.0 != 0.0;
        }
        Some(odd)
    }

    /// Adds to `line` the distances from `start` along the unit vector `run` at which it meets the
    /// face, and the parts where the face does not decide that.
    pub(super) fn meet(&self, start: [f64; 3], run: [f64; 3], line: &mut Line) {
        // A line that grazes the cylinder can count as a miss or as two hits.
        let wide = chord(&self.across, self.radius + CLEAR, start, run);
        let Some((middle, wide)) = wide else {
            return;
        };
        let held = |at: f64| {
            let point = std::array::from_fn(|axis| start[axis] + at * run[axis]);
            let [x, y] = self.across.flat(point);
            self.holds(y.atan2(x), self.across.height(point))
        };
        let deep = chord(&self.across, (self.radius - CLEAR).max(0.0), start, run);
        let exact = chord(&self.across, self.radius, start, run).filter(|_| deep.is_some());
        let Some((middle, half)) = exact else {
            if held(middle) != Some(false) {
                line.blind.push([middle - wide, middle + wide]);
            }
            return;
        };
        for at in [middle - half, middle + half] {
            match held(at) {
                Some(true) => line.hits.push(at),
                Some(false) => {}
                None => line.blind.push([at, at]),
            }
        }
    }
}

/// Points along an edge of the cylinder `own`, where it meets the surface `other`.
fn chain(edge: &Value, own: &Surface, other: Option<&Value>) -> Mapping<Vec<[f64; 2]>> {
    let Surface::Cylinder(across, _) = own else {
        return Err("the face is no cylinder".into());
    };
    let at = |key: &str| -> Mapping<[f64; 3]> {
        let stored = edge
            .pointer(&format!("/geometry/{key}"))
            .ok_or("an outline edge states no point")?;
        vector(stored, 1000.0)
    };
    let ends = [at("startPoint")?, at("midPoint")?, at("endPoint")?];
    let place = |point: [f64; 3]| {
        let [x, y] = across.flat(point);
        [y.atan2(x), across.height(point)]
    };
    let [start, middle, end] = ends.map(place);
    match edge.pointer("/curve/type").and_then(Value::as_str) {
        Some("LINE") => Ok(vec![start, end]),
        Some("CIRCLE") => {
            if (middle[1] - start[1]).abs().max((end[1] - start[1]).abs()) > NEAR {
                return Err("a circle of a stored cylinder does not run about its axis".into());
            }
            let turn = |from: f64, to: f64| (to - from).rem_euclid(TAU);
            let whole = turn(start[0], end[0]);
            let sweep = if apart(ends[0], ends[2]) <= NEAR {
                TAU
            } else if turn(start[0], middle[0]) <= whole {
                whole
            } else {
                whole - TAU
            };
            let mut points = vec![start];
            let mut done = TAU / PIECES;
            while done < sweep.abs() {
                points.push([start[0] + done * sweep.signum(), start[1]]);
                done += TAU / PIECES;
            }
            points.push(end);
            Ok(points)
        }
        Some(_) => {
            let other = Surface::new(other.ok_or("an edge does not part two surfaces")?)?;
            Ok(trace([own, &other], ends)?.into_iter().map(place).collect())
        }
        None => Err("an outline edge states no curve".into()),
    }
}

#[cfg(test)]
mod tests {
    use cadmpeg_core::json;

    use super::*;

    const RADIUS: f64 = 5.0;

    fn edge(kind: &str, points: [[f64; 3]; 3]) -> Value {
        let [start, middle, end] = points.map(|point| {
            let [x, y, z] = point.map(|part| part / 1000.0);
            json!({"x": x, "y": y, "z": z})
        });
        json!({"curve": {"type": kind},
            "geometry": {"startPoint": start, "midPoint": middle, "endPoint": end}})
    }

    /// A cylinder about the x axis with the edges `edges`, each beside the surface `other`.
    fn round(edges: &[Value], other: &Value) -> Mapping<Round> {
        let names: Vec<String> = (0..edges.len()).map(|index| format!("E{index}")).collect();
        let surface = json!({"type": "CYLINDER", "radius": RADIUS / 1000.0,
            "origin": {"x": 0.0, "y": 0.0, "z": 0.0}, "axis": {"x": 1.0, "y": 0.0, "z": 0.0}});
        let coedges: Vec<Value> = names.iter().map(|name| json!({"edgeId": name})).collect();
        let face = json!({"surface": surface, "loops": [{"coedges": coedges}]});
        let known = names.iter().map(String::as_str).zip(edges).collect();
        let beside = names
            .iter()
            .map(|name| (name.as_str(), vec![&surface, other]))
            .collect();
        Round::new(&face, &known, &beside)
    }

    fn up(round: &Round, x: f64, y: f64) -> Option<Vec<f64>> {
        let mut line = Line::default();
        round.meet([x, y, 0.0], [0.0, 0.0, 1.0], &mut line);
        line.blind.is_empty().then_some(line.hits)
    }

    fn close(hits: Option<Vec<f64>>, expected: &[f64]) -> bool {
        hits.is_some_and(|hits| {
            hits.len() == expected.len()
                && hits.iter().zip(expected).all(|(a, b)| (a - b).abs() < 1e-9)
        })
    }

    fn plane(normal: [f64; 3]) -> Value {
        let [x, y, z] = normal;
        json!({"type": "PLANE", "origin": {"x": 0.01, "y": 0.0, "z": 0.0},
            "normal": {"x": x, "y": y, "z": z}})
    }

    #[test]
    fn a_line_meets_a_whole_cylinder_twice_between_its_rims_only() {
        let rim = |x| edge("CIRCLE", [[x, 5.0, 0.0], [x, -5.0, 0.0], [x, 5.0, 0.0]]);
        let tube = round(&[rim(0.0), rim(20.0)], &plane([1.0, 0.0, 0.0])).unwrap();
        assert!(close(up(&tube, 10.0, 3.0), &[-4.0, 4.0]));
        assert!(close(up(&tube, 25.0, 3.0), &[]));
        assert!(close(up(&tube, 10.0, 6.0), &[]));
        assert_eq!(up(&tube, 20.0, 3.0), None);
        assert_eq!(up(&tube, 10.0, 5.0), None);
    }

    #[test]
    fn a_line_meets_a_trimmed_cylinder_on_its_own_side_of_a_slanted_edge() {
        // The upper half, from x = 0 to the plane x = 10 + z.
        let edges = [
            edge(
                "CIRCLE",
                [[0.0, 5.0, 0.0], [0.0, 0.0, 5.0], [0.0, -5.0, 0.0]],
            ),
            edge(
                "LINE",
                [[0.0, -5.0, 0.0], [5.0, -5.0, 0.0], [10.0, -5.0, 0.0]],
            ),
            edge(
                "ELLIPSE",
                [[10.0, -5.0, 0.0], [15.0, 0.0, 5.0], [10.0, 5.0, 0.0]],
            ),
            edge("LINE", [[10.0, 5.0, 0.0], [5.0, 5.0, 0.0], [0.0, 5.0, 0.0]]),
        ];
        let half = round(&edges, &plane([1.0, 0.0, -1.0])).unwrap();
        assert!(close(up(&half, 5.0, 3.0), &[4.0]));
        assert!(close(up(&half, 13.9, 3.0), &[4.0]));
        assert!(close(up(&half, 14.1, 3.0), &[]));
        assert_eq!(up(&half, 14.0, 3.0), None);
        // A path that turns too often about the axis counts no edge.
        assert!(half.count(1.0, 5.0, 0.31).is_some());
        assert_eq!(half.count(1.0, 5.0, 1e9), None);
    }

    #[test]
    fn a_hole_through_a_cylinder_is_followed_in_every_division_of_its_edge() {
        let rim = |x| edge("CIRCLE", [[x, 5.0, 0.0], [x, -5.0, 0.0], [x, 5.0, 0.0]]);
        // A hole of radius 2 about the z axis at x = 10, in the upper half only.
        let hole = json!({"type": "CYLINDER", "radius": 0.002,
            "origin": {"x": 0.01, "y": 0.0, "z": 0.0}, "axis": {"x": 0.0, "y": 0.0, "z": 1.0}});
        let side = 21.0_f64.sqrt();
        let [right, left] = [[12.0, 0.0, 5.0], [8.0, 0.0, 5.0]];
        let [back, front] = [[10.0, 2.0, side], [10.0, -2.0, side]];
        let cut = |points| edge("ICURVE", points);
        for edges in [
            vec![cut([right, left, right])],
            vec![cut([right, back, left]), cut([left, front, right])],
            vec![cut([back, left, front]), cut([front, right, back])],
        ] {
            let mut edges = edges;
            edges.extend([rim(0.0), rim(20.0)]);
            let tube = round(&edges, &hole).unwrap();
            let rest = 24.0_f64.sqrt();
            assert!(close(up(&tube, 10.0, 1.0), &[-rest]));
            assert!(close(up(&tube, 13.0, 1.0), &[-rest, rest]));
            // These lines run through the ends of the edges or along the middle of the hole.
            assert!(close(up(&tube, 10.0, 0.0), &[-5.0]));
            assert!(close(up(&tube, 13.0, 0.0), &[-5.0, 5.0]));
            assert!(close(up(&tube, 7.0, 0.0), &[-5.0, 5.0]));
            assert_eq!(up(&tube, 12.0, 0.0), None);
        }
    }

    #[test]
    fn an_edge_beside_the_surfaces_that_it_parts_leaves_the_face_unread() {
        let window = edge(
            "ICURVE",
            [[4.0, 0.0, 5.0], [6.0, 0.0, 5.0], [4.0, 0.0, 5.0]],
        );
        assert!(round(&[window], &plane([1.0, 0.0, 0.0])).is_err());
    }
}
