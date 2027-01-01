// SPDX-License-Identifier: Apache-2.0
//! Where a line meets a stored cylinder face whose axis does not run along the line.

use std::collections::BTreeMap;
use std::f64::consts::TAU;

use serde_json::Value;

use super::super::{dot, gap, Plane, NEAR, SQUARE};
use super::CLEAR;
use crate::reader::topology::{sub, unit, vector};
use crate::reader::{number, rows, text, Mapping};

/// A surface that shares an edge with a cylinder.
enum Other {
    Plane(Plane),
    Cylinder(Plane, f64),
}

impl Other {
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

    /// The distances from `start` along the unit vector `run` at which the line meets the surface.
    fn meets(&self, start: [f64; 3], run: [f64; 3]) -> Vec<f64> {
        match self {
            Self::Plane(plane) => {
                let rate = dot(run, plane.normal);
                if rate.abs() <= SQUARE {
                    return Vec::new();
                }
                vec![-plane.height(start) / rate]
            }
            Self::Cylinder(across, radius) => chord(across, *radius, start, run)
                .map_or_else(Vec::new, |(middle, half)| {
                    vec![middle - half, middle + half]
                }),
        }
    }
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

/// An edge of the face, by the angles about the axis that it covers and its place along it.
enum Rim {
    Along(f64),
    Turn {
        from: f64,
        sweep: f64,
        height: f64,
    },
    Curve {
        from: f64,
        sweep: f64,
        reach: [f64; 2],
        other: Other,
    },
}

/// A cylinder face.
pub(super) struct Round {
    across: Plane,
    radius: f64,
    rims: Vec<Rim>,
}

impl Round {
    /// Reads `face`. `beside` gives the surfaces of the faces at each edge.
    pub(super) fn new(
        face: &Value,
        edges: &BTreeMap<&str, &Value>,
        beside: &BTreeMap<&str, Vec<&Value>>,
    ) -> Mapping<Self> {
        let surface = face.get("surface").ok_or("a face states no surface")?;
        let Other::Cylinder(across, radius) = Other::new(surface)? else {
            return Err("the face is no cylinder".into());
        };
        let mut read = Self {
            across,
            radius,
            rims: Vec::new(),
        };
        for ring in rows(face, "loops")? {
            for coedge in rows(ring, "coedges")? {
                let id = text(coedge, "edgeId")?;
                let edge = edges
                    .get(id)
                    .ok_or("a face lists an edge that its body does not hold")?;
                let others = beside.get(id).map_or(&[][..], Vec::as_slice);
                read.rims.push(read.rim(edge, surface, others)?);
            }
        }
        Ok(read)
    }

    fn angle(&self, point: [f64; 3]) -> f64 {
        let [x, y] = self.across.flat(point);
        y.atan2(x)
    }

    fn rim(&self, edge: &Value, surface: &Value, beside: &[&Value]) -> Mapping<Rim> {
        let at = |key: &str| -> Mapping<[f64; 3]> {
            let stored = edge
                .pointer(&format!("/geometry/{key}"))
                .ok_or("an outline edge states no point")?;
            vector(stored, 1000.0)
        };
        let [start, middle, end] = [at("startPoint")?, at("midPoint")?, at("endPoint")?];
        let kind = edge
            .pointer("/curve/type")
            .and_then(Value::as_str)
            .ok_or("an outline edge states no curve")?;
        if kind == "LINE" {
            return Ok(Rim::Along(self.angle(start)));
        }
        let heights = [start, middle, end].map(|point| self.across.height(point));
        let low = heights.into_iter().fold(f64::INFINITY, f64::min);
        let high = heights.into_iter().fold(f64::NEG_INFINITY, f64::max);
        let level = kind == "CIRCLE" && high - low <= NEAR;
        let apart = sub(start, end);
        let closed = dot(apart, apart).sqrt() <= NEAR;
        if closed && !level {
            return Err("a closed edge does not run about the axis of its cylinder".into());
        }
        let turn = |from, to| (self.angle(to) - self.angle(from)).rem_euclid(TAU);
        let (from, sweep) = if closed {
            (self.angle(start), TAU)
        } else if turn(start, middle) <= turn(start, end) {
            (self.angle(start), turn(start, end))
        } else {
            (self.angle(end), turn(end, start))
        };
        if level {
            return Ok(Rim::Turn {
                from,
                sweep,
                height: heights[0],
            });
        }
        let mut others = beside.iter().filter(|other| **other != surface);
        let (Some(other), None) = (others.next(), others.next()) else {
            return Err("an edge does not part two surfaces".into());
        };
        let slack = sweep * self.radius + high - low;
        Ok(Rim::Curve {
            from,
            sweep,
            reach: [low - slack, high + slack],
            other: Other::new(other)?,
        })
    }

    /// Whether the face holds the point of its cylinder at `angle` and `height`; none where the
    /// point lies too near to an edge.
    fn holds(&self, angle: f64, height: f64) -> Option<bool> {
        let slack = CLEAR / self.radius;
        let mut inside = false;
        for rim in &self.rims {
            let (from, sweep) = match rim {
                Rim::Along(at) => {
                    let off = (angle - at).rem_euclid(TAU);
                    if off.min(TAU - off) <= slack {
                        return None;
                    }
                    continue;
                }
                Rim::Turn { from, sweep, .. } | Rim::Curve { from, sweep, .. } => (*from, *sweep),
            };
            let over = (angle - from).rem_euclid(TAU);
            if sweep < TAU {
                if over <= slack || TAU - over <= slack || (over - sweep).abs() <= slack {
                    return None;
                }
                if over > sweep {
                    continue;
                }
            }
            let places = match rim {
                Rim::Along(_) => continue,
                Rim::Turn { height, .. } => vec![*height],
                Rim::Curve { reach, other, .. } => {
                    let [x, y] = [angle.cos(), angle.sin()].map(|part| part * self.radius);
                    let foot = std::array::from_fn(|axis| {
                        self.across.origin[axis] + x * self.across.u[axis] + y * self.across.v[axis]
                    });
                    let mut places = other.meets(foot, self.across.normal);
                    places.retain(|at| (reach[0]..=reach[1]).contains(at));
                    places
                }
            };
            if places.is_empty() || places.iter().any(|at| (at - height).abs() <= CLEAR) {
                return None;
            }
            let above = places.iter().filter(|at| **at > height).count();
            if above == places.len() {
                inside = !inside;
            } else if above > 0 {
                return None;
            }
        }
        Some(inside)
    }

    /// The distances from `start` along the unit vector `run` at which the line meets the face;
    /// none where the face does not decide them.
    pub(super) fn hits(&self, start: [f64; 3], run: [f64; 3]) -> Option<Vec<f64>> {
        // A line that grazes the cylinder can count as a miss or as two hits.
        let wide = chord(&self.across, self.radius + CLEAR, start, run);
        let Some((middle, _)) = wide else {
            return Some(Vec::new());
        };
        let held = |at: f64| {
            let point = std::array::from_fn(|axis| start[axis] + at * run[axis]);
            self.holds(self.angle(point), self.across.height(point))
        };
        let deep = chord(&self.across, (self.radius - CLEAR).max(0.0), start, run);
        if deep.is_none() {
            return (held(middle) == Some(false)).then(Vec::new);
        }
        let (middle, half) = chord(&self.across, self.radius, start, run)?;
        let mut hits = Vec::new();
        for at in [middle - half, middle + half] {
            if held(at)? {
                hits.push(at);
            }
        }
        Some(hits)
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
        round.hits([x, y, 0.0], [0.0, 0.0, 1.0])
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
    }

    #[test]
    fn a_closed_edge_that_does_not_run_about_the_axis_leaves_the_face_unread() {
        let window = edge(
            "ICURVE",
            [[4.0, 0.0, 5.0], [6.0, 0.0, 5.0], [4.0, 0.0, 5.0]],
        );
        assert!(round(&[window], &plane([1.0, 0.0, 0.0])).is_err());
    }
}
