// SPDX-License-Identifier: Apache-2.0
//! The regions of the profile of an extrude, read from the material that it adds or removes.
//!
//! A line along the sketch normal through a point of a region meets the stored bodies before and
//! after the step. The step selects the region when the material on the line differs.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::TAU;

use serde_json::Value;

mod round;

use super::{along, circle, Net, Plane, Side, NEAR};
use crate::reader::regions::{Recovery, BUDGET_LOSS};
use crate::reader::topology::{unit, vector};
use crate::reader::{rows, text, Mapping};

/// A line this close to the edge of a stored face, in millimetres, does not decide its side.
const CLEAR: f64 = 1e-2;
/// The samples in the interior of a region; all samples must agree.
const SAMPLES: usize = 3;
/// The distance, in millimetres, of a sample from the boundary piece that it stands for.
const RIM: f64 = 5e-2;
const UNCLEAR: &str = "the material before and after the step does not decide a sketch region";

/// The parts of a line inside a body, in order along it.
type Spans = Vec<[f64; 2]>;

/// A planar face that a line along the sketch normal can cross.
struct Wall {
    plane: Plane,
    sides: Vec<Side>,
}

/// A face that a line along the sketch normal must miss: its extent in the sketch.
type Shadow = [[f64; 2]; 2];

/// The faces of one body.
struct Body {
    walls: Vec<Wall>,
    rounds: Vec<round::Round>,
    shadows: Vec<Shadow>,
}

fn shadow(face: &Value, sketch: &Plane) -> Mapping<Shadow> {
    let corner = |key: &str| -> Mapping<[f64; 3]> {
        vector(
            face.pointer(&format!("/box/{key}"))
                .ok_or("a stored face states no extent")?,
            1000.0,
        )
    };
    let [low, high] = [corner("minCorner")?, corner("maxCorner")?];
    let mut extent = [[f64::INFINITY; 2], [f64::NEG_INFINITY; 2]];
    for x in [low[0], high[0]] {
        for y in [low[1], high[1]] {
            for z in [low[2], high[2]] {
                for (axis, at) in sketch.flat([x, y, z]).into_iter().enumerate() {
                    extent[0][axis] = extent[0][axis].min(at);
                    extent[1][axis] = extent[1][axis].max(at);
                }
            }
        }
    }
    Ok(extent)
}

impl Body {
    fn new(body: &Value, sketch: &Plane) -> Mapping<Self> {
        let mut edges = BTreeMap::new();
        for edge in rows(body, "edges")? {
            edges.insert(text(edge, "id")?, edge);
        }
        let mut beside: BTreeMap<&str, Vec<&Value>> = BTreeMap::new();
        for face in rows(body, "faces")? {
            let surface = face.get("surface").ok_or("a face states no surface")?;
            for ring in rows(face, "loops")? {
                for coedge in rows(ring, "coedges")? {
                    beside
                        .entry(text(coedge, "edgeId")?)
                        .or_default()
                        .push(surface);
                }
            }
        }
        let mut read = Self {
            walls: Vec::new(),
            rounds: Vec::new(),
            shadows: Vec::new(),
        };
        for face in rows(body, "faces")? {
            let surface = face.get("surface").ok_or("a face states no surface")?;
            let axis = |key: &str| -> Mapping<[f64; 3]> {
                let stored = surface.get(key).ok_or("a stored surface is incomplete")?;
                unit(vector(stored, 1.0)?)
            };
            match text(surface, "type")? {
                "PLANE" => {
                    let normal = axis("normal")?;
                    if super::dot(normal, sketch.normal).abs() <= super::SQUARE {
                        continue;
                    }
                    let origin = surface
                        .get("origin")
                        .ok_or("a stored surface is incomplete")?;
                    let plane = Plane::across(vector(origin, 1000.0)?, normal)?;
                    let mut sides = Vec::new();
                    let mut plain = true;
                    for ring in rows(face, "loops")? {
                        for coedge in rows(ring, "coedges")? {
                            let edge = edges
                                .get(text(coedge, "edgeId")?)
                                .ok_or("a face lists an edge that its body does not hold")?;
                            match Side::new(edge, &plane) {
                                Ok(side) => sides.push(side),
                                Err(_) => plain = false,
                            }
                        }
                    }
                    if plain {
                        read.walls.push(Wall { plane, sides });
                    } else {
                        read.shadows.push(shadow(face, sketch)?);
                    }
                }
                "CYLINDER"
                    if 1.0 - super::dot(axis("axis")?, sketch.normal).abs() <= super::SQUARE => {}
                "CYLINDER" => match round::Round::new(face, &edges, &beside) {
                    Ok(round) => read.rounds.push(round),
                    Err(_) => read.shadows.push(shadow(face, sketch)?),
                },
                _ => read.shadows.push(shadow(face, sketch)?),
            }
        }
        Ok(read)
    }

    /// The parts of the sketch normal through `point` that lie in the body; none where the
    /// stored faces do not decide them.
    fn spans(&self, sketch: &Plane, point: [f64; 2]) -> Option<Spans> {
        if self.shadows.iter().any(|[low, high]| {
            (0..2).all(|axis| point[axis] >= low[axis] - CLEAR && point[axis] <= high[axis] + CLEAR)
        }) {
            return None;
        }
        let start = sketch.lift(point);
        let mut hits = Vec::new();
        for wall in &self.walls {
            let rate = super::dot(sketch.normal, wall.plane.normal);
            let at = -wall.plane.height(start) / rate;
            let mut hit = start;
            for (part, normal) in hit.iter_mut().zip(sketch.normal) {
                *part += at * normal;
            }
            if encloses(&wall.sides, wall.plane.flat(hit))? {
                hits.push(at);
            }
        }
        for round in &self.rounds {
            hits.extend(round.hits(start, sketch.normal)?);
        }
        hits.sort_by(f64::total_cmp);
        if !hits.len().is_multiple_of(2) {
            return None;
        }
        Some(
            hits.chunks_exact(2)
                .filter_map(|pair| match pair {
                    [from, to] => Some([*from, *to]),
                    _ => None,
                })
                .collect(),
        )
    }
}

/// Whether the loops `sides` enclose `point`; none where it lies too near to one of them.
fn encloses(sides: &[Side], point: [f64; 2]) -> Option<bool> {
    let mut inside = false;
    for side in sides {
        if side.distance(point) <= CLEAR {
            return None;
        }
        match side {
            Side::Line([a, b]) => {
                if (a[1] > point[1]) != (b[1] > point[1])
                    && a[0] + (point[1] - a[1]) / (b[1] - a[1]) * (b[0] - a[0]) > point[0]
                {
                    inside = !inside;
                }
            }
            Side::Arc {
                center,
                radius,
                from,
                sweep,
            } => {
                // The chord of the arc, then the part between the chord and the arc.
                let end = |angle: f64| {
                    [
                        center[0] + radius * angle.cos(),
                        center[1] + radius * angle.sin(),
                    ]
                };
                let [a, b] = [end(*from), end(from + sweep)];
                let round = super::gap(*center, point) < *radius;
                if *sweep >= TAU {
                    inside ^= round;
                    continue;
                }
                if (a[1] > point[1]) != (b[1] > point[1])
                    && a[0] + (point[1] - a[1]) / (b[1] - a[1]) * (b[0] - a[0]) > point[0]
                {
                    inside = !inside;
                }
                // A counterclockwise arc runs on the right of its chord.
                let left = (b[0] - a[0]) * (point[1] - a[1]) - (b[1] - a[1]) * (point[0] - a[0]);
                inside ^= round && left < 0.0;
            }
        }
    }
    Some(inside)
}

fn union(mut spans: Spans) -> Spans {
    spans.sort_by(|a, b| a[0].total_cmp(&b[0]));
    let mut joined: Spans = Vec::new();
    for span in spans {
        match joined.last_mut() {
            Some(last) if span[0] <= last[1] + NEAR => last[1] = last[1].max(span[1]),
            _ => joined.push(span),
        }
    }
    joined
}

/// The parts of `spans` outside `others`, both in order.
fn without(spans: &Spans, others: &Spans) -> Spans {
    let mut left = Vec::new();
    for &[from, to] in spans {
        let mut at = from;
        for &[start, end] in others {
            if start > at && start < to {
                left.push([at, start]);
            }
            if start < to && end > at {
                at = end;
            }
        }
        if at < to {
            left.push([at, to]);
        }
    }
    left.retain(|[from, to]| to - from > NEAR);
    left
}

fn same(first: &Spans, second: &Spans) -> bool {
    first.len() == second.len()
        && first
            .iter()
            .flatten()
            .zip(second.iter().flatten())
            .all(|(a, b)| (a - b).abs() <= NEAR)
}

/// The distance from `from` along the unit vector `run` to the nearest sketch curve.
fn reach(net: &Net, from: [f64; 2], run: [f64; 2]) -> Option<f64> {
    let mut nearest: Option<f64> = None;
    for edge in &net.edges {
        let mut offer = |at: f64| {
            let point = [from[0] + at * run[0], from[1] + at * run[1]];
            if at > CLEAR
                && super::super::clearance(edge, point) <= NEAR
                && nearest.is_none_or(|known| at < known)
            {
                nearest = Some(at);
            }
        };
        if let Some((center, radius)) = circle(edge) {
            let off = [from[0] - center[0], from[1] - center[1]];
            let half = off[0] * run[0] + off[1] * run[1];
            let rest = half * half - (off[0] * off[0] + off[1] * off[1] - radius * radius);
            if rest >= 0.0 {
                offer(-half - rest.sqrt());
                offer(-half + rest.sqrt());
            }
        } else {
            let along = [edge.b[0] - edge.a[0], edge.b[1] - edge.a[1]];
            let across = run[0] * along[1] - run[1] * along[0];
            if across.abs() > super::SQUARE {
                let off = [edge.a[0] - from[0], edge.a[1] - from[1]];
                offer((off[0] * along[1] - off[1] * along[0]) / across);
            }
        }
    }
    nearest
}

/// Points inside a region, from the middles of its boundary pieces inwards: some in its
/// interior, and one beside each piece.
fn points(net: &Net, face: usize) -> Mapping<[Vec<[f64; 2]>; 2]> {
    let face = net.faces.get(face).ok_or(BUDGET_LOSS)?;
    let [mut interior, mut rim] = [Vec::new(), Vec::new()];
    for &half in std::iter::once(&face.outer).chain(&face.holes).flatten() {
        let (piece, edge) = net.piece(half)?;
        let middle = f64::midpoint(piece.range[0], piece.range[1]);
        let from = along(edge, middle);
        let run = match circle(edge) {
            Some(_) => [-middle.sin(), middle.cos()],
            None => {
                let length = super::gap(edge.a, edge.b);
                [
                    (edge.b[0] - edge.a[0]) / length,
                    (edge.b[1] - edge.a[1]) / length,
                ]
            }
        };
        let sense = if half.is_multiple_of(2) { 1.0 } else { -1.0 };
        let inward = [-run[1] * sense, run[0] * sense];
        if let Some(reach) = reach(net, from, inward) {
            let at = |depth: f64| [from[0] + depth * inward[0], from[1] + depth * inward[1]];
            interior.extend([0.5, 0.25, 0.75].map(|part| at(part * reach)));
            if reach > 2.0 * RIM {
                rim.push(at(RIM));
            }
        }
    }
    Ok([interior, rim])
}

/// The material on the sketch normal through each sample of a region.
struct Sample {
    before: Spans,
    changed: Spans,
}

/// The regions whose material the step changes: it adds to `before`, or removes from it.
/// `doubtful` are the regions that the queries can name.
pub(super) fn selected(
    net: &Net,
    sketch: &Plane,
    states: [&[&Value]; 2],
    adds: bool,
    doubtful: &BTreeSet<usize>,
    recovery: &mut Recovery,
) -> Mapping<Vec<usize>> {
    let [before, after] = states.map(|bodies| {
        bodies
            .iter()
            .map(|body| Body::new(body, sketch))
            .collect::<Mapping<Vec<_>>>()
    });
    let [before, after] = [before?, after?];
    let faces = before
        .iter()
        .chain(&after)
        .map(|body| body.walls.len() + body.rounds.len() + body.shadows.len())
        .sum::<usize>();
    let on = |bodies: &[Body], point| -> Option<Spans> {
        let mut spans = Vec::new();
        for body in bodies {
            spans.extend(body.spans(sketch, point)?);
        }
        Some(union(spans))
    };
    let mut read: Vec<Vec<Sample>> = Vec::new();
    for face in 0..net.faces.len() {
        let mut samples = Vec::new();
        let [interior, rim] = points(net, face)?;
        let inner = interior.len();
        for (index, point) in interior.into_iter().chain(rim).enumerate() {
            if index < inner && samples.len() == SAMPLES {
                continue;
            }
            recovery.budget.work(faces)?;
            let (Some(before), Some(after)) = (on(&before, point), on(&after, point)) else {
                continue;
            };
            let [changed, other] = [without(&after, &before), without(&before, &after)];
            let (changed, other) = if adds {
                (changed, other)
            } else {
                (other, changed)
            };
            if !other.is_empty() {
                return Err("the step changes material against its operation".into());
            }
            samples.push(Sample { before, changed });
        }
        read.push(samples);
    }
    let reach = read
        .iter()
        .flatten()
        .flat_map(|sample| &sample.changed)
        .fold(None, |known: Option<[f64; 2]>, span| {
            Some(known.map_or(*span, |[from, to]| [from.min(span[0]), to.max(span[1])]))
        })
        .ok_or("the step changes no material over a sketch region")?;
    let mut selected = Vec::new();
    for (face, samples) in read.iter().enumerate() {
        // The step can change only the free part, or the solid part, of its reach.
        let mut shown = None;
        for sample in samples {
            let solid = without(&vec![reach], &without(&vec![reach], &sample.before));
            let open = if adds {
                without(&vec![reach], &sample.before)
            } else {
                solid
            };
            if open.is_empty() {
                continue;
            }
            let taken = same(&sample.changed, &open);
            if !taken && !sample.changed.is_empty() || shown.is_some_and(|known| known != taken) {
                return Err(UNCLEAR.into());
            }
            shown = Some(taken);
        }
        match shown {
            Some(true) => selected.push(face),
            Some(false) => {}
            None if doubtful.contains(&face) => return Err(UNCLEAR.into()),
            None => {}
        }
    }
    Ok(selected)
}
