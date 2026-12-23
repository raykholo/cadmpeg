// SPDX-License-Identifier: Apache-2.0
//! A region pick stored while one of its curves was not yet construction geometry.
//!
//! The pick is read as the one present region that borders every curve it names
//! that still bounds regions, on the stated side of that curve.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::TAU;

use serde_json::Value;

use super::{
    id, kind, operation, rows, sketch, text, topology, Edge, FaceRegion, Mapping, Recovery, Ring,
    RingUse, SketchEntityId, SolvedSketch, TrimmedRegion, BUDGET_LOSS,
};

/// The refusal of a boundary that names construction geometry.
pub(super) const REFUSAL: &str = "a sketch-region boundary selects construction geometry";

/// Sketch points this close, in millimetres, are one vertex.
const MEET: f64 = 1e-6;
/// Two vertices closer than this, in millimetres, cannot be told apart reliably.
const APART: f64 = 1e-3;
/// Directions closer than this, in radians, are tangent at their vertex.
const TANGENT: f64 = 1e-7;

fn refused(reason: impl std::fmt::Display) -> String {
    format!("{REFUSAL}, and {reason}")
}

/// One curve of the pick, and whether the region lies to the left of the curve.
struct Named {
    source: String,
    curve: SketchEntityId,
    left: bool,
}

/// The present region of a query whose stored region a construction curve bounded.
pub(super) fn face(
    resolved: &Value,
    inputs: &topology::Inputs<'_>,
    sketches: &[SolvedSketch],
    recovery: &mut Recovery,
) -> Mapping<FaceRegion> {
    kind(resolved, "FACE", "IMPRINT")?;
    let native = operation(resolved, ".imprint")?;
    let sketch_id = id("sketch", native);
    recovery.budget.work(sketches.len())?;
    let solved = sketch::find(sketches, &sketch_id)
        .ok_or("the selected sketch has no resolved geometry and plane")?;
    let [disambiguation] = rows(resolved, "disambiguationData")? else {
        return Err("the sketch region has no unique boundary disambiguation".into());
    };
    if text(disambiguation, "disambiguationType")? != "TOPOLOGY" {
        return Err("the sketch region has no topology boundary disambiguation".into());
    }
    let mut named = Vec::new();
    for boundary in rows(disambiguation, "entities")? {
        let [edge, side] = boundary
            .as_array()
            .map(Vec::as_slice)
            .ok_or("a sketch-region boundary is missing")?
        else {
            return Err("a sketch-region boundary has no directed edge".into());
        };
        let side = side
            .as_i64()
            .filter(|side| matches!(side, -1 | 1))
            .ok_or("a sketch-region boundary has no resolved side")?;
        kind(edge, "EDGE", "IMPRINT")?;
        if operation(edge, ".imprint")? != native {
            return Err("a sketch-region boundary belongs to another sketch".into());
        }
        let derived = edge
            .get("derivedFrom")
            .ok_or("a sketch-region edge has no source sketch entity")?;
        kind(derived, "EDGE", "SKETCH_ENTITY")?;
        if operation(derived, ".wireOp")? != native {
            return Err("a sketch-region edge belongs to another sketch".into());
        }
        let source = text(derived, "sketchEntityId")?;
        let curve = id("entity", &format!("{native}/{source}"));
        recovery.budget.work(solved.all_entities().count())?;
        let Some(entity) = solved.entity(&curve) else {
            return Err(refused(format_args!(
                "the curve {source} of the query no longer exists"
            )));
        };
        let clockwise = super::super::boolean_field(
            inputs
                .sketch_entity(native, source)?
                .get("geometry")
                .unwrap_or(&Value::Null),
            "clockwise",
        )?;
        if !entity.construction {
            named.push(Named {
                source: source.to_owned(),
                curve: entity.id.clone(),
                left: (side == 1) != clockwise,
            });
        }
    }
    Ok(FaceRegion {
        sketch: solved.id.clone(),
        region: select(solved, &named, recovery)?,
        crossing_order_assumed: false,
        boundary_inferred: false,
        arrangement_assumed: false,
    })
}

fn select(
    solved: &SolvedSketch,
    named: &[Named],
    recovery: &mut Recovery,
) -> Mapping<TrimmedRegion> {
    if named.is_empty() {
        return Err(refused("no curve of the query bounds a present region"));
    }
    let net = Net::new(solved, recovery)?;
    let names = named
        .iter()
        .map(|named| named.source.as_str())
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect::<Vec<_>>()
        .join(", ");
    let mut candidates: Option<BTreeSet<usize>> = None;
    for named in named {
        recovery.budget.work(net.owner.len())?;
        let bordering: BTreeSet<usize> = net
            .owner
            .iter()
            .enumerate()
            .filter_map(|(half, face)| {
                let piece = net.pieces.get(half / 2)?;
                let edge = net.edges.get(piece.edge)?;
                (edge.id == named.curve && (half % 2 == 0) == named.left)
                    .then_some(*face)
                    .flatten()
            })
            .collect();
        candidates = Some(match candidates {
            Some(known) => known.intersection(&bordering).copied().collect(),
            None => bordering,
        });
    }
    let candidates: Vec<usize> = candidates.into_iter().flatten().collect();
    let [face] = candidates.as_slice() else {
        let count = if candidates.is_empty() {
            "no present region borders"
        } else {
            "several present regions border"
        };
        return Err(refused(format_args!(
            "{count} the curves {names} on the stated sides"
        )));
    };
    let face = net.faces.get(*face).ok_or(BUDGET_LOSS)?;
    let outer = net.ring(&face.outer, recovery)?;
    let holes = face
        .holes
        .iter()
        .map(|hole| net.ring(hole, recovery))
        .collect::<Mapping<_>>()?;
    Ok(TrimmedRegion { outer, holes })
}

/// A part of one curve between two vertices, in the direction of the curve.
/// A whole circle that nothing meets has no vertices.
#[derive(Clone, Copy)]
struct Piece {
    edge: usize,
    range: [f64; 2],
    ends: Option<[usize; 2]>,
}

struct Face {
    /// The half edges of the outer loop, with the face to their left.
    outer: Vec<usize>,
    holes: Vec<Vec<usize>>,
}

/// The planar arrangement of the sketch curves that bound regions. Half edge
/// `2 * piece` runs along its curve and `2 * piece + 1` against it.
struct Net {
    edges: Vec<Edge>,
    vertices: Vec<[f64; 2]>,
    pieces: Vec<Piece>,
    faces: Vec<Face>,
    /// The face to the left of each half edge; none for the outside.
    owner: Vec<Option<usize>>,
}

/// The center and radius of a circle or an arc; none for a line.
fn circle(edge: &Edge) -> Mapping<Option<([f64; 2], f64)>> {
    Ok(edge.conic()?.map(|conic| (conic.center, conic.radii[0])))
}

fn gap([a, b]: [f64; 2], [c, d]: [f64; 2]) -> f64 {
    (a - c).hypot(b - d)
}

/// The parameter of `point` on `edge`, when the point lies on the edge.
fn parameter(edge: &Edge, point: [f64; 2]) -> Mapping<Option<f64>> {
    let Some((center, radius)) = circle(edge)? else {
        let [dx, dy] = [edge.b[0] - edge.a[0], edge.b[1] - edge.a[1]];
        let length = dx.hypot(dy);
        let [x, y] = [point[0] - edge.a[0], point[1] - edge.a[1]];
        let along = (x * dx + y * dy) / length;
        let off = (x * dy - y * dx).abs() / length;
        return Ok((off <= MEET && along >= -MEET && along <= length + MEET)
            .then(|| (along / length).clamp(0.0, 1.0)));
    };
    if (gap(point, center) - radius).abs() > MEET {
        return Ok(None);
    }
    let [from, to] = edge.range;
    let angle = (point[1] - center[1]).atan2(point[0] - center[0]);
    let offset = (angle - from).rem_euclid(TAU);
    if edge.closed {
        return Ok(Some(angle.rem_euclid(TAU)));
    }
    Ok(if gap(point, edge.a) <= MEET {
        Some(from)
    } else if gap(point, edge.b) <= MEET {
        Some(to)
    } else {
        (offset <= to - from).then_some(from + offset)
    })
}

/// The points where the carriers of two curves meet. Coincident carriers give
/// none: their pieces split at the end points and then repeat.
fn crossings(first: &Edge, second: &Edge) -> Mapping<Vec<[f64; 2]>> {
    Ok(match (circle(first)?, circle(second)?) {
        (None, None) => {
            let d = [first.b[0] - first.a[0], first.b[1] - first.a[1]];
            let e = [second.b[0] - second.a[0], second.b[1] - second.a[1]];
            let determinant = super::cross(d, e);
            if determinant.abs() <= TANGENT * d[0].hypot(d[1]) * e[0].hypot(e[1]) {
                Vec::new()
            } else {
                let offset = [second.a[0] - first.a[0], second.a[1] - first.a[1]];
                let t = super::cross(offset, e) / determinant;
                vec![[first.a[0] + t * d[0], first.a[1] + t * d[1]]]
            }
        }
        (Some((center, radius)), None) => line_circle(second, center, radius),
        (None, Some((center, radius))) => line_circle(first, center, radius),
        (Some((from, first_radius)), Some((to, second_radius))) => {
            circle_circle([from, to], [first_radius, second_radius])
        }
    })
}

fn circle_circle(centers: [[f64; 2]; 2], [first, second]: [f64; 2]) -> Vec<[f64; 2]> {
    let [from, to] = centers;
    let distance = gap(from, to);
    let inner = (first - second).abs();
    if distance <= MEET || distance > first + second + MEET || distance < inner - MEET {
        return Vec::new();
    }
    let along = (first * first - second * second + distance * distance) / (2.0 * distance);
    let unit = [(to[0] - from[0]) / distance, (to[1] - from[1]) / distance];
    let middle = [from[0] + along * unit[0], from[1] + along * unit[1]];
    if (distance - first - second).abs() <= MEET || (distance - inner).abs() <= MEET {
        return vec![middle];
    }
    let half = (first * first - along * along).max(0.0).sqrt();
    [half, -half]
        .map(|h| [middle[0] - h * unit[1], middle[1] + h * unit[0]])
        .to_vec()
}

fn line_circle(line: &Edge, center: [f64; 2], radius: f64) -> Vec<[f64; 2]> {
    let [dx, dy] = [line.b[0] - line.a[0], line.b[1] - line.a[1]];
    let length = dx.hypot(dy);
    let unit = [dx / length, dy / length];
    let along = (center[0] - line.a[0]) * unit[0] + (center[1] - line.a[1]) * unit[1];
    let foot = [line.a[0] + along * unit[0], line.a[1] + along * unit[1]];
    let distance = gap(center, foot);
    if distance > radius + MEET {
        Vec::new()
    } else if (distance - radius).abs() <= MEET {
        vec![foot]
    } else {
        let half = (radius * radius - distance * distance).max(0.0).sqrt();
        [-half, half]
            .map(|h| [foot[0] + h * unit[0], foot[1] + h * unit[1]])
            .to_vec()
    }
}

fn vertex(vertices: &mut Vec<[f64; 2]>, point: [f64; 2]) -> usize {
    vertices
        .iter()
        .position(|known| gap(*known, point) <= MEET)
        .unwrap_or_else(|| {
            vertices.push(point);
            vertices.len() - 1
        })
}

fn root(parents: &[usize], mut node: usize) -> usize {
    while let Some(&parent) = parents.get(node) {
        if parent == node {
            break;
        }
        node = parent;
    }
    node
}

impl Net {
    fn new(solved: &SolvedSketch, recovery: &mut Recovery) -> Mapping<Self> {
        let mut edges = Vec::new();
        for entity in &solved.entities {
            let curve = entity.geometry.kind();
            if entity.construction || curve == "point" {
                continue;
            }
            if !matches!(curve, "line" | "circle" | "arc") {
                return Err(refused(format_args!(
                    "the sketch also has a {curve} curve, which this reading does not cover"
                )));
            }
            let edge = Edge::new(entity.id.clone(), &entity.wire(&solved.id))?;
            let empty = match circle(&edge)? {
                Some((_, radius)) => radius <= APART,
                None => gap(edge.a, edge.b) <= APART,
            };
            if empty {
                return Err(refused("the sketch has a degenerate curve"));
            }
            edges.push(edge);
        }
        let count = edges.len();
        recovery
            .budget
            .work(count.checked_mul(count).ok_or(BUDGET_LOSS)?)?;
        let mut vertices = Vec::new();
        let mut cuts: Vec<BTreeSet<usize>> = edges.iter().map(|_| BTreeSet::new()).collect();
        for (i, first) in edges.iter().enumerate() {
            if !first.closed {
                let ends = [first.a, first.b].map(|point| vertex(&mut vertices, point));
                cuts.get_mut(i).ok_or(BUDGET_LOSS)?.extend(ends);
            }
            for (j, second) in edges.iter().enumerate().skip(i + 1) {
                let mut points = crossings(first, second)?;
                for (one, other) in [(first, second), (second, first)] {
                    if !one.closed {
                        points.extend(
                            [one.a, one.b]
                                .into_iter()
                                .filter(|point| matches!(parameter(other, *point), Ok(Some(_)))),
                        );
                    }
                }
                for point in points {
                    if parameter(first, point)?.is_some() && parameter(second, point)?.is_some() {
                        let shared = vertex(&mut vertices, point);
                        for edge in [i, j] {
                            cuts.get_mut(edge).ok_or(BUDGET_LOSS)?.insert(shared);
                        }
                    }
                }
            }
        }
        recovery.budget.work(
            vertices
                .len()
                .checked_mul(vertices.len())
                .ok_or(BUDGET_LOSS)?,
        )?;
        for (i, first) in vertices.iter().enumerate() {
            if vertices
                .iter()
                .skip(i + 1)
                .any(|other| gap(*first, *other) <= APART)
            {
                return Err(refused("two sketch points are too close to separate"));
            }
        }
        let mut pieces = Vec::new();
        for (index, (edge, cut)) in edges.iter().zip(&cuts).enumerate() {
            let mut stops = cut
                .iter()
                .map(|&at| {
                    let point = *vertices.get(at).ok_or(BUDGET_LOSS)?;
                    Ok((parameter(edge, point)?.ok_or(BUDGET_LOSS)?, at))
                })
                .collect::<Mapping<Vec<(f64, usize)>>>()?;
            stops.sort_by(|a, b| a.0.total_cmp(&b.0));
            if edge.closed {
                let Some(&(first, at)) = stops.first() else {
                    pieces.push(Piece {
                        edge: index,
                        range: [0.0, TAU],
                        ends: None,
                    });
                    continue;
                };
                stops.push((first + TAU, at));
            }
            for pair in stops.windows(2) {
                if let [(from, start), (to, end)] = *pair {
                    pieces.push(Piece {
                        edge: index,
                        range: [from, to],
                        ends: Some([start, end]),
                    });
                }
            }
        }
        // A curve end that nothing else meets bounds no region.
        loop {
            recovery.budget.work(pieces.len())?;
            let mut degree: Vec<usize> = vertices.iter().map(|_| 0).collect();
            for end in pieces.iter().filter_map(|piece| piece.ends).flatten() {
                *degree.get_mut(end).ok_or(BUDGET_LOSS)? += 1;
            }
            let before = pieces.len();
            pieces.retain(|piece| {
                piece.ends.is_none_or(|ends| {
                    ends.iter()
                        .all(|&end| degree.get(end).is_some_and(|&n| n > 1))
                })
            });
            if pieces.len() == before {
                break;
            }
        }
        let mut net = Self {
            edges,
            vertices,
            pieces,
            faces: Vec::new(),
            owner: Vec::new(),
        };
        net.trace(recovery)?;
        Ok(net)
    }

    fn piece(&self, half: usize) -> Mapping<(Piece, &Edge)> {
        let piece = *self.pieces.get(half / 2).ok_or(BUDGET_LOSS)?;
        Ok((piece, self.edges.get(piece.edge).ok_or(BUDGET_LOSS)?))
    }

    /// The vertex a half edge starts at.
    fn tail(&self, half: usize) -> Option<usize> {
        let [start, end] = self.pieces.get(half / 2)?.ends?;
        Some(if half.is_multiple_of(2) { start } else { end })
    }

    /// The direction and signed curvature with which a half edge leaves its tail.
    fn departure(&self, half: usize) -> Mapping<(f64, f64)> {
        let (piece, edge) = self.piece(half)?;
        let against = half % 2 == 1;
        let sense = if against { -1.0 } else { 1.0 };
        let (x, y, curvature) = match circle(edge)? {
            Some((_, radius)) => {
                let [from, to] = piece.range;
                let t = if against { to } else { from };
                (-sense * t.sin(), sense * t.cos(), sense / radius)
            }
            None => (
                sense * (edge.b[0] - edge.a[0]),
                sense * (edge.b[1] - edge.a[1]),
                0.0,
            ),
        };
        let angle = y.atan2(x).rem_euclid(TAU);
        let angle = if angle > TAU - TANGENT {
            angle - TAU
        } else {
            angle
        };
        Ok((angle, curvature))
    }

    /// The half edges out of each vertex, counterclockwise.
    fn stars(&self) -> Mapping<BTreeMap<usize, Vec<usize>>> {
        let mut stars: BTreeMap<usize, Vec<(f64, f64, usize)>> = BTreeMap::new();
        for half in 0..self.pieces.len() * 2 {
            if let Some(tail) = self.tail(half) {
                let (angle, curvature) = self.departure(half)?;
                stars
                    .entry(tail)
                    .or_default()
                    .push((angle, curvature, half));
            }
        }
        stars
            .into_iter()
            .map(|(at, mut star)| {
                star.sort_by(|a, b| a.0.total_cmp(&b.0));
                let mut ordered = Vec::with_capacity(star.len());
                for group in star.chunk_by_mut(|a, b| b.0 - a.0 <= TANGENT) {
                    group.sort_by(|a, b| a.1.total_cmp(&b.1));
                    if group
                        .windows(2)
                        .any(|pair| matches!(pair, [a, b] if b.1 - a.1 <= TANGENT))
                    {
                        return Err(refused("two sketch curves lie on one another"));
                    }
                    ordered.extend(group.iter().map(|entry| entry.2));
                }
                Ok((at, ordered))
            })
            .collect()
    }

    fn point(&self, half: usize, at: f64) -> Mapping<[f64; 2]> {
        let (_, edge) = self.piece(half)?;
        Ok(match circle(edge)? {
            Some(([x, y], radius)) => [x + radius * at.cos(), y + radius * at.sin()],
            None => [
                edge.a[0] + at * (edge.b[0] - edge.a[0]),
                edge.a[1] + at * (edge.b[1] - edge.a[1]),
            ],
        })
    }

    /// The signed area of a loop, positive when counterclockwise.
    fn area(&self, cycle: &[usize]) -> Mapping<f64> {
        let mut area = 0.0;
        for &half in cycle {
            let (piece, edge) = self.piece(half)?;
            let [from, to] = piece.range;
            let [a, b] = [self.point(half, from)?, self.point(half, to)?];
            let mut along = super::cross(a, b) / 2.0;
            if let Some((_, radius)) = circle(edge)? {
                let sweep = to - from;
                along += radius * radius * (sweep - sweep.sin()) / 2.0;
            }
            area += if half % 2 == 0 { along } else { -along };
        }
        Ok(area)
    }

    fn loop_edges(&self, cycle: &[usize]) -> Mapping<Ring> {
        let edges = cycle
            .iter()
            .map(|&half| {
                let (piece, edge) = self.piece(half)?;
                let mut part = edge.clone();
                if let Some([start, end]) = piece.ends {
                    part.a = *self.vertices.get(start).ok_or(BUDGET_LOSS)?;
                    part.b = *self.vertices.get(end).ok_or(BUDGET_LOSS)?;
                    part.range = piece.range;
                    part.closed = false;
                }
                Ok((part, half % 2 == 1))
            })
            .collect::<Mapping<_>>()?;
        Ok(Ring { edges })
    }

    fn trace(&mut self, recovery: &mut Recovery) -> Mapping<()> {
        let stars = self.stars()?;
        let halves = self.pieces.len() * 2;
        let mut seen: Vec<bool> = (0..halves).map(|_| false).collect();
        let mut cycles = Vec::new();
        for start in 0..halves {
            let mut cycle = Vec::new();
            let mut half = start;
            while seen.get(half) == Some(&false) {
                recovery.budget.work(1)?;
                *seen.get_mut(half).ok_or(BUDGET_LOSS)? = true;
                cycle.push(half);
                let Some(head) = self.tail(half ^ 1) else {
                    break;
                };
                // The next edge clockwise from the way back keeps the face on the left.
                let star = stars.get(&head).ok_or(BUDGET_LOSS)?;
                let back = star
                    .iter()
                    .position(|&out| out == half ^ 1)
                    .ok_or(BUDGET_LOSS)?;
                half = *star
                    .get((back + star.len() - 1) % star.len())
                    .ok_or(BUDGET_LOSS)?;
            }
            if !cycle.is_empty() {
                cycles.push(cycle);
            }
        }
        let mut parents: Vec<usize> = (0..self.vertices.len()).collect();
        for [start, end] in self.pieces.iter().filter_map(|piece| piece.ends) {
            let [start, end] = [start, end].map(|at| root(&parents, at));
            *parents.get_mut(start).ok_or(BUDGET_LOSS)? = end;
        }
        let component = |cycle: &[usize]| {
            let half = cycle.first().copied().unwrap_or_default();
            match self.tail(half) {
                Some(at) => (false, root(&parents, at)),
                None => (true, half / 2),
            }
        };
        let mut outers = Vec::new();
        let mut inners = Vec::new();
        for cycle in cycles {
            let area = self.area(&cycle)?;
            if area.abs() <= MEET * MEET {
                return Err(refused("the sketch has a region without area"));
            }
            let of = component(&cycle);
            if area > 0.0 {
                outers.push((area, of, self.loop_edges(&cycle)?, cycle));
            } else {
                inners.push((of, cycle));
            }
        }
        let mut faces: Vec<Face> = outers
            .iter()
            .map(|(.., cycle)| Face {
                outer: cycle.clone(),
                holes: Vec::new(),
            })
            .collect();
        for (of, cycle) in inners {
            let half = *cycle.first().ok_or(BUDGET_LOSS)?;
            let [from, to] = self.piece(half)?.0.range;
            let witness = self.point(half, from + (to - from) / 2.0)?;
            let mut holder: Option<(f64, usize)> = None;
            for (index, (area, other, ring, _)) in outers.iter().enumerate() {
                recovery.budget.work(ring.edges.len())?;
                if *other != of
                    && holder.is_none_or(|(least, _)| *area < least)
                    && ring.contains(witness)?
                {
                    holder = Some((*area, index));
                }
            }
            if let Some((_, index)) = holder {
                faces.get_mut(index).ok_or(BUDGET_LOSS)?.holes.push(cycle);
            }
        }
        let mut owner: Vec<Option<usize>> = (0..halves).map(|_| None).collect();
        for (index, face) in faces.iter().enumerate() {
            for &half in face.outer.iter().chain(face.holes.iter().flatten()) {
                *owner.get_mut(half).ok_or(BUDGET_LOSS)? = Some(index);
            }
        }
        self.faces = faces;
        self.owner = owner;
        Ok(())
    }

    /// The curve uses of one loop. Consecutive pieces of one curve are one use.
    fn ring(&self, cycle: &[usize], recovery: &mut Recovery) -> Mapping<Vec<RingUse>> {
        let mut met = BTreeSet::new();
        let mut runs: Vec<(usize, bool, [f64; 2])> = Vec::new();
        for &half in cycle {
            if self.tail(half).is_some_and(|at| !met.insert(at)) {
                return Err(refused("the present region touches itself"));
            }
            let (piece, _) = self.piece(half)?;
            let next = (piece.edge, half % 2 == 1, piece.range);
            match runs.last_mut() {
                Some(run) if run.0 == next.0 && run.1 == next.1 => extend(&mut run.2, next),
                _ => runs.push(next),
            }
        }
        if let [first, .., last] = runs.as_slice() {
            if first.0 == last.0 && first.1 == last.1 {
                let next = *first;
                runs.remove(0);
                let run = runs.last_mut().ok_or(BUDGET_LOSS)?;
                extend(&mut run.2, next);
            }
        }
        runs.into_iter()
            .map(|(index, reversed, [from, to])| {
                let edge = self.edges.get(index).ok_or(BUDGET_LOSS)?;
                recovery.budget.boundary(edge)?;
                let interval = if circle(edge)?.is_none() {
                    [from, to]
                } else if edge.closed && to - from >= TAU - TANGENT {
                    [0.0, TAU]
                } else if edge.closed {
                    let start = from.rem_euclid(TAU);
                    [start, start + (to - from)]
                } else {
                    [from, to]
                };
                Ok(RingUse {
                    entity: edge.id.clone(),
                    interval,
                    reversed,
                })
            })
            .collect()
    }
}

/// Grows a run by the piece that follows it in the loop.
fn extend(range: &mut [f64; 2], (_, reversed, [from, to]): (usize, bool, [f64; 2])) {
    if reversed {
        range[0] -= to - from;
    } else {
        range[1] += to - from;
    }
}
