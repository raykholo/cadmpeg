// SPDX-License-Identifier: Apache-2.0
//! The regions of the profile of an extrude, read from the material that it adds or removes.
//!
//! A line along the sketch normal through a point of a region meets the stored bodies before and
//! after the step. The step selects the region when the material on the line differs.

use std::collections::BTreeMap;
use std::f64::consts::TAU;

use serde_json::Value;

mod round;

use super::{along, circle, Asked, Net, Plane, Side, NEAR};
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

/// A face with no reading: its extent in the sketch and along the sketch normal.
type Shadow = [[f64; 3]; 2];

/// What a line along the sketch normal meets in a body.
#[derive(Default)]
struct Line {
    hits: Vec<f64>,
    /// The parts of the line where the stored faces do not decide that.
    blind: Spans,
}

impl Line {
    /// The parts of the line in the body, outside one part that holds every blind part.
    fn spans(mut self) -> Option<(Spans, Option<[f64; 2]>)> {
        self.hits.sort_by(f64::total_cmp);
        let hull = self
            .blind
            .into_iter()
            .reduce(|known, part| [known[0].min(part[0]), known[1].max(part[1])])
            .map(|[low, high]| [low - CLEAR, high + CLEAR]);
        let Some([low, high]) = hull else {
            return self
                .hits
                .len()
                .is_multiple_of(2)
                .then(|| (pairs(&self.hits), None));
        };
        // Each end of the line lies outside the body.
        let mut below: Vec<f64> = self.hits.iter().copied().filter(|at| *at < low).collect();
        if !below.len().is_multiple_of(2) {
            below.push(low);
        }
        let mut above: Vec<f64> = self.hits.iter().copied().filter(|at| *at > high).collect();
        if !above.len().is_multiple_of(2) {
            above.insert(0, high);
        }
        let mut spans = pairs(&below);
        spans.extend(pairs(&above));
        Some((spans, Some([low, high])))
    }
}

fn pairs(ends: &[f64]) -> Spans {
    ends.chunks_exact(2)
        .filter_map(|pair| match pair {
            [from, to] => Some([*from, *to]),
            _ => None,
        })
        .collect()
}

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
    let mut extent = [[f64::INFINITY; 3], [f64::NEG_INFINITY; 3]];
    for x in [low[0], high[0]] {
        for y in [low[1], high[1]] {
            for z in [low[2], high[2]] {
                let [u, v] = sketch.flat([x, y, z]);
                let corner = [u, v, sketch.height([x, y, z])];
                for (axis, at) in corner.into_iter().enumerate() {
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

    /// The parts of the sketch normal through `point` that lie in the body, and the part where the
    /// stored faces do not decide them; none where they contradict one another.
    fn spans(&self, sketch: &Plane, point: [f64; 2]) -> Option<(Spans, Option<[f64; 2]>)> {
        let mut line = Line::default();
        for [low, high] in &self.shadows {
            if (0..2)
                .all(|axis| point[axis] >= low[axis] - CLEAR && point[axis] <= high[axis] + CLEAR)
            {
                line.blind.push([low[2], high[2]]);
            }
        }
        let start = sketch.lift(point);
        for wall in &self.walls {
            let rate = super::dot(sketch.normal, wall.plane.normal);
            let at = -wall.plane.height(start) / rate;
            let mut hit = start;
            for (part, normal) in hit.iter_mut().zip(sketch.normal) {
                *part += at * normal;
            }
            match encloses(&wall.sides, wall.plane.flat(hit)) {
                Some(true) => line.hits.push(at),
                Some(false) => {}
                None => line.blind.push([at, at]),
            }
        }
        for round in &self.rounds {
            round.meet(start, sketch.normal, &mut line);
        }
        line.spans()
    }
}

/// The directions, in radians, in which a face counts its edges. Another direction serves where one
/// runs through a corner.
const RAYS: [f64; 4] = [0.0, 0.7, 1.9, 2.6];

/// Whether the loops `sides` enclose `point`; none where it lies too near to one.
fn encloses(sides: &[Side], point: [f64; 2]) -> Option<bool> {
    if sides.iter().any(|side| side.distance(point) <= CLEAR) {
        return None;
    }
    RAYS.into_iter().find_map(|ray| crosses(sides, point, ray))
}

/// Whether the ray from `point` in the direction `ray` meets the loops an odd number of times; none
/// where it runs through a corner or touches an arc.
fn crosses(sides: &[Side], point: [f64; 2], ray: f64) -> Option<bool> {
    let (sin, cos) = ray.sin_cos();
    // The ray is the first axis.
    let turned = |at: [f64; 2]| {
        let [x, y] = [at[0] - point[0], at[1] - point[1]];
        [x * cos + y * sin, y * cos - x * sin]
    };
    let mut count = 0;
    for side in sides {
        match side {
            Side::Line(ends) => {
                let [a, b] = ends.map(turned);
                if a[1].abs().min(b[1].abs()) <= NEAR {
                    return None;
                }
                let at = a[0] - a[1] / (b[1] - a[1]) * (b[0] - a[0]);
                let met = (a[1] > 0.0) != (b[1] > 0.0) && at > 0.0;
                count = usize::checked_add(count, usize::from(met))?;
            }
            Side::Arc {
                center,
                radius,
                from,
                sweep,
            } => {
                let [x, y] = turned(*center);
                if (y.abs() - radius).abs() <= NEAR {
                    return None;
                }
                if y.abs() > *radius {
                    continue;
                }
                let half = (radius * radius - y * y).sqrt();
                for out in [-half, half] {
                    let along = ((-y).atan2(out) + ray - from).rem_euclid(TAU);
                    let whole = *sweep >= TAU;
                    let near = along.min(TAU - along).min((along - sweep).abs());
                    if !whole && near * radius <= NEAR {
                        return None;
                    }
                    let met = (whole || along < *sweep) && x + out > 0.0;
                    count = usize::checked_add(count, usize::from(met))?;
                }
            }
        }
    }
    Some(!count.is_multiple_of(2))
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

impl Sample {
    /// Whether a part that no face decides lies in the reach of the step.
    fn hides(&self, reach: [f64; 2]) -> bool {
        self.blind
            .iter()
            .any(|[from, to]| *from < reach[1] && *to > reach[0])
    }

    /// Whether the step takes the line. None where the decided part of its reach has nothing
    /// that the step can change: free space for an addition, material for a cut.
    fn taken(&self, reach: [f64; 2], adds: bool) -> Mapping<Option<bool>> {
        let free = without(&vec![reach], &self.before);
        let open = if adds {
            free
        } else {
            without(&vec![reach], &free)
        };
        let open = without(&open, &self.blind);
        if open.is_empty() {
            return Ok(None);
        }
        let taken = same(&self.changed, &open);
        if !taken && !self.changed.is_empty() {
            return Err(UNCLEAR.into());
        }
        Ok(Some(taken))
    }
}

/// The distance from `from` along the unit vector `run` to the nearest sketch curve.
fn reach(net: &Net, from: [f64; 2], run: [f64; 2]) -> Option<f64> {
    let mut nearest: Option<f64> = None;
    for edge in &net.edges {
        let mut offer = |at: f64| {
            let point = [from[0] + at * run[0], from[1] + at * run[1]];
            if at > NEAR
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
        // No point lies clear of both sides of a narrower region.
        if let Some(reach) = reach(net, from, inward).filter(|reach| *reach > 2.0 * CLEAR) {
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
    /// The parts of the line that the stored faces do not decide.
    blind: Spans,
}

/// The regions whose material the step changes: it adds to `before`, or removes from it.
/// The number of the regions that the queries select decides the regions that no line decides.
pub(super) fn selected(
    net: &Net,
    sketch: &Plane,
    states: [&[&Value]; 2],
    adds: bool,
    asked: &Asked,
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
        .flat_map(|body| [body.walls.len(), body.rounds.len(), body.shadows.len()])
        .try_fold(0, usize::checked_add)
        .ok_or(BUDGET_LOSS)?;
    let on = |bodies: &[Body], point, blind: &mut Spans| -> Option<Spans> {
        let mut spans = Vec::new();
        for body in bodies {
            let (inside, hidden) = body.spans(sketch, point)?;
            spans.extend(inside);
            blind.extend(hidden);
        }
        Some(union(spans))
    };
    let mut read: Vec<Vec<Sample>> = Vec::new();
    for face in 0..net.faces.len() {
        let mut samples = Vec::new();
        let [interior, rim] = points(net, face)?;
        let inner = interior.len();
        let mut clear = 0;
        for (index, point) in interior.into_iter().chain(rim).enumerate() {
            if index < inner && clear == SAMPLES {
                continue;
            }
            recovery.budget.work(faces)?;
            let mut blind = Vec::new();
            let (Some(before), Some(after)) = (
                on(&before, point, &mut blind),
                on(&after, point, &mut blind),
            ) else {
                continue;
            };
            let blind = union(blind);
            clear = usize::checked_add(clear, usize::from(blind.is_empty())).ok_or(BUDGET_LOSS)?;
            let [changed, other] = [without(&after, &before), without(&before, &after)]
                .map(|parts| without(&parts, &blind));
            let (changed, other) = if adds {
                (changed, other)
            } else {
                (other, changed)
            };
            if !other.is_empty() {
                return Err("the step changes material against its operation".into());
            }
            samples.push(Sample {
                before,
                changed,
                blind,
            });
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
    let mut open = Vec::new();
    for (face, samples) in read.iter().enumerate() {
        let mut shown = None;
        // A line with an undecided part in the reach counts only where no other line decides.
        for partly in [false, true] {
            if shown.is_some() {
                break;
            }
            for sample in samples.iter().filter(|s| s.hides(reach) == partly) {
                let Some(taken) = sample.taken(reach, adds)? else {
                    continue;
                };
                if shown.is_some_and(|known| known != taken) {
                    return Err(UNCLEAR.into());
                }
                shown = Some(taken);
            }
        }
        match shown {
            Some(true) => selected.push(face),
            Some(false) => {}
            None if asked.doubtful.contains(&face) => open.push(face),
            None => {}
        }
    }
    if open.is_empty() {
        return Ok(selected);
    }
    let missing = asked
        .count
        .filter(|_| selected.iter().all(|face| asked.doubtful.contains(face)))
        .and_then(|count| count.checked_sub(selected.len()));
    if missing == Some(open.len()) && open.iter().all(|face| asked.fitting.contains(face)) {
        selected.extend(open);
        selected.sort_unstable();
    } else if missing != Some(0) {
        return Err(UNCLEAR.into());
    }
    Ok(selected)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_line_keeps_what_it_meets_outside_the_part_that_no_face_decides() {
        let line = |hits: &[f64], blind: &[[f64; 2]]| {
            Line {
                hits: hits.to_vec(),
                blind: blind.to_vec(),
            }
            .spans()
        };
        assert_eq!(
            line(&[8.0, 1.0, 3.0, 5.0], &[]),
            Some((vec![[1.0, 3.0], [5.0, 8.0]], None))
        );
        assert_eq!(line(&[1.0, 3.0, 5.0], &[]), None);
        // The body runs from 5 into the undecided part, and from there to 30.
        let hull = [20.0 - CLEAR, 22.0 + CLEAR];
        assert_eq!(
            line(&[30.0, 1.0, 3.0, 5.0, 21.5], &[[20.0, 20.0], [21.0, 22.0]]),
            Some((
                vec![[1.0, 3.0], [5.0, hull[0]], [hull[1], 30.0]],
                Some(hull)
            ))
        );
    }

    #[test]
    fn a_line_with_an_undecided_part_in_the_reach_counts_by_its_other_part() {
        let sample = |before: [f64; 2], changed: &[[f64; 2]], blind: [f64; 2]| Sample {
            before: vec![before],
            changed: changed.to_vec(),
            blind: vec![blind],
        };
        let reach = [0.0, 6.0];
        // The body begins at 7, and no face decides the line from 5 to 7.
        let added = |changed| sample([7.0, 9.0], changed, [5.0, 7.0]).taken(reach, true);
        assert!(sample([7.0, 9.0], &[], [5.0, 7.0]).hides(reach));
        assert_eq!(added(&[[0.0, 5.0]]), Ok(Some(true)));
        assert_eq!(added(&[]), Ok(Some(false)));
        assert_eq!(added(&[[0.0, 3.0]]), Err(UNCLEAR.into()));
        // A cut takes the material below the undecided part.
        let cut = |changed| sample([2.0, 5.0], changed, [5.0, 7.0]).taken(reach, false);
        assert_eq!(cut(&[[2.0, 5.0]]), Ok(Some(true)));
        assert_eq!(cut(&[]), Ok(Some(false)));
        // Nothing is left to decide.
        assert_eq!(
            sample([7.0, 9.0], &[], [-1.0, 7.0]).taken(reach, true),
            Ok(None)
        );
    }

    #[test]
    fn a_face_counts_its_edges_in_a_direction_that_meets_no_corner() {
        // A square with corners on both axes. Each edge states its own copy of a corner.
        let off = 1e-15;
        let sides = [
            Side::Line([[2.0, off], [0.0, 2.0]]),
            Side::Line([[0.0, 2.0], [-2.0, off]]),
            Side::Line([[-2.0, -off], [0.0, -2.0]]),
            Side::Line([[0.0, -2.0], [2.0, -off]]),
        ];
        assert_eq!(crosses(&sides, [0.5, 0.0], 0.0), None);
        assert_eq!(encloses(&sides, [0.5, 0.0]), Some(true));
        assert_eq!(encloses(&sides, [-3.0, 0.0]), Some(false));
        assert_eq!(encloses(&sides, [1.0, 1.0]), None);
    }

    #[test]
    fn a_hole_in_two_arcs_holds_its_center_and_each_point_of_its_diameter() {
        let arc = |radius, from, sweep| Side::Arc {
            center: [0.3, 0.1],
            radius,
            from,
            sweep,
        };
        let half = std::f64::consts::PI;
        for from in [0.0, 0.7, -2.0] {
            let ring = [
                arc(3.0, 0.0, TAU),
                arc(2.0, from, half),
                arc(2.0, from + half, half),
            ];
            for along in [-2.5_f64, -1.0, 0.0, 1.0, 2.5] {
                let point = [0.3 + along * from.cos(), 0.1 + along * from.sin()];
                assert_eq!(encloses(&ring, point), Some(along.abs() > 2.0));
            }
        }
    }

    #[test]
    fn a_chord_under_the_point_does_not_hide_it_from_its_arc() {
        // The upper half disc of radius 2, with its chord in two pieces.
        let sides = [
            Side::Arc {
                center: [0.0, 0.0],
                radius: 2.0,
                from: 0.0,
                sweep: std::f64::consts::PI,
            },
            Side::Line([[-2.0, 0.0], [0.5, 0.0]]),
            Side::Line([[0.5, 0.0], [2.0, 0.0]]),
        ];
        assert_eq!(encloses(&sides, [0.0, 1.0]), Some(true));
        assert_eq!(encloses(&sides, [0.0, -1.0]), Some(false));
        assert_eq!(encloses(&sides, [-3.0, 0.0]), Some(false));
        assert_eq!(encloses(&sides, [1.8, 1.8]), Some(false));
    }
}
