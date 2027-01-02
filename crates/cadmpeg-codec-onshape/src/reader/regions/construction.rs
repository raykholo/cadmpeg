// SPDX-License-Identifier: Apache-2.0
//! A region pick stored while one of its curves was not yet construction geometry.
//!
//! The pick is read as the one present region that borders every curve it names
//! that still bounds regions, on the stated side of that curve.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::TAU;
use std::rc::Rc;

use serde_json::Value;

use super::chords::{chords, Bent};
use super::closing::undivided;
use super::{
    id, kind, operation, rows, sketch, text, Edge, EdgeKind, FaceRegion, Mapping, Recovery, Ring,
    RingUse, SketchEntityId, SolvedSketch, TrimmedRegion, BUDGET_LOSS,
};
use crate::reader::sketch::{FaceEdge, SolvedEntity};

mod outline;

pub(in crate::reader) use outline::{charge_rings, other_sides, profile as outline_profile, Sides};

/// The refusal of a boundary that names construction geometry.
pub(super) const REFUSAL: &str = "a sketch-region boundary selects construction geometry";

/// Sketch points this close, in millimetres, are one vertex.
pub(super) const MEET: f64 = 1e-6;
/// Two vertices closer than this, in millimetres, cannot be told apart reliably.
const APART: f64 = 1e-3;
/// Directions closer than this, in radians, are tangent at their vertex.
const TANGENT: f64 = 1e-7;
/// A curve that leaves the end of a spline this close to it, in radians, can lie on either side of
/// its first chord.
const ALONG_CHORD: f64 = 1e-2;
/// How near the end of a spline, in millimetres, a curve from that end may be close to it.
const NEAR_END: f64 = 0.1;
/// The refusal of a curve that meets a spline between its ends.
const MET_SPLINE: &str = "a sketch curve meets a spline between its ends, or comes too close to it";
/// The refusal of two curves that run along one another.
const OVERLAID: &str = "two sketch curves lie on one another";

fn refused(reason: impl std::fmt::Display) -> String {
    format!("{REFUSAL}, and {reason}")
}

/// A refusal of the arrangement as a refusal of the pick. An exhausted budget stays itself.
fn unarranged(reason: String) -> String {
    if reason == BUDGET_LOSS {
        reason
    } else {
        refused(reason)
    }
}

/// One curve of the pick, and whether the region lies to the left of the curve.
pub(super) struct Named {
    pub(super) source: String,
    pub(super) curve: SketchEntityId,
    pub(super) left: bool,
}

/// The side and the source curve of one directed boundary of a face query of the sketch
/// `native`.
pub(super) fn boundary<'a>(stored: &'a Value, native: &str) -> Mapping<(i64, &'a str)> {
    let [edge, side] = stored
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
    Ok((side, text(derived, "sketchEntityId")?))
}

/// The present regions that border every curve of `named` on its stated side.
pub(super) fn bordering_all(
    net: &Net,
    named: &[Named],
    recovery: &mut Recovery,
) -> Mapping<Vec<usize>> {
    let mut candidates: Option<BTreeSet<usize>> = None;
    for named in named {
        recovery.budget.work(
            net.owner
                .len()
                .checked_add(net.repeated.len())
                .ok_or(BUDGET_LOSS)?,
        )?;
        let bordering = net.beside(named.left, |edge, _| edge.id == named.curve);
        candidates = Some(match candidates {
            Some(known) => known.intersection(&bordering).copied().collect(),
            None => bordering,
        });
    }
    Ok(candidates.into_iter().flatten().collect())
}

/// The present region of a query whose stored region a construction curve bounded.
pub(super) fn face(
    resolved: &Value,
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
    for stored in rows(disambiguation, "entities")? {
        let (side, source) = boundary(stored, native)?;
        let curve = id("entity", &format!("{native}/{source}"));
        recovery.budget.work(solved.all_entities().count())?;
        let Some(entity) = solved.entity(&curve) else {
            return Err(refused(format_args!(
                "the curve {source} of the query no longer exists"
            )));
        };
        let clockwise = entity.side_clockwise()?;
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
        arc_sense: super::ArcSense::Stated,
        boundary_inferred: false,
        arrangement_assumed: false,
    })
}

pub(super) fn select(
    solved: &SolvedSketch,
    named: &[Named],
    recovery: &mut Recovery,
) -> Mapping<TrimmedRegion> {
    if named.is_empty() {
        return Err(refused("no curve of the query bounds a present region"));
    }
    let net = Net::of(solved, &[], recovery).map_err(unarranged)?;
    net.require_clear_ends(recovery).map_err(unarranged)?;
    let names = named
        .iter()
        .map(|named| named.source.as_str())
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect::<Vec<_>>()
        .join(", ");
    let candidates = bordering_all(&net, named, recovery)?;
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
    net.face_area(*face)
        .and_then(|area| {
            undivided(
                solved,
                area,
                |faced, recovery| bordering_all(faced, named, recovery),
                recovery,
            )
        })
        .map_err(unarranged)?;
    net.region(*face, recovery).map_err(unarranged)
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
pub(super) struct Net {
    /// The curves of the sketch, then the edges of the sketched face. A spline is the run of its
    /// chords.
    edges: Vec<Edge>,
    /// The count of the edges that are curves of the sketch.
    drawn: usize,
    bent: Vec<Bent>,
    /// The sketch holds a text, whose letters are not in the arrangement.
    lettered: bool,
    vertices: Vec<[f64; 2]>,
    /// The vertices at which one piece ends and nothing else meets it, before such pieces go.
    loose: Vec<usize>,
    /// The connected part of the sketch that each vertex belongs to, before such pieces go.
    parts: Vec<usize>,
    pieces: Vec<Piece>,
    /// Each piece of a sketch curve that runs along an earlier piece, and that piece.
    repeated: Vec<[Piece; 2]>,
    faces: Vec<Face>,
    /// The face to the left of each half edge; none for the outside.
    owner: Vec<Option<usize>>,
}

/// The center and radius of a circle or an arc; none for a line.
fn circle(edge: &Edge) -> Option<([f64; 2], f64)> {
    edge.conic.map(|conic| (conic.center, conic.radii[0]))
}

fn gap([a, b]: [f64; 2], [c, d]: [f64; 2]) -> f64 {
    (a - c).hypot(b - d)
}

/// The parameter of `point` on `edge`, when the point lies on the edge.
fn parameter(edge: &Edge, point: [f64; 2]) -> Option<f64> {
    let Some((center, radius)) = circle(edge) else {
        let [dx, dy] = [edge.b[0] - edge.a[0], edge.b[1] - edge.a[1]];
        let length = dx.hypot(dy);
        let [x, y] = [point[0] - edge.a[0], point[1] - edge.a[1]];
        let along = (x * dx + y * dy) / length;
        let off = (x * dy - y * dx).abs() / length;
        return (off <= MEET && along >= -MEET && along <= length + MEET)
            .then(|| (along / length).clamp(0.0, 1.0));
    };
    if (gap(point, center) - radius).abs() > MEET {
        return None;
    }
    let [from, to] = edge.range;
    let angle = (point[1] - center[1]).atan2(point[0] - center[0]);
    let offset = (angle - from).rem_euclid(TAU);
    if edge.closed {
        return Some(angle.rem_euclid(TAU));
    }
    if gap(point, edge.a) <= MEET {
        Some(from)
    } else if gap(point, edge.b) <= MEET {
        Some(to)
    } else {
        (offset <= to - from).then_some(from + offset)
    }
}

/// The point of `edge` at the parameter `at`.
fn along(edge: &Edge, at: f64) -> [f64; 2] {
    match circle(edge) {
        Some(([x, y], radius)) => [x + radius * at.cos(), y + radius * at.sin()],
        None => [
            edge.a[0] + at * (edge.b[0] - edge.a[0]),
            edge.a[1] + at * (edge.b[1] - edge.a[1]),
        ],
    }
}

/// The distance from `point` to the nearest point of `edge`.
fn clearance(edge: &Edge, point: [f64; 2]) -> f64 {
    let ends = gap(point, edge.a).min(gap(point, edge.b));
    let Some((center, radius)) = circle(edge) else {
        let along = [edge.b[0] - edge.a[0], edge.b[1] - edge.a[1]];
        let offset = [point[0] - edge.a[0], point[1] - edge.a[1]];
        let at = super::dot(offset, along) / super::dot(along, along);
        return if (0.0..=1.0).contains(&at) {
            super::cross(along, offset).abs() / along[0].hypot(along[1])
        } else {
            ends
        };
    };
    let [from, to] = edge.range;
    let angle = (point[1] - center[1]).atan2(point[0] - center[0]);
    if (angle - from).rem_euclid(TAU) <= to - from {
        (gap(point, center) - radius).abs()
    } else {
        ends
    }
}

/// The points where the carriers of two curves meet. Coincident carriers give
/// none: their pieces split at the end points and then repeat.
fn crossings(first: &Edge, second: &Edge) -> Vec<[f64; 2]> {
    match (circle(first), circle(second)) {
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
    }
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

/// Whether the circles of two curves are no more than `within` apart.
fn coincident(first: &Edge, second: &Edge, within: f64) -> bool {
    match (circle(first), circle(second)) {
        (Some((from, one)), Some((to, other))) => {
            gap(from, to) <= within && (one - other).abs() <= within
        }
        _ => false,
    }
}

/// Whether `piece` of `edge` lies in the part `listed` of that curve.
fn within(listed: &Edge, edge: &Edge, piece: &Piece) -> bool {
    let [from, to] = listed.range;
    let middle = f64::midpoint(piece.range[0], piece.range[1]);
    edge.id == listed.id
        && if matches!(edge.kind, EdgeKind::Line) {
            from <= middle && middle <= to
        } else {
            (middle - from).rem_euclid(TAU) <= to - from
        }
}

fn vertex(vertices: &mut Vec<[f64; 2]>, point: [f64; 2]) -> usize {
    vertices
        .iter()
        .position(|known| gap(*known, point) <= MEET)
        .unwrap_or_else(|| {
            let index = vertices.len();
            vertices.push(point);
            index
        })
}

/// Refuses a spline that another curve, or the spline itself, meets or nears between its ends.
fn require_free_run(
    edges: &[Edge],
    cuts: &[BTreeSet<usize>],
    spline: &Bent,
    recovery: &mut Recovery,
) -> Mapping<()> {
    let run = edges.get(spline.edges.clone()).ok_or(BUDGET_LOSS)?;
    let ([first, ..], [.., last]) = (run, run) else {
        return Err(BUDGET_LOSS.into());
    };
    let ends = [first.a, last.b];
    if gap(first.a, last.b) <= APART {
        return Err("the sketch has a closed spline, which this reading does not cover".into());
    }
    let own = cuts.get(spline.edges.clone()).ok_or(BUDGET_LOSS)?;
    if own.iter().any(|cut| cut.len() != 2) {
        return Err(MET_SPLINE.into());
    }
    recovery
        .budget
        .work(run.len().checked_mul(edges.len()).ok_or(BUDGET_LOSS)?)?;
    for (at, other) in edges.iter().enumerate() {
        if spline.edges.contains(&at) {
            continue;
        }
        let from = ends.map(|end| parameter(other, end).is_some());
        let met = run.iter().skip(1).map(|chord| chord.a).any(|joint| {
            let beside_end = ends
                .iter()
                .zip(from)
                .any(|(end, meets)| meets && gap(*end, joint) <= NEAR_END);
            !beside_end && clearance(other, joint) <= APART
        });
        if met {
            return Err(MET_SPLINE.into());
        }
    }
    Ok(())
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

/// The arrangement of one sketch, with the curves and the face edges that it was built from.
pub(super) struct Built {
    entities: Vec<SolvedEntity>,
    face: Vec<FaceEdge>,
    net: Mapping<Rc<Net>>,
}

impl Net {
    /// The arrangement of the solid curves of `solved` with the edges `face` of the body face
    /// that carries the sketch. The picks of one sketch share it.
    pub(super) fn of(
        solved: &SolvedSketch,
        face: &[FaceEdge],
        recovery: &mut Recovery,
    ) -> Mapping<Rc<Self>> {
        recovery.check()?;
        let known = recovery
            .nets
            .get(solved.id.as_str())
            .map_or(&[][..], Vec::as_slice);
        let work = solved
            .entities
            .len()
            .checked_add(face.len())
            .and_then(|curves| curves.checked_mul(known.len()))
            .ok_or(BUDGET_LOSS)?;
        recovery.budget.work(work)?;
        if let Some(built) = known
            .iter()
            .find(|built| built.entities == solved.entities && built.face == face)
        {
            return built.net.clone();
        }
        let net = Self::new(solved, face, recovery).map(Rc::new);
        recovery
            .nets
            .entry(solved.id.as_str().to_owned())
            .or_default()
            .push(Built {
                entities: solved.entities.clone(),
                face: face.to_vec(),
                net: net.clone(),
            });
        net
    }

    /// A face edge that runs along a sketch curve gives way to it.
    fn new(solved: &SolvedSketch, face: &[FaceEdge], recovery: &mut Recovery) -> Mapping<Self> {
        let mut edges = Vec::new();
        let mut bent = Vec::new();
        let mut lettered = false;
        let mut drawn = 0_usize;
        for (entity, of_face) in solved
            .entities
            .iter()
            .map(|entity| (entity, false))
            .chain(face.iter().map(|edge| (&edge.curve, true)))
        {
            let curve = entity.geometry.kind();
            if entity.construction || curve == "point" {
                continue;
            }
            if curve == "text" {
                lettered = true;
                continue;
            }
            if curve == "nurbs" && !of_face {
                let (run, domain) = chords(entity)?;
                recovery.budget.work(run.len())?;
                let start = edges.len();
                edges.extend(run);
                drawn = edges.len();
                bent.push(Bent {
                    edges: start..drawn,
                    domain,
                });
                continue;
            }
            if !matches!(curve, "line" | "circle" | "arc") {
                return Err(format!(
                    "the sketch also has a {curve} curve, which this reading does not cover"
                ));
            }
            let edge = Edge::from_solved(entity, None)?;
            // A line with one vertex for both ends bounds and divides nothing.
            if !of_face && matches!(edge.kind, EdgeKind::Line) && gap(edge.a, edge.b) <= MEET {
                continue;
            }
            let empty = match circle(&edge) {
                Some((_, radius)) => radius <= APART,
                None => gap(edge.a, edge.b) <= APART,
            };
            if empty {
                return Err("the sketch has a degenerate curve".into());
            }
            edges.push(edge);
            drawn = drawn
                .checked_add(usize::from(!of_face))
                .ok_or(BUDGET_LOSS)?;
        }
        let count = edges.len();
        recovery
            .budget
            .work(count.checked_mul(count).ok_or(BUDGET_LOSS)?)?;
        let mut vertices = Vec::new();
        let mut cuts: Vec<BTreeSet<usize>> = edges.iter().map(|_| BTreeSet::new()).collect();
        for (i, first) in edges.iter().enumerate() {
            if !first.closed {
                for point in [first.a, first.b] {
                    recovery.budget.work(vertices.len())?;
                    let end = vertex(&mut vertices, point);
                    cuts.get_mut(i).ok_or(BUDGET_LOSS)?.insert(end);
                }
            }
            for (j, second) in edges.iter().enumerate().skip(i).skip(1) {
                // A face edge that runs along a sketch circle gives way to it below.
                if j < drawn
                    && first.closed
                    && second.closed
                    && coincident(first, second, APART)
                    && !coincident(first, second, MEET)
                {
                    return Err(OVERLAID.into());
                }
                let mut points = crossings(first, second);
                for (one, other) in [(first, second), (second, first)] {
                    if !one.closed {
                        points.extend(
                            [one.a, one.b]
                                .into_iter()
                                .filter(|point| parameter(other, *point).is_some()),
                        );
                    }
                }
                for point in points {
                    if parameter(first, point).is_some() && parameter(second, point).is_some() {
                        recovery.budget.work(vertices.len())?;
                        let shared = vertex(&mut vertices, point);
                        for edge in [i, j] {
                            cuts.get_mut(edge).ok_or(BUDGET_LOSS)?.insert(shared);
                        }
                    }
                }
            }
        }
        for spline in &bent {
            require_free_run(&edges, &cuts, spline, recovery)?;
        }
        recovery.budget.work(
            vertices
                .len()
                .checked_mul(vertices.len())
                .ok_or(BUDGET_LOSS)?,
        )?;
        for (i, first) in vertices.iter().enumerate() {
            let near = vertices
                .iter()
                .skip(i)
                .skip(1)
                .map(|other| gap(*first, *other))
                .find(|distance| *distance <= APART);
            if let Some(distance) = near {
                return Err(format!(
                    "two sketch points are too close to separate: the gap between them is {distance:.6} mm"
                ));
            }
        }
        let mut pieces = Vec::new();
        for (index, (edge, cut)) in edges.iter().zip(&cuts).enumerate() {
            let mut stops = cut
                .iter()
                .map(|&at| {
                    let point = *vertices.get(at).ok_or(BUDGET_LOSS)?;
                    Ok((parameter(edge, point).ok_or(BUDGET_LOSS)?, at))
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
        let mut net = Self {
            edges,
            drawn,
            bent,
            lettered,
            vertices,
            loose: Vec::new(),
            parts: Vec::new(),
            pieces,
            repeated: Vec::new(),
            faces: Vec::new(),
            owner: Vec::new(),
        };
        net.drop_repeated(drawn, recovery)?;
        net.prune(recovery)?;
        net.trace(recovery)?;
        Ok(net)
    }

    fn spline(&self, edge: usize) -> Option<&Bent> {
        self.bent.iter().find(|spline| spline.edges.contains(&edge))
    }

    /// Refuses a sketch with a text where the reading takes every region of the sketch.
    pub(super) fn require_no_text(&self) -> Mapping<()> {
        if self.lettered {
            Err("the sketch also has a text curve, which this reading does not cover".into())
        } else {
            Ok(())
        }
    }

    /// Refuses a sketch with a spline or a text where the reading compares whole curves.
    fn require_plain(&self) -> Mapping<()> {
        self.require_no_text()?;
        if self.bent.is_empty() {
            Ok(())
        } else {
            Err("the sketch also has a nurbs curve, which this reading does not cover".into())
        }
    }

    /// Keeps one piece of those that run along one another, so that each stretch bounds once.
    /// A piece of one of the first `drawn` curves that goes stays known by its curve.
    fn drop_repeated(&mut self, drawn: usize, recovery: &mut Recovery) -> Mapping<()> {
        let mut kept: Vec<Piece> = Vec::with_capacity(self.pieces.len());
        for &piece in &self.pieces {
            recovery.budget.work(kept.len())?;
            let mut along = None;
            for &known in &kept {
                if self.same_stretch(&known, &piece)? {
                    along = Some(known);
                    break;
                }
            }
            match along {
                Some(known) if piece.edge < drawn => self.repeated.push([piece, known]),
                Some(_) => {}
                None => kept.push(piece),
            }
        }
        self.pieces = kept;
        Ok(())
    }

    /// Whether two pieces have the same ends and the same run between them.
    fn same_stretch(&self, first: &Piece, second: &Piece) -> Mapping<bool> {
        let sorted = |piece: &Piece| {
            piece
                .ends
                .map(|[start, end]| [start.min(end), start.max(end)])
        };
        if sorted(first) != sorted(second) {
            return Ok(false);
        }
        let [one, other] = [first, second].map(|piece| self.edges.get(piece.edge));
        let [one, other] = [one.ok_or(BUDGET_LOSS)?, other.ok_or(BUDGET_LOSS)?];
        let middle =
            |edge: &Edge, piece: &Piece| along(edge, f64::midpoint(piece.range[0], piece.range[1]));
        // A whole circle has at most one vertex, so its middle alone does not state its size.
        let whole = first.ends.is_none_or(|[start, end]| start == end);
        Ok(gap(middle(one, first), middle(other, second)) <= MEET
            && (!whole || coincident(one, other, MEET)))
    }

    /// Refuses a free curve end that comes too close to another curve to be called free.
    pub(super) fn require_clear_ends(&self, recovery: &mut Recovery) -> Mapping<()> {
        for &at in &self.loose {
            let point = *self.vertices.get(at).ok_or(BUDGET_LOSS)?;
            recovery.budget.work(self.edges.len())?;
            for edge in &self.edges {
                if parameter(edge, point).is_none() && clearance(edge, point) <= APART {
                    return Err(
                        "a sketch curve ends too close to another curve to separate them".into(),
                    );
                }
            }
        }
        Ok(())
    }

    /// Drops the pieces that bound no region because nothing meets one of their ends.
    fn prune(&mut self, recovery: &mut Recovery) -> Mapping<()> {
        let mut parents: Vec<usize> = (0..self.vertices.len()).collect();
        for [start, end] in self.pieces.iter().filter_map(|piece| piece.ends) {
            let [start, end] = [start, end].map(|at| root(&parents, at));
            *parents.get_mut(start).ok_or(BUDGET_LOSS)? = end;
        }
        self.parts = (0..self.vertices.len())
            .map(|at| root(&parents, at))
            .collect();
        let Self {
            vertices,
            pieces,
            loose,
            ..
        } = self;
        let mut first = true;
        loop {
            recovery.budget.work(pieces.len())?;
            let mut degree: Vec<usize> = vertices.iter().map(|_| 0).collect();
            for end in pieces.iter().filter_map(|piece| piece.ends).flatten() {
                let count = degree.get_mut(end).ok_or(BUDGET_LOSS)?;
                *count = count.checked_add(1).ok_or(BUDGET_LOSS)?;
            }
            if first {
                *loose = (0..degree.len())
                    .filter(|&at| degree.get(at) == Some(&1))
                    .collect();
                first = false;
            }
            let before = pieces.len();
            pieces.retain(|piece| {
                piece.ends.is_none_or(|ends| {
                    ends.iter()
                        .all(|&end| degree.get(end).is_some_and(|&n| n > 1))
                })
            });
            if pieces.len() == before {
                return Ok(());
            }
        }
    }

    pub(super) fn region(&self, face: usize, recovery: &mut Recovery) -> Mapping<TrimmedRegion> {
        let face = self.faces.get(face).ok_or(BUDGET_LOSS)?;
        let outer = self.ring(&face.outer, recovery)?;
        let holes = face
            .holes
            .iter()
            .map(|hole| self.ring(hole, recovery))
            .collect::<Mapping<_>>()?;
        Ok(TrimmedRegion { outer, holes })
    }

    /// The area of a face less its holes.
    pub(super) fn face_area(&self, face: usize) -> Mapping<f64> {
        let face = self.faces.get(face).ok_or(BUDGET_LOSS)?;
        let mut area = self.area(&face.outer)?;
        for hole in &face.holes {
            area += self.area(hole)?;
        }
        Ok(area)
    }

    /// Whether an edge of the sketched face parts one of `faces` from a region that is not one of
    /// them.
    fn parts_at_face_edge(&self, faces: &[usize]) -> bool {
        let taken = |half: Option<&Option<usize>>| {
            half.copied()
                .flatten()
                .is_some_and(|face| faces.contains(&face))
        };
        self.pieces
            .iter()
            .zip(self.owner.chunks(2))
            .any(|(piece, sides)| {
                piece.edge >= self.drawn && taken(sides.first()) != taken(sides.get(1))
            })
    }

    /// Whether `id` is a whole circle or ellipse that no other curve meets.
    fn is_ring(&self, id: &SketchEntityId) -> bool {
        self.runs(|edge, _| edge.id == *id).into_iter().any(|half| {
            self.pieces
                .get(half / 2)
                .is_some_and(|piece| piece.ends.is_none())
        })
    }

    /// Whether a part of the curve `id` has a region on each side.
    fn parts_at(&self, id: &SketchEntityId) -> bool {
        self.runs(|edge, _| edge.id == *id).into_iter().any(|half| {
            [half, half ^ 1]
                .iter()
                .all(|&side| self.owner.get(side).copied().flatten().is_some())
        })
    }

    /// The half edges that run along the pieces of the curves that `of` takes. A piece that
    /// gave way to another curve runs along the piece of that curve.
    fn runs(&self, of: impl Fn(&Edge, &Piece) -> bool) -> Vec<usize> {
        let takes = |piece: &Piece| {
            self.edges
                .get(piece.edge)
                .is_some_and(|edge| of(edge, piece))
        };
        let own = (0..self.pieces.len())
            .filter(|&index| self.pieces.get(index).is_some_and(takes))
            .filter_map(|index| index.checked_mul(2));
        let given = self.repeated.iter().filter_map(|[piece, known]| {
            if !takes(piece) {
                return None;
            }
            let index = self
                .pieces
                .iter()
                .position(|at| at.edge == known.edge && at.range == known.range)?;
            // Circles run counterclockwise, so only lines can run against one another.
            let against = piece.ends != known.ends;
            index.checked_mul(2)?.checked_add(usize::from(against))
        });
        own.chain(given).collect()
    }

    /// The faces on one side of the pieces of the curves that `of` takes.
    fn beside(&self, left: bool, of: impl Fn(&Edge, &Piece) -> bool) -> BTreeSet<usize> {
        self.runs(of)
            .into_iter()
            .filter_map(|half| {
                self.owner
                    .get(if left { half } else { half ^ 1 })
                    .copied()
                    .flatten()
            })
            .collect()
    }

    /// The faces on one side of the curve `id`.
    pub(super) fn along(&self, id: &SketchEntityId, left: bool) -> BTreeSet<usize> {
        self.beside(left, |edge, _| edge.id == *id)
    }

    /// The faces on one side of the piece of the curve `id` that starts at `vertex`, or that
    /// ends there.
    pub(super) fn at_vertex(
        &self,
        id: &SketchEntityId,
        vertex: usize,
        start: bool,
        left: bool,
    ) -> BTreeSet<usize> {
        self.beside(left, |edge, piece| {
            edge.id == *id
                && piece
                    .ends
                    .is_some_and(|[from, to]| (if start { from } else { to }) == vertex)
        })
    }

    /// The faces on one side of the piece of the circle `id` that holds the point at `angle`.
    pub(super) fn at_angle(&self, id: &SketchEntityId, angle: f64, left: bool) -> BTreeSet<usize> {
        self.beside(left, |edge, piece| {
            let [from, to] = piece.range;
            edge.id == *id && (angle - from).rem_euclid(TAU) <= to - from
        })
    }

    /// Whether the curve `id` is in the arrangement. A face edge along a sketch curve is not.
    pub(super) fn holds(&self, id: &SketchEntityId) -> bool {
        self.edges.iter().any(|edge| edge.id == *id)
    }

    /// The vertices that lie on the curve `id` and on each of `partners`, with the parameter on
    /// the curve: the fraction of a line, or the angle on a circle.
    pub(super) fn shared(
        &self,
        id: &SketchEntityId,
        partners: &[SketchEntityId],
        recovery: &mut Recovery,
    ) -> Mapping<Vec<(f64, usize)>> {
        recovery.budget.work(
            self.edges
                .len()
                .checked_add(self.vertices.len())
                .zip(partners.len().checked_add(1))
                .and_then(|(places, rounds)| places.checked_mul(rounds))
                .ok_or(BUDGET_LOSS)?,
        )?;
        let find = |id: &SketchEntityId| {
            self.edges
                .iter()
                .find(|edge| edge.id == *id)
                .ok_or("a sketch-region trimming curve is not in the arrangement")
        };
        for (at, edge) in self.edges.iter().enumerate() {
            if (edge.id == *id || partners.contains(&edge.id)) && self.spline(at).is_some() {
                return Err("a sketch-region trimming curve is a spline".into());
            }
        }
        let own = find(id)?;
        let partners = partners.iter().map(find).collect::<Result<Vec<_>, _>>()?;
        Ok(self
            .vertices
            .iter()
            .enumerate()
            .filter(|(_, point)| {
                partners
                    .iter()
                    .all(|partner| parameter(partner, **point).is_some())
            })
            .filter_map(|(at, point)| Some((parameter(own, *point)?, at)))
            .collect())
    }

    /// The vertex at the start of the whole circle `id`, whose reference direction is at `angle`.
    pub(super) fn circle_start(
        &self,
        id: &SketchEntityId,
        angle: f64,
        recovery: &mut Recovery,
    ) -> Mapping<Option<usize>> {
        recovery.budget.work(
            self.edges
                .len()
                .checked_add(self.vertices.len())
                .ok_or(BUDGET_LOSS)?,
        )?;
        let own = self
            .edges
            .iter()
            .find(|edge| edge.id == *id)
            .ok_or("a sketch-region trimming curve is not in the arrangement")?;
        let start = along(own, angle);
        Ok(self
            .vertices
            .iter()
            .position(|point| gap(*point, start) <= MEET && parameter(own, *point).is_some()))
    }

    /// Whether a part of `listed` bounds a region on either side.
    pub(super) fn bounds(&self, listed: &Edge) -> bool {
        !self
            .runs(|edge, piece| within(listed, edge, piece))
            .is_empty()
    }

    /// The faces that border the part `listed` of a sketch curve on its stated side.
    pub(super) fn bordering(&self, listed: &Edge) -> BTreeSet<usize> {
        self.beside(listed.side >= 0, |edge, piece| within(listed, edge, piece))
    }

    /// The loose end nearest to another curve, among the curves joined to `listed`, and its
    /// distance to that curve.
    pub(super) fn open_end(
        &self,
        listed: &Edge,
        recovery: &mut Recovery,
    ) -> Mapping<Option<([f64; 2], f64)>> {
        let part = self
            .vertices
            .iter()
            .position(|known| gap(*known, listed.a) <= MEET)
            .and_then(|at| self.parts.get(at));
        let mut nearest: Option<([f64; 2], f64)> = None;
        for &at in &self.loose {
            if part.is_none() || self.parts.get(at) != part {
                continue;
            }
            let point = *self.vertices.get(at).ok_or(BUDGET_LOSS)?;
            recovery.budget.work(self.edges.len())?;
            for edge in &self.edges {
                if parameter(edge, point).is_some() {
                    continue;
                }
                let distance = clearance(edge, point);
                if nearest.is_none_or(|(_, least)| distance < least) {
                    nearest = Some((point, distance));
                }
            }
        }
        Ok(nearest)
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
        let (x, y, curvature) = match circle(edge) {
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
        for half in 0..self.pieces.len().checked_mul(2).ok_or(BUDGET_LOSS)? {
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
                let close = |from: &(f64, f64, usize), to: &(f64, f64, usize), turn: f64| {
                    to.0 + turn - from.0 <= ALONG_CHORD
                        && [from.2, to.2].iter().any(|half| {
                            self.pieces
                                .get(half / 2)
                                .is_some_and(|piece| self.spline(piece.edge).is_some())
                        })
                };
                let wraps = matches!(star.as_slice(), [first, .., last] if close(last, first, TAU));
                if star.len() > 2
                    && (wraps
                        || star
                            .windows(2)
                            .any(|pair| matches!(pair, [a, b] if close(a, b, 0.0))))
                {
                    return Err("a sketch curve leaves the end of a spline along the spline".into());
                }
                let mut ordered = Vec::with_capacity(star.len());
                for group in star.chunk_by_mut(|a, b| b.0 - a.0 <= TANGENT) {
                    group.sort_by(|a, b| a.1.total_cmp(&b.1));
                    if group
                        .windows(2)
                        .any(|pair| matches!(pair, [a, b] if b.1 - a.1 <= TANGENT))
                    {
                        return Err(OVERLAID.into());
                    }
                    ordered.extend(group.iter().map(|entry| entry.2));
                }
                Ok((at, ordered))
            })
            .collect()
    }

    fn point(&self, half: usize, at: f64) -> Mapping<[f64; 2]> {
        Ok(along(self.piece(half)?.1, at))
    }

    /// The signed area of a loop, positive when counterclockwise.
    fn area(&self, cycle: &[usize]) -> Mapping<f64> {
        let mut area = 0.0;
        for &half in cycle {
            let (piece, edge) = self.piece(half)?;
            let [from, to] = piece.range;
            let [a, b] = [self.point(half, from)?, self.point(half, to)?];
            let mut along = super::cross(a, b) / 2.0;
            if let Some((_, radius)) = circle(edge) {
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

    /// The links that join the vertices of each connected part.
    fn parents(&self) -> Mapping<Vec<usize>> {
        let mut parents: Vec<usize> = (0..self.vertices.len()).collect();
        for [start, end] in self.pieces.iter().filter_map(|piece| piece.ends) {
            let [start, end] = [start, end].map(|at| root(&parents, at));
            *parents.get_mut(start).ok_or(BUDGET_LOSS)? = end;
        }
        Ok(parents)
    }

    /// The connected part that `cycle` runs along: a vertex of it, or a circle without one.
    fn component(&self, parents: &[usize], cycle: &[usize]) -> (bool, usize) {
        let half = cycle.first().copied().unwrap_or_default();
        match self.tail(half) {
            Some(at) => (false, root(parents, at)),
            None => (true, half / 2),
        }
    }

    /// The faces that touch the outside of the sketch along an edge or at a vertex, or every face.
    pub(super) fn whole(&self, outermost: bool, recovery: &mut Recovery) -> Mapping<Vec<usize>> {
        recovery.budget.work(
            self.pieces
                .len()
                .checked_add(self.faces.len())
                .ok_or(BUDGET_LOSS)?,
        )?;
        let parents = self.parents()?;
        let enclosed: BTreeSet<_> = self
            .faces
            .iter()
            .flat_map(|face| &face.holes)
            .map(|hole| self.component(&parents, hole))
            .collect();
        let outside: BTreeSet<usize> = self
            .owner
            .iter()
            .enumerate()
            .filter(|(_, face)| face.is_none())
            .filter_map(|(half, _)| self.tail(half))
            .collect();
        Ok(self
            .faces
            .iter()
            .enumerate()
            .filter(|(_, face)| {
                !outermost
                    || (!enclosed.contains(&self.component(&parents, &face.outer))
                        && face.outer.iter().any(|&half| {
                            self.owner.get(half ^ 1) == Some(&None)
                                || self.tail(half).is_some_and(|at| outside.contains(&at))
                        }))
            })
            .map(|(index, _)| index)
            .collect())
    }

    /// The boundary loops of the pieces. A piece with one region on both sides, as where a line
    /// joins an inner loop to an outer loop, bounds nothing: it goes, and the loops close
    /// without it.
    fn cycles(&mut self, recovery: &mut Recovery) -> Mapping<Vec<Vec<usize>>> {
        loop {
            let cycles = self.walk(recovery)?;
            recovery.budget.work(self.pieces.len())?;
            let mut loops: Vec<Option<usize>> =
                self.pieces.iter().flat_map(|_| [None, None]).collect();
            for (index, cycle) in cycles.iter().enumerate() {
                for &half in cycle {
                    *loops.get_mut(half).ok_or(BUDGET_LOSS)? = Some(index);
                }
            }
            let mut sides = loops.chunks_exact(2);
            let before = self.pieces.len();
            self.pieces.retain(|piece| {
                let same = matches!(sides.next(), Some([left, right]) if left == right);
                piece.ends.is_none() || !same
            });
            if self.pieces.len() == before {
                return Ok(cycles);
            }
        }
    }

    fn walk(&self, recovery: &mut Recovery) -> Mapping<Vec<Vec<usize>>> {
        let stars = self.stars()?;
        let halves = self.pieces.len().checked_mul(2).ok_or(BUDGET_LOSS)?;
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
                    .get(
                        back.checked_sub(1)
                            .or_else(|| star.len().checked_sub(1))
                            .ok_or(BUDGET_LOSS)?,
                    )
                    .ok_or(BUDGET_LOSS)?;
            }
            if !cycle.is_empty() {
                cycles.push(cycle);
            }
        }
        Ok(cycles)
    }

    fn trace(&mut self, recovery: &mut Recovery) -> Mapping<()> {
        let cycles = self.cycles(recovery)?;
        let halves = self.pieces.len().checked_mul(2).ok_or(BUDGET_LOSS)?;
        let parents = self.parents()?;
        let component = |cycle: &[usize]| self.component(&parents, cycle);
        let mut outers = Vec::new();
        let mut inners = Vec::new();
        for cycle in cycles {
            let area = self.area(&cycle)?;
            if area.abs() <= MEET * MEET {
                return Err("the sketch has a region without area".into());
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
            let mut held = Vec::new();
            for (half, share) in [(cycle.first(), 0.5), (cycle.get(cycle.len() / 2), 0.2)] {
                let half = *half.ok_or(BUDGET_LOSS)?;
                let [from, to] = self.piece(half)?.0.range;
                let witness = self.point(half, from + (to - from) * share)?;
                let mut holder: Option<(f64, usize)> = None;
                for (index, (area, other, ring, _)) in outers.iter().enumerate() {
                    recovery.budget.work(ring.edges.len())?;
                    if *other != of
                        && holder.is_none_or(|(least, _)| *area < least)
                        && ring.contains(witness)
                    {
                        holder = Some((*area, index));
                    }
                }
                held.push(holder.map(|(_, index)| index));
            }
            let [holder, second] = held.as_slice() else {
                return Err(BUDGET_LOSS.into());
            };
            if holder != second {
                return Err("the region around an inner loop of the sketch is not certain".into());
            }
            if let Some(index) = *holder {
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

    /// The curve uses of one loop. Consecutive pieces of one curve are one use. Where the loop
    /// meets itself at a vertex, the vertex divides the uses.
    fn ring(&self, cycle: &[usize], recovery: &mut Recovery) -> Mapping<Vec<RingUse>> {
        let mut met = BTreeSet::new();
        let mut pinched = false;
        let halves: BTreeSet<usize> = cycle.iter().copied().collect();
        let mut runs: Vec<(usize, bool, [f64; 2])> = Vec::new();
        for &half in cycle {
            if halves.contains(&(half ^ 1)) {
                return Err("the present region lies on both sides of a curve".into());
            }
            pinched |= self.tail(half).is_some_and(|at| !met.insert(at));
            let (piece, _) = self.piece(half)?;
            // The chords of a spline are one use of it.
            let spline = self.spline(piece.edge);
            let next = spline.map_or((piece.edge, half % 2 == 1, piece.range), |spline| {
                (spline.edges.start, half % 2 == 1, spline.domain)
            });
            match runs.last_mut() {
                Some(run) if spline.is_some() && run.0 == next.0 && run.1 == next.1 => {}
                Some(run) if run.0 == next.0 && run.1 == next.1 => extend(&mut run.2, next),
                _ => runs.push(next),
            }
        }
        if let [first, .., last] = runs.as_slice() {
            if first.0 == last.0 && first.1 == last.1 {
                let next = *first;
                runs.remove(0);
                if self.spline(next.0).is_none() {
                    let run = runs.last_mut().ok_or(BUDGET_LOSS)?;
                    extend(&mut run.2, next);
                }
            }
        }
        runs.into_iter()
            .map(|(index, reversed, [from, to])| {
                let edge = self.edges.get(index).ok_or(BUDGET_LOSS)?;
                recovery.budget.boundary(edge)?;
                let interval = if circle(edge).is_none() {
                    [from, to]
                } else if edge.closed && to - from >= TAU - TANGENT {
                    let start = if pinched { from.rem_euclid(TAU) } else { 0.0 };
                    [start, start + TAU]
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
