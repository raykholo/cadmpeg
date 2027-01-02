// SPDX-License-Identifier: Apache-2.0
//! The regions of the profile of a feature, read from the bodies that it makes.
//!
//! An extrude or a full revolve that creates bodies leaves the boundary of its profile in them:
//! the edges of an end face, or the faces about the axis. The sketch curves that run along that
//! boundary part the selected regions from the others. Another extrude shows them in the
//! material that it adds or removes.

use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::f64::consts::{PI, TAU};
use std::rc::Rc;

use cadmpeg_ir::design::ids::SketchEntityId;
use serde_json::Value;

mod material;

use super::{along, boundary, circle, gap, Edge, Net, Piece};
use crate::reader::features::{
    enabled, queries, region_query, sketch_axis, value, whole_sketch_region_query,
};
use crate::reader::regions::closing::EPS_SAME_AREA;
use crate::reader::regions::{
    conic_ids, interval_close, operation, same_region, state_face_edges, Recovery, BUDGET_LOSS,
};
use crate::reader::selection::{Axis, Profile, RingUse, TrimmedRegion};
use crate::reader::sketch::{self, FaceEdge, SketchFrame, SolvedSketch};
use crate::reader::topology::{self, cross, sub, unit, vector};
use crate::reader::{id, number, optional_rows, query, rows, text, Mapping};

/// A stored body point this close to a sketch curve, in millimetres, lies on it.
const NEAR: f64 = 1e-4;
/// Unit vectors whose product is this small are perpendicular.
const SQUARE: f64 = 1e-9;
const OPEN: &str = "the sketch curves do not cover the outline of the new body";

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.into_iter().zip(b).map(|(a, b)| a * b).sum()
}

/// A plane with its own coordinates, in millimetres.
struct Plane {
    origin: [f64; 3],
    u: [f64; 3],
    v: [f64; 3],
    normal: [f64; 3],
}

impl Plane {
    fn new(frame: SketchFrame) -> Mapping<Self> {
        let [normal, u] = [unit(frame.normal)?, unit(frame.u_axis)?];
        Ok(Self {
            origin: frame.origin,
            u,
            v: cross(normal, u),
            normal,
        })
    }

    fn across(origin: [f64; 3], normal: [f64; 3]) -> Mapping<Self> {
        let mut aside = [0.0; 3];
        let least = (0..3)
            .min_by(|a, b| normal[*a].abs().total_cmp(&normal[*b].abs()))
            .unwrap_or_default();
        aside[least] = 1.0;
        let u = unit(cross(normal, aside))?;
        Ok(Self {
            origin,
            u,
            v: cross(normal, u),
            normal,
        })
    }

    fn lift(&self, [u, v]: [f64; 2]) -> [f64; 3] {
        std::array::from_fn(|axis| self.origin[axis] + u * self.u[axis] + v * self.v[axis])
    }

    fn flat(&self, point: [f64; 3]) -> [f64; 2] {
        let from = sub(point, self.origin);
        [dot(from, self.u), dot(from, self.v)]
    }

    fn height(&self, point: [f64; 3]) -> f64 {
        dot(sub(point, self.origin), self.normal)
    }
}

/// The ends and the middle of a piece of a sketch curve.
fn samples(edge: &Edge, piece: &Piece) -> [[f64; 2]; 3] {
    let [from, to] = piece.range;
    [from, f64::midpoint(from, to), to].map(|at| along(edge, at))
}

fn extent(edge: &Edge, piece: &Piece) -> f64 {
    let [from, to] = piece.range;
    (to - from)
        * match circle(edge) {
            Some((_, radius)) => radius,
            None => gap(edge.a, edge.b),
        }
}

/// A stored edge of an end face, in the coordinates of the sketch.
enum Side {
    Line([[f64; 2]; 2]),
    Arc {
        center: [f64; 2],
        radius: f64,
        from: f64,
        sweep: f64,
    },
}

impl Side {
    fn new(edge: &Value, plane: &Plane) -> Mapping<Self> {
        let geometry = edge
            .get("geometry")
            .ok_or("an outline edge states no geometry")?;
        let at = |key: &str| -> Mapping<[f64; 2]> {
            let stored = geometry.get(key).ok_or("an outline edge states no point")?;
            Ok(plane.flat(vector(stored, 1000.0)?))
        };
        let curve = edge.get("curve").ok_or("an outline edge states no curve")?;
        let [start, middle, end] = [at("startPoint")?, at("midPoint")?, at("endPoint")?];
        match text(curve, "type")? {
            "LINE" => Ok(Self::Line([start, end])),
            "CIRCLE" => {
                let origin = curve
                    .get("origin")
                    .ok_or("an outline circle states no center")?;
                let center = plane.flat(vector(origin, 1000.0)?);
                let angle = |point: [f64; 2]| (point[1] - center[1]).atan2(point[0] - center[0]);
                let turn = |from: [f64; 2], to: [f64; 2]| (angle(to) - angle(from)).rem_euclid(TAU);
                let (from, sweep) = if gap(start, end) <= NEAR {
                    (angle(start), TAU)
                } else if turn(start, middle) <= turn(start, end) {
                    (angle(start), turn(start, end))
                } else {
                    (angle(end), turn(end, start))
                };
                Ok(Self::Arc {
                    center,
                    radius: number(curve, "radius")? * 1000.0,
                    from,
                    sweep,
                })
            }
            kind => Err(format!("a {kind} outline edge has no region reading")),
        }
    }

    fn length(&self) -> f64 {
        match self {
            Self::Line([a, b]) => gap(*a, *b),
            Self::Arc { radius, sweep, .. } => radius * sweep,
        }
    }

    fn distance(&self, point: [f64; 2]) -> f64 {
        match self {
            Self::Line([a, b]) => {
                let run = [b[0] - a[0], b[1] - a[1]];
                let from = [point[0] - a[0], point[1] - a[1]];
                let size = run[0] * run[0] + run[1] * run[1];
                let at = ((from[0] * run[0] + from[1] * run[1]) / size).clamp(0.0, 1.0);
                gap(point, [a[0] + at * run[0], a[1] + at * run[1]])
            }
            Self::Arc {
                center,
                radius,
                from,
                sweep,
            } => {
                let angle = (point[1] - center[1]).atan2(point[0] - center[0]);
                if (angle - from).rem_euclid(TAU) <= *sweep {
                    return (gap(point, *center) - radius).abs();
                }
                [*from, from + sweep]
                    .map(|at| {
                        gap(
                            point,
                            [center[0] + radius * at.cos(), center[1] + radius * at.sin()],
                        )
                    })
                    .into_iter()
                    .fold(f64::INFINITY, f64::min)
            }
        }
    }

    fn holds(&self, edge: &Edge, piece: &Piece) -> bool {
        match (self, circle(edge)) {
            (Self::Line([a, b]), None) => {
                let length = gap(*a, *b);
                let run = [b[0] - a[0], b[1] - a[1]];
                samples(edge, piece).iter().all(|point| {
                    let from = [point[0] - a[0], point[1] - a[1]];
                    let along = (from[0] * run[0] + from[1] * run[1]) / length;
                    let off = (from[0] * run[1] - from[1] * run[0]) / length;
                    off.abs() <= NEAR && along >= -NEAR && along <= length + NEAR
                })
            }
            (
                Self::Arc {
                    center,
                    radius,
                    from,
                    sweep,
                },
                Some((own, size)),
            ) => {
                let slack = NEAR / radius;
                gap(*center, own) <= NEAR
                    && (radius - size).abs() <= NEAR
                    && samples(edge, piece).iter().all(|point| {
                        let angle = (point[1] - center[1]).atan2(point[0] - center[0]);
                        (angle - from + slack).rem_euclid(TAU) <= sweep + 2.0 * slack
                    })
            }
            _ => false,
        }
    }
}

/// The pieces that run along the edges of the lower end face of the extruded bodies.
fn caps(net: &Net, plane: &Plane, bodies: &[&Value]) -> Mapping<BTreeSet<usize>> {
    let mut found: Vec<(f64, &Value, &Value)> = Vec::new();
    for body in bodies {
        for face in rows(body, "faces")? {
            let Some(surface) = face
                .get("surface")
                .filter(|surface| surface.get("type").and_then(Value::as_str) == Some("PLANE"))
            else {
                continue;
            };
            let stored = |key: &str| surface.get(key).ok_or("a stored plane is incomplete");
            let normal = unit(vector(stored("normal")?, 1.0)?)?;
            if cross(normal, plane.normal)
                .iter()
                .all(|part| part.abs() <= SQUARE)
            {
                let height = plane.height(vector(stored("origin")?, 1000.0)?);
                found.push((height, body, face));
            }
        }
    }
    let mut heights: Vec<f64> = found.iter().map(|(height, ..)| *height).collect();
    heights.sort_by(f64::total_cmp);
    heights.dedup_by(|a, b| (*a - *b).abs() <= NEAR);
    let [lower, _] = heights.as_slice() else {
        return Err("the new bodies do not lie between two end planes".into());
    };
    let mut marked = BTreeSet::new();
    for (_, body, face) in found.iter().filter(|(height, ..)| height - lower <= NEAR) {
        let mut edges = BTreeMap::new();
        for edge in rows(body, "edges")? {
            edges.insert(text(edge, "id")?, edge);
        }
        for coedge in rows(face, "loops")?
            .iter()
            .map(|ring| rows(ring, "coedges"))
            .collect::<Mapping<Vec<_>>>()?
            .into_iter()
            .flatten()
        {
            let edge = edges
                .get(text(coedge, "edgeId")?)
                .ok_or("an end face lists an edge that its body does not hold")?;
            let side = Side::new(edge, plane)?;
            let mut covered = 0.0;
            for (index, piece) in net.pieces.iter().enumerate() {
                let edge = net.edges.get(piece.edge).ok_or(BUDGET_LOSS)?;
                if side.holds(edge, piece) {
                    covered += extent(edge, piece);
                    marked.insert(index);
                }
            }
            if (covered - side.length()).abs() > 4.0 * NEAR {
                return Err(OPEN.into());
            }
        }
    }
    Ok(marked)
}

/// The half of the sketch plane on one side of the axis of a revolve.
struct Half {
    origin: [f64; 2],
    direction: [f64; 2],
    sign: f64,
}

impl Half {
    /// The position along the axis and the distance from it.
    fn place(&self, point: [f64; 2]) -> [f64; 2] {
        let [x, y] = [point[0] - self.origin[0], point[1] - self.origin[1]];
        let [dx, dy] = self.direction;
        [x * dx + y * dy, self.sign * (dx * y - dy * x)]
    }

    /// The area that a piece sweeps in one full turn.
    fn swept(&self, edge: &Edge, piece: &Piece) -> f64 {
        let [start, _, end] = samples(edge, piece);
        let Some((center, radius)) = circle(edge) else {
            return PI * (self.place(start)[1] + self.place(end)[1]) * gap(start, end);
        };
        let [from, to] = piece.range;
        let [dx, dy] = self.direction;
        let height = |at: f64| -dx * at.cos() - dy * at.sin();
        TAU * radius
            * (self.place(center)[1] * (to - from)
                + self.sign * radius * (height(to) - height(from)))
    }
}

/// How a stored face about the axis meets the half plane.
enum Trace {
    Line { at: [f64; 2], run: [f64; 2] },
    Round { center: [f64; 2], radius: f64 },
}

impl Trace {
    fn new(surface: &Value, axis: &Axis) -> Mapping<Self> {
        let point = |key: &str| -> Mapping<[f64; 3]> {
            vector(
                surface.get(key).ok_or("a stored surface is incomplete")?,
                1000.0,
            )
        };
        let size = |key: &str| -> Mapping<f64> { Ok(number(surface, key)? * 1000.0) };
        let origin = sub(point("origin")?, axis.origin);
        let at = dot(origin, axis.direction);
        let off = sub(origin, axis.direction.map(|part| part * at));
        let kind = text(surface, "type")?;
        if kind != "PLANE" && dot(off, off).sqrt() > NEAR {
            return Err("a face of the new body does not lie about the axis".into());
        }
        let sense = |key: &str| -> Mapping<f64> {
            let stored = surface.get(key).ok_or("a stored surface is incomplete")?;
            let sense = dot(unit(vector(stored, 1.0)?)?, axis.direction);
            if 1.0 - sense.abs() > SQUARE {
                return Err("a face of the new body does not lie about the axis".into());
            }
            Ok(sense.signum())
        };
        Ok(match kind {
            "PLANE" => {
                sense("normal")?;
                Self::Line {
                    at: [at, 0.0],
                    run: [0.0, 1.0],
                }
            }
            "CYLINDER" => {
                sense("axis")?;
                Self::Line {
                    at: [at, size("radius")?],
                    run: [1.0, 0.0],
                }
            }
            "CONE" => {
                let (sin, cos) = number(surface, "halfAngle")?.sin_cos();
                Self::Line {
                    at: [at, size("radius")?],
                    run: [sense("axis")? * cos, sin],
                }
            }
            "TORUS" => {
                sense("axis")?;
                Self::Round {
                    center: [at, size("majorRadius")?],
                    radius: size("minorRadius")?,
                }
            }
            "SPHERE" => Self::Round {
                center: [at, 0.0],
                radius: size("radius")?,
            },
            kind => return Err(format!("a {kind} face has no region reading")),
        })
    }

    fn holds(&self, half: &Half, edge: &Edge, piece: &Piece) -> bool {
        let points = samples(edge, piece).map(|point| half.place(point));
        if points.iter().any(|point| point[1] < -NEAR) {
            return false;
        }
        match (self, circle(edge)) {
            (Self::Line { at, run }, None) => points.iter().all(|point| {
                ((point[0] - at[0]) * run[1] - (point[1] - at[1]) * run[0]).abs() <= NEAR
            }),
            (Self::Round { center, radius }, Some((own, size))) => {
                gap(*center, half.place(own)) <= NEAR && (radius - size).abs() <= NEAR
            }
            _ => false,
        }
    }

    /// The position of a point along the trace.
    fn order(&self, point: [f64; 2]) -> f64 {
        match self {
            Self::Line { at, run } => (point[0] - at[0]) * run[0] + (point[1] - at[1]) * run[1],
            Self::Round { center, .. } => (point[1] - center[1])
                .atan2(point[0] - center[0])
                .rem_euclid(TAU),
        }
    }
}

/// The distances from the axis, and along it, of the circles that bound a face about the axis.
fn rims(face: &Value, edges: &BTreeMap<&str, &Value>, axis: &Axis) -> Mapping<Vec<[f64; 2]>> {
    let mut rims = Vec::new();
    for ring in rows(face, "loops")? {
        let [coedge] = rows(ring, "coedges")? else {
            return Err("a face about the axis has a loop that is not one circle".into());
        };
        let edge = edges
            .get(text(coedge, "edgeId")?)
            .ok_or("a face lists an edge that its body does not hold")?;
        if edge.pointer("/curve/type").and_then(Value::as_str) != Some("CIRCLE") {
            return Err("a face about the axis has a loop that is not one circle".into());
        }
        let start = edge
            .pointer("/geometry/startPoint")
            .ok_or("an outline edge states no point")?;
        let from = sub(vector(start, 1000.0)?, axis.origin);
        let at = dot(from, axis.direction);
        let off = sub(from, axis.direction.map(|part| part * at));
        rims.push([at, dot(off, off).sqrt()]);
    }
    Ok(rims)
}

/// The pieces that sweep the faces of the revolved bodies.
fn turned(net: &Net, axis: &Axis, half: &Half, bodies: &[&Value]) -> Mapping<BTreeSet<usize>> {
    let mut marked = BTreeSet::new();
    for body in bodies {
        let mut edges = BTreeMap::new();
        for edge in rows(body, "edges")? {
            edges.insert(text(edge, "id")?, edge);
        }
        for face in rows(body, "faces")? {
            let trace = Trace::new(face.get("surface").ok_or("a face states no surface")?, axis)?;
            let mut stops: Vec<f64> = rims(face, &edges, axis)?
                .into_iter()
                .map(|rim| trace.order(rim))
                .collect();
            stops.sort_by(f64::total_cmp);
            // The stops part the trace into spans; the two outer spans of a circle are one.
            let round = matches!(trace, Trace::Round { .. });
            let mut spans: BTreeMap<usize, (f64, Vec<usize>)> = BTreeMap::new();
            for (index, piece) in net.pieces.iter().enumerate() {
                let edge = net.edges.get(piece.edge).ok_or(BUDGET_LOSS)?;
                if !trace.holds(half, edge, piece) {
                    continue;
                }
                let middle = trace.order(half.place(samples(edge, piece)[1]));
                let span = stops.iter().filter(|stop| **stop < middle).count();
                let span = if round && span == stops.len() {
                    0
                } else {
                    span
                };
                let (area, pieces) = spans.entry(span).or_default();
                *area += half.swept(edge, piece);
                pieces.push(index);
            }
            if !round && stops.len() == 2 {
                spans.retain(|span, _| *span == 1);
            }
            let area = number(face, "area")? * 1e6;
            let slack = 10.0 * NEAR * area.sqrt().max(1.0);
            let mut fits = spans
                .into_values()
                .filter(|(swept, _)| (swept - area).abs() <= slack);
            let (Some((_, pieces)), None) = (fits.next(), fits.next()) else {
                return Err(OPEN.into());
            };
            marked.extend(pieces);
        }
    }
    Ok(marked)
}

/// The regions inside the closed outline `marked`. The pieces of `free` lie on the axis, where
/// a body has no face.
fn inside(net: &Net, marked: &BTreeSet<usize>, free: &BTreeSet<usize>) -> Mapping<Vec<usize>> {
    let outside = net.faces.len();
    let mut beside: BTreeMap<usize, Vec<(usize, bool)>> = BTreeMap::new();
    for index in (0..net.pieces.len()).filter(|index| !free.contains(index)) {
        let owner = |side: usize| {
            index
                .checked_mul(2)
                .and_then(|half| half.checked_add(side))
                .and_then(|half| net.owner.get(half).copied().flatten())
                .unwrap_or(outside)
        };
        let [left, right] = [owner(0), owner(1)];
        let crosses = marked.contains(&index);
        beside.entry(left).or_default().push((right, crosses));
        beside.entry(right).or_default().push((left, crosses));
    }
    let mut taken = BTreeMap::from([(outside, false)]);
    let mut open = VecDeque::from([outside]);
    while let Some(at) = open.pop_front() {
        let own = taken.get(&at).copied().unwrap_or_default();
        for &(next, crosses) in beside.get(&at).into_iter().flatten() {
            match taken.get(&next) {
                Some(known) if *known != (own != crosses) => return Err(OPEN.into()),
                Some(_) => {}
                None => {
                    taken.insert(next, own != crosses);
                    open.push_back(next);
                }
            }
        }
    }
    if taken.len() <= outside {
        return Err("a sketch region meets the others only on the axis".into());
    }
    Ok(taken
        .into_iter()
        .filter_map(|(face, selected)| selected.then_some(face))
        .collect())
}

/// What the region queries of a feature name.
struct Named {
    sketch: String,
    /// The sketch curves that the queries list.
    curves: BTreeSet<String>,
    /// The sketch curves that a query lists alone.
    alone: BTreeSet<String>,
    /// Whether a query lists an edge that is no curve of the sketch.
    beyond: bool,
    /// The curves that each description of a region lists.
    described: Vec<BTreeSet<String>>,
    /// Whether a query takes the regions of the sketch without a list of curves.
    whole: bool,
    /// Whether each of these queries takes only the regions that touch the outside of the sketch.
    outermost: bool,
    /// The number of regions, one for each deterministic id. None where a query stores no id.
    count: Option<usize>,
}

impl Named {
    /// The queries of the parameter `key` of `feature`.
    fn new(feature: &Value, key: &str) -> Mapping<Self> {
        let mut sketch: Option<String> = None;
        let mut curves = BTreeSet::new();
        let mut alone = BTreeSet::new();
        let mut beyond = false;
        let mut described = Vec::new();
        let mut whole = false;
        let mut outermost = true;
        let mut ids = Some(BTreeSet::new());
        for source in queries(feature, key)? {
            let own: Vec<&str> = optional_rows(source, "deterministicIds")?
                .iter()
                .filter_map(Value::as_str)
                .collect();
            if own.is_empty() {
                ids = None;
            } else if let Some(ids) = &mut ids {
                ids.extend(own);
            }
            let selection = region_query(source);
            if whole_sketch_region_query(&selection) {
                let native = text(&selection, "featureId")?;
                if sketch.as_deref().is_some_and(|known| known != native) {
                    return Err("regions from multiple sketches are not supported yet".into());
                }
                sketch = Some(native.to_owned());
                whole = true;
                outermost &=
                    selection.get("filterInnerLoops").and_then(Value::as_bool) == Some(true);
                continue;
            }
            for leaf in query::resolved_leaves(source)? {
                let native = operation(&leaf, ".imprint")?;
                if sketch.as_deref().is_some_and(|known| known != native) {
                    return Err("regions from multiple sketches are not supported yet".into());
                }
                let mut own = Vec::new();
                for data in optional_rows(&leaf, "disambiguationData")? {
                    for listed in optional_rows(data, "entities")? {
                        match boundary(listed, native) {
                            Ok((_, curve)) => {
                                own.push(id("entity", &format!("{native}/{curve}")));
                            }
                            Err(_) => beyond = true,
                        }
                    }
                }
                if let [curve] = own.as_slice() {
                    alone.insert(curve.clone());
                }
                described.push(own.iter().cloned().collect());
                curves.extend(own);
                sketch = Some(native.to_owned());
            }
        }
        Ok(Self {
            sketch: sketch.ok_or("the sketch-region selection is empty")?,
            curves,
            alone,
            beyond,
            described,
            whole,
            outermost,
            count: ids.map(|ids| ids.len()),
        })
    }
}

/// Refuses an extrude whose ends can differ from its profile.
fn straight(feature: &Value) -> Mapping<()> {
    for shaping in ["hasDraft", "hasSecondDirectionDraft", "hasExtrudeDirection"] {
        if enabled(feature, shaping)? {
            return Err("the ends of the bodies can differ from the profile".into());
        }
    }
    Ok(())
}

/// What the queries ask of an arrangement.
struct Asked {
    /// The regions that they can name, where the material does not show whether they do.
    doubtful: BTreeSet<usize>,
    /// Those of them that fit a whole description. Only these fill up the number.
    fitting: BTreeSet<usize>,
    /// The number of the regions that they select, where it is known.
    count: Option<usize>,
}

/// What `named` asks of `net`.
fn asked(net: &Net, named: &Named, recovery: &mut Recovery) -> Mapping<Asked> {
    let mut doubtful = BTreeSet::new();
    let mut fitting = BTreeSet::new();
    let beside = |curve: &str| -> BTreeSet<usize> {
        [true, false]
            .into_iter()
            .flat_map(|left| net.beside(left, |edge, _| edge.id.as_str() == curve))
            .collect()
    };
    for listed in &named.described {
        recovery.budget.work(net.edges.len())?;
        let sides: Vec<_> = listed.iter().map(|curve| beside(curve)).collect();
        doubtful.extend(sides.iter().flatten().copied());
        // A description that names an edge of the sketched face tells no more than its curves do.
        if !named.beyond {
            fitting.extend(
                sides
                    .into_iter()
                    .reduce(|all, faces| all.intersection(&faces).copied().collect())
                    .unwrap_or_default(),
            );
        }
    }
    if named.whole {
        // The edges of the sketched face can close off regions that touch the outside without them.
        if !named.outermost || net.drawn == net.edges.len() {
            fitting.extend(net.whole(named.outermost, recovery)?);
            doubtful.extend(fitting.iter().copied());
        } else {
            doubtful.extend(0..net.faces.len());
        }
    }
    if named.beyond {
        doubtful.extend(0..net.faces.len());
    }
    Ok(Asked {
        doubtful,
        fitting,
        count: named.count,
    })
}

/// The regions of `net` whose material an extrude changes. Each region that the queries can name
/// needs a line that decides it, or the number of the selected regions.
fn changed(
    feature: &Value,
    ordinal: usize,
    net: &Net,
    plane: &Plane,
    asked: &Asked,
    inputs: &topology::Inputs<'_>,
    recovery: &mut Recovery,
) -> Mapping<Vec<usize>> {
    if feature.get("featureType").and_then(Value::as_str) != Some("extrude") {
        return Err("only an extrude shows its profile along the sketch normal".into());
    }
    straight(feature)?;
    let adds = match value(feature, "operationType") {
        Some("NEW" | "ADD") => true,
        Some("REMOVE") => false,
        _ => return Err("the operation of the feature shows no profile".into()),
    };
    let after = ordinal.checked_add(1).ok_or(BUDGET_LOSS)?;
    let states = [inputs.solids(ordinal)?, inputs.solids(after)?];
    material::selected(net, plane, [&states[0], &states[1]], adds, asked, recovery)
}

/// The arrangement of a sketch with the edges `face` of its face, for a reading of stored bodies.
fn plain_net(
    solved: &SolvedSketch,
    face: &[FaceEdge],
    recovery: &mut Recovery,
) -> Mapping<Rc<Net>> {
    let net = Net::of(solved, face, recovery)?;
    net.require_plain()?;
    net.require_clear_ends(recovery)?;
    Ok(net)
}

/// The regions whose material an extrude changes, in the arrangement of the sketch curves. Where
/// an edge of the sketched face parts changed material from other, the regions are those of the
/// arrangement with the face edges. Where the edges of that face are not read, no edge of any flat
/// face in the plane of the sketch may do so. `drawn` is false where a query names a face edge, so
/// that only that arrangement holds its region.
fn shown(
    feature: &Value,
    ordinal: usize,
    solved: &SolvedSketch,
    drawn: bool,
    asked: impl Fn(&Net, &mut Recovery) -> Mapping<Asked>,
    inputs: &topology::Inputs<'_>,
    recovery: &mut Recovery,
) -> Mapping<(Rc<Net>, Vec<usize>)> {
    let plane = Plane::new(solved.frame)?;
    // The ids count the regions of the arrangement with the edges of the sketched face.
    let read = |face: &[FaceEdge],
                counted: bool,
                recovery: &mut Recovery|
     -> Mapping<(Rc<Net>, Vec<usize>)> {
        let net = plain_net(solved, face, recovery)?;
        let mut asked = asked(&net, recovery)?;
        asked.count = asked.count.filter(|_| counted);
        let faces = changed(feature, ordinal, &net, &plane, &asked, inputs, recovery)?;
        Ok((net, faces))
    };
    let level;
    let edges = match &solved.face {
        Ok(edges) => edges,
        Err(reason) => {
            level = level_edges(solved, &plane, inputs)?;
            if level.is_empty() {
                return Err(reason.clone());
            }
            &level
        }
    };
    if edges.is_empty() {
        return if drawn {
            read(&[], true, recovery)
        } else {
            Err(OPEN.into())
        };
    }
    let (faced, parts) = read(edges, solved.face.is_ok(), recovery)?;
    if drawn && !faced.parts_at_face_edge(&parts) {
        if let Ok((net, faces)) = read(&[], false, recovery) {
            let area = |net: &Net, faces: &[usize]| {
                faces.iter().try_fold(0.0, |sum, face| {
                    Ok::<_, String>(sum + net.face_area(*face)?)
                })
            };
            let (whole, sum) = (area(&net, &faces)?, area(&faced, &parts)?);
            if (whole - sum).abs() <= EPS_SAME_AREA * whole {
                return Ok((net, faces));
            }
        }
    }
    match &solved.face {
        Ok(_) => Ok((faced, parts)),
        // One of these edges divides the region, and it may be no edge of the sketched face.
        Err(reason) => Err(reason.clone()),
    }
}

/// The edges of every flat face in the plane of the sketch, in the state before the sketch. They
/// hold the edges of the sketched face, also where the file does not show which face that is.
fn level_edges(
    solved: &SolvedSketch,
    plane: &Plane,
    inputs: &topology::Inputs<'_>,
) -> Mapping<Vec<FaceEdge>> {
    let native = solved.id.as_str().rsplit('#').next().unwrap_or_default();
    let (ordinal, feature) = inputs
        .feature_record(native)
        .ok_or("the sketch has no record")?;
    let mut sketched = Vec::new();
    for query in queries(feature, "sketchPlane")? {
        for id in optional_rows(query, "deterministicIds")? {
            sketched.push(id.as_str().ok_or("a stored face id is no text")?);
        }
    }
    // A missing state is not filled from the final bodies here.
    inputs.solids(ordinal)?;
    let edges =
        inputs
            .load(ordinal, feature)?
            .level_edges(plane.origin, plane.normal, NEAR, &sketched)?;
    sketch::face_boundary(native, solved.frame, &edges)
}

fn selected(
    feature: &Value,
    ordinal: usize,
    net: &Net,
    plane: &Plane,
    listed: &BTreeSet<String>,
    inputs: &topology::Inputs<'_>,
) -> Mapping<Vec<usize>> {
    let bodies = inputs.new_solids(ordinal)?;
    match feature.get("featureType").and_then(Value::as_str) {
        Some("extrude") => {
            for shaping in ["hasDraft", "hasSecondDirectionDraft", "hasExtrudeDirection"] {
                if enabled(feature, shaping)? {
                    return Err("the ends of the new body can differ from its profile".into());
                }
            }
            inside(net, &caps(net, plane, &bodies)?, &BTreeSet::new())
        }
        Some("revolve") => {
            if value(feature, "revolveType") != Some("FULL") && !enabled(feature, "fullRevolve")? {
                return Err("only a full turn shows its profile about the axis".into());
            }
            let drawn = sketch_axis(feature, &inputs.sketches.borrow());
            let axis = match drawn {
                Ok(axis) => axis,
                Err(_) => inputs.load(ordinal, feature)?.axis(feature, "axis")?,
            };
            if dot(axis.direction, plane.normal).abs() > SQUARE
                || plane.height(axis.origin).abs() > NEAR
            {
                return Err("the axis does not lie in the sketch plane".into());
            }
            let origin = plane.flat(axis.origin);
            let direction = [dot(axis.direction, plane.u), dot(axis.direction, plane.v)];
            let mut read = Vec::new();
            for sign in [1.0, -1.0] {
                let half = Half {
                    origin,
                    direction,
                    sign,
                };
                let free = net
                    .pieces
                    .iter()
                    .enumerate()
                    .filter(|(_, piece)| {
                        net.edges.get(piece.edge).is_some_and(|edge| {
                            samples(edge, piece)
                                .iter()
                                .all(|point| half.place(*point)[1].abs() <= NEAR)
                        })
                    })
                    .map(|(index, _)| index)
                    .collect();
                let faces = turned(net, &axis, &half, &bodies)
                    .and_then(|marked| inside(net, &marked, &free));
                if let Ok(faces) = faces {
                    let mut known = BTreeSet::new();
                    for (half, _) in net
                        .owner
                        .iter()
                        .enumerate()
                        .filter(|(_, owner)| owner.is_some_and(|owner| faces.contains(&owner)))
                    {
                        known.insert(net.piece(half)?.1.id.as_str());
                    }
                    let named = listed.iter().filter(|curve| known.contains(curve.as_str()));
                    read.push((named.count(), faces));
                }
            }
            // A profile drawn on both sides of the axis gives one body; the queries name its side.
            read.sort_by_key(|(named, _)| std::cmp::Reverse(*named));
            let second = read.get(1).map(|(named, _)| *named);
            match read.into_iter().next() {
                Some((named, faces)) if second.is_none_or(|second| second < named) => Ok(faces),
                Some(_) => Err("both sides of the axis hold the profile".into()),
                None => Err(OPEN.into()),
            }
        }
        _ => Err("the feature does not show its profile in its bodies".into()),
    }
}

/// The profile of `feature` from the solid bodies before and after it.
pub(in crate::reader) fn profile(
    feature: &Value,
    inputs: &topology::Inputs<'_>,
) -> Mapping<Profile> {
    if value(feature, "bodyType") != Some("SOLID") {
        return Err("the feature makes no solid body".into());
    }
    let (ordinal, _) = inputs
        .feature_record(text(feature, "featureId")?)
        .ok_or("the feature has no record")?;
    let named = Named::new(feature, "entities")?;
    let sketches = inputs.sketches.borrow();
    let solved = sketch::find(&sketches, &id("sketch", &named.sketch))
        .ok_or("the selected sketch has no resolved geometry and plane")?;
    if solved.has_native_geometry() {
        return Err("the selected sketch contains unresolved geometry".into());
    }
    let plane = Plane::new(solved.frame)?;
    let mut recovery = inputs
        .regions
        .try_borrow_mut()
        .map_err(|_| "the sketch-region recovery state is already in use")?;
    let mut read = None;
    if !named.beyond && value(feature, "operationType") == Some("NEW") {
        // The outline of a new body runs along the curves that bound its profile, so no edge of
        // the sketched face divides it.
        let net = plain_net(solved, &[], &mut recovery)?;
        let faces = selected(feature, ordinal, &net, &plane, &named.curves, inputs);
        read = faces.ok().map(|faces| (net, faces));
    }
    let (net, faces) = match read {
        Some(read) => read,
        None => shown(
            feature,
            ordinal,
            solved,
            !named.beyond,
            |net, recovery| asked(net, &named, recovery),
            inputs,
            &mut recovery,
        )?,
    };
    if faces.is_empty() {
        return Err(OPEN.into());
    }
    let regions = faces
        .into_iter()
        .map(|face| net.region(face, &mut recovery))
        .collect::<Mapping<Vec<_>>>()?;
    let sketch = solved.id.clone();
    drop(recovery);
    drop(sketches);
    state_face_edges(&sketch, &regions, inputs)?;
    inputs.sampling_report.borrow_mut().push_coded(
        sketch.as_str(),
        crate::loss::OnshapeLossCode::RegionResultAssumed,
        "the sketch-region queries of a feature have no reading of their own; the regions that the stored bodies after the feature show are read as the selection",
    );
    Ok(Profile::Regions {
        sketch,
        regions,
        every_curve: false,
    })
}

/// The uses of the curves `alone` on the boundary of `region`, each with its place on a hole.
fn uses<'a>(
    region: &'a TrimmedRegion,
    alone: &'a BTreeSet<String>,
) -> impl Iterator<Item = (bool, &'a RingUse)> {
    std::iter::once((false, &region.outer))
        .chain(region.holes.iter().map(|hole| (true, hole)))
        .flat_map(|(hole, ring)| ring.iter().map(move |used| (hole, used)))
        .filter(|(_, used)| alone.contains(used.entity.as_str()))
}

/// Whether `first` and `second` lie on the two sides of one part of a curve of `alone`.
fn opposite(first: &TrimmedRegion, second: &TrimmedRegion, alone: &BTreeSet<String>) -> bool {
    uses(first, alone).any(|(inner, one)| {
        uses(second, alone).any(|(outer, other)| {
            one.entity == other.entity
                && interval_close(one.interval, other.interval, true)
                && (one.reversed != other.reversed || inner != outer)
        })
    })
}

/// What the stored bodies say about the sides of curves that queries list alone.
pub(in crate::reader) enum Sides {
    /// They show the regions of the profile, or no region of it has such a curve.
    Stated,
    /// They show the profile on the other side of such curves.
    Other(Profile),
    /// They do not show the sides.
    Unproven,
}

/// The curves that a description in `queries` lists alone.
fn listed_alone(queries: &[Value]) -> Mapping<BTreeSet<String>> {
    let mut alone = BTreeSet::new();
    for source in queries {
        if whole_sketch_region_query(&region_query(source)) {
            continue;
        }
        for leaf in query::resolved_leaves(source)? {
            let native = operation(&leaf, ".imprint")?;
            let mut listed = Vec::new();
            for data in optional_rows(&leaf, "disambiguationData")? {
                listed.extend(optional_rows(data, "entities")?);
            }
            if let [only] = listed.as_slice() {
                if let Ok((_, curve)) = boundary(only, native) {
                    alone.insert(id("entity", &format!("{native}/{curve}")));
                }
            }
        }
    }
    Ok(alone)
}

/// Charges a whole circle or ellipse that one of `queries` lists alone and that bounds a region
/// of `profile`, where it also bounds a region on its other side.
pub(in crate::reader) fn charge_rings(
    queries: &[Value],
    profile: &Profile,
    inputs: &topology::Inputs<'_>,
) {
    if let Profile::Several(parts) = profile {
        for part in parts {
            charge_rings(queries, part, inputs);
        }
        return;
    }
    let Profile::Regions {
        sketch, regions, ..
    } = profile
    else {
        return;
    };
    let Ok(alone) = listed_alone(queries) else {
        return;
    };
    let sketches = inputs.sketches.borrow();
    let Some(solved) = sketch::find(&sketches, sketch.as_str()) else {
        return;
    };
    let listed: BTreeSet<&SketchEntityId> = regions
        .iter()
        .flat_map(|region| uses(region, &alone))
        .map(|(_, used)| &used.entity)
        .filter(|curve| {
            solved
                .entity(curve.as_str())
                .is_some_and(|entity| matches!(entity.geometry.kind(), "circle" | "ellipse"))
        })
        .collect();
    if listed.is_empty() {
        return;
    }
    let arranged = inputs
        .regions
        .try_borrow_mut()
        .map_err(|_| "the sketch-region recovery state is already in use".to_owned())
        .and_then(|mut recovery| {
            recovery.attempt(|recovery| {
                let drawn = Net::of(solved, &[], recovery)?;
                // The rest of the sketched face can be the region on the other side.
                let faced = match &solved.face {
                    Ok(edges) if edges.is_empty() => Some(Rc::clone(&drawn)),
                    Ok(edges) => Some(Net::of(solved, edges, recovery)?),
                    Err(_) => None,
                };
                Ok(listed.iter().any(|curve| {
                    drawn.is_ring(curve) && faced.as_ref().is_none_or(|faced| faced.parts_at(curve))
                }))
            })
        });
    // A sketch without an arrangement does not show that the circle has one side only.
    if arranged.unwrap_or(true) {
        inputs.sampling_report.borrow_mut().push_coded(
            sketch.as_str(),
            crate::loss::OnshapeLossCode::RegionRingSideAssumed,
            "a sketch-region query lists one whole circle or ellipse that can have a region on each side, and the stored bodies do not show which one the feature uses; side 1 is read as the region inside",
        );
    }
}

/// The sides of the curves that the queries of an extrude list alone, from the stored bodies.
pub(in crate::reader) fn other_sides(
    feature: &Value,
    profile: &Profile,
    inputs: &topology::Inputs<'_>,
) -> Mapping<Sides> {
    let Profile::Regions {
        sketch, regions, ..
    } = profile
    else {
        return Ok(match profile {
            Profile::Several(_) => Sides::Unproven,
            _ => Sides::Stated,
        });
    };
    let named = Named::new(feature, "entities")?;
    if !regions
        .iter()
        .any(|region| uses(region, &named.alone).next().is_some())
    {
        return Ok(Sides::Stated);
    }
    if value(feature, "bodyType") != Some("SOLID") || named.beyond || named.whole {
        return Ok(Sides::Unproven);
    }
    let (ordinal, _) = inputs
        .feature_record(text(feature, "featureId")?)
        .ok_or("the feature has no record")?;
    let sketches = inputs.sketches.borrow();
    let solved = sketch::find(&sketches, &id("sketch", &named.sketch))
        .ok_or("the selected sketch has no resolved geometry and plane")?;
    let mut recovery = inputs
        .regions
        .try_borrow_mut()
        .map_err(|_| "the sketch-region recovery state is already in use")?;
    let shown = recovery.attempt(|recovery| {
        let (net, faces) = shown(
            feature,
            ordinal,
            solved,
            true,
            |_, _| {
                Ok(Asked {
                    doubtful: BTreeSet::new(),
                    fitting: BTreeSet::new(),
                    count: None,
                })
            },
            inputs,
            recovery,
        )?;
        if net.drawn < net.edges.len() {
            return Err("an edge of the sketched face divides a region".into());
        }
        faces
            .into_iter()
            .map(|face| net.region(face, recovery))
            .collect::<Mapping<Vec<_>>>()
    })?;
    let conic = conic_ids(&sketches, sketch);
    let missing = |from: &[TrimmedRegion], list: &[TrimmedRegion]| -> Vec<TrimmedRegion> {
        from.iter()
            .filter(|region| !list.iter().any(|other| same_region(region, other, &conic)))
            .cloned()
            .collect()
    };
    let (gone, new) = (missing(regions, &shown), missing(&shown, regions));
    if new.is_empty() && gone.is_empty() {
        return Ok(Sides::Stated);
    }
    if gone.len() != new.len()
        || shown.len() != regions.len()
        || !gone.iter().all(|region| {
            new.iter()
                .any(|other| opposite(region, other, &named.alone))
        })
        || !new.iter().all(|region| {
            gone.iter()
                .any(|other| opposite(region, other, &named.alone))
        })
    {
        return Ok(Sides::Unproven);
    }
    inputs.sampling_report.borrow_mut().push_coded(
        sketch.as_str(),
        crate::loss::OnshapeLossCode::RegionResultAssumed,
        "a sketch-region query lists one curve, and the stored bodies after the feature show the region on the other side of it",
    );
    Ok(Sides::Other(Profile::Regions {
        sketch: sketch.clone(),
        regions: shown,
        every_curve: false,
    }))
}
