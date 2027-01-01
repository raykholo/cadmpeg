// SPDX-License-Identifier: Apache-2.0
//! A region pick that lists one edge of the sketched face and no sketch curve.

use serde_json::Value;

use super::closing::with_face;
use super::construction::MEET;
use super::{
    entity_count, id, kind, operation, rows, sketch, text, topology, ArcSense, FaceRegion, Mapping,
    Point2, Recovery, SketchEntityId, SolvedGeometry, SolvedSketch,
};

/// Largest deviation from one of the cosine between two parallel sketch normals.
const EPS_PARALLEL: f64 = 1e-9;

const TRIMMED: &str = "a part of an edge of the sketched face bounds the region; not supported yet";

/// The edge that bounds the sketch region, and its stated side, where the one boundary of
/// `resolved` is the end edge of an extrude.
fn end_edge(resolved: &Value) -> Option<(&Value, &Value)> {
    let Ok([data]) = rows(resolved, "disambiguationData") else {
        return None;
    };
    let Ok([boundary]) = rows(data, "entities") else {
        return None;
    };
    let [edge, side] = boundary.as_array()?.as_slice() else {
        return None;
    };
    (edge.pointer("/derivedFrom/queryType")?.as_str()? == "CAP_EDGE").then_some((edge, side))
}

/// The ends of the sketch line that `swept` names, on the plane of `solved`.
fn drawn_line(
    swept: &Value,
    solved: &SolvedSketch,
    sketches: &[SolvedSketch],
) -> Mapping<[Point2; 2]> {
    kind(swept, "EDGE", "CAP_EDGE")?;
    let [data] = rows(swept, "disambiguationData")? else {
        return Err("the CAP_EDGE query has no unique source curve".into());
    };
    if text(data, "disambiguationType")? != "ORIGINAL_DEPENDENCY" {
        return Err("the CAP_EDGE query does not name its source curve".into());
    }
    let [source] = rows(data, "originals")? else {
        return Err("the CAP_EDGE query has no unique source curve".into());
    };
    kind(source, "EDGE", "SKETCH_ENTITY")?;
    let owner = operation(source, ".wireOp")?;
    let drawn = sketch::find(sketches, &id("sketch", owner))
        .ok_or("the sketch of the CAP_EDGE query has no resolved geometry and plane")?;
    let name = text(source, "sketchEntityId")?;
    let curve = drawn
        .entity(&id("entity", &format!("{owner}/{name}")))
        .ok_or("the sketch curve of the CAP_EDGE query has no resolved geometry")?;
    let SolvedGeometry::Line { start, end } = &curve.geometry else {
        return Err(format!(
            "the CAP_EDGE query names a sketch curve of kind {}, whose end edge is not read",
            curve.geometry.kind()
        ));
    };
    let dot = |a: [f64; 3], b: [f64; 3]| a.into_iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    let frame = solved.frame;
    if dot(drawn.frame.normal, frame.normal).abs() < 1.0 - EPS_PARALLEL {
        return Err("the sketch of the CAP_EDGE query is not parallel to the sketched face".into());
    }
    let across = topology::cross(frame.normal, frame.u_axis);
    Ok([*start, *end].map(|point| {
        let offset = topology::sub(drawn.frame.at(point), frame.origin);
        Point2 {
            u: dot(offset, frame.u_axis),
            v: dot(offset, across),
        }
    }))
}

/// The one straight edge of the sketched face between the points of `line`.
fn face_edge(solved: &SolvedSketch, line: [Point2; 2]) -> Mapping<SketchEntityId> {
    let meet = |a: &Point2, b: &Point2| (a.u - b.u).hypot(a.v - b.v) <= MEET;
    let [from, to] = &line;
    let found: Vec<_> = solved
        .face
        .as_ref()
        .map_err(Clone::clone)?
        .iter()
        .filter(|edge| {
            matches!(&edge.curve.geometry, SolvedGeometry::Line { start, end }
                if (meet(start, from) && meet(end, to)) || (meet(start, to) && meet(end, from)))
        })
        .collect();
    match found.as_slice() {
        [edge] => Ok(edge.curve.id.clone()),
        [] => Err("no edge of the sketched face runs along the curve that the region names".into()),
        _ => Err(
            "several edges of the sketched face run along the curve that the region names".into(),
        ),
    }
}

/// The region of the sketch `native` that the face query names by one edge of the sketched face;
/// none where the query lists another boundary. The side counts along the stored edge.
pub(super) fn face(
    resolved: &Value,
    native: &str,
    solved: &SolvedSketch,
    sketches: &[SolvedSketch],
    recovery: &mut Recovery,
) -> Mapping<Option<FaceRegion>> {
    let Some((edge, side)) = end_edge(resolved) else {
        return Ok(None);
    };
    kind(edge, "EDGE", "IMPRINT")?;
    if operation(edge, ".imprint")? != native {
        return Err("a sketch-region boundary belongs to another sketch".into());
    }
    if edge.get("disambiguationData").is_some() {
        return Err(TRIMMED.into());
    }
    let left = match side.as_i64() {
        Some(1) => true,
        Some(-1) => false,
        _ => return Err("a sketch-region boundary has no resolved side".into()),
    };
    recovery.budget.work(entity_count(sketches))?;
    let swept = edge
        .get("derivedFrom")
        .ok_or("a sketch-region edge has no source")?;
    let line = drawn_line(swept, solved, sketches)?;
    let named = face_edge(solved, line)?;
    let net = with_face(solved, recovery)?
        .ok_or("the region names an edge of the sketched face, and the sketch takes none")?;
    let found: Vec<usize> = net.along(&named, left).into_iter().collect();
    let [face] = found.as_slice() else {
        return Err(if found.is_empty() && net.along(&named, !left).is_empty() {
            "a sketch curve covers the face edge that the region names".into()
        } else if found.is_empty() {
            "no bounded region lies on the stated side of the face edge".into()
        } else {
            TRIMMED.into()
        });
    };
    Ok(Some(FaceRegion {
        sketch: solved.id.clone(),
        region: net.region(*face, recovery)?,
        crossing_order_assumed: false,
        arc_sense: ArcSense::Stated,
        boundary_inferred: false,
        arrangement_assumed: true,
    }))
}
