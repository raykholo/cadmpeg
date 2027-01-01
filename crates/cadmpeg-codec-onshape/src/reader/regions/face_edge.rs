// SPDX-License-Identifier: Apache-2.0
//! A region pick that lists one edge of the sketched face and no sketch curve.

use serde_json::Value;

use super::closing::with_face;
use super::construction::MEET;
use super::{
    entity_count, id, kind, operation, rows, sketch, text, topology, ArcSense, FaceRegion, Mapping,
    Recovery, SketchEntityId, SolvedGeometry, SolvedSketch,
};

const TRIMMED: &str = "a part of an edge of the sketched face bounds the region; not supported yet";

/// The edge that bounds the sketch region, and its stated side, where the one boundary of
/// `resolved` is the end edge of an extrude, alone or merged with other edges.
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
    matches!(
        edge.pointer("/derivedFrom/queryType")?.as_str()?,
        "CAP_EDGE" | "MERGE"
    )
    .then_some((edge, side))
}

/// A sketch line that an extrude ends in an edge, in model coordinates, and the unit normal of its
/// sketch.
struct Swept {
    ends: [[f64; 3]; 2],
    normal: [f64; 3],
    /// Whether the edge is merged with others, so that the face edge can be longer.
    merged: bool,
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.into_iter().zip(b).map(|(a, b)| a * b).sum()
}

/// `offset` without its part along the unit vector `axis`.
fn across(offset: [f64; 3], axis: [f64; 3]) -> [f64; 3] {
    let along = dot(offset, axis);
    topology::sub(offset, axis.map(|part| along * part))
}

fn small(offset: [f64; 3]) -> bool {
    dot(offset, offset).sqrt() <= MEET
}

impl Swept {
    /// Whether the edge from `from` to `to` is the line, moved along the normal of its sketch.
    fn ends_in(&self, from: [f64; 3], to: [f64; 3]) -> bool {
        let moved = |a: [f64; 3], b: [f64; 3]| {
            let offset = topology::sub(a, b);
            small(across(offset, self.normal))
        };
        let [start, end] = self.ends;
        // Both ends move by one distance.
        if dot(topology::sub(to, from), self.normal).abs() > MEET {
            return false;
        }
        if (moved(from, start) && moved(to, end)) || (moved(from, end) && moved(to, start)) {
            return true;
        }
        if !self.merged {
            return false;
        }
        let Ok(along) = topology::unit(topology::sub(end, start)) else {
            return false;
        };
        let aside = |point: [f64; 3]| {
            small(across(
                across(topology::sub(point, start), self.normal),
                along,
            ))
        };
        let at = |point: [f64; 3]| dot(topology::sub(point, start), along);
        let (low, high) = (at(from).min(at(to)), at(from).max(at(to)));
        aside(from) && aside(to) && low < at(end) - MEET && high > MEET
    }
}

/// The sketch line that the query `query` of an end edge names.
fn swept_line(query: &Value, merged: bool, sketches: &[SolvedSketch]) -> Mapping<Swept> {
    kind(query, "EDGE", "CAP_EDGE")?;
    let [data] = rows(query, "disambiguationData")? else {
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
    Ok(Swept {
        ends: [drawn.frame.at(*start), drawn.frame.at(*end)],
        normal: topology::unit(drawn.frame.normal)?,
        merged,
    })
}

/// The one straight edge of the sketched face that `source` names.
fn face_edge(
    source: &Value,
    solved: &SolvedSketch,
    sketches: &[SolvedSketch],
) -> Mapping<SketchEntityId> {
    let lines = if text(source, "queryType")? == "MERGE" {
        kind(source, "EDGE", "MERGE")?;
        rows(source, "derivedFrom")?
            .iter()
            .filter(|edge| text(edge, "queryType").is_ok_and(|form| form == "CAP_EDGE"))
            .map(|edge| swept_line(edge, true, sketches))
            .collect::<Mapping<Vec<_>>>()?
    } else {
        vec![swept_line(source, false, sketches)?]
    };
    if lines.is_empty() {
        return Err(
            "the merged edge that the region names has no end edge of a sketch line".into(),
        );
    }
    let found: Vec<_> = solved
        .face
        .as_ref()
        .map_err(Clone::clone)?
        .iter()
        .filter(|edge| match &edge.curve.geometry {
            SolvedGeometry::Line { start, end } => {
                let (from, to) = (solved.frame.at(*start), solved.frame.at(*end));
                lines.iter().all(|line| line.ends_in(from, to))
            }
            _ => false,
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

/// The sketch curve that meets the edge `source` at the one end that `edge` states, and whether
/// the stored edge starts there; none where `edge` states no end.
fn stated_end(
    edge: &Value,
    source: &Value,
    native: &str,
    solved: &SolvedSketch,
) -> Mapping<Option<(SketchEntityId, bool)>> {
    if edge.get("disambiguationData").is_none() {
        return Ok(None);
    }
    let [data] = rows(edge, "disambiguationData")? else {
        return Err(TRIMMED.into());
    };
    if text(data, "disambiguationType")? != "TOPOLOGY" {
        return Err(TRIMMED.into());
    }
    let [pair] = rows(data, "entities")? else {
        return Err(TRIMMED.into());
    };
    let Some([vertex, side]) = pair.as_array().map(Vec::as_slice) else {
        return Err(TRIMMED.into());
    };
    kind(vertex, "VERTEX", "INTERSECT")?;
    if operation(vertex, ".imprint")? != native || vertex.get("disambiguationData").is_some() {
        return Err(TRIMMED.into());
    }
    let curves = rows(vertex, "derivedFrom")?;
    let [curve] = curves
        .iter()
        .filter(|curve| *curve != source)
        .collect::<Vec<_>>()[..]
    else {
        return Err(TRIMMED.into());
    };
    kind(curve, "EDGE", "SKETCH_ENTITY")?;
    if curves.len() != 2 || operation(curve, ".wireOp")? != native {
        return Err(TRIMMED.into());
    }
    let name = text(curve, "sketchEntityId")?;
    let partner = solved
        .entity(&id("entity", &format!("{native}/{name}")))
        .ok_or("a sketch-region trimming curve has no solved geometry")?;
    if partner.construction {
        return Err(super::construction::REFUSAL.into());
    }
    match side.as_i64() {
        Some(-1) => Ok(Some((partner.id.clone(), true))),
        Some(1) => Ok(Some((partner.id.clone(), false))),
        _ => Err(TRIMMED.into()),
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
    let left = match side.as_i64() {
        Some(1) => true,
        Some(-1) => false,
        _ => return Err("a sketch-region boundary has no resolved side".into()),
    };
    recovery.budget.work(entity_count(sketches))?;
    let source = edge
        .get("derivedFrom")
        .ok_or("a sketch-region edge has no source")?;
    let end = stated_end(edge, source, native, solved)?;
    let named = face_edge(source, solved, sketches)?;
    let net = with_face(solved, recovery)?
        .ok_or("the region names an edge of the sketched face, and the sketch takes none")?;
    let found: Vec<usize> = match end {
        None => net.along(&named, left),
        Some((partner, start)) => {
            let shared = net.shared(&named, &[partner], recovery)?;
            let [(_, vertex)] = shared.as_slice() else {
                return Err("the face edge and its trimming curve do not meet at one point".into());
            };
            net.at_vertex(&named, *vertex, start, left)
        }
    }
    .into_iter()
    .collect();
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
