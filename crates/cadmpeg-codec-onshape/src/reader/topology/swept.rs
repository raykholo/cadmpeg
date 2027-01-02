// SPDX-License-Identifier: Apache-2.0
//! The stored edge that a query names by the sketch curves it was swept from.
use std::collections::BTreeSet;

use cadmpeg_core::json;
use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::{cross, sub, vector, Inputs, OperandKind};
use crate::reader::query::{self, SweptEdge};
use crate::reader::sketch::{self, SolvedGeometry};
use crate::reader::{features, id, microversion, optional_rows, rows, text, Mapping};

/// How far apart the ends of two sketch curves can lie at one corner, in millimetres.
const CORNER_TOLERANCE_MM: f64 = 1e-6;
/// How far the ends of a swept edge can lie from the line through the corner, in millimetres.
const SWEPT_LINE_TOLERANCE_MM: f64 = 1e-6;

/// A feature record whose swept-edge queries state the ids of their stored edges.
pub(in crate::reader) struct Resolved {
    pub(in crate::reader) record: Value,
    /// The parameters that hold those queries.
    pub(in crate::reader) keys: BTreeSet<String>,
}

impl Inputs<'_> {
    /// `feature` with the id of each edge that a query without one names by its sketch curves.
    /// `None` when no query resolves. The reason of each refused query stays with the inputs.
    pub(in crate::reader) fn resolve_swept_edges(
        &self,
        ordinal: usize,
        feature: &Value,
    ) -> Option<Resolved> {
        if features::is_custom(feature) {
            return None;
        }
        let mut found = Vec::new();
        for (row, parameter) in optional_rows(feature, "parameters")
            .unwrap_or_default()
            .iter()
            .enumerate()
        {
            for (at, query) in optional_rows(parameter, "queries")
                .unwrap_or_default()
                .iter()
                .enumerate()
            {
                if !query::needs_deterministic_ids(query) {
                    continue;
                }
                let edge = query::swept_edge(query)
                    .map_err(String::from)
                    .and_then(|swept| self.swept_edge(ordinal, &swept));
                match (edge, query.get("queryString").and_then(Value::as_str)) {
                    (Ok(edge), _) => found.push((row, at, edge)),
                    (Err(reason), Some(source)) => {
                        self.refused_queries
                            .borrow_mut()
                            .entry(ordinal)
                            .or_default()
                            .insert(source.to_owned(), reason);
                    }
                    (Err(_), None) => {}
                }
            }
        }
        if found.is_empty() {
            return None;
        }
        let mut record = feature.clone();
        let mut keys = BTreeSet::new();
        for (row, at, edge) in found {
            let parameter = record.get_mut("parameters")?.get_mut(row)?;
            if let Some(key) = parameter.get("parameterId").and_then(Value::as_str) {
                keys.insert(key.to_owned());
            }
            parameter
                .get_mut("queries")?
                .get_mut(at)?
                .as_object_mut()?
                .insert("deterministicIds".to_owned(), json!([edge]));
        }
        Some(Resolved { record, keys })
    }

    /// The one straight edge of the stored state before `ordinal` that lies on the line through
    /// the common end of the two curves, normal to their sketch.
    fn swept_edge(&self, ordinal: usize, swept: &SweptEdge) -> Mapping<String> {
        self.unique_feature(&swept.feature, ordinal)
            .map_err(|_| "the SWEPT_EDGE query names an extrude that is not one earlier feature")?;
        let (creator, record) = self
            .feature_record(&swept.feature)
            .ok_or("the extrude of the SWEPT_EDGE query is missing")?;
        if text(record, "featureType")? != "extrude" || features::is_custom(record) {
            return Err(
                "the SWEPT_EDGE query names a feature that is not a standard extrude".into(),
            );
        }
        let line = self.corner_line(swept)?;
        if !self.indices.contains(&ordinal) {
            return Err(format!(
                "bodydetails for rollback index {ordinal} is missing"
            ));
        }
        let response = self
            .bundle
            .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
            .map_err(|_| format!("bodydetails for rollback index {ordinal} is unreadable"))?;
        microversion(response, "microversionId", self.mid)?;
        let mut candidates = Vec::new();
        for body in rows(response, "bodies")? {
            for edge in optional_rows(body, "edges")? {
                if edge.pointer("/curve/type").and_then(Value::as_str) != Some("LINE") {
                    continue;
                }
                let end = |key: &str| -> Mapping<[f64; 3]> {
                    vector(
                        edge.pointer(&format!("/geometry/{key}"))
                            .ok_or("an input edge has no stored end points")?,
                        1000.0,
                    )
                };
                let ends = [end("startPoint")?, end("endPoint")?];
                if ends.iter().all(|point| line.passes(*point)) {
                    candidates.push(text(edge, "id")?);
                }
            }
        }
        let edge = match candidates.as_slice() {
            [edge] => *edge,
            [] => {
                return Err(
                    "no input edge lies where the SWEPT_EDGE query's sketch corner sweeps".into(),
                )
            }
            several => {
                return Err(format!(
                    "{} input edges lie where the SWEPT_EDGE query's sketch corner sweeps",
                    several.len()
                ))
            }
        };
        let made = |at: usize| {
            self.producer(at, edge, OperandKind::Edge)
                .is_ok_and(|producer| producer == swept.feature)
        };
        if !creator.checked_add(1).is_some_and(&made) && !made(ordinal) {
            return Err(
                "the stored states do not prove that the extrude of the SWEPT_EDGE query made the edge at its sketch corner"
                    .into(),
            );
        }
        Ok(edge.to_owned())
    }

    /// The line normal to the sketch through the one common end of the two curves.
    fn corner_line(&self, swept: &SweptEdge) -> Mapping<CornerLine> {
        let sketches = self.sketches.borrow();
        let sketch_id = id("sketch", &swept.sketch);
        let sketch = sketch::find(&sketches, &sketch_id)
            .ok_or("the sketch of the SWEPT_EDGE query has no resolved geometry and plane")?;
        // A turned frame moves a corner of the sketch to another place of the body.
        if self.assumed_sketch_frames.borrow().contains(&sketch_id) {
            return Err(
                "the sketch of the SWEPT_EDGE query has an assumed in-plane frame, which does not place its corner"
                    .into(),
            );
        }
        let ends = |curve: &str| -> Mapping<[Point2; 2]> {
            let geometry = &sketch
                .entity(&id("entity", &format!("{}/{curve}", swept.sketch)))
                .ok_or("a sketch curve of the SWEPT_EDGE query is missing")?
                .geometry;
            match geometry {
                SolvedGeometry::Line { start, end } => Ok([*start, *end]),
                SolvedGeometry::Arc { .. } => {
                    Ok([geometry.arc_end(true)?, geometry.arc_end(false)?])
                }
                other => Err(format!(
                    "the SWEPT_EDGE query names a sketch curve of kind {}, whose ends are not read",
                    other.kind()
                )),
            }
        };
        let [first, second] = &swept.curves;
        let (first, second) = (ends(first)?, ends(second)?);
        let frame = sketch.frame;
        let [across_x, across_y, across_z] = cross(frame.normal, frame.u_axis);
        let [along_x, along_y, along_z] = frame.u_axis;
        let [x, y, z] = frame.origin;
        let lines: Vec<_> = first
            .iter()
            .filter(|point| {
                second.iter().any(|other| {
                    (point.u - other.u).hypot(point.v - other.v) <= CORNER_TOLERANCE_MM
                })
            })
            .map(|point| CornerLine {
                corner: [
                    x + point.u * along_x + point.v * across_x,
                    y + point.u * along_y + point.v * across_y,
                    z + point.u * along_z + point.v * across_z,
                ],
                normal: frame.normal,
            })
            .collect();
        match <[CornerLine; 1]>::try_from(lines) {
            Ok([line]) => Ok(line),
            Err(lines) if lines.is_empty() => {
                Err("the sketch curves of the SWEPT_EDGE query share no end".into())
            }
            Err(_) => Err(
                "the sketch curves of the SWEPT_EDGE query meet at two corners, and the query does not say which"
                    .into(),
            ),
        }
    }
}

/// The line that a sketch corner sweeps along the unit normal of its sketch.
struct CornerLine {
    corner: [f64; 3],
    normal: [f64; 3],
}

impl CornerLine {
    fn passes(&self, point: [f64; 3]) -> bool {
        let [x, y, z] = cross(sub(point, self.corner), self.normal);
        x.hypot(y).hypot(z) <= SWEPT_LINE_TOLERANCE_MM
    }
}
