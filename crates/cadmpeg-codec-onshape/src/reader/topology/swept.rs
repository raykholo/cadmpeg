// SPDX-License-Identifier: Apache-2.0
//! The stored edge or face that a query names by the sketch curves it was swept from.
use std::collections::BTreeSet;

use cadmpeg_core::json;
use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::{carrier_gap, carrier_normal, cross, dot, sub, unit, vector, Inputs, OperandKind};
use crate::reader::query::{self, CapFace, SweptEdge, SweptFace};
use crate::reader::sketch::{self, SolvedGeometry};
use crate::reader::{features, id, microversion, optional_rows, rows, text, Mapping};

/// How far apart the ends of two sketch curves can lie at one corner, in millimetres.
const CORNER_TOLERANCE_MM: f64 = 1e-6;
/// How far the ends of a swept edge can lie from the line through the corner, in millimetres.
const SWEPT_LINE_TOLERANCE_MM: f64 = 1e-6;

/// How far a swept curve can lie from the carrier of its face, in millimetres.
const SWEPT_FACE_TOLERANCE_MM: f64 = 1e-5;
/// The largest product of the unit normal of a side face and the unit sweep direction.
const SIDE_TOLERANCE: f64 = 1e-9;

/// A feature record whose swept queries state the ids of their stored edges and faces.
pub(in crate::reader) struct Resolved {
    pub(in crate::reader) record: Value,
    /// The parameters that hold the queries of edges.
    pub(in crate::reader) edges: BTreeSet<String>,
    /// The parameters that hold the queries of faces.
    pub(in crate::reader) faces: BTreeSet<String>,
}

impl Inputs<'_> {
    /// The response of the stored state before the feature at `ordinal`.
    pub(super) fn state_before(&self, ordinal: usize) -> Mapping<&Value> {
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
        Ok(response)
    }

    /// `feature` with the plane query of the host sketch where it is a sketch on a region of
    /// that sketch. A region lies in the plane of its sketch.
    fn on_host_plane(&self, sketch: usize, feature: &Value) -> Option<Value> {
        if text(feature, "featureType").ok()? != "newSketch" {
            return None;
        }
        let mut ordinal = sketch;
        let mut host = None;
        loop {
            let [query] = features::queries(host.unwrap_or(feature), "sketchPlane").ok()? else {
                return None;
            };
            let Some(native) = query::region_sketch(query).ok().flatten() else {
                break;
            };
            self.unique_feature(&native, ordinal).ok()?;
            let (at, record) = self.feature_record(&native)?;
            if at >= ordinal
                || text(record, "featureType").ok()? != "newSketch"
                || crate::reader::suppression(record) != Ok(false)
            {
                return None;
            }
            ordinal = at;
            host = Some(record);
        }
        let plane = features::queries(host?, "sketchPlane").ok()?;
        let mut record = feature.clone();
        for parameter in record.get_mut("parameters")?.as_array_mut()? {
            if parameter.get("parameterId").and_then(Value::as_str) == Some("sketchPlane") {
                parameter["queries"] = json!(plane);
            }
        }
        self.region_hosts.borrow_mut().insert(sketch, ordinal);
        Some(record)
    }

    /// The stored frame of the face `face` that carries the sketch at `ordinal`. The face of a
    /// sketch on a region carries the host sketch, and a later step can change it.
    pub(in crate::reader) fn sketched_face_frame(
        &self,
        ordinal: usize,
        feature: &Value,
        face: &str,
    ) -> Mapping<Value> {
        let host = self.region_hosts.borrow().get(&ordinal).copied();
        self.load(host.unwrap_or(ordinal), feature)?
            .face_frame(face)
    }

    /// The direction out of the material at the face `face` that carries the sketch at `ordinal`;
    /// none where the stored face states no side.
    pub(in crate::reader) fn sketched_face_outward(
        &self,
        ordinal: usize,
        feature: &Value,
        face: &str,
    ) -> Option<[f64; 3]> {
        let host = self.region_hosts.borrow().get(&ordinal).copied();
        let state = self.load(host.unwrap_or(ordinal), feature).ok()?;
        let sense = state.face_sense(face)?;
        let normal = vector(state.face_frame(face).ok()?.get("normal")?, 1.0).ok()?;
        Some(if sense {
            normal
        } else {
            normal.map(|part| -part)
        })
    }

    /// `feature` with the id of each edge or face that a query without one names by its sketch
    /// curves, and with the plane query of the host sketch for a sketch on a region.
    /// `None` when no query resolves. The reason of each refused query stays with the inputs.
    pub(in crate::reader) fn resolve_swept_edges(
        &self,
        ordinal: usize,
        feature: &Value,
    ) -> Option<Resolved> {
        if features::is_custom(feature) {
            return None;
        }
        let hosted = self.on_host_plane(ordinal, feature);
        let feature = hosted.as_ref().unwrap_or(feature);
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
                let named = match query::cap_face(query) {
                    Ok(Some(cap)) => Ok(Some(self.cap_face(ordinal, &cap))),
                    Ok(None) => query::swept_face(query)
                        .map(|swept| swept.map(|swept| self.swept_face(ordinal, &swept))),
                    Err(reason) => Err(reason),
                };
                let (edge, face) = match named {
                    Ok(Some(face)) => (face, true),
                    Err(reason) => (Err(reason.into()), true),
                    Ok(None) => (
                        query::cap_edge(query)
                            .map_err(String::from)
                            .and_then(|cap| match cap {
                                Some(cap) => self.cap_edge(ordinal, &cap),
                                None => query::swept_edge(query)
                                    .map_err(String::from)
                                    .and_then(|swept| self.swept_edge(ordinal, &swept)),
                            }),
                        false,
                    ),
                };
                match (edge, query.get("queryString").and_then(Value::as_str)) {
                    (Ok(edge), _) => found.push((row, at, edge, face)),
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
        if found.is_empty() && hosted.is_none() {
            return None;
        }
        let mut record = feature.clone();
        let [mut edges, mut faces] = [BTreeSet::new(), BTreeSet::new()];
        for (row, at, edge, face) in found {
            let parameter = record.get_mut("parameters")?.get_mut(row)?;
            if let Some(key) = parameter.get("parameterId").and_then(Value::as_str) {
                let keys = if face { &mut faces } else { &mut edges };
                keys.insert(key.to_owned());
            }
            parameter
                .get_mut("queries")?
                .get_mut(at)?
                .as_object_mut()?
                .insert("deterministicIds".to_owned(), json!([edge]));
        }
        Some(Resolved {
            record,
            edges,
            faces,
        })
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
        let response = self.state_before(ordinal)?;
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

    /// The one face of the stored state before `ordinal` that the named feature swept from the
    /// named sketch curve.
    fn swept_face(&self, ordinal: usize, swept: &SweptFace) -> Mapping<String> {
        self.unique_feature(&swept.feature, ordinal)
            .map_err(|_| "the SWEPT_FACE query names a feature that is not one earlier feature")?;
        let (creator, record) = self
            .feature_record(&swept.feature)
            .ok_or("the feature of the SWEPT_FACE query is missing")?;
        let kind = if swept.turned { "revolve" } else { "extrude" };
        if text(record, "featureType")? != kind || features::is_custom(record) {
            return Err(format!(
                "the SWEPT_FACE query names a feature that is not a standard {kind}"
            ));
        }
        let drawn = self.drawn_curve(swept)?;
        if !swept.turned
            && (features::enabled(record, "hasDraft")?
                || features::enabled(record, "hasExtrudeDirection")?)
        {
            return Err("the extrude of the SWEPT_FACE query turns its side faces".into());
        }
        let response = self.state_before(ordinal)?;
        let mut candidates = Vec::new();
        for body in rows(response, "bodies")? {
            for face in optional_rows(body, "faces")? {
                // At its sketch curve, a swept face stands upright on the sketch. The tip of a cone
                // has no normal; the middle of the curve has one.
                let fits = drawn.points.iter().enumerate().all(|(at, point)| {
                    carrier_gap(face, *point).is_ok_and(|gap| gap <= SWEPT_FACE_TOLERANCE_MM)
                        && carrier_normal(face, *point).map_or(at != 1, |normal| {
                            dot(normal, drawn.normal).abs() <= SIDE_TOLERANCE
                        })
                });
                if fits {
                    candidates.push(text(face, "id")?);
                }
            }
        }
        if candidates.is_empty() {
            return Err(
                "no input face lies where the SWEPT_FACE query's sketch curve sweeps".into(),
            );
        }
        let made = |face: &str, at: usize| {
            self.producer(at, face, OperandKind::Face)
                .is_ok_and(|producer| producer == swept.feature)
        };
        let after = creator.checked_add(1);
        candidates.retain(|face| after.is_some_and(|at| made(face, at)) || made(face, ordinal));
        match candidates.as_slice() {
            [face] => Ok((*face).to_owned()),
            [] => Err(
                "the stored states do not prove that the feature of the SWEPT_FACE query made the face at its sketch curve"
                    .into(),
            ),
            several => Err(format!(
                "{} input faces lie where the SWEPT_FACE query's sketch curve sweeps",
                several.len()
            )),
        }
    }

    /// The one planar face of the stored state before `ordinal` that the named loft made in the
    /// plane of the named section.
    fn cap_face(&self, ordinal: usize, cap: &CapFace) -> Mapping<String> {
        self.unique_feature(&cap.feature, ordinal)
            .map_err(|_| "the CAP_FACE query names a loft that is not one earlier feature")?;
        let (creator, record) = self
            .feature_record(&cap.feature)
            .ok_or("the loft of the CAP_FACE query is missing")?;
        if text(record, "featureType")? != "loft" || features::is_custom(record) {
            return Err("the CAP_FACE query names a feature that is not a standard loft".into());
        }
        let (origin, normal) = {
            let sketches = self.sketches.borrow();
            let sketch = sketch::find(&sketches, &id("sketch", &cap.sketch))
                .ok_or("the section of the CAP_FACE query has no resolved plane")?;
            (sketch.frame.origin, unit(sketch.frame.normal)?)
        };
        let response = self.state_before(ordinal)?;
        let made = |face: &str, at: usize| {
            self.producer(at, face, OperandKind::Face)
                .is_ok_and(|producer| producer == cap.feature)
        };
        let mut candidates = Vec::new();
        for body in rows(response, "bodies")? {
            for face in optional_rows(body, "faces")? {
                let in_plane = face.pointer("/surface/type").and_then(Value::as_str)
                    == Some("PLANE")
                    && carrier_gap(face, origin).is_ok_and(|gap| gap <= SWEPT_FACE_TOLERANCE_MM)
                    && carrier_normal(face, origin).is_ok_and(|of_face| {
                        let across = cross(of_face, normal);
                        dot(across, across).sqrt() <= SIDE_TOLERANCE
                    });
                let name = text(face, "id")?;
                let after = creator.checked_add(1);
                if in_plane && (after.is_some_and(|at| made(name, at)) || made(name, ordinal)) {
                    candidates.push(name);
                }
            }
        }
        match candidates.as_slice() {
            [face] => Ok((*face).to_owned()),
            several => Err(format!(
                "{} input faces of the loft lie in the plane of the CAP_FACE query's section",
                several.len()
            )),
        }
    }

    /// Three points of the sketch curve of `swept`, the second inside it, that fix its face, and the
    /// normal of the sketch.
    fn drawn_curve(&self, swept: &SweptFace) -> Mapping<DrawnCurve> {
        let sketches = self.sketches.borrow();
        let sketch_id = id("sketch", &swept.sketch);
        let sketch = sketch::find(&sketches, &sketch_id)
            .ok_or("the sketch of the SWEPT_FACE query has no resolved geometry and plane")?;
        if self.assumed_sketch_frames.borrow().contains(&sketch_id) {
            return Err(
                "the sketch of the SWEPT_FACE query has an assumed in-plane frame, which does not place its curve"
                    .into(),
            );
        }
        let geometry = &sketch
            .entity(&id("entity", &format!("{}/{}", swept.sketch, swept.curve)))
            .ok_or("the sketch curve of the SWEPT_FACE query is missing")?
            .geometry;
        let round = |center: &Point2, radius: f64, angles: [f64; 3]| {
            angles
                .map(|angle| {
                    [
                        center.u + radius * angle.cos(),
                        center.v + radius * angle.sin(),
                    ]
                })
                .to_vec()
        };
        let flat = match geometry {
            SolvedGeometry::Line { start, end } => vec![
                [start.u, start.v],
                [f64::midpoint(start.u, end.u), f64::midpoint(start.v, end.v)],
                [end.u, end.v],
            ],
            SolvedGeometry::Circle { center, radius } => round(center, *radius, [0.0, 2.0, 4.0]),
            SolvedGeometry::Arc {
                center,
                radius,
                start_angle,
                end_angle,
            } => round(
                center,
                *radius,
                [
                    *start_angle,
                    f64::midpoint(*start_angle, *end_angle),
                    *end_angle,
                ],
            ),
            other => {
                return Err(format!(
                    "the SWEPT_FACE query names a sketch curve of kind {}, whose face is not read",
                    other.kind()
                ))
            }
        };
        let frame = sketch.frame;
        let across = cross(frame.normal, frame.u_axis);
        Ok(DrawnCurve {
            points: flat
                .into_iter()
                .map(|[u, v]| {
                    let mut point = frame.origin;
                    for ((at, along), across) in point.iter_mut().zip(frame.u_axis).zip(across) {
                        *at += u * along + v * across;
                    }
                    point
                })
                .collect(),
            normal: unit(frame.normal)?,
        })
    }

    /// The line normal to the sketch through the one common end of the two curves, or through the
    /// one end of a curve that lies on the other.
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
        let mut corners: Vec<Point2> = first
            .iter()
            .filter(|point| {
                second.iter().any(|other| {
                    (point.u - other.u).hypot(point.v - other.v) <= CORNER_TOLERANCE_MM
                })
            })
            .copied()
            .collect();
        if corners.is_empty() {
            let is_line = |curve: &str| {
                sketch
                    .entity(&id("entity", &format!("{}/{curve}", swept.sketch)))
                    .is_some_and(|entity| matches!(entity.geometry, SolvedGeometry::Line { .. }))
            };
            let [one, two] = &swept.curves;
            for (line, ends, points) in [(one, &first, &second), (two, &second, &first)] {
                if is_line(line) {
                    corners.extend(points.iter().filter(|point| inside_line(ends, point)));
                }
            }
        }
        let lines: Vec<_> = corners
            .iter()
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

/// Whether `point` lies on the line from `start` to `end`, and not at one of its ends.
fn inside_line([start, end]: &[Point2; 2], point: &Point2) -> bool {
    let [run_u, run_v] = [end.u - start.u, end.v - start.v];
    let length = run_u.hypot(run_v);
    let [u, v] = [point.u - start.u, point.v - start.v];
    let along = (u * run_u + v * run_v) / length;
    let off = (u * run_v - v * run_u) / length;
    off.abs() <= CORNER_TOLERANCE_MM
        && along > CORNER_TOLERANCE_MM
        && along < length - CORNER_TOLERANCE_MM
}

/// Points of a sketch curve, in model coordinates, and the unit normal of its sketch.
struct DrawnCurve {
    points: Vec<[f64; 3]>,
    normal: [f64; 3],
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
