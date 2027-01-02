// SPDX-License-Identifier: Apache-2.0
//! The stored edge that a query names as the end of an extrude over its sketch curves.
use serde_json::Value;

use super::{cross, dot, sub, unit, vector, Inputs, OperandKind};
use crate::reader::query::CapEdge;
use crate::reader::sketch::{self, SketchFrame, SolvedGeometry};
use crate::reader::{features, id, optional_rows, rows, text, Mapping};

/// How far a cap edge can lie from the projection of its sketch curve, in millimetres.
const CAP_EDGE_TOLERANCE_MM: f64 = 1e-5;

/// The line or circle of a sketch curve, in sketch coordinates.
enum Course {
    Line { from: [f64; 2], along: [f64; 2] },
    Circle { center: [f64; 2], radius: f64 },
}

impl Course {
    fn gap(&self, [u, v]: [f64; 2]) -> f64 {
        match self {
            Self::Line {
                from: [x, y],
                along: [dx, dy],
            } => ((u - x) * dy - (v - y) * dx).abs(),
            Self::Circle {
                center: [x, y],
                radius,
            } => ((u - x).hypot(v - y) - radius).abs(),
        }
    }

    fn curve_type(&self) -> &'static str {
        match self {
            Self::Line { .. } => "LINE",
            Self::Circle { .. } => "CIRCLE",
        }
    }
}

impl Inputs<'_> {
    /// The one edge of the stored state before `ordinal` that the named extrude made over the
    /// named sketch curves at the named end.
    pub(super) fn cap_edge(&self, ordinal: usize, cap: &CapEdge) -> Mapping<String> {
        self.unique_feature(&cap.feature, ordinal)
            .map_err(|_| "the CAP_EDGE query names an extrude that is not one earlier feature")?;
        let (creator, record) = self
            .feature_record(&cap.feature)
            .ok_or("the extrude of the CAP_EDGE query is missing")?;
        if text(record, "featureType")? != "extrude" || features::is_custom(record) {
            return Err("the CAP_EDGE query names a feature that is not a standard extrude".into());
        }
        for key in [
            "hasDraft",
            "hasExtrudeDirection",
            "hasSecondDirection",
            "startOffset",
        ] {
            if features::enabled(record, key)? {
                return Err(format!(
                    "the extrude of the CAP_EDGE query has {key}, and its ends are not read then"
                ));
            }
        }
        let reversed = features::enabled(record, features::extrude_reversal_key(record))?;
        let (frame, courses) = self.cap_courses(cap)?;
        let normal = unit(frame.normal)?;
        let axes = [frame.u_axis, cross(frame.normal, frame.u_axis)];
        let mut candidates = Vec::new();
        for body in rows(self.state_before(ordinal)?, "bodies")? {
            for edge in optional_rows(body, "edges")? {
                let kind = edge.pointer("/curve/type").and_then(Value::as_str);
                if courses
                    .iter()
                    .any(|course| Some(course.curve_type()) != kind)
                {
                    continue;
                }
                let mut heights = Vec::new();
                let mut over = true;
                for key in ["startPoint", "midPoint", "endPoint"] {
                    let Some(point) = edge.pointer(&format!("/geometry/{key}")) else {
                        over = false;
                        break;
                    };
                    let offset = sub(vector(point, 1000.0)?, frame.origin);
                    let at = axes.map(|axis| dot(offset, axis));
                    over &= courses
                        .iter()
                        .all(|course| course.gap(at) <= CAP_EDGE_TOLERANCE_MM);
                    let height = dot(offset, normal);
                    heights.push(if reversed { -height } else { height });
                }
                let level = heights.first().copied().unwrap_or_default();
                let flat = heights
                    .iter()
                    .all(|height| (height - level).abs() <= CAP_EDGE_TOLERANCE_MM);
                if over && flat && (level > CAP_EDGE_TOLERANCE_MM) == cap.end {
                    candidates.push(text(edge, "id")?);
                }
            }
        }
        let made = |edge: &str, at: usize| {
            self.producer(at, edge, OperandKind::Edge)
                .is_ok_and(|producer| producer == cap.feature)
        };
        let after = creator.checked_add(1);
        candidates.retain(|edge| after.is_some_and(|at| made(edge, at)) || made(edge, ordinal));
        match candidates.as_slice() {
            [edge] => Ok((*edge).to_owned()),
            several => Err(format!(
                "{} input edges of the extrude lie over the sketch curves of the CAP_EDGE query at its end",
                several.len()
            )),
        }
    }

    /// The frame of the sketch that `cap` names, and the lines and circles of its curves.
    fn cap_courses(&self, cap: &CapEdge) -> Mapping<(SketchFrame, Vec<Course>)> {
        let sketches = self.sketches.borrow();
        let sketch_id = id("sketch", &cap.sketch);
        let sketch = sketch::find(&sketches, &sketch_id)
            .ok_or("the sketch of the CAP_EDGE query has no resolved geometry and plane")?;
        if self.assumed_sketch_frames.borrow().contains(&sketch_id) {
            return Err(
                "the sketch of the CAP_EDGE query has an assumed in-plane frame, which does not place its curve"
                    .into(),
            );
        }
        let courses = cap
            .curves
            .iter()
            .map(|curve| {
                let entity = sketch
                    .entity(&id("entity", &format!("{}/{curve}", cap.sketch)))
                    .ok_or("a sketch curve of the CAP_EDGE query is missing")?;
                course(&entity.geometry)
            })
            .collect::<Mapping<Vec<_>>>()?;
        Ok((sketch.frame, courses))
    }
}

fn course(geometry: &SolvedGeometry) -> Mapping<Course> {
    match geometry {
        SolvedGeometry::Line { start, end } => {
            let [x, y] = [end.u - start.u, end.v - start.v];
            let length = x.hypot(y);
            if length <= CAP_EDGE_TOLERANCE_MM {
                return Err("a sketch curve of the CAP_EDGE query has no length".into());
            }
            Ok(Course::Line {
                from: [start.u, start.v],
                along: [x / length, y / length],
            })
        }
        SolvedGeometry::Circle { center, radius } | SolvedGeometry::Arc { center, radius, .. } => {
            Ok(Course::Circle {
                center: [center.u, center.v],
                radius: *radius,
            })
        }
        other => Err(format!(
            "the CAP_EDGE query names a sketch curve of kind {}, whose edge is not read",
            other.kind()
        )),
    }
}
