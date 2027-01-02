// SPDX-License-Identifier: Apache-2.0
//! The stored boundary of the body face that a sketch lies on.

use std::f64::consts::TAU;

use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::super::topology::{self, EdgeSample};
use super::super::{number, text, Mapping};
use super::record::mint_entity;
use super::{SketchFrame, SolvedEntity, SolvedGeometry};

/// Largest distance, in millimetres, from the sketch plane to a face edge.
const EPS_ON_PLANE_MM: f64 = 1e-6;
/// Two ends closer than this, in millimetres, close a circle.
const EPS_CLOSED_MM: f64 = 1e-6;
/// Largest deviation from one of the cosine between two parallel axes.
const EPS_PARALLEL_AXIS: f64 = 1e-9;

/// One edge of the face that a sketch lies on.
#[derive(Debug, Clone, PartialEq)]
pub(in crate::reader) struct FaceEdge {
    /// The edge as a curve of the sketch.
    pub(in crate::reader) curve: SolvedEntity,
    /// The stored edge.
    pub(in crate::reader) sample: EdgeSample,
    /// Whether a region of the sketch runs along the edge.
    pub(in crate::reader) bounds_region: bool,
}

/// The stored face edges `edges` as curves of the sketch `native` in `frame`.
pub(in crate::reader) fn boundary(
    native: &str,
    frame: SketchFrame,
    edges: &[Value],
) -> Mapping<Vec<FaceEdge>> {
    edges
        .iter()
        .map(|edge| {
            let sample = topology::sample(edge)?;
            let id = mint_entity(native, &format!("face-edge/{}", sample.edge))?;
            Ok(FaceEdge {
                curve: SolvedEntity {
                    id,
                    construction: false,
                    endpoint_refs: Vec::new(),
                    conic: None,
                    geometry: geometry(edge, &sample, frame)?,
                },
                sample,
                bounds_region: false,
            })
        })
        .collect()
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.into_iter().zip(b).map(|(a, b)| a * b).sum()
}

fn geometry(edge: &Value, sample: &EdgeSample, frame: SketchFrame) -> Mapping<SolvedGeometry> {
    let v_axis = topology::cross(frame.normal, frame.u_axis);
    let project = |point: [f64; 3]| -> Mapping<Point2> {
        let offset = topology::sub(point, frame.origin);
        if dot(offset, frame.normal).abs() > EPS_ON_PLANE_MM {
            return Err("an edge of the sketched face leaves the sketch plane".into());
        }
        Ok(Point2 {
            u: dot(offset, frame.u_axis),
            v: dot(offset, v_axis),
        })
    };
    let curve = edge
        .get("curve")
        .ok_or("the input edge has no analytic curve")?;
    let [start, middle, end] = [
        project(sample.start)?,
        project(sample.interior)?,
        project(sample.end)?,
    ];
    match text(curve, "type")? {
        "LINE" => Ok(SolvedGeometry::Line { start, end }),
        "CIRCLE" => {
            let axis = topology::unit(topology::vector(
                curve
                    .get("normal")
                    .or_else(|| curve.get("direction"))
                    .ok_or("circle axis is missing")?,
                1.0,
            )?)?;
            if dot(axis, frame.normal).abs() < 1.0 - EPS_PARALLEL_AXIS {
                return Err("a circular edge of the sketched face leaves the sketch plane".into());
            }
            let center = project(topology::vector(
                curve.get("origin").ok_or("circle center is missing")?,
                1000.0,
            )?)?;
            let radius = number(curve, "radius")? * 1000.0;
            if (start.u - end.u).hypot(start.v - end.v) <= EPS_CLOSED_MM {
                return Ok(SolvedGeometry::Circle { center, radius });
            }
            let angle = |point: Point2| (point.v - center.v).atan2(point.u - center.u);
            let turn = |from: f64, to: f64| (to - from).rem_euclid(TAU);
            let [from, through, to] = [angle(start), angle(middle), angle(end)];
            let (first, last) = if turn(from, through) < turn(from, to) {
                (from, to)
            } else {
                (to, from)
            };
            Ok(SolvedGeometry::Arc {
                center,
                radius,
                start_angle: first,
                end_angle: first + turn(first, last),
            })
        }
        other => Err(format!(
            "the sketched face has a {other} edge, which this reading does not cover"
        )),
    }
}

#[cfg(test)]
#[allow(clippy::indexing_slicing, clippy::panic)]
mod tests {
    use super::*;
    use cadmpeg_core::json;

    const FRAME: SketchFrame = SketchFrame {
        origin: [10.0, 0.0, 5.0],
        normal: [0.0, 0.0, -1.0],
        u_axis: [1.0, 0.0, 0.0],
    };

    fn arc(middle: [f64; 3]) -> Value {
        json!({"id":"rim","curve":{"type":"CIRCLE","radius":0.002,
            "origin":topology::point([0.01,0.0,0.005]),"normal":topology::point([0.0,0.0,1.0])},
            "geometry":{"startPoint":topology::point([0.012,0.0,0.005]),
                "midPoint":topology::point(middle),
                "endPoint":topology::point([0.01,0.002,0.005])}})
    }

    // The sketch normal is opposite to the model z axis, so v runs along negative y. The quarter
    // through (1, 1) direction in the model runs from -90 to 0 degrees in the sketch; its
    // complement runs from 0 to 270 degrees.
    #[test]
    fn a_face_arc_runs_through_its_stored_middle_in_the_sketch_frame() {
        let half = 0.002 * std::f64::consts::FRAC_1_SQRT_2;
        for (sense, first, sweep) in [
            (1.0, -std::f64::consts::FRAC_PI_2, 0.25 * TAU),
            (-1.0, 0.0, 0.75 * TAU),
        ] {
            let edge = arc([0.01 + sense * half, sense * half, 0.005]);
            let edges = boundary("drawn", FRAME, &[edge]).unwrap();
            let SolvedGeometry::Arc {
                center,
                radius,
                start_angle,
                end_angle,
            } = edges[0].curve.geometry
            else {
                panic!("expected an arc: {edges:?}");
            };
            assert!(center.u.abs() < 1e-9 && center.v.abs() < 1e-9);
            assert!((radius - 2.0).abs() < 1e-9);
            assert!((start_angle - first).abs() < 1e-9, "{start_angle}");
            assert!((end_angle - start_angle - sweep).abs() < 1e-9);
        }
    }

    #[test]
    fn a_face_edge_off_the_sketch_plane_is_refused() {
        let edge = json!({"id":"riser",
            "curve":{"type":"LINE","direction":topology::point([0.0,0.0,1.0])},
            "geometry":{"startPoint":topology::point([0.01,0.0,0.005]),
                "midPoint":topology::point([0.01,0.0,0.006]),
                "endPoint":topology::point([0.01,0.0,0.007])}});
        let reason = boundary("drawn", FRAME, &[edge]).unwrap_err();
        assert!(reason.contains("leaves the sketch plane"), "{reason}");
    }
}
