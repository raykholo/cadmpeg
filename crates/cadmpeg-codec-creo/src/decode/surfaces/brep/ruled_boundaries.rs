// SPDX-License-Identifier: Apache-2.0
//! Boundary curves of `ruled_srf` faces.
//!
//! The chart of a `ruled_srf` face runs `u` from zero to one along both rails and
//! `v` from the first rail to the second, so a boundary at constant `u` is a
//! straight ruling and a boundary at `v = 0` or `v = 1` is a rail.

use std::collections::BTreeMap;

use cadmpeg_ir::geometry::analytic::{CircleCurve, LineCurve};
use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::units::{OrthonormalFrame3, UnitVector3};

use crate::container::ContainerScan;
use crate::decode::analytic::vertices::{finite_model_point, model_points_agree};
use crate::decode::uniqueness::UniqueById;
use crate::surface::{PositionalRuledArcZFrame, PositionalRuledArcZRail, PositionalRuledRail};

const EPS_CHART: f64 = 1.0e-9;

/// One edge of a ruled face, oriented from the edge's start vertex to its end.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct RuledBoundary {
    /// The edge's curve. Its parameter runs from the start vertex to the end vertex.
    pub(super) geometry: CurveGeometry,
    pub(super) range: [f64; 2],
    /// Start and end of the edge in the chart of the neutral surface.
    pub(super) path: [[f64; 2]; 2],
    pub(super) offset: usize,
}

impl RuledBoundary {
    /// Whether `other` is a circle on the same locus as this boundary's circle.
    pub(super) fn is_on_circle(&self, other: &CurveGeometry) -> bool {
        let (
            CurveGeometry::Solved(SolvedCurveGeometry::Circle(stated)),
            CurveGeometry::Solved(SolvedCurveGeometry::Circle(other)),
        ) = (&self.geometry, other)
        else {
            return false;
        };
        let radius = stated.radius().get();
        model_points_agree(stated.center(), other.center())
            && (radius - other.radius().get()).abs() <= EPS_CHART * radius.max(1.0)
            && stated
                .frame()
                .axis()
                .as_raw()
                .cross(*other.frame().axis().as_raw())
                .norm()
                <= EPS_CHART
    }
}

/// The boundary of each ruled face whose stored chart path and solved vertices
/// agree, by curve and face.
pub(super) fn collect(
    scan: &ContainerScan,
    edge_vertices: &BTreeMap<u32, [u32; 2]>,
    solved_vertices: &BTreeMap<u32, [f64; 3]>,
) -> BTreeMap<(u32, u32), RuledBoundary> {
    let records = UniqueById::new(&scan.surfaces.parameters, |record| record.surface_id);
    let mut boundaries = BTreeMap::<(u32, u32), Option<RuledBoundary>>::new();
    let mut retain = |curve: u32, face: u32, path: &[[f64; 2]], offset: usize| {
        if scan.surfaces.withholds_curve_charts(curve) {
            return;
        }
        let Some(frame) = records
            .get(face)
            .and_then(crate::surface::SurfaceParameterRecord::ruled_arc_z_frame)
        else {
            return;
        };
        let vertices = edge_vertices.get(&curve).and_then(|[start, end]| {
            Some([*solved_vertices.get(start)?, *solved_vertices.get(end)?])
        });
        let found = vertices.and_then(|vertices| boundary(&frame, path, vertices, offset));
        state(&mut boundaries, (curve, face), found);
    };
    for pcurve in &scan.curves.pcurves {
        for (face, path) in pcurve
            .faces
            .into_iter()
            .zip([pcurve.face_0_endpoints, pcurve.face_1_endpoints])
        {
            if let Some(face) = face {
                retain(pcurve.curve_id, face.get(), &path, pcurve.offset);
            }
        }
    }
    for pcurve in &scan.curves.bound_prototype_pcurves {
        for (face, path) in pcurve
            .faces
            .into_iter()
            .zip([pcurve.face_0_endpoints, pcurve.face_1_endpoints])
        {
            if let Some(face) = face {
                retain(pcurve.curve_id, face.get(), &path, pcurve.offset);
            }
        }
    }
    for pcurve in &scan.curves.two_chart_pcurves {
        let [first, second] = pcurve.faces;
        let mut paths = [Vec::new(), Vec::new()];
        for [first, second] in &pcurve.samples {
            paths[0].push(*first);
            paths[1].push(*second);
        }
        let [first_path, second_path] = paths;
        retain(pcurve.curve_id, first, &first_path, pcurve.offset);
        retain(pcurve.curve_id, second, &second_path, pcurve.offset);
    }
    boundaries
        .into_iter()
        .filter_map(|(key, boundary)| Some((key, boundary?)))
        .collect()
}

/// Record what one stored path states for one use of a curve.
///
/// A row without an `fc` prefix can be read both as a positional endpoint pair
/// and as two samples, so one use can be stated twice. It keeps its boundary
/// only while every path states the same edge.
fn state(
    boundaries: &mut BTreeMap<(u32, u32), Option<RuledBoundary>>,
    key: (u32, u32),
    found: Option<RuledBoundary>,
) {
    boundaries
        .entry(key)
        .and_modify(|previous| {
            let agrees = previous
                .as_ref()
                .zip(found.as_ref())
                .is_some_and(|(first, next)| {
                    first.geometry == next.geometry
                        && first.range == next.range
                        && first.path == next.path
                });
            if !agrees {
                *previous = None;
            }
        })
        .or_insert(found);
}

fn boundary(
    frame: &PositionalRuledArcZFrame,
    path: &[[f64; 2]],
    vertices: [[f64; 3]; 2],
    offset: usize,
) -> Option<RuledBoundary> {
    let range = frame.parameter_range()?;
    let [Some(first), Some(last)] = [path.first(), path.last()].map(|end| {
        let [u, v] = *end?;
        Some([chart_coordinate(u)?, chart_coordinate(v)?])
    }) else {
        return None;
    };
    let [start_vertex, end_vertex] = vertices.map(finite_model_point);
    let (start_vertex, end_vertex) = (start_vertex?, end_vertex?);
    let first_point = finite_model_point(chart_point(frame, range, first))?;
    let last_point = finite_model_point(chart_point(frame, range, last))?;
    let forward =
        model_points_agree(first_point, start_vertex) && model_points_agree(last_point, end_vertex);
    let backward =
        model_points_agree(first_point, end_vertex) && model_points_agree(last_point, start_vertex);
    let [start, end] = match (forward, backward) {
        (true, false) => [first, last],
        (false, true) => [last, first],
        _ => return None,
    };
    let constant = |axis: usize| {
        path.iter()
            .all(|uv| (uv[axis] - start[axis]).abs() <= EPS_CHART)
    };
    let (geometry, curve_range) = if constant(0) {
        straight(vertices)?
    } else if constant(1) {
        let rail = if start[1].abs() <= EPS_CHART {
            &frame.first
        } else if (start[1] - 1.0).abs() <= EPS_CHART {
            &frame.second
        } else {
            return None;
        };
        match rail {
            PositionalRuledRail::Line(_) => straight(vertices)?,
            PositionalRuledRail::ArcZ(arc) => {
                circular(arc, [angle(range, start[0]), angle(range, end[0])])?
            }
        }
    } else {
        return None;
    };
    Some(RuledBoundary {
        geometry,
        range: curve_range,
        path: [start, end].map(|[u, v]| [angle(range, u), v]),
        offset,
    })
}

/// A stored chart coordinate in `[0, 1]`, with a bound that rounding missed
/// restored.
fn chart_coordinate(value: f64) -> Option<f64> {
    if value.abs() <= EPS_CHART {
        Some(0.0)
    } else if (value - 1.0).abs() <= EPS_CHART {
        Some(1.0)
    } else {
        (0.0..=1.0).contains(&value).then_some(value)
    }
}

fn angle(range: [f64; 2], fraction: f64) -> f64 {
    range[0] + fraction * (range[1] - range[0])
}

fn chart_point(frame: &PositionalRuledArcZFrame, range: [f64; 2], uv: [f64; 2]) -> [f64; 3] {
    let rail_point = |rail: &PositionalRuledRail| match rail {
        PositionalRuledRail::Line(line) => {
            let (start, end) = (line.start.get(), line.end.get());
            [
                start.x + uv[0] * (end.x - start.x),
                start.y + uv[0] * (end.y - start.y),
                start.z + uv[0] * (end.z - start.z),
            ]
        }
        PositionalRuledRail::ArcZ(arc) => {
            let center = arc.center.get();
            let radial = radial_direction(arc, angle(range, uv[0]));
            let radius = arc.radius.get();
            [
                center.x + radius * radial.x,
                center.y + radius * radial.y,
                center.z + radius * radial.z,
            ]
        }
    };
    let (first, second) = (rail_point(&frame.first), rail_point(&frame.second));
    std::array::from_fn(|index| first[index] + uv[1] * (second[index] - first[index]))
}

fn radial_direction(arc: &PositionalRuledArcZRail, angle: f64) -> Vector3 {
    let reference = *arc.ref_direction.as_raw();
    let transverse = arc.axis.as_raw().cross(reference);
    reference.scale(angle.cos()) + transverse.scale(angle.sin())
}

fn straight(vertices: [[f64; 3]; 2]) -> Option<(CurveGeometry, [f64; 2])> {
    let [start, end] = vertices.map(Vector3::from);
    let (direction, length) = UnitVector3::normalized_with_length(end - start)?;
    let line = LineCurve::try_new(Point3::from(vertices[0]), *direction.as_raw()).ok()?;
    Some((
        CurveGeometry::Solved(SolvedCurveGeometry::Line(line)),
        [0.0, length.get()],
    ))
}

fn circular(arc: &PositionalRuledArcZRail, angles: [f64; 2]) -> Option<(CurveGeometry, [f64; 2])> {
    let [start, end] = angles;
    let axis = if end > start {
        arc.axis
    } else {
        arc.axis.reversed()
    };
    let (reference, _) = UnitVector3::normalized_with_length(radial_direction(arc, start))?;
    let frame = OrthonormalFrame3::from_units(axis, reference)?;
    Some((
        CurveGeometry::Solved(SolvedCurveGeometry::Circle(CircleCurve::new(
            arc.center, frame, arc.radius,
        ))),
        [0.0, (end - start).abs()],
    ))
}

#[cfg(test)]
mod tests;
