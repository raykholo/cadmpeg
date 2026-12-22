// SPDX-License-Identifier: Apache-2.0
//! Restate a straight pcurve over tolerant coedge intervals that leave its knot
//! span.
//!
//! A one-span, non-rational, non-periodic pcurve of degree 1 is a line: its two
//! poles give its point at every parameter. The pass runs on the emitted graph,
//! where the face surface and the edge vertices of each use are at hand. One
//! pcurve record can serve several coedges, so the pass decides every use before
//! it changes a carrier, and the carrier then spans all of them.

use std::collections::BTreeMap;

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::eval::decode::{pcurve_uv, surface_point};
use cadmpeg_ir::eval::EvaluationFailure;
use cadmpeg_ir::geometry::legacy_cache::FitTolerance;
use cadmpeg_ir::geometry::pcurve::{PcurveGeometry, PcurveNurbs};
use cadmpeg_ir::geometry::procedural_curves::DirectedParameterRange;
use cadmpeg_ir::ids::CoedgeId;
use cadmpeg_ir::math::{Point2, Point3};
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::topology::Sense;
use cadmpeg_ir::units::{binding_allowance, COINCIDENCE_TOLERANCE};

use super::{AsmBrep, FastMap};

/// Round-off by which an interval may pass a knot and still lie in the span.
const EPS_KNOT_SPAN: f64 = 1.0e-9;

/// Restate the line pcurves of the tolerant coedges in `stated`. Each entry
/// holds a coedge and the interval its record states, in coedge order.
///
/// A use changes only when its stated interval, negated under a reversed
/// wrapper, leaves the knot span, the line at that interval meets the edge
/// vertices through the face surface, and the interval the use already holds
/// does not.
pub(super) fn restate_line_pcurves(
    ctx: &DecodeContext<'_>,
    out: &mut AsmBrep,
    stated: &[(CoedgeId, [f64; 2])],
) -> Result<(), CodecError> {
    if stated.is_empty() {
        return Ok(());
    }
    let mut accepted = BTreeMap::new();
    let mut spans: BTreeMap<usize, [f64; 2]> = BTreeMap::new();
    {
        let coedges: FastMap<&str, usize> = out
            .coedges
            .iter()
            .enumerate()
            .map(|(index, coedge)| (coedge.id.as_str(), index))
            .collect();
        let pcurves: FastMap<&str, usize> = out
            .pcurves
            .iter()
            .enumerate()
            .map(|(index, pcurve)| (pcurve.id.as_str(), index))
            .collect();
        let loops: FastMap<&str, _> = out.loops.iter().map(|lp| (lp.id.as_str(), lp)).collect();
        let faces: FastMap<&str, _> = out.faces.iter().map(|f| (f.id.as_str(), f)).collect();
        let surfaces: FastMap<&str, _> = out.surfaces.iter().map(|s| (s.id.as_str(), s)).collect();
        let edges: FastMap<&str, _> = out.edges.iter().map(|e| (e.id.as_str(), e)).collect();
        let vertices: FastMap<&str, _> = out.vertices.iter().map(|v| (v.id.as_str(), v)).collect();
        let points: FastMap<&str, _> = out.points.iter().map(|p| (p.id.as_str(), p)).collect();

        for (id, interval) in stated {
            let Some(&coedge_index) = coedges.get(id.as_str()) else {
                continue;
            };
            let coedge = &out.coedges[coedge_index];
            let [use_] = coedge.pcurves.as_slice() else {
                continue;
            };
            let Some(&pcurve_index) = pcurves.get(use_.pcurve.as_str()) else {
                continue;
            };
            let pcurve = &out.pcurves[pcurve_index];
            let Some(held) = use_.parameter_range.map(DirectedParameterRange::endpoints) else {
                continue;
            };
            let PcurveGeometry::Nurbs { nurbs } = &pcurve.geometry else {
                continue;
            };
            let (Some(line), Some(reversed)) = (Line::of(nurbs), pcurve.wrapper_reversed()) else {
                continue;
            };
            let sign = if reversed { -1.0 } else { 1.0 };
            let [first, last] = interval.map(|value| sign * value);
            if first == last || (line.holds(first) && line.holds(last)) {
                continue;
            }
            let Some(face) = loops
                .get(coedge.owner_loop.as_str())
                .and_then(|lp| faces.get(lp.face.as_str()))
            else {
                continue;
            };
            let Some(surface) = surfaces
                .get(face.surface.as_str())
                .filter(|surface| surface.geometry.procedural_construction().is_none())
            else {
                continue;
            };
            let Some(edge) = edges.get(coedge.edge.as_str()) else {
                continue;
            };
            let Some(ends) = &edge.ends else {
                continue;
            };
            let (Some(start), Some(end)) = (
                vertices.get(ends.start.as_str()),
                vertices.get(ends.end.as_str()),
            ) else {
                continue;
            };
            let (Some(start_point), Some(end_point)) = (
                points.get(start.point.as_str()),
                points.get(end.point.as_str()),
            ) else {
                continue;
            };
            let Some(linear) = PositiveLength::new(COINCIDENCE_TOLERANCE) else {
                continue;
            };
            let allowance = binding_allowance(
                linear,
                &[
                    edge.tolerance.map(PositiveLength::get),
                    start.tolerance.map(PositiveLength::get),
                    end.tolerance.map(PositiveLength::get),
                    face.tolerance.map(PositiveLength::get),
                    pcurve.fit_tolerance().map(FitTolerance::get),
                ],
            );
            let start = start_point.position().get();
            let end = end_point.position().get();
            let image = |parameter: f64| -> Result<Option<Point3>, CodecError> {
                let uv = match pcurve_uv(ctx, &pcurve.geometry, parameter) {
                    Ok(uv) => uv.get(),
                    Err(EvaluationFailure::ResourceLimit(limit)) => {
                        return Err(CodecError::ResourceLimit(limit))
                    }
                    Err(_) => return Ok(None),
                };
                match surface_point(ctx, &surface.geometry, uv.u, uv.v) {
                    Ok(point) => Ok(Some(point.get())),
                    Err(EvaluationFailure::ResourceLimit(limit)) => {
                        Err(CodecError::ResourceLimit(limit))
                    }
                    Err(_) => Ok(None),
                }
            };
            let meets =
                |image: Point3, vertex: Point3| Point3::distance(image, vertex) <= allowance;
            // Whether the images at `range` meet the vertices in edge order,
            // and in the opposite order.
            let orders = |range: [f64; 2]| -> Result<(bool, bool), CodecError> {
                let (Some(a), Some(b)) = (image(range[0])?, image(range[1])?) else {
                    return Ok((false, false));
                };
                Ok((
                    meets(a, start) && meets(b, end),
                    meets(a, end) && meets(b, start),
                ))
            };
            if orders(held)? != (false, false) {
                continue;
            }
            // The stated values, ordered by the vertex each one reaches. A
            // closed edge reaches both orders; the coedge sense then decides.
            let range = match orders([first, last])? {
                (true, true) if coedge.sense == Sense::Reversed => [last, first],
                (true, _) => [first, last],
                (false, true) => [last, first],
                (false, false) => continue,
            };
            accepted.insert(coedge_index, range);
            let span = spans.entry(pcurve_index).or_insert([line.first, line.last]);
            *span = [
                span[0].min(range[0]).min(range[1]),
                span[1].max(range[0]).max(range[1]),
            ];
        }
    }
    for (coedge, range) in accepted {
        let range = DirectedParameterRange::new(range).map_err(CodecError::malformed)?;
        if let Some(use_) = out.coedges[coedge].pcurves.first_mut() {
            use_.parameter_range = Some(range);
        }
    }
    for (pcurve, [low, high]) in spans {
        let PcurveGeometry::Nurbs { nurbs } = &mut out.pcurves[pcurve].geometry else {
            continue;
        };
        let Some(line) = Line::of(nurbs) else {
            continue;
        };
        *nurbs = PcurveNurbs::from_lanes(
            1,
            vec![low, low, high, high],
            vec![line.at(low), line.at(high)],
            None,
            false,
        )
        .map_err(CodecError::malformed)?;
    }
    Ok(())
}

/// The two knots and poles of a straight pcurve.
struct Line {
    first: f64,
    last: f64,
    start: Point2,
    end: Point2,
}

impl Line {
    fn of(nurbs: &PcurveNurbs) -> Option<Self> {
        if nurbs.degree() != 1 || nurbs.weights().is_some() || nurbs.periodic() {
            return None;
        }
        let [start, end] = <[_; 2]>::try_from(nurbs.control_points()).ok()?;
        let first = *nurbs.knots().get(1)?;
        let last = *nurbs.knots().get(2)?;
        (first < last).then_some(Self {
            first,
            last,
            start: start.get(),
            end: end.get(),
        })
    }

    fn holds(&self, parameter: f64) -> bool {
        cadmpeg_ir::math::parameter_in_domain(parameter, [self.first, self.last], EPS_KNOT_SPAN)
    }

    fn at(&self, parameter: f64) -> Point2 {
        let fraction = (parameter - self.first) / (self.last - self.first);
        Point2::new(
            self.start.u + fraction * (self.end.u - self.start.u),
            self.start.v + fraction * (self.end.v - self.start.v),
        )
    }
}

#[cfg(test)]
mod tests;
