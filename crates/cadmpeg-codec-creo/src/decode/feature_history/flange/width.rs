// SPDX-License-Identifier: Apache-2.0
//! The part of its attached edge that a flange wall spans.

use std::collections::BTreeSet;

use super::body::{parallel, perpendicular, CoaxialCylinders, FlangeBody};
use crate::container::ContainerScan;
use crate::decode::analytic::equations::PlaneEquation;
use crate::decode::feature_history::wall::states_flat_wall;
use crate::decode::operation::FlangeSpan;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::sweep::planes::feature_plane_equations;
use crate::vecmath::{dot, scale, sub};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::NonNegativeLength;
use cadmpeg_ir::units::UnitVector3;

/// Magnitude below which a component of a unit direction is zero.
const EPS_COMPONENT: f64 = 1.0e-9;

/// The span of the one wall of the flange on the edge of the one flat wall
/// that its bend is tangent to.
///
/// The planes normal to the bend axis give two ends of the edge and two ends
/// of the wall. Each set-back between them must be a stored length of the
/// flange. Another bend, another station, an unread face, or a set-back that
/// no stored length or two stored lengths fit states no span.
pub(super) fn width(
    scan: &ContainerScan,
    ir: &CadIr,
    carriers: &SourceUnitCarriers,
    body: &FlangeBody,
) -> Option<FlangeSpan> {
    let [bend] = body.cylinders.as_slice() else {
        return None;
    };
    let &[inner, outer] = bend.radii.as_slice() else {
        return None;
    };
    let axis = ascending(bend.axis)?;
    let walls = scan
        .features
        .rows
        .iter()
        .map(|row| row.feature_id)
        .filter(|&feature_id| states_flat_wall(scan, feature_id))
        .collect::<BTreeSet<_>>();
    let mut attached = None;
    for wall in walls {
        let planes = feature_plane_equations(scan, ir, carriers, wall)?;
        if is_tangent(body, &planes, bend, inner, outer) && attached.replace(planes).is_some() {
            return None;
        }
    }
    let edge = body.stations(&attached?, bend.point, axis);
    let wall = body.stations(&body.planes, bend.point, axis);
    let (&[edge_start, edge_end], &[wall_start, wall_end]) = (edge.as_slice(), wall.as_slice())
    else {
        return None;
    };
    let gaps = [wall_start - edge_start, edge_end - wall_end];
    if gaps.iter().all(|&gap| body.same(gap, 0.0)) {
        return Some(FlangeSpan::Full);
    }
    let elements = if body.same(gaps[0], gaps[1]) { 2 } else { 1 };
    let setback = |gap: f64| {
        if body.same(gap, 0.0) {
            return Some(NonNegativeLength::ZERO);
        }
        body.stored(gap, elements).map(NonNegativeLength::from)
    };
    let [first, second] = gaps.map(setback);
    Some(FlangeSpan::Setbacks {
        first: first?,
        second: second?,
        direction: UnitVector3::normalized(Vector3::from(axis))?,
    })
}

/// The axis with its first component that is not zero made positive.
fn ascending(axis: [f64; 3]) -> Option<[f64; 3]> {
    let leading = axis
        .into_iter()
        .find(|component| component.abs() > EPS_COMPONENT)?;
    Some(scale(axis, leading.signum()))
}

/// Whether two faces of a flat wall continue into the bend: they are parallel
/// to its axis, on one side of it, one an inner and one an outer radius away.
fn is_tangent(
    body: &FlangeBody,
    planes: &[PlaneEquation],
    bend: &CoaxialCylinders,
    inner: f64,
    outer: f64,
) -> bool {
    planes
        .iter()
        .filter(|plane| perpendicular(plane.normal, bend.axis))
        .any(|face| {
            let station = |plane: &PlaneEquation| dot(sub(plane.origin, bend.point), face.normal);
            let near = station(face);
            body.same(near.abs(), inner)
                && planes.iter().any(|plane| {
                    parallel(plane.normal, face.normal)
                        && body.same(station(plane), outer.copysign(near))
                })
        })
}
