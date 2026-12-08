// SPDX-License-Identifier: Apache-2.0
//! Ordered polygon boundary and stored control.

use super::{
    read, PmDcReference, PmDcSketchConstraint, PmDcSketchConstraintKind, PmDcSketchEntity,
    PmDcSketchEntityKind,
};
use cadmpeg_ir::design::ids::{ParameterId, SketchConstraintId};
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::units::Quantity;
use std::collections::BTreeMap;
use std::collections::{HashMap, HashSet};

pub(super) fn project(
    polygon: &PmDcSketchEntity,
    constraints: &[PmDcSketchConstraint],
    entities: &HashMap<(&str, u32), &read::ReadEntity>,
    reads: &[read::ReadEntity],
    kinds: &BTreeMap<ParameterId, Quantity>,
) -> Option<read::ReadConstraint> {
    let PmDcSketchEntityKind::Polygon { reference, value } = polygon.kind else {
        return None;
    };
    let token = polygon.identity.segment_token.as_str();
    let resolve = |reference: PmDcReference| {
        entities
            .get(&(token, reference.index().checked_sub(1)?))
            .copied()
    };
    let center = resolve(reference)?;
    if !matches!(center.curve.planar, Some(PlanarCurve::Point(_))) {
        return None;
    }
    let index = polygon.identity.record_ordinal.checked_add(1)?;
    let mut next = BTreeMap::new();
    for constraint in constraints {
        if constraint.identity.segment_token != polygon.identity.segment_token {
            continue;
        }
        let PmDcSketchConstraintKind::PolygonRelation {
            first,
            second,
            reference: origin,
            polygon: owners,
            ..
        } = constraint.kind
        else {
            continue;
        };
        if origin != reference || owners.iter().any(|owner| owner.index() != index) {
            continue;
        }
        let (a, b) = (resolve(first)?, resolve(second)?);
        if matches!(a.curve.planar, Some(PlanarCurve::Line { .. }))
            && matches!(b.curve.planar, Some(PlanarCurve::Line { .. }))
            && next.insert(first.index(), second.index()).is_some()
        {
            return None;
        }
    }
    if next.len() < 3 {
        return None;
    }
    let start = *next.keys().next()?;
    let mut current = start;
    let mut ordered = Vec::new();
    let mut seen = HashSet::new();
    loop {
        if !seen.insert(current) {
            return None;
        }
        let edge = resolve(PmDcReference::from_packed(current))?;
        if edge.sketch != center.sketch {
            return None;
        }
        ordered.push(edge);
        current = *next.get(&current)?;
        if current == start {
            break;
        }
    }
    if ordered.len() != next.len() {
        return None;
    }
    for (a, b) in ordered.iter().zip(ordered.iter().cycle().skip(1)) {
        if a.curve.ends?.get(1) != b.curve.ends?.first() {
            return None;
        }
    }
    let mut members = vec![center.id.clone()];
    members.extend(ordered.iter().map(|edge| edge.id.clone()));
    let pending = read::PendingConstraint {
        decision: read::RelationDecision::Native {
            native_kind: cadmpeg_core::nonblank_literal!("polygon"),
            native_state: None,
            native_flags: None,
            entities: members,
            parameter: None,
            operands: Vec::new(),
        },
        orientation: None,
        id: SketchConstraintId::mint(format!(
            "inventor:design:polygon#{}-{}",
            token, polygon.identity.record_ordinal
        ))
        .ok()?,
        sketch: center.sketch.clone(),
        native_ref: polygon.id(),
    };
    let mut result = read::design_constraint(&pending, reads, kinds);
    result.design.native_options.insert(
        cadmpeg_ir::codec_name!("inventor:polygon.control"),
        cadmpeg_ir::design::options::NativeOption::Integer(
            cadmpeg_ir::design::dimension::Dimension::Literal(i64::from(value)),
        ),
    );
    Some(result)
}
