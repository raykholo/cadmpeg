// SPDX-License-Identifier: Apache-2.0
//! A region pick that names one sketch curve which no stored file holds.
//!
//! The pick is read as the one present region that borders every other curve
//! it names, on the stated side of that curve.

use std::collections::BTreeSet;

use serde_json::Value;

use super::closing::undivided;
use super::construction::{self, Named, Net};
use super::{
    id, kind, operation, rows, sketch, text, topology, FaceRegion, Mapping, Recovery, SolvedSketch,
    BUDGET_LOSS, NO_SOURCE_CURVE,
};

/// The present region of a query with one absent curve. Every error leaves the pick refused.
pub(super) fn face(
    resolved: &Value,
    inputs: &topology::Inputs<'_>,
    sketches: &[SolvedSketch],
    recovery: &mut Recovery,
) -> Mapping<FaceRegion> {
    kind(resolved, "FACE", "IMPRINT")?;
    let native = operation(resolved, ".imprint")?;
    recovery.budget.work(sketches.len())?;
    let solved = sketch::find(sketches, &id("sketch", native)).ok_or(NO_SOURCE_CURVE)?;
    let [disambiguation] = rows(resolved, "disambiguationData")? else {
        return Err(NO_SOURCE_CURVE.into());
    };
    if text(disambiguation, "disambiguationType")? != "TOPOLOGY" {
        return Err(NO_SOURCE_CURVE.into());
    }
    let mut named = Vec::new();
    let mut absent = 0_usize;
    for stored in rows(disambiguation, "entities")? {
        let (side, source) = construction::boundary(stored, native)?;
        let curve = id("entity", &format!("{native}/{source}"));
        recovery.budget.work(solved.all_entities().count())?;
        let Some(entity) = solved.entity(&curve) else {
            if inputs.sketch_entity(native, source).is_ok()
                || inputs.reports_sketch_entity(native, source)?
            {
                return Err(NO_SOURCE_CURVE.into());
            }
            absent = absent.checked_add(1).ok_or(BUDGET_LOSS)?;
            continue;
        };
        if entity.construction {
            return Err(NO_SOURCE_CURVE.into());
        }
        let clockwise = entity.side_clockwise()?;
        named.push(Named {
            source: source.to_owned(),
            curve: entity.id.clone(),
            left: (side == 1) != clockwise,
        });
    }
    if absent != 1 || named.is_empty() {
        return Err(NO_SOURCE_CURVE.into());
    }
    let net = Net::new(solved, &[], recovery)?;
    let candidates = construction::bordering_all(&net, &named, recovery)?;
    let [face] = candidates.as_slice() else {
        return Err(NO_SOURCE_CURVE.into());
    };
    net.require_clear_ends(recovery)?;
    undivided(
        solved,
        net.face_area(*face)?,
        |faced, recovery| construction::bordering_all(faced, &named, recovery),
        recovery,
    )?;
    let region = net.region(*face, recovery)?;
    // The absent curve is one boundary, so at most one curve of the region has no name.
    let unnamed: BTreeSet<_> = region
        .outer
        .iter()
        .chain(region.holes.iter().flatten())
        .map(|usage| &usage.entity)
        .filter(|entity| !named.iter().any(|known| known.curve == **entity))
        .collect();
    if unnamed.len() > 1 {
        return Err(NO_SOURCE_CURVE.into());
    }
    Ok(FaceRegion {
        sketch: solved.id.clone(),
        region,
        crossing_order_assumed: false,
        arc_sense: super::ArcSense::Stated,
        boundary_inferred: false,
        arrangement_assumed: false,
    })
}
