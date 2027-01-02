// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::design::regions::chains::{chains, path, Chain};
use cadmpeg_ir::math::point_grid::PointGrid;
use cadmpeg_ir::math::Point2;
use serde_json::Value;
use std::collections::BTreeSet;

use super::intersection::coordinate_roundoff;
use super::refusal::{Cause, Reading, Refusal};
use super::selection::{Entities, Profile};
use super::sketch::{self, SolvedEntity, SolvedSketch};
use super::{features, rows, text, topology, Mapping};

const PATH_CONNECTION_TOLERANCE_MM: f64 = 1e-6;
const PATH_CONNECTION_WORK_LIMIT: usize = 1_000_000;

pub(super) fn strip_path_operation_suffix(id: &str) -> Option<&str> {
    [".wireOp", ".opHelix"]
        .iter()
        .find_map(|suffix| id.strip_suffix(suffix))
}

pub(super) fn validate_record(feature: &Value) -> Reading<()> {
    read_record(feature).map_err(|refusal| Refusal::new(Cause::Parameters, refusal))
}

fn read_record(feature: &Value) -> Reading<()> {
    let mut seen = BTreeSet::new();
    for row in rows(feature, "parameters")? {
        let key = text(row, "parameterId")?;
        if !seen.insert(key) {
            return Err(format!("parameter {key} repeats").into());
        }
        match key {
            "bodyType"
            | "operationType"
            | "surfaceOperationType"
            | "profileControl"
            | "twistType" => {
                text(row, "value")?;
            }
            "profiles"
            | "surfaceProfiles"
            | "wallShape"
            | "path"
            | "lockFaces"
            | "lockDirectionQuery"
            | "booleanScope"
            | "booleanSurfaceScope" => {
                for query in rows(row, "queries")? {
                    if !query.is_object() {
                        return Err(format!("parameter {key} has a malformed query").into());
                    }
                    if query.get("queryString").is_some() {
                        let source = text(query, "queryString")?;
                        if source.contains("qCompressed(") {
                            super::query::resolved_leaves(query)?;
                        }
                    }
                    if let Some(ids) = query.get("deterministicIds") {
                        if !ids
                            .as_array()
                            .is_some_and(|ids| ids.iter().all(Value::is_string))
                        {
                            return Err(
                                format!("parameter {key} has malformed deterministic ids").into()
                            );
                        }
                    }
                }
            }
            "midplane"
            | "flipWall"
            | "pathOppositeDirection"
            | "extendToFullPath"
            | "hasTwist"
            | "ccw"
            | "keepProfileOrientation"
            | "hasScale"
            | "trimEnds"
            | "defaultScope"
            | "defaultSurfaceScope" => {
                features::required_boolean(feature, key)?;
            }
            _ => {}
        }
    }
    features::parameter(feature, "bodyType")?;
    features::parameter(feature, "operationType")?;
    features::parameter(feature, "profiles")?;
    features::parameter(feature, "path")?;
    Ok(())
}

/// The profile and the path in the order it runs, and whether the path curves
/// state that direction.
pub(super) fn operands(
    feature: &Value,
    profile_key: &str,
    inputs: &topology::Inputs<'_>,
) -> Reading<(Profile, Entities, bool)> {
    let profile = features::profile(feature, profile_key, inputs)?;
    let sketches = inputs.sketches.borrow();
    let selected = features::sketch_path_entities(features::queries(feature, "path")?, &sketches)?;
    let (entities, directed) = order_path(&selected.entities, &sketches)?;
    let path = Entities {
        entities,
        sketch: selected.sketch,
    };
    Ok((profile, path, directed))
}

fn endpoints(entity: &SolvedEntity) -> Mapping<[Point2; 2]> {
    if entity.construction {
        return Err("the sweep path contains a construction curve".into());
    }
    span_ends(entity)
}

fn span_ends(entity: &SolvedEntity) -> Mapping<[Point2; 2]> {
    entity
        .geometry
        .ends()?
        .ok_or_else(|| "the path curve needs resolved endpoints".into())
}

/// The reason for a path that parts or branches.
const NOT_ONE_CHAIN: &str = "the path curves do not form one open or closed chain";

/// The order of the curves of a pattern path, which can be construction curves.
pub(super) fn pattern_path(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
) -> Reading<Vec<SketchEntityId>> {
    if entities.len() == 1 {
        return Ok(entities.to_vec());
    }
    let order = chain_order(&curve_ends(entities, sketches, span_ends)?)?.ok_or(NOT_ONE_CHAIN)?;
    Ok(in_order(entities, order))
}

/// The curves of a sweep path in its direction, and whether they state it.
fn order_path(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
) -> Reading<(Vec<SketchEntityId>, bool)> {
    let joints = joints(&curve_ends(entities, sketches, endpoints)?)?;
    let path = path(&joints, |curve| curve).ok_or(NOT_ONE_CHAIN)?;
    let order = path.links.iter().map(|link| link.curve);
    Ok((in_order(entities, order), path.stated()))
}

/// The selection `picked` as curves. A query for every solid curve of a sketch states no order;
/// its curves run along their one open chain.
pub(super) fn solid_curves(
    picked: Profile,
    queries: &[Value],
    sketches: &[SolvedSketch],
) -> Reading<Profile> {
    let Profile::Sketch(sketch) = &picked else {
        return Ok(picked);
    };
    let solid = |query: &Value| {
        query.get("btType").and_then(Value::as_str) == Some("BTMIndividualCreatedByQuery-137")
            && query.get("filterConstruction").and_then(Value::as_bool) == Some(true)
    };
    if !queries.iter().all(solid) {
        return Ok(picked);
    }
    let solved = sketch::find(sketches, sketch.as_str()).ok_or("the path sketch is missing")?;
    let entities: Vec<_> = solved
        .entities
        .iter()
        .filter(|entity| !entity.construction && entity.geometry.kind() != "point")
        .map(|entity| entity.id.clone())
        .collect();
    let joints = joints(&curve_ends(&entities, sketches, endpoints)?)?;
    let path = path(&joints, |curve| curve)
        .filter(|path| !path.closed)
        .ok_or("the curves of the sketch do not form one open chain")?;
    Ok(Profile::Entities(Entities {
        sketch: sketch.clone(),
        entities: in_order(&entities, path.links.iter().map(|link| link.curve)),
    }))
}

fn in_order(
    entities: &[SketchEntityId],
    order: impl IntoIterator<Item = usize>,
) -> Vec<SketchEntityId> {
    order.into_iter().map(|at| entities[at].clone()).collect()
}

fn curve_ends(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
    ends_of: fn(&SolvedEntity) -> Mapping<[Point2; 2]>,
) -> Reading<Vec<[[f64; 3]; 2]>> {
    check_work(entities.len())?;
    Ok(entities
        .iter()
        .map(|id| {
            let entity =
                sketch::find_entity(sketches, id.as_str()).ok_or("the path curve is missing")?;
            let owner = sketches
                .iter()
                .find(|sketch| sketch.entity(id.as_str()).is_some())
                .ok_or("the path sketch is missing")?;
            Ok(ends_of(entity)?.map(|end| owner.frame.at(end)))
        })
        .collect::<Mapping<Vec<_>>>()?)
}

fn check_work(spans: usize) -> Reading<()> {
    if spans
        .checked_mul(spans)
        .is_none_or(|n| n > PATH_CONNECTION_WORK_LIMIT)
    {
        return Err(Refusal::new(
            Cause::PathBudget,
            "the path connectivity work budget is exhausted",
        ));
    }
    Ok(())
}

/// The joint at each end of the spans with the end points `ends`.
fn joints(ends: &[[[f64; 3]; 2]]) -> Reading<Vec<[usize; 2]>> {
    check_work(ends.len())?;
    let tolerance = PATH_CONNECTION_TOLERANCE_MM.max(coordinate_roundoff(
        ends.iter().flatten().flatten().copied(),
    ));
    let mut joints = PointGrid::<[f64; 3], 3>::new(tolerance);
    Ok(ends
        .iter()
        .map(|pair| pair.map(|point| joints.weld(point)))
        .collect())
}

/// The order of the spans with the end points `ends` along one open or closed
/// chain, from the free end of the earliest span that has one. `None` where
/// the spans are not one chain.
pub(super) fn chain_order(ends: &[[[f64; 3]; 2]]) -> Reading<Option<Vec<usize>>> {
    Ok(match chains(&joints(ends)?).as_slice() {
        [Chain::Open(links) | Chain::Closed(links)] => {
            Some(links.iter().map(|link| link.curve).collect())
        }
        _ => None,
    })
}

#[cfg(test)]
mod tests;
