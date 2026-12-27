// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::design::regions::chains::{chains, Chain};
use cadmpeg_ir::math::point_grid::PointGrid;
use serde_json::Value;
use std::collections::BTreeSet;

use super::operation::Operation;
use super::refusal::{Cause, Control, Reading, Refusal};
use super::selection::{Entities, Profile};
use super::sketch::{self, SolvedEntity, SolvedSketch};
use super::{features, rows, text, topology, Mapping};

const PARAMETER_IDS: &[&str] = &[
    "bodyType",
    "operationType",
    "surfaceOperationType",
    "profiles",
    "surfaceProfiles",
    "wallShape",
    "midplane",
    "thickness1",
    "flipWall",
    "thickness2",
    "thickness",
    "path",
    "pathOppositeDirection",
    "extendToFullPath",
    "profileControl",
    "keepProfileOrientation",
    "asVersion",
    "lockFaces",
    "lockDirectionQuery",
    "hasTwist",
    "twistType",
    "turns",
    "angle",
    "pitch",
    "ccw",
    "hasScale",
    "scaleFactor",
    "trimEnds",
    "defaultScope",
    "booleanScope",
    "defaultSurfaceScope",
    "booleanSurfaceScope",
];
const PATH_CONNECTION_ROUNDOFF_FACTOR: f64 = 64.0;
const PATH_CONNECTION_WORK_LIMIT: usize = 1_000_000;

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

pub(super) fn map(feature: &Value, inputs: &topology::Inputs<'_>) -> Reading<Operation> {
    for row in rows(feature, "parameters")? {
        let key = text(row, "parameterId")?;
        if !PARAMETER_IDS.contains(&key) {
            return Err(format!("sweep parameter {key} is not supported yet").into());
        }
        if key == "profileControl" && text(row, "value")? != "NONE" {
            return Err(Refusal::control(
                Control::SweepProfile,
                "this sweep profile control is not supported yet",
            ));
        }
        if matches!(key, "lockFaces" | "lockDirectionQuery") && !rows(row, "queries")?.is_empty() {
            return Err(format!("sweep {key} is not supported yet").into());
        }
    }
    if features::value(feature, "bodyType") != Some("SOLID") {
        return Err("this sweep body type is not supported yet".into());
    }
    if !matches!(
        features::value(feature, "operationType"),
        Some("NEW" | "ADD")
    ) {
        return Err(Refusal::control(
            Control::SweepBoolean,
            "this sweep Boolean operation is not supported yet",
        ));
    }
    for (key, cause) in [
        ("pathOppositeDirection", Cause::Other),
        ("extendToFullPath", Cause::Other),
        ("hasTwist", Cause::Other),
        ("hasScale", Cause::Control(Control::SweepScale)),
        (
            "keepProfileOrientation",
            Cause::Control(Control::SweepProfile),
        ),
        ("trimEnds", Cause::Other),
    ] {
        if features::enabled(feature, key)? {
            return Err(Refusal::new(
                cause,
                format!("sweep {key} is not supported yet"),
            ));
        }
    }
    if helix_path(feature)? {
        features::profile(feature, "profiles", inputs)
            .map_err(|refusal| Refusal::new(Cause::SweepOperands, refusal))?;
    } else {
        operands(feature, "profiles", inputs)?;
    }
    features::operation(feature)?;
    Ok(Operation::Sweep)
}

fn helix_path(feature: &Value) -> Reading<bool> {
    let mut named = false;
    for query in features::queries(feature, "path")? {
        for leaf in super::query::resolved_leaves(query)? {
            let helix = leaf
                .get("operationId")
                .and_then(Value::as_array)
                .is_some_and(|ids| {
                    ids.len() == 1 && ids[0].as_str().is_some_and(|id| id.ends_with(".opHelix"))
                });
            if !helix || leaf.get("entityType").and_then(Value::as_str) != Some("EDGE") {
                return Ok(false);
            }
            named = true;
        }
    }
    Ok(named)
}

pub(super) fn operands(
    feature: &Value,
    profile_key: &str,
    inputs: &topology::Inputs<'_>,
) -> Reading<(Profile, Entities)> {
    read_operands(feature, profile_key, inputs).map_err(|refusal| {
        if refusal.cause == Cause::PathBudget {
            refusal
        } else {
            Refusal::new(Cause::SweepOperands, refusal)
        }
    })
}

fn read_operands(
    feature: &Value,
    profile_key: &str,
    inputs: &topology::Inputs<'_>,
) -> Reading<(Profile, Entities)> {
    let profile = features::profile(feature, profile_key, inputs)?;
    let sketches = inputs.sketches.borrow();
    let selected = features::sketch_path_entities(features::queries(feature, "path")?, &sketches)?;
    let path = Entities {
        entities: order_path(&selected.entities, &sketches)?,
        sketch: selected.sketch,
    };
    Ok((profile, path))
}

fn endpoints(entity: &SolvedEntity) -> Mapping<[[f64; 2]; 2]> {
    if entity.construction {
        return Err("the sweep path contains a construction curve".into());
    }
    span_ends(entity)
}

fn span_ends(entity: &SolvedEntity) -> Mapping<[[f64; 2]; 2]> {
    entity
        .geometry
        .ends()?
        .map(|ends| ends.map(|end| [end.u, end.v]))
        .ok_or_else(|| "the path curve needs resolved endpoints".into())
}

/// The order of the curves of a pattern path, which can be construction curves.
pub(super) fn pattern_path(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
) -> Reading<Vec<SketchEntityId>> {
    if entities.len() == 1 {
        return Ok(entities.to_vec());
    }
    order_curves(entities, sketches, span_ends)
}

fn order_path(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
) -> Reading<Vec<SketchEntityId>> {
    order_curves(entities, sketches, endpoints)
}

fn order_curves(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
    ends_of: fn(&SolvedEntity) -> Mapping<[[f64; 2]; 2]>,
) -> Reading<Vec<SketchEntityId>> {
    if entities
        .len()
        .checked_mul(entities.len())
        .is_none_or(|n| n > PATH_CONNECTION_WORK_LIMIT)
    {
        return Err(Refusal::new(
            Cause::PathBudget,
            "the path connectivity work budget is exhausted",
        ));
    }
    let ends = entities
        .iter()
        .map(|id| {
            let entity =
                sketch::find_entity(sketches, id.as_str()).ok_or("the path curve is missing")?;
            let owner = sketches
                .iter()
                .find(|sketch| sketch.entity(id.as_str()).is_some())
                .ok_or("the path sketch is missing")?;
            ends_of(entity).map(|ends| {
                ends.map(|[u, v]| {
                    let frame = owner.frame;
                    let y = topology::cross(frame.normal, frame.u_axis);
                    std::array::from_fn::<_, 3, _>(|i| {
                        frame.origin[i] + u * frame.u_axis[i] + v * y[i]
                    })
                })
            })
        })
        .collect::<Mapping<Vec<_>>>()?;
    Ok(chain_order(&ends)?
        .ok_or("the path curves do not form one open or closed chain")?
        .into_iter()
        .map(|at| entities[at].clone())
        .collect())
}

/// The order of the spans with the end points `ends` along one open or closed
/// chain. `None` where the spans are not one chain.
pub(super) fn chain_order(ends: &[[[f64; 3]; 2]]) -> Reading<Option<Vec<usize>>> {
    if ends
        .len()
        .checked_mul(ends.len())
        .is_none_or(|n| n > PATH_CONNECTION_WORK_LIMIT)
    {
        return Err(Refusal::new(
            Cause::PathBudget,
            "the path connectivity work budget is exhausted",
        ));
    }
    let tolerance = PATH_CONNECTION_ROUNDOFF_FACTOR
        * f64::EPSILON
        * ends
            .iter()
            .flatten()
            .flatten()
            .copied()
            .map(f64::abs)
            .fold(1.0_f64, f64::max);
    let mut joints = PointGrid::<[f64; 3], 3>::new(tolerance);
    let joints: Vec<_> = ends
        .iter()
        .map(|pair| pair.map(|point| joints.weld(point)))
        .collect();
    Ok(match chains(&joints).as_slice() {
        [Chain::Open(links) | Chain::Closed(links)] => {
            Some(links.iter().map(|link| link.curve).collect())
        }
        _ => None,
    })
}

#[cfg(test)]
mod tests;
