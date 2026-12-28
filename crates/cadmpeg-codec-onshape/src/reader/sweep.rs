// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::ids::SketchEntityId;
use serde_json::Value;
use std::collections::BTreeSet;

use super::operation::Operation;
use super::refusal::{Cause, Control, Reading, Refusal};
use super::selection::{Entities, Profile};
use super::sketch::{self, SolvedEntity, SolvedGeometry, SolvedSketch};
use super::{features, regions, rows, text, topology, Mapping};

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

/// Refuse a record whose parameter list has no sweep form.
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

/// Whether every path selection is an edge that a helix operation names.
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

/// The profile and the path of a sweep, and whether each path curve states the
/// direction of the path.
pub(super) fn operands(
    feature: &Value,
    profile_key: &str,
    inputs: &topology::Inputs<'_>,
) -> Reading<(Profile, Entities, bool)> {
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
) -> Reading<(Profile, Entities, bool)> {
    let profile = features::profile(feature, profile_key, inputs)?;
    let sketches = inputs.sketches.borrow();
    let selected = features::sketch_path_entities(features::queries(feature, "path")?, &sketches)?;
    let (order, stated) = order_curves(&selected.entities, &sketches, endpoints)?.directed();
    let path = Entities {
        entities: in_order(&selected.entities, &order),
        sketch: selected.sketch,
    };
    Ok((profile, path, stated))
}

fn endpoints(entity: &SolvedEntity) -> Mapping<[[f64; 2]; 2]> {
    if entity.construction {
        return Err("the sweep path contains a construction curve".into());
    }
    span_ends(entity)
}

fn span_ends(entity: &SolvedEntity) -> Mapping<[[f64; 2]; 2]> {
    if let SolvedGeometry::Nurbs {
        degree,
        knots,
        points,
    } = &entity.geometry
    {
        let curve = sketch::spline(degree, knots, points)?;
        let points = curve.control_points();
        let [from, to] = cadmpeg_ir::eval::nurbs_pcurve_parameter_domain(
            curve.degree(),
            curve.knots(),
            points.len(),
        )
        .ok_or("the path spline has no parameter domain")?
        .endpoints();
        let degree = cadmpeg_core::decode::index_from_u32(curve.degree());
        if curve.knots().iter().take(degree + 1).any(|k| *k != from)
            || curve
                .knots()
                .iter()
                .skip(points.len())
                .take(degree + 1)
                .any(|k| *k != to)
        {
            return Err("the path spline needs resolved clamped endpoints".into());
        }
        let first = points.first().ok_or("the path spline has no poles")?;
        let last = points.last().ok_or("the path spline has no poles")?;
        return Ok([[first.u, first.v], [last.u, last.v]]);
    }
    regions::curve_endpoints(entity)
}

/// The sketch curves of a pattern path in path order. A path of one curve
/// needs no end points, so it can be closed.
pub(super) fn pattern_path(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
) -> Reading<Vec<SketchEntityId>> {
    if entities.len() == 1 {
        return Ok(entities.to_vec());
    }
    let chain = order_curves(entities, sketches, span_ends)?;
    Ok(in_order(entities, &chain.order))
}

fn in_order(entities: &[SketchEntityId], order: &[usize]) -> Vec<SketchEntityId> {
    order.iter().map(|&at| entities[at].clone()).collect()
}

fn order_curves(
    entities: &[SketchEntityId],
    sketches: &[SolvedSketch],
    ends_of: fn(&SolvedEntity) -> Mapping<[[f64; 2]; 2]>,
) -> Reading<Chain> {
    if entities
        .len()
        .checked_mul(entities.len())
        .is_none_or(|n| n > PATH_CONNECTION_WORK_LIMIT)
    {
        return Err(Refusal::new(
            Cause::PathBudget,
            "the sweep path connectivity work budget is exhausted",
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
    Ok(chain_order(&ends)?.ok_or("the path curves do not form one open or closed chain")?)
}

/// Spans that follow each other along one open or closed chain.
pub(super) struct Chain {
    pub(super) order: Vec<usize>,
    /// The number of spans that run from their first end to their second.
    forward: usize,
    closed: bool,
}

impl Chain {
    /// The spans in the direction in which more of them run forward, and
    /// whether that direction is the one of each span of an open chain.
    fn directed(self) -> (Vec<usize>, bool) {
        let backward = self.order.len() - self.forward;
        let mut order = self.order;
        if backward > self.forward {
            order.reverse();
        }
        (order, !self.closed && (backward == 0 || self.forward == 0))
    }
}

/// The order of the spans with the end points `ends` along one open or closed
/// chain, from the free end of the earliest span that has one. `None` where
/// the spans are not one chain.
pub(super) fn chain_order(ends: &[[[f64; 3]; 2]]) -> Reading<Option<Chain>> {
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
    let close =
        |a: [f64; 3], b: [f64; 3]| (a[0] - b[0]).hypot(a[1] - b[1]).hypot(a[2] - b[2]) <= tolerance;
    let mut vertices: Vec<[f64; 3]> = Vec::new();
    let mut edges = Vec::new();
    let mut degree = Vec::new();
    for pair in ends.iter().copied() {
        let mut edge = [0; 2];
        for (side, point) in pair.into_iter().enumerate() {
            let vertex = vertices
                .iter()
                .position(|p| close(*p, point))
                .unwrap_or_else(|| {
                    vertices.push(point);
                    degree.push(0);
                    vertices.len() - 1
                });
            edge[side] = vertex;
            degree[vertex] += 1;
        }
        edges.push(edge);
    }
    let terminals: Vec<_> = degree
        .iter()
        .enumerate()
        .filter(|(_, d)| **d == 1)
        .map(|(i, _)| i)
        .collect();
    if degree.iter().any(|d| *d > 2) || !matches!(terminals.len(), 0 | 2) {
        return Ok(None);
    }
    let Some(mut vertex) = terminals
        .first()
        .copied()
        .or_else(|| edges.first().map(|e| e[0]))
    else {
        return Ok(None);
    };
    let mut used = BTreeSet::new();
    let mut ordered = Vec::new();
    let mut forward = 0;
    for _ in 0..edges.len() {
        let Some((index, edge)) = edges
            .iter()
            .enumerate()
            .find(|(i, e)| !used.contains(i) && e.contains(&vertex))
        else {
            return Ok(None);
        };
        used.insert(index);
        ordered.push(index);
        vertex = if edge[0] == vertex {
            forward += 1;
            edge[1]
        } else {
            edge[0]
        };
    }
    Ok(Some(Chain {
        order: ordered,
        forward,
        closed: terminals.is_empty(),
    }))
}

#[cfg(test)]
mod tests;
