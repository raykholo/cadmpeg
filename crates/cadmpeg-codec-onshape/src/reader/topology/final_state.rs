// SPDX-License-Identifier: Apache-2.0
//! The batched final-state reply: one `FeatureScript` evaluation at the final
//! state, read in place of a rollback snapshot.
use std::collections::{BTreeMap, BTreeSet};

use serde_json::{json, Value};

use super::{edge_samples, State};
use crate::reader::{id, microversion, optional_rows, rows, text, Mapping, ROWS};

/// Maximum nesting of the wire value tree.
const DEPTH: usize = 32;
/// Maximum number of wire values read from one reply.
const NODES: usize = 1 << 22;
/// Member names whose three-number array value is a point or direction.
const VECTORS: [&str; 8] = [
    "origin",
    "normal",
    "direction",
    "startPoint",
    "midPoint",
    "endPoint",
    "startVector",
    "endVector",
];

/// Final bodies, faces and edges by ID, in the field layout of a rollback
/// response.
pub(super) struct FinalState {
    bodies: BTreeSet<String>,
    faces: BTreeMap<String, Value>,
    edges: BTreeMap<String, Value>,
    /// Feature IDs that created each entity.
    creators: BTreeMap<String, Vec<String>>,
}

fn plain(value: &Value, depth: usize, nodes: &mut usize) -> Mapping<Value> {
    if depth > DEPTH {
        return Err("the final-state value nests too deeply".into());
    }
    *nodes = nodes
        .checked_sub(1)
        .ok_or("the final-state reply exceeds the value limit")?;
    let class = text(value, "btType")?;
    let body = value.get("value").ok_or("a final-state value is missing")?;
    match class.rsplit('.').next().unwrap_or(class) {
        "BTFSValueMap" => {
            let mut map = serde_json::Map::new();
            for entry in body.as_array().ok_or("a final-state map has no entries")? {
                let key = plain(
                    entry.get("key").ok_or("a map entry has no key")?,
                    depth + 1,
                    nodes,
                )?;
                let key = key.as_str().ok_or("a map key is not a string")?.to_owned();
                let item = plain(
                    entry.get("value").ok_or("a map entry has no value")?,
                    depth + 1,
                    nodes,
                )?;
                if map.insert(key, item).is_some() {
                    return Err("a final-state map repeats a key".into());
                }
            }
            Ok(Value::Object(map))
        }
        "BTFSValueArray" => body
            .as_array()
            .ok_or("a final-state array has no items")?
            .iter()
            .map(|item| plain(item, depth + 1, nodes))
            .collect::<Mapping<Vec<_>>>()
            .map(Value::Array),
        "BTFSValueString" if body.is_string() => Ok(body.clone()),
        "BTFSValueNumber" if body.is_number() => Ok(body.clone()),
        "BTFSValueBoolean" if body.is_boolean() => Ok(body.clone()),
        other => Err(format!("final-state value class {other} is not supported")),
    }
}

fn vectors(value: &mut Value) {
    match value {
        Value::Object(map) => {
            for (key, item) in map.iter_mut() {
                if VECTORS.contains(&key.as_str()) {
                    if let Some([x, y, z]) = item.as_array().map(Vec::as_slice) {
                        if [x, y, z].iter().all(|n| n.is_number()) {
                            *item = json!({"x": x, "y": y, "z": z});
                            continue;
                        }
                    }
                }
                vectors(item);
            }
        }
        Value::Array(items) => items.iter_mut().for_each(vectors),
        _ => {}
    }
}

impl FinalState {
    /// Reads the reply member. `mid` is the pinned document microversion.
    pub(super) fn parse(response: &Value, mid: &str) -> Mapping<Self> {
        for key in ["sourceMicroversion", "microversionId"] {
            microversion(response, key, mid)?;
        }
        let mut nodes = NODES;
        let mut result = plain(
            response
                .get("result")
                .ok_or("the final-state result is missing")?,
            0,
            &mut nodes,
        )?;
        vectors(&mut result);
        let mut state = Self {
            bodies: BTreeSet::new(),
            faces: BTreeMap::new(),
            edges: BTreeMap::new(),
            creators: BTreeMap::new(),
        };
        if let Some(created) = result.get("created").and_then(Value::as_object) {
            for (feature, ids) in created {
                for entity in ids.as_array().ok_or("a created list is not an array")? {
                    let entity = entity.as_str().ok_or("a created id is not a string")?;
                    state
                        .creators
                        .entry(entity.to_owned())
                        .or_default()
                        .push(feature.clone());
                }
                if state.creators.len() > ROWS {
                    return Err("the final state exceeds the creation limit".into());
                }
            }
        }
        let mut vertices = 0usize;
        for body in rows(&result, "bodies")? {
            if !state.bodies.insert(text(body, "id")?.to_owned()) {
                return Err("the final state repeats a body id".into());
            }
            for (kind, arena) in [("faces", &mut state.faces), ("edges", &mut state.edges)] {
                for row in optional_rows(body, kind)? {
                    if arena
                        .insert(text(row, "id")?.to_owned(), row.clone())
                        .is_some()
                    {
                        return Err(format!("the final state repeats a {kind} id"));
                    }
                }
            }
            vertices += optional_rows(body, "vertices")?.len();
            if state.faces.len() > ROWS || state.edges.len() > ROWS || vertices > ROWS {
                return Err("the final state exceeds the topology limit".into());
            }
        }
        Ok(state)
    }

    /// The one feature, ahead of the consuming feature at `ordinal`, that
    /// created the entity.
    pub(super) fn producer(
        &self,
        native: &str,
        ordinal: usize,
        features: &[Value],
    ) -> Mapping<String> {
        let [creator] = self
            .creators
            .get(native)
            .map(Vec::as_slice)
            .unwrap_or_default()
        else {
            return Err("feature dependency topology id has no single final-state producer".into());
        };
        let position = features
            .iter()
            .position(|feature| feature.get("featureId").and_then(Value::as_str) == Some(creator))
            .ok_or("the final-state producer is not a feature of the part studio")?;
        if position >= ordinal {
            return Err("the final-state producer does not precede the consuming feature".into());
        }
        Ok(creator.clone())
    }

    /// Resolves the IDs a feature selects. `Ok(Err(ids))` lists the IDs the
    /// final state lacks.
    pub(super) fn resolve(
        &self,
        ordinal: usize,
        feature: &Value,
        native_ref: &str,
        report: &mut crate::reader::Report,
    ) -> Mapping<Result<State, Vec<String>>> {
        let selected = selected_ids(feature);
        if selected.is_empty() {
            return Err("the feature selects no deterministic id".into());
        }
        let missing: Vec<String> = selected
            .iter()
            .filter(|id| {
                !(self.bodies.contains(*id)
                    || self.faces.contains_key(*id)
                    || self.edges.contains_key(*id))
            })
            .cloned()
            .collect();
        if !missing.is_empty() {
            return Ok(Err(missing));
        }
        let edges: BTreeSet<String> = selected
            .iter()
            .filter(|id| self.edges.contains_key(*id))
            .cloned()
            .collect();
        let samples = edge_samples(ordinal, &self.faces, &self.edges, Some(&edges), report)?;
        let feature_id = text(feature, "featureId")?;
        let row = json!({"id": id("input", feature_id), "input_of": id("feature", feature_id),
            "bodies": selected.iter().filter(|id| self.bodies.contains(*id)).collect::<Vec<_>>(),
            "faces": selected.iter().filter(|id| self.faces.contains_key(*id)).collect::<Vec<_>>(),
            "edges": edges, "vertices": [], "edge_geometry": samples, "native_ref": native_ref});
        Ok(Ok(State {
            row,
            faces: self.faces.clone(),
            edges: self.edges.clone(),
            complete_vertices: false,
            from_final: true,
        }))
    }
}

/// The deterministic IDs in a feature's parameters.
fn selected_ids(feature: &Value) -> BTreeSet<String> {
    let mut ids = BTreeSet::new();
    let mut pending = vec![(feature.get("parameters"), 0usize)];
    while let Some((Some(value), depth)) = pending.pop() {
        if depth > DEPTH {
            continue;
        }
        match value {
            Value::Object(map) => {
                for (key, item) in map {
                    if key == "deterministicIds" {
                        ids.extend(
                            item.as_array()
                                .into_iter()
                                .flatten()
                                .filter_map(|id| id.as_str().map(str::to_owned)),
                        );
                    } else {
                        pending.push((Some(item), depth + 1));
                    }
                }
            }
            Value::Array(items) => pending.extend(items.iter().map(|i| (Some(i), depth + 1))),
            _ => {}
        }
    }
    ids
}
