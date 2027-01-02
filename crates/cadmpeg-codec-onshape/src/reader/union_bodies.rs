// SPDX-License-Identifier: Apache-2.0
//! The bodies of a union whose tool queries store no deterministic id.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::json;
use serde_json::Value;

use super::{derived, features, query, rows, text, Report};
use crate::archive::Bundle;
use crate::loss::OnshapeLossCode;

/// The ids of each query of the tools of a union, by the place of the query.
type Named = Vec<(usize, Vec<String>)>;

/// Writes the ids of the bodies that a union merged into its tool queries that store none.
pub(super) fn apply_to_bundle(bundle: &mut Bundle<'_>, report: &mut Report) {
    let members = bundle.json_mut();
    let found: Vec<(String, usize, Named)> = members
        .iter()
        .filter_map(|(path, history)| Some((path, path.strip_suffix("/features.json")?, history)))
        .flat_map(|(path, folder, history)| {
            let features = rows(history, "features").unwrap_or_default();
            features
                .iter()
                .enumerate()
                .filter_map(|(ordinal, feature)| {
                    let last = ordinal.checked_add(1) == Some(features.len());
                    let named = tools(members, folder, feature, ordinal, last)?;
                    Some((path.clone(), ordinal, named))
                })
                .collect::<Vec<_>>()
        })
        .collect();
    for (path, ordinal, named) in found {
        let Some(feature) = members
            .get_mut(&path)
            .and_then(|history| history.get_mut("features")?.get_mut(ordinal))
        else {
            continue;
        };
        let subject = text(feature, "name")
            .or_else(|_| text(feature, "featureId"))
            .unwrap_or("feature")
            .to_owned();
        let Some(queries) = feature
            .get_mut("parameters")
            .and_then(Value::as_array_mut)
            .into_iter()
            .flatten()
            .find(|row| is_tools(row))
            .and_then(|row| row.get_mut("queries")?.as_array_mut())
        else {
            continue;
        };
        for (at, ids) in named {
            if let Some(query) = queries.get_mut(at).and_then(Value::as_object_mut) {
                query.insert("deterministicIds".to_owned(), json!(ids));
            }
        }
        report.push_coded(
            &subject,
            OnshapeLossCode::UnionBodiesAssumed,
            "a tool query of the union stores no deterministic id; the bodies that the union changes are read as its tools (ONSHAPE-079)",
        );
    }
}

fn is_tools(row: &Value) -> bool {
    row.get("parameterId").and_then(Value::as_str) == Some("tools")
}

/// The bodies that the union `feature` merged, one or more for each tool query without an id.
fn tools(
    members: &BTreeMap<String, Value>,
    folder: &str,
    feature: &Value,
    ordinal: usize,
    last: bool,
) -> Option<Named> {
    if text(feature, "featureType") != Ok(derived::BOOLEAN_TYPE)
        || super::suppression(feature) != Ok(false)
        || features::is_custom(feature)
        || !matches!(
            features::value(feature, "operationType"),
            None | Some("UNION")
        )
        || features::enabled(feature, "keepTools") != Ok(false)
    {
        return None;
    }
    let mut stated_tools = rows(feature, "parameters")
        .ok()?
        .iter()
        .filter(|row| is_tools(row));
    let (Some(stored), None) = (stated_tools.next(), stated_tools.next()) else {
        return None;
    };
    let mut unread = Vec::new();
    let mut stated = BTreeSet::new();
    for (at, stored) in rows(stored, "queries").ok()?.iter().enumerate() {
        if query::needs_deterministic_ids(stored) {
            unread.push(at);
            continue;
        }
        for id in rows(stored, "deterministicIds").ok()? {
            stated.insert(id.as_str()?.to_owned());
        }
    }
    let end = *unread.last()?;
    let before = bodies(members, folder, ordinal)?;
    let merged: Vec<&str> = match bodies(members, folder, ordinal.checked_add(1)?) {
        Some(after) => {
            let (kept, gone): (Vec<&str>, Vec<&str>) = before
                .iter()
                .filter(|(id, faces)| after.get(*id) != Some(*faces))
                .map(|(id, _)| *id)
                .partition(|id| after.contains_key(id));
            // The body that holds the merged ones keeps its faces, and nothing tells which it is.
            if kept.is_empty() && after.keys().all(|id| before.contains_key(id)) {
                return None;
            }
            kept.into_iter().chain(gone).collect()
        }
        // No state follows the last step. Each query selects a body of its own.
        None if last && before.len() == unread.len().checked_add(stated.len())? => {
            before.keys().copied().collect()
        }
        None => return None,
    };
    if merged.len() < 2 || !stated.iter().all(|id| merged.contains(&id.as_str())) {
        return None;
    }
    let mut left = merged.into_iter().filter(|id| !stated.contains(*id));
    let mut named = Vec::new();
    for at in unread {
        let mut ids = vec![left.next()?.to_owned()];
        if at == end {
            ids.extend(left.by_ref().map(str::to_owned));
        }
        named.push((at, ids));
    }
    Some(named)
}

/// The face ids of each body of a stored state.
fn bodies<'a>(
    members: &'a BTreeMap<String, Value>,
    folder: &str,
    at: usize,
) -> Option<BTreeMap<&'a str, BTreeSet<&'a str>>> {
    let state = members.get(&format!("{folder}/bodydetails/{at}.json"))?;
    rows(state, "bodies")
        .ok()?
        .iter()
        .map(|body| {
            let faces = rows(body, "faces").ok()?;
            let faces: Option<BTreeSet<&str>> =
                faces.iter().map(|face| text(face, "id").ok()).collect();
            Some((text(body, "id").ok()?, faces?))
        })
        .collect()
}

#[cfg(test)]
mod tests;
