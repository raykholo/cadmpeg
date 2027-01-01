// SPDX-License-Identifier: Apache-2.0
//! The target of a Boolean whose scope query stores no deterministic id.

use std::collections::BTreeMap;

use cadmpeg_core::json;
use serde_json::Value;

use super::{query, rows, sketch, text, Report};
use crate::archive::Bundle;
use crate::loss::OnshapeLossCode;

const SCOPE: &str = "booleanScope";

/// Writes the id of the only body that exists before a feature into its scope where no query
/// of the scope stores one.
pub(super) fn apply_to_bundle(bundle: &mut Bundle<'_>, report: &mut Report) {
    let members = bundle.json_mut();
    let found: Vec<(String, usize, String)> = members
        .iter()
        .filter_map(|(path, history)| Some((path, path.strip_suffix("/features.json")?, history)))
        .flat_map(|(path, folder, history)| {
            rows(history, "features")
                .unwrap_or_default()
                .iter()
                .enumerate()
                .filter(|(_, feature)| names_no_body(feature))
                .filter_map(|(ordinal, _)| {
                    let body = target(members, folder, ordinal)?;
                    Some((path.clone(), ordinal, body))
                })
                .collect::<Vec<_>>()
        })
        .collect();
    for (path, ordinal, body) in found {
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
        let queries = feature
            .get_mut("parameters")
            .and_then(Value::as_array_mut)
            .into_iter()
            .flatten()
            .find(|row| is_scope(row))
            .and_then(|row| row.get_mut("queries")?.as_array_mut());
        let query = queries.and_then(|queries| {
            queries.truncate(1);
            queries.first_mut()?.as_object_mut()
        });
        if let Some(query) = query {
            query.insert("deterministicIds".to_owned(), json!([body]));
            report.push_coded(
                &subject,
                OnshapeLossCode::ScopeBodyAssumed,
                "the Boolean scope stores no deterministic id; the only body that exists before the feature is read as its target (ONSHAPE-076)",
            );
        }
    }
}

fn is_scope(row: &Value) -> bool {
    row.get("parameterId").and_then(Value::as_str) == Some(SCOPE)
}

/// Whether the feature acts on a scope whose queries store no id.
fn names_no_body(feature: &Value) -> bool {
    if feature.get("suppressed").and_then(Value::as_bool) == Some(true) {
        return false;
    }
    let mut scopes = rows(feature, "parameters")
        .unwrap_or_default()
        .iter()
        .filter(|row| is_scope(row));
    let (Some(scope), None) = (scopes.next(), scopes.next()) else {
        return false;
    };
    rows(scope, "queries").is_ok_and(|queries| {
        !queries.is_empty()
            && queries.iter().all(|stored| {
                query::needs_deterministic_ids(stored)
                    && sketch::created_by(stored, "BODY").is_none()
            })
    })
}

/// The only body of the state before the feature. A stored state after the feature that holds
/// the same bodies shows that the feature had no target.
fn target(members: &BTreeMap<String, Value>, folder: &str, ordinal: usize) -> Option<String> {
    let bodies = |at: usize| {
        members
            .get(&format!("{folder}/bodydetails/{at}.json"))
            .and_then(|state| rows(state, "bodies").ok())
    };
    let before = bodies(ordinal)?;
    let [body] = before else {
        return None;
    };
    if bodies(ordinal.checked_add(1)?).is_some_and(|after| after == before) {
        return None;
    }
    text(body, "id").ok().map(str::to_owned)
}
