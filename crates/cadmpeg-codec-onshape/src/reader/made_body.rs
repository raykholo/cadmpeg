// SPDX-License-Identifier: Apache-2.0
//! The body of a query that names the operation that made it and stores no deterministic id.

use std::collections::BTreeMap;

use cadmpeg_core::json;
use serde_json::Value;

use super::{features, query, rows, text, Report};
use crate::archive::Bundle;
use crate::loss::OnshapeLossCode;

/// A query of a feature, by its place in the record, and the body that it names.
struct Found {
    feature: usize,
    parameter: usize,
    query: usize,
    body: String,
}

/// Writes the id of the one body that a feature made into each later query that names that
/// body by the operation and stores no id.
pub(super) fn apply_to_bundle(bundle: &mut Bundle<'_>, report: &mut Report) {
    let members = bundle.json_mut();
    let found: Vec<(String, Vec<Found>)> = members
        .iter()
        .filter_map(|(path, history)| {
            let folder = path.strip_suffix("/features.json")?;
            Some((path.clone(), in_history(members, folder, history)))
        })
        .collect();
    for (path, found) in found {
        let Some(history) = members.get_mut(&path) else {
            continue;
        };
        let mut said = None;
        for Found {
            feature: ordinal,
            parameter,
            query,
            body,
        } in found
        {
            let Some(feature) = history
                .get_mut("features")
                .and_then(|features| features.get_mut(ordinal))
            else {
                continue;
            };
            let subject = text(feature, "name")
                .or_else(|_| text(feature, "featureId"))
                .unwrap_or("feature")
                .to_owned();
            let Some(query) = feature
                .get_mut("parameters")
                .and_then(|rows| rows.get_mut(parameter)?.get_mut("queries")?.get_mut(query))
                .and_then(Value::as_object_mut)
            else {
                continue;
            };
            query.insert("deterministicIds".to_owned(), json!([body]));
            if said.replace(ordinal) != Some(ordinal) {
                report.push_coded(
                    &subject,
                    OnshapeLossCode::MadeBodyAssumed,
                    "a body query stores no deterministic id; the one body that the feature it names made is read as its body (ONSHAPE-078)",
                );
            }
        }
    }
}

fn in_history(members: &BTreeMap<String, Value>, folder: &str, history: &Value) -> Vec<Found> {
    let features = rows(history, "features").unwrap_or_default();
    let bodies = |at: usize| -> Option<Vec<&str>> {
        let state = members.get(&format!("{folder}/bodydetails/{at}.json"))?;
        let bodies = rows(state, "bodies").ok()?;
        bodies.iter().map(|body| text(body, "id").ok()).collect()
    };
    let made = |maker: &str, before: usize| -> Option<String> {
        let mut at = features
            .iter()
            .enumerate()
            .filter(|(_, feature)| text(feature, "featureId") == Ok(maker))
            .map(|(at, _)| at);
        let (Some(at), None) = (at.next(), at.next()) else {
            return None;
        };
        if at >= before {
            return None;
        }
        let earlier = bodies(at)?;
        let mut new = bodies(at.checked_add(1)?)?
            .into_iter()
            .filter(|body| !earlier.contains(body));
        let (Some(body), None) = (new.next(), new.next()) else {
            return None;
        };
        bodies(before)?.contains(&body).then(|| body.to_owned())
    };
    let mut found = Vec::new();
    for (ordinal, feature) in features.iter().enumerate() {
        if super::suppression(feature) != Ok(false) || features::is_custom(feature) {
            continue;
        }
        for (parameter, row) in rows(feature, "parameters")
            .unwrap_or_default()
            .iter()
            .enumerate()
        {
            for (at, stored) in rows(row, "queries").unwrap_or_default().iter().enumerate() {
                if !query::needs_deterministic_ids(stored) {
                    continue;
                }
                let body = query::body_maker(stored)
                    .ok()
                    .flatten()
                    .and_then(|maker| made(&maker, ordinal));
                if let Some(body) = body {
                    found.push(Found {
                        feature: ordinal,
                        parameter,
                        query: at,
                        body,
                    });
                }
            }
        }
    }
    found
}
