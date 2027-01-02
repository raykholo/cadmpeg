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

/// Whether the one new body after `maker` is every body that its operation made. A new body of
/// another operation can stand beside one that joined an earlier body, and then the query can name
/// that one.
fn made_one(maker: &Value, copied: bool) -> bool {
    let value = |key: &str| features::value(maker, key);
    if copied && value("patternType") != Some("PART") {
        return false;
    }
    let operation = if value("bodyType") == Some("SURFACE") {
        "surfaceOperationType"
    } else {
        "operationType"
    };
    if value(operation) == Some("NEW") {
        return true;
    }
    let seeds = match value("bodyType") {
        _ if copied => "entities",
        Some("SURFACE") => "surfaceEntities",
        Some("THIN") => "wallShape",
        _ => "entities",
    };
    let one_seed = match features::queries(maker, seeds) {
        Ok([seed]) => rows(seed, "deterministicIds").is_ok_and(|ids| ids.len() == 1),
        _ => false,
    };
    one_seed && (!copied || one_copy(maker))
}

/// Whether a pattern of bodies makes one copy of its seed.
fn one_copy(maker: &Value) -> bool {
    if text(maker, "featureType") == Ok("mirror") {
        return true;
    }
    let count = features::parameter(maker, "instanceCount")
        .ok()
        .and_then(|count| text(count, "expression").ok());
    count.map(str::trim) == Some("2")
        && ["hasSecondDir", "isCentered"]
            .iter()
            .all(|key| features::enabled(maker, key) == Ok(false))
}

fn in_history(members: &BTreeMap<String, Value>, folder: &str, history: &Value) -> Vec<Found> {
    let features = rows(history, "features").unwrap_or_default();
    let bodies = |at: usize| -> Option<Vec<&str>> {
        let state = members.get(&format!("{folder}/bodydetails/{at}.json"))?;
        let bodies = rows(state, "bodies").ok()?;
        bodies.iter().map(|body| text(body, "id").ok()).collect()
    };
    let made = |maker: &query::BodyMaker, before: usize| -> Option<String> {
        let mut at = features
            .iter()
            .enumerate()
            .filter(|(_, feature)| text(feature, "featureId") == Ok(maker.feature.as_str()))
            .map(|(at, _)| at);
        let (Some(at), None) = (at.next(), at.next()) else {
            return None;
        };
        if at >= before || !made_one(features.get(at)?, maker.copied) {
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

#[cfg(test)]
mod tests {
    use super::*;

    /// A feature with the parameters `values`, and with one query of `picked` ids for `key`.
    fn maker(kind: &str, values: &[(&str, Value)], key: &str, picked: usize) -> Value {
        let ids: Vec<_> = (0..picked).map(|at| format!("id{at}")).collect();
        let mut rows = vec![json!({"parameterId": key, "queries": [{"deterministicIds": ids}]})];
        for (name, value) in values {
            let field = if *name == "instanceCount" {
                "expression"
            } else {
                "value"
            };
            rows.push(json!({"parameterId": name, field: value}));
        }
        json!({"featureType": kind, "parameters": rows})
    }

    #[test]
    fn a_joining_pattern_of_one_seed_makes_one_body_where_it_makes_one_copy() {
        let pattern = |kind: &str, of: &str, count: &str, flag: &str| {
            let values = [
                ("patternType", json!(of)),
                ("operationType", json!("ADD")),
                ("instanceCount", json!(count)),
                (flag, json!(true)),
            ];
            made_one(&maker(kind, &values, "entities", 1), true)
        };
        assert!(pattern("linearPattern", "PART", "2", "other"));
        assert!(pattern("mirror", "PART", "", "other"));
        assert!(!pattern("linearPattern", "FEATURE", "2", "other"));
        assert!(!pattern("linearPattern", "PART", "3", "other"));
        assert!(!pattern("linearPattern", "PART", "2", "hasSecondDir"));
        assert!(!pattern("circularPattern", "PART", "2", "isCentered"));
    }

    #[test]
    fn a_joining_sweep_counts_the_seeds_of_its_body_type() {
        for (body, operation, key) in [
            ("SOLID", "operationType", "entities"),
            ("SURFACE", "surfaceOperationType", "surfaceEntities"),
            ("THIN", "operationType", "wallShape"),
        ] {
            let values = [("bodyType", json!(body)), (operation, json!("ADD"))];
            for (picked, one) in [(1, true), (2, false)] {
                let feature = maker("extrude", &values, key, picked);
                assert_eq!(made_one(&feature, false), one, "{body} {picked}");
            }
            let other = if key == "entities" {
                "wallShape"
            } else {
                "entities"
            };
            assert!(
                !made_one(&maker("extrude", &values, other, 1), false),
                "{body}"
            );
        }
    }
}
