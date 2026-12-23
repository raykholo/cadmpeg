// SPDX-License-Identifier: Apache-2.0
//! The query of an edge that an extrude sweeps from the corner of two sketch curves.
use serde_json::Value;

use crate::reader::refusal::{Reading, Refusal};
use crate::reader::{rows, text};

/// The edge that the extrude `feature` sweeps from the corner where `curves` of `sketch` meet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::reader) struct SweptEdge {
    pub(in crate::reader) feature: String,
    pub(in crate::reader) sketch: String,
    pub(in crate::reader) curves: [String; 2],
}

/// The swept edge that the text of `query` states, or a refusal that names the stored form.
pub(in crate::reader) fn swept_edge(query: &Value) -> Reading<SweptEdge> {
    let source = text(query, "queryString")?;
    if !super::is_expression(source) {
        let form = call_name(source).unwrap_or("unnamed");
        return Err(Refusal::form(format!(
            "the {form} query form is not read without a deterministic id"
        )));
    }
    let edge = super::resolved(query)?;
    let kind = edge
        .get("queryType")
        .and_then(Value::as_str)
        .unwrap_or("untyped");
    if kind != "SWEPT_EDGE" {
        return Err(Refusal::form(format!(
            "the {kind} query form is not read without a deterministic id"
        )));
    }
    created_edge(
        &edge,
        &[
            "disambiguationData",
            "entityType",
            "historyType",
            "operationId",
            "queryType",
        ],
    )?;
    let feature = operation(&edge, ".opExtrude")?;
    let [origin] = rows(&edge, "disambiguationData")? else {
        return Err(form("does not state one disambiguation"));
    };
    if text(origin, "disambiguationType")? != "ORIGINAL_DEPENDENCY" {
        return Err(form("is not disambiguated by its original sketch curves"));
    }
    only(origin, &["disambiguationType", "originals"])?;
    let [first, second] = rows(origin, "originals")? else {
        return Err(form("does not name two sketch curves"));
    };
    let curve = |original: &Value| -> Reading<(String, String)> {
        if text(original, "queryType")? != "SKETCH_ENTITY" {
            return Err(form("names an original that is not a sketch curve"));
        }
        created_edge(
            original,
            &[
                "entityType",
                "historyType",
                "operationId",
                "queryType",
                "sketchEntityId",
            ],
        )?;
        Ok((
            operation(original, ".wireOp")?,
            text(original, "sketchEntityId")?.to_owned(),
        ))
    };
    let (sketch, first) = curve(first)?;
    let (other, second) = curve(second)?;
    if sketch != other || first == second {
        return Err(form("does not name two curves of one sketch"));
    }
    Ok(SweptEdge {
        feature,
        sketch,
        curves: [first, second],
    })
}

fn form(reason: &str) -> Refusal {
    Refusal::form(format!("the SWEPT_EDGE query form {reason}"))
}

/// The function that the query text calls first.
fn call_name(source: &str) -> Option<&str> {
    let source = source.trim();
    let call = source
        .strip_prefix("query")
        .and_then(|rest| rest.trim_start().strip_prefix('='))
        .unwrap_or(source);
    let name = call.split_once('(')?.0.trim();
    (!name.is_empty() && name.chars().all(|c| c.is_ascii_alphanumeric() || c == '_'))
        .then_some(name)
}

fn only(record: &Value, keys: &[&str]) -> Reading<()> {
    let fields = record
        .as_object()
        .ok_or_else(|| form("holds a record that is not an object"))?;
    match fields.keys().find(|key| !keys.contains(&key.as_str())) {
        Some(key) => Err(form(&format!(
            "stores the field {key}, which has no settled meaning"
        ))),
        None => Ok(()),
    }
}

fn created_edge(record: &Value, keys: &[&str]) -> Reading<()> {
    only(record, keys)?;
    if text(record, "entityType")? != "EDGE" || text(record, "historyType")? != "CREATION" {
        return Err(form("does not name the creation of an edge"));
    }
    Ok(())
}

/// The feature whose operation `suffix` made the entity of `record`.
fn operation(record: &Value, suffix: &str) -> Reading<String> {
    let [operation] = rows(record, "operationId")? else {
        return Err(form("does not name one operation"));
    };
    operation
        .as_str()
        .and_then(|operation| operation.strip_suffix(suffix))
        .filter(|feature| !feature.is_empty())
        .map(str::to_owned)
        .ok_or_else(|| form(&format!("does not name a {suffix} operation")))
}
