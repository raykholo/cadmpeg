// SPDX-License-Identifier: Apache-2.0
//! The queries of an edge that an extrude sweeps from the corner of two sketch curves, and of a
//! face that an extrude or a revolve sweeps from one sketch curve, and of a body by its maker.
use serde_json::Value;

use crate::reader::refusal::{Reading, Refusal};
use crate::reader::{rows, text};

const EDGE: &str = "SWEPT_EDGE";
const FACE: &str = "SWEPT_FACE";
const CAP: &str = "CAP_FACE";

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
    if kind != EDGE {
        return Err(Refusal::form(format!(
            "the {kind} query form is not read without a deterministic id"
        )));
    }
    created(
        &edge,
        EDGE,
        &[
            "disambiguationData",
            "entityType",
            "historyType",
            "operationId",
            "queryType",
        ],
    )?;
    let feature = operation(&edge, EDGE, ".opExtrude")?;
    let [origin] = rows(&edge, "disambiguationData")? else {
        return Err(form(EDGE, "does not state one disambiguation"));
    };
    if text(origin, "disambiguationType")? != "ORIGINAL_DEPENDENCY" {
        return Err(form(
            EDGE,
            "is not disambiguated by its original sketch curves",
        ));
    }
    only(origin, EDGE, &["disambiguationType", "originals"])?;
    let [first, second] = rows(origin, "originals")? else {
        return Err(form(EDGE, "does not name two sketch curves"));
    };
    let (sketch, first) = drawn(first, EDGE)?;
    let (other, second) = drawn(second, EDGE)?;
    if sketch != other || first == second {
        return Err(form(EDGE, "does not name two curves of one sketch"));
    }
    Ok(SweptEdge {
        feature,
        sketch,
        curves: [first, second],
    })
}

/// The face that `feature` sweeps from `curve` of `sketch`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::reader) struct SweptFace {
    pub(in crate::reader) feature: String,
    /// Whether the feature is a revolve, and not an extrude.
    pub(in crate::reader) turned: bool,
    pub(in crate::reader) sketch: String,
    pub(in crate::reader) curve: String,
}

/// The swept face that the text of `query` states; `None` where the text is of another form.
pub(in crate::reader) fn swept_face(query: &Value) -> Reading<Option<SweptFace>> {
    if !super::is_expression(text(query, "queryString")?) {
        return Ok(None);
    }
    let face = super::resolved(query)?;
    if face.get("queryType").and_then(Value::as_str) != Some(FACE) {
        return Ok(None);
    }
    created(
        &face,
        FACE,
        &[
            "disambiguationData",
            "entityType",
            "historyType",
            "operationId",
            "queryType",
        ],
    )?;
    let (feature, turned) = match operation(&face, FACE, ".opExtrude") {
        Ok(feature) => (feature, false),
        Err(_) => (operation(&face, FACE, ".opRevolve")?, true),
    };
    let [origin] = rows(&face, "disambiguationData")? else {
        return Err(form(FACE, "does not state one disambiguation"));
    };
    if text(origin, "disambiguationType")? != "ORIGINAL_DEPENDENCY" {
        return Err(form(
            FACE,
            "is not disambiguated by its original sketch curve",
        ));
    }
    only(origin, FACE, &["disambiguationType", "originals"])?;
    let [original] = rows(origin, "originals")? else {
        return Err(form(FACE, "does not name one sketch curve"));
    };
    let (sketch, curve) = drawn(original, FACE)?;
    Ok(Some(SweptFace {
        feature,
        turned,
        sketch,
        curve,
    }))
}

/// The end face of the loft `feature` at its section `sketch`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::reader) struct CapFace {
    pub(in crate::reader) feature: String,
    pub(in crate::reader) sketch: String,
}

/// The loft end that the text of `query` states; `None` where the text is of another form.
pub(in crate::reader) fn cap_face(query: &Value) -> Reading<Option<CapFace>> {
    if !super::is_expression(text(query, "queryString")?) {
        return Ok(None);
    }
    let face = super::resolved(query)?;
    let states = |record: &Value, key: &str, value: &str| {
        record.get(key).and_then(Value::as_str) == Some(value)
    };
    if !states(&face, "queryType", CAP) {
        return Ok(None);
    }
    let Ok(feature) = operation(&face, CAP, ".opLoft") else {
        return Ok(None);
    };
    only(
        &face,
        CAP,
        &[
            "disambiguationData",
            "entityType",
            "historyType",
            "isStart",
            "operationId",
            "queryType",
        ],
    )?;
    let [origin] = rows(&face, "disambiguationData")? else {
        return Err(form(CAP, "does not state one disambiguation"));
    };
    only(origin, CAP, &["disambiguationType", "originals"])?;
    let [region] = rows(origin, "originals")? else {
        return Err(form(CAP, "does not name one section"));
    };
    if !states(origin, "disambiguationType", "ORIGINAL_DEPENDENCY")
        || [&face, region].iter().any(|record| {
            !states(record, "entityType", "FACE") || !states(record, "historyType", "CREATION")
        })
        || !states(region, "queryType", "IMPRINT")
    {
        return Err(form(CAP, "does not name the region of its section"));
    }
    Ok(Some(CapFace {
        feature,
        sketch: operation(region, CAP, ".imprint")?,
    }))
}

/// The sketch whose region `query` selects; `None` where the query is of another form.
pub(in crate::reader) fn region_sketch(query: &Value) -> Reading<Option<String>> {
    if !super::is_expression(text(query, "queryString")?) {
        return Ok(None);
    }
    let face = super::resolved(query)?;
    let states = |key: &str, value: &str| face.get(key).and_then(Value::as_str) == Some(value);
    if !(states("queryType", "IMPRINT")
        && states("entityType", "FACE")
        && states("historyType", "CREATION"))
    {
        return Ok(None);
    }
    operation(&face, "IMPRINT", ".imprint").map(Some)
}

/// The feature whose operation made the body that `query` names: a body swept from sketch curves,
/// or a copy of a body by a pattern. `None` where the query is of another form.
pub(in crate::reader) fn body_maker(query: &Value) -> Reading<Option<String>> {
    if !super::is_expression(text(query, "queryString")?) {
        return Ok(None);
    }
    let body = super::resolved(query)?;
    let states = |key: &str, value: &str| body.get(key).and_then(Value::as_str) == Some(value);
    if !states("entityType", "BODY") || !states("historyType", "CREATION") {
        return Ok(None);
    }
    if states("queryType", "COPY") {
        return operation(&body, "COPY", ".opPattern").map(Some);
    }
    if !states("queryType", "SWEPT_BODY") {
        return Ok(None);
    }
    let [origin] = rows(&body, "disambiguationData")? else {
        return Ok(None);
    };
    if text(origin, "disambiguationType")? != "ORIGINAL_DEPENDENCY" {
        return Ok(None);
    }
    operation(&body, "SWEPT_BODY", ".opExtrude")
        .or_else(|_| operation(&body, "SWEPT_BODY", ".opRevolve"))
        .map(Some)
}

/// The sketch and the curve that `original` names.
fn drawn(original: &Value, kind: &str) -> Reading<(String, String)> {
    if text(original, "queryType")? != "SKETCH_ENTITY" {
        return Err(form(kind, "names an original that is not a sketch curve"));
    }
    created(
        original,
        kind,
        &[
            "entityType",
            "historyType",
            "operationId",
            "queryType",
            "sketchEntityId",
        ],
    )?;
    Ok((
        operation(original, kind, ".wireOp")?,
        text(original, "sketchEntityId")?.to_owned(),
    ))
}

fn form(kind: &str, reason: &str) -> Refusal {
    Refusal::form(format!("the {kind} query form {reason}"))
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

fn only(record: &Value, kind: &str, keys: &[&str]) -> Reading<()> {
    let fields = record
        .as_object()
        .ok_or_else(|| form(kind, "holds a record that is not an object"))?;
    match fields.keys().find(|key| !keys.contains(&key.as_str())) {
        Some(key) => Err(form(
            kind,
            &format!("stores the field {key}, which has no settled meaning"),
        )),
        None => Ok(()),
    }
}

fn created(record: &Value, kind: &str, keys: &[&str]) -> Reading<()> {
    only(record, kind, keys)?;
    let drawn = text(record, "queryType")? == "SKETCH_ENTITY";
    let entity = if kind == FACE && !drawn {
        "FACE"
    } else {
        "EDGE"
    };
    if text(record, "entityType")? != entity || text(record, "historyType")? != "CREATION" {
        return Err(form(
            kind,
            if entity == "FACE" {
                "does not name the creation of a face"
            } else {
                "does not name the creation of an edge"
            },
        ));
    }
    Ok(())
}

/// The feature whose operation `suffix` made the entity of `record`.
fn operation(record: &Value, kind: &str, suffix: &str) -> Reading<String> {
    let [operation] = rows(record, "operationId")? else {
        return Err(form(kind, "does not name one operation"));
    };
    operation
        .as_str()
        .and_then(|operation| operation.strip_suffix(suffix))
        .filter(|feature| !feature.is_empty())
        .map(str::to_owned)
        .ok_or_else(|| form(kind, &format!("does not name a {suffix} operation")))
}
