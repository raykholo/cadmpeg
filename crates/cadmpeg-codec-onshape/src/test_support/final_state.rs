// SPDX-License-Identifier: Apache-2.0
//! Final-state reply builders in `FeatureScript`'s wire form.
use cadmpeg_core::json;
use serde_json::Value;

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

/// Encodes a plain JSON value as `BTFSValue` maps, arrays, strings, numbers
/// and Booleans. A point object under a vector member becomes a number array.
pub(crate) fn wire(value: &Value) -> Value {
    let leaf = |class: &str, value: Value| json!({"btType": format!("com.belmonttech.serialize.fsvalue.{class}"), "typeTag": "", "value": value});
    match value {
        Value::Object(map) => leaf(
            "BTFSValueMap",
            Value::Array(
                map.iter()
                    .map(|(key, item)| {
                        let item = match item.as_object() {
                            Some(point)
                                if VECTORS.contains(&key.as_str())
                                    && ["x", "y", "z"].iter().all(|k| point.contains_key(*k)) =>
                            {
                                wire(&json!([point["x"], point["y"], point["z"]]))
                            }
                            _ => wire(item),
                        };
                        json!({"btType": "BTFSValueMapEntry-2077", "key": wire(&json!(key)), "value": item})
                    })
                    .collect(),
            ),
        ),
        Value::Array(items) => leaf("BTFSValueArray", items.iter().map(wire).collect()),
        Value::String(_) => leaf("BTFSValueString", value.clone()),
        Value::Number(_) => leaf("BTFSValueNumber", value.clone()),
        Value::Bool(_) => leaf("BTFSValueBoolean", value.clone()),
        Value::Null => unreachable!("a final-state reply has no null"),
    }
}

/// A reply for the document microversion `mid` holding the bodies of a
/// rollback response and the entity IDs each feature created.
pub(crate) fn reply(snapshot: &Value, mid: &str, created: &Value) -> Value {
    let bodies: Vec<Value> = snapshot["bodies"]
        .as_array()
        .unwrap()
        .iter()
        .map(|body| {
            let mut body = body.clone();
            body.as_object_mut()
                .unwrap()
                .retain(|key, _| matches!(key.as_str(), "id" | "faces" | "edges" | "vertices"));
            body
        })
        .collect();
    json!({"btType": "BTFeatureScriptEvalResponse-1859", "sourceMicroversion": mid,
        "result": wire(&json!({"bodies": bodies, "created": created}))})
}
