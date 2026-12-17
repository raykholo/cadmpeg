// SPDX-License-Identifier: Apache-2.0
use super::review::{edit, members};
use serde_json::Value;

pub(crate) fn repeated() -> Vec<u8> {
    edit(&super::fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            let features = value["features"].as_array_mut().unwrap();
            let mut copy = features[1].clone();
            copy["name"] = Value::from("Repeated record");
            features.insert(2, copy);
        }
    })
}

pub(crate) fn repeated_identical() -> Vec<u8> {
    edit(&super::fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            let features = value["features"].as_array_mut().unwrap();
            features.insert(2, features[1].clone());
        }
    })
}

pub(crate) fn malformed_scope() -> Vec<u8> {
    edit(&super::fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][1]["parameters"]
                .as_array_mut()
                .unwrap()
                .push(cadmpeg_core::json!({"parameterId":"booleanScope","queries":"body"}));
        }
    })
}

pub(crate) fn unreadable_step() -> Vec<u8> {
    members(&super::fixture("plate-fillet"), |members| {
        for (path, bytes) in members.iter_mut() {
            if path.ends_with("export.step") {
                *bytes = b"invalid STEP".to_vec();
            }
        }
    })
}

pub(crate) fn created_body_after_modification() -> Vec<u8> {
    let bytes = edit(&super::fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            let mut modifier = value["features"][1].clone();
            modifier["featureId"] = Value::String("modifier".into());
            modifier["name"] = Value::String("modifier".into());
            super::review::parameter(&mut modifier, "operationType")["value"] =
                Value::String("ADD".into());
            let mut consumer = modifier.clone();
            consumer["featureId"] = Value::String("consumer".into());
            consumer["name"] = Value::String("consumer".into());
            let parameters = consumer["parameters"].as_array_mut().unwrap();
            parameters.push(cadmpeg_core::json!({"parameterId":"defaultScope","value":false}));
            parameters.push(
                cadmpeg_core::json!({"parameterId":"booleanScope","queries":[{
                    "operationId":["Plate.opExtrude"],"historyType":"CREATION",
                    "entityType":"BODY","deterministicIds":["modified-body"]
                }]}),
            );
            let features = value["features"].as_array_mut().unwrap();
            features.truncate(2);
            features.push(modifier);
            features.push(consumer);
            value["rollbackIndex"] = cadmpeg_core::json!(4);
        }
    });
    members(&bytes, |members| {
        let prefix = "partstudios/studio/bodydetails/";
        let mut after: Value =
            serde_json::from_slice(&members[&format!("{prefix}2.json")]).unwrap();
        after["bodies"][0]["id"] = Value::String("modified-body".into());
        members.insert(
            format!("{prefix}3.json"),
            serde_json::to_vec(&after).unwrap(),
        );
        members.insert(format!("{prefix}index.json"), b"[2,3]".to_vec());
    })
}
