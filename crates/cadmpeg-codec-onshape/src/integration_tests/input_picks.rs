// SPDX-License-Identifier: Apache-2.0
//! A pick of a feature states the entity of the input state that its id names.
use crate::reader::id;
use crate::test_support::{fixture, review};
use cadmpeg_core::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

/// The plate fixture with its last step replaced by a `kind` feature. Its
/// input state holds the body `block` with the faces `cap` and `floor` and the
/// edges `upright` and `other`.
fn bundle(kind: &str, parameters: &Value) -> Vec<u8> {
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/bodydetails/2.json") {
            let body = &mut value["bodies"][0];
            body["id"] = json!("block");
            let mut other = body["edges"][0].clone();
            other["id"] = json!("other");
            body["edges"].as_array_mut().unwrap().push(other);
            body["faces"] = json!([
                {"id": "cap", "loops": [], "surface": {"type": "PLANE",
                    "origin": {"x": 0.0, "y": 0.0, "z": 0.002},
                    "normal": {"x": 0.0, "y": 0.0, "z": 1.0}}},
                {"id": "floor", "loops": [], "surface": {"type": "PLANE",
                    "origin": {"x": 0.0, "y": 0.0, "z": 0.0},
                    "normal": {"x": 0.0, "y": 0.0, "z": -1.0}}}
            ]);
        }
        if path.ends_with("/features.json") {
            value["features"][2]["featureType"] = json!(kind);
            value["features"][2]["parameters"] = parameters.clone();
        }
    })
}

fn query(key: &str, ids: &[&str]) -> Value {
    json!({"parameterId": key, "queries": [
        {"btType": "BTMIndividualQuery-138", "deterministicIds": ids}]})
}

/// An extrude of the base sketch with the rows `more`.
fn extrude(operation: &str, more: &[Value]) -> Value {
    let mut rows = vec![
        json!({"parameterId": "bodyType", "value": "SOLID"}),
        json!({"parameterId": "operationType", "value": operation}),
        json!({"parameterId": "entities", "queries": [
            {"btType": "BTMIndividualSketchRegionQuery-140", "featureId": "Base sketch"}]}),
        json!({"parameterId": "endBound", "value": "BLIND"}),
        json!({"parameterId": "depth", "expression": "2 mm"}),
    ];
    rows.extend_from_slice(more);
    Value::Array(rows)
}

fn thicken(face: &str) -> Value {
    json!([
        query("entities", &[face]),
        {"parameterId": "midplane", "value": true},
        {"parameterId": "keepTools", "value": false},
        {"parameterId": "thickness", "expression": "6 mm"},
        {"parameterId": "operationType", "value": "NEW"}
    ])
}

fn delete(body: &str) -> Value {
    json!([
        query("entities", &[body]),
        {"parameterId": "compositePartOption", "value": "DELETE"},
        {"parameterId": "nonCompositeEntities", "queries": []}
    ])
}

fn extend(edge: &str) -> Value {
    json!([
        query("entities", &[edge]),
        {"parameterId": "endCondition", "value": "BLIND"},
        {"parameterId": "extendDistance", "expression": "3 mm"},
        {"parameterId": "oppositeDirection", "value": false},
        {"parameterId": "maintainCurvature", "value": false},
        {"parameterId": "tangentPropagation", "value": true}
    ])
}

/// Every native pick in `value` that the id `native` names.
fn picks(value: &Value, native: &str) -> Vec<Value> {
    let mut found = Vec::new();
    match value {
        Value::Array(rows) => {
            for row in rows {
                found.extend(picks(row, native));
            }
        }
        Value::Object(members) => {
            if value["target"]["kind"] == "native" && value["native"]["value"]["value"] == native {
                found.push(value.clone());
            }
            for member in members.values() {
                found.extend(picks(member, native));
            }
        }
        _ => {}
    }
    found
}

fn feature_picks(result: &DecodeResult, native: &str) -> Vec<Value> {
    picks(
        &review::design_operation(result.ir(), "Corner round"),
        native,
    )
}

/// Decodes `kind` and checks that the `count` picks of `native` all state the
/// input entity of the kind `entity`.
fn assert_resolved(kind: &str, parameters: &Value, entity: &str, native: &str, count: usize) {
    let result = review::decode(&bundle(kind, parameters));
    let found = feature_picks(&result, native);
    assert_eq!(found.len(), count, "{kind} {native}: {found:?}");
    for pick in &found {
        assert_eq!(
            pick["resolved"],
            json!([{"kind": entity, "value": id(entity, native)}]),
            "{kind} {native}: {pick}"
        );
    }
    review::validate(result);
}

#[test]
fn face_operands_state_the_input_face() {
    let start = extrude(
        "NEW",
        &[
            json!({"parameterId": "startOffset", "value": true}),
            json!({"parameterId": "startOffsetBound", "value": "ENTITY"}),
            query("startOffsetEntity", &["cap"]),
        ],
    );
    assert_resolved("extrude", &start, "face", "cap", 1);
    assert_resolved("thicken", &thicken("cap"), "face", "cap", 1);
    let mirror = json!([
        query("faces", &["floor"]),
        query("mirrorPlane", &["cap"]),
        {"parameterId": "patternType", "value": "FACE"},
        {"parameterId": "operationType", "value": "NEW"}
    ]);
    assert_resolved("mirror", &mirror, "face", "floor", 1);
    assert_resolved("mirror", &mirror, "face", "cap", 1);
}

#[test]
fn edge_operands_state_the_input_edge() {
    let mut fillet = json!([
        query("entities", &["upright"]),
        {"parameterId": "radius", "expression": "1 mm"},
        {"parameterId": "crossSection", "value": "CIRCULAR"}
    ]);
    assert_resolved("fillet", &fillet, "edge", "upright", 1);
    fillet
        .as_array_mut()
        .unwrap()
        .push(json!({"parameterId": "tangentPropagation", "value": true}));
    assert_resolved("fillet", &fillet, "edge", "upright", 1);
    // The set and the stored seed order each pick both edges.
    let chamfer = json!([
        query("entities", &["upright", "other"]),
        {"parameterId": "chamferType", "value": "EQUAL_OFFSETS"},
        {"parameterId": "width", "expression": "1 mm"}
    ]);
    assert_resolved("chamfer", &chamfer, "edge", "upright", 2);
    assert_resolved("chamfer", &chamfer, "edge", "other", 2);
    let pattern = json!([
        query("entities", &["cap"]),
        query("axis", &["upright"]),
        {"parameterId": "patternType", "value": "FACE"},
        {"parameterId": "angle", "expression": "30 deg"},
        {"parameterId": "instanceCount", "expression": "4"},
        {"parameterId": "equalSpace", "value": false}
    ]);
    assert_resolved("circularPattern", &pattern, "edge", "upright", 1);
}

#[test]
fn a_fillet_seed_states_the_input_face() {
    let fillet = json!([
        query("entities", &["cap"]),
        {"parameterId": "radius", "expression": "1 mm"},
        {"parameterId": "crossSection", "value": "CIRCULAR"}
    ]);
    assert_resolved("fillet", &fillet, "face", "cap", 1);
}

#[test]
fn body_operands_state_the_input_body() {
    assert_resolved("deleteBodies", &delete("block"), "body", "block", 1);
    let cut = extrude(
        "REMOVE",
        &[
            json!({"parameterId": "defaultScope", "value": false}),
            query("booleanScope", &["block"]),
        ],
    );
    assert_resolved("extrude", &cut, "body", "block", 1);
}

#[test]
fn an_id_that_names_no_input_entity_of_the_operand_kind_stays_as_it_was() {
    for (kind, parameters, native) in [
        ("thicken", thicken("absent"), "absent"),
        ("thicken", thicken("block"), "block"),
        ("thicken", thicken("upright"), "upright"),
        ("deleteBodies", delete("absent"), "absent"),
        ("deleteBodies", delete("cap"), "cap"),
        ("extendSurface", extend("absent"), "absent"),
        ("extendSurface", extend("cap"), "cap"),
    ] {
        let result = review::decode(&bundle(kind, &parameters));
        let found = feature_picks(&result, native);
        assert_eq!(found.len(), 1, "{kind} {native}: {found:?}");
        assert!(
            found[0].get("resolved").is_none(),
            "{kind} {native}: {found:?}"
        );
        review::validate(result);
    }
}

#[test]
fn a_plane_states_its_input_faces_only_before_the_current_state() {
    let plane = json!([
        {"parameterId": "cplaneType", "value": "MID_PLANE"},
        query("entities", &["cap", "floor"])
    ]);
    // A plane keeps the state, so the input of a last plane is the current state.
    let last = review::decode(&bundle("cPlane", &plane));
    let followed = review::decode(&review::edit(&bundle("cPlane", &plane), |path, value| {
        if path.ends_with("/features.json") {
            value["features"].as_array_mut().unwrap().push(json!({
                "featureId": "Later", "featureType": "deleteBodies", "name": "Later",
                "parameters": delete("block")
            }));
            value["rollbackIndex"] = json!(4);
        }
    }));
    for (result, resolves) in [(last, false), (followed, true)] {
        for native in ["cap", "floor"] {
            let found = feature_picks(&result, native);
            assert_eq!(found.len(), 1, "{native}: {found:?}");
            let expected = resolves.then(|| json!([{"kind": "face", "value": id("face", native)}]));
            assert_eq!(found[0].get("resolved"), expected.as_ref(), "{native}");
        }
        review::validate(result);
    }
}

/// The faces in the input state of a refold are flat, and a bend is not.
#[test]
fn a_refold_keeps_its_bends_native() {
    let result = review::decode(&bundle(
        "sheetMetalRefold",
        &json!([query("toRefold", &["cap"])]),
    ));
    let found = feature_picks(&result, "cap");
    assert_eq!(found.len(), 1, "{found:?}");
    assert!(found[0].get("resolved").is_none(), "{found:?}");
}
