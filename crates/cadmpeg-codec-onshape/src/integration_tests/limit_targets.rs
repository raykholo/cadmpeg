// SPDX-License-Identifier: Apache-2.0
//! An extrude limit states the face or body of its input state that it ends on.
use crate::test_support::{fixture, review};
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

/// The plate fixture with its last step replaced by an extrude that ends on `id`.
fn limited_bundle(bound: &str, key: &str, id: &str, edit: impl Fn(&mut Value)) -> Vec<u8> {
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/bodydetails/2.json") {
            value["bodies"][0]["id"] = json!("block");
            value["bodies"][0]["faces"] = json!([{
                "id": "wall",
                "surface": {"type": "CYLINDER", "origin": {"x": 0, "y": 0, "z": 0.002},
                    "axis": {"x": 0.0, "y": 0.0, "z": 1.0}, "radius": 0.004},
                "loops": [{"coedges": [{"edgeId": "upright"}]}]
            }]);
            edit(value);
        }
        if path.ends_with("/features.json") {
            let mut extrude = value["features"][1].clone();
            extrude["featureId"] = value["features"][2]["featureId"].clone();
            extrude["name"] = value["features"][2]["name"].clone();
            let parameters = extrude["parameters"].as_array_mut().unwrap();
            for parameter in parameters.iter_mut() {
                if parameter["parameterId"] == "endBound" {
                    parameter["value"] = json!(bound);
                }
            }
            parameters.push(json!({"parameterId": key, "queries": [
                {"btType": "BTMIndividualQuery-138", "deterministicIds": [id]}]}));
            value["features"][2] = extrude;
        }
    })
}

/// The one pick of the end limit of the extrude `Corner round`.
fn end_pick(result: &cadmpeg_ir::codec::DecodeResult) -> Value {
    let operation = review::design_operation(result.ir(), "Corner round");
    let end = &operation["value"]["span"]["end"];
    assert_eq!(end["kind"], "to_geometry", "{operation}");
    end["value"]["target"]["picks"]["value"][0].clone()
}

#[test]
fn a_limit_face_resolves_in_the_input_state() {
    let result = review::decode(&limited_bundle(
        "UP_TO_SURFACE",
        "endBoundEntityFace",
        "wall",
        |_| {},
    ));
    assert_eq!(
        end_pick(&result)["resolved"],
        json!([{"kind": "face", "value": "onshape:model:face#wall"}])
    );
    review::validate(result);
}

#[test]
fn a_limit_body_resolves_in_the_input_state() {
    let result = review::decode(&limited_bundle(
        "UP_TO_BODY",
        "endBoundEntityBody",
        "block",
        |_| {},
    ));
    assert_eq!(
        end_pick(&result)["resolved"],
        json!([{"kind": "body", "value": "onshape:model:body#block"}])
    );
    review::validate(result);
}

#[test]
fn a_limit_id_that_names_no_entity_of_its_kind_stays_unresolved() {
    for (bound, key, id) in [
        ("UP_TO_SURFACE", "endBoundEntityFace", "absent"),
        ("UP_TO_SURFACE", "endBoundEntityFace", "block"),
        ("UP_TO_BODY", "endBoundEntityBody", "wall"),
    ] {
        let result = review::decode(&limited_bundle(bound, key, id, |_| {}));
        let pick = end_pick(&result);
        assert_eq!(pick["native"]["value"]["value"], id, "{pick}");
        assert!(pick.get("resolved").is_none(), "{bound} {id}: {pick}");
    }
}

#[test]
fn a_limit_does_not_resolve_from_an_unreadable_input_evaluation() {
    let result = review::decode(&limited_bundle(
        "UP_TO_SURFACE",
        "endBoundEntityFace",
        "wall",
        |state| state["bodies"][0]["vertices"] = json!([{"id": "invalid-point"}]),
    ));
    assert!(end_pick(&result).get("resolved").is_none());
}
