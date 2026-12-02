// SPDX-License-Identifier: Apache-2.0
//! A batched final-state reply stands in for an absent rollback snapshot.
use crate::test_support::final_state::reply;
use crate::test_support::fixture;
use crate::test_support::review::{decode, members, validate, wire};
use cadmpeg_core::json;
use serde_json::Value;

const SNAPSHOT: &str = "partstudios/studio/bodydetails/2.json";
const INDEX: &str = "partstudios/studio/bodydetails/index.json";
const FINAL: &str = "partstudios/studio/final-state.json";
const MID: &str = "synthetic-microversion";

fn kind(wire: &Value) -> &Value {
    &wire["design"]["features"][2]["definition"]["operation"]["kind"]
}

fn without_snapshot(edit: impl FnOnce(&mut Value)) -> Vec<u8> {
    members(&fixture("plate-fillet"), |members| {
        let snapshot: Value =
            cadmpeg_core::serde_erase::json::from_slice(&members.remove(SNAPSHOT).unwrap())
                .unwrap();
        members.insert(INDEX.into(), b"[]".to_vec());
        let mut state = reply(&snapshot, MID, &json!({"Plate": ["upright"]}));
        edit(&mut state);
        members.insert(
            FINAL.into(),
            cadmpeg_core::serde_erase::json::to_vec(&state).unwrap(),
        );
    })
}

fn losses(result: &cadmpeg_ir::codec::DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.to_string() == code)
        .count()
}

#[test]
fn a_final_state_reply_resolves_a_fillet_like_its_snapshot() {
    let stored = decode(&fixture("plate-fillet"));
    let stored_wire = wire(&stored);
    assert_eq!(kind(&stored_wire), "fillet");
    let result = decode(&without_snapshot(|_| ()));
    let result_wire = wire(&result);
    assert_eq!(kind(&result_wire), "fillet", "{:?}", result.report().losses);
    assert_eq!(
        result_wire["design"]["features"][2]["definition"]["operation"],
        stored_wire["design"]["features"][2]["definition"]["operation"]
    );
    assert_eq!(
        losses(&result, "onshape/snapshot.final-state-missing-id"),
        0
    );
    validate(result);
}

#[test]
fn a_selected_id_absent_from_the_final_state_refuses_the_feature() {
    let bytes = without_snapshot(|state| {
        let text = cadmpeg_core::serde_erase::json::to_string(state)
            .unwrap()
            .replace("upright", "other");
        *state = cadmpeg_core::serde_erase::json::from_slice(text.as_bytes()).unwrap();
    });
    let result = decode(&bytes);
    assert_eq!(kind(&wire(&result)), "unresolved");
    assert_eq!(
        losses(&result, "onshape/snapshot.final-state-missing-id"),
        1
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/history.not-supported"));
    validate(result);
}

#[test]
fn no_snapshot_and_no_final_state_member_keeps_the_missing_snapshot_refusal() {
    let bytes = members(&fixture("plate-fillet"), |members| {
        members.remove(SNAPSHOT);
        members.insert(INDEX.into(), b"[]".to_vec());
    });
    let result = decode(&bytes);
    assert_eq!(kind(&wire(&result)), "unresolved");
    assert_eq!(
        losses(&result, "onshape/snapshot.final-state-missing-id"),
        0
    );
    assert!(result.report().losses.iter().any(|loss| loss
        .message
        .contains("bodydetails for rollback index 2 is missing")));
    validate(result);
}

#[test]
fn a_snapshot_wins_over_a_final_state_reply() {
    let bytes = members(&fixture("plate-fillet"), |members| {
        let snapshot: Value =
            cadmpeg_core::serde_erase::json::from_slice(&members[SNAPSHOT]).unwrap();
        let mut state = reply(&snapshot, MID, &json!({"Plate": ["upright"]}));
        state["result"] = json!(null);
        members.insert(
            FINAL.into(),
            cadmpeg_core::serde_erase::json::to_vec(&state).unwrap(),
        );
    });
    let result = decode(&bytes);
    assert_eq!(kind(&wire(&result)), "fillet");
    validate(result);
}

#[test]
fn the_featurescript_final_member_resolves_the_same_reply() {
    let bytes = members(&without_snapshot(|_| ()), |members| {
        let reply = members.remove(FINAL).unwrap();
        members.insert("partstudios/studio/featurescript-final.json".into(), reply);
    });
    let result = decode(&bytes);
    assert_eq!(kind(&wire(&result)), "fillet");
    validate(result);
}

#[test]
fn a_stringified_geometry_reply_keeps_the_feature_unresolved() {
    let bytes = without_snapshot(|state| {
        *state = json!({
            "sourceMicroversion": MID,
            "result": crate::test_support::final_state::wire(&json!({
                "bodies": [{
                    "id": ["body"],
                    "faces": [],
                    "edges": [{"id": ["upright"], "c": "Line", "ends": "tangents"}]
                }],
                "created": {"Plate": ["upright"]}
            }))
        });
    });
    let result = decode(&bytes);
    assert_eq!(kind(&wire(&result)), "unresolved");
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/record.malformed"));
    validate(result);
}
