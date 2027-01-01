// SPDX-License-Identifier: Apache-2.0
//! Body queries without a deterministic id that name the feature that made the body.
#![allow(clippy::indexing_slicing)]
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

use crate::loss::OnshapeLossCode;
use crate::reader::id;
use crate::test_support::fixture;
use crate::test_support::regions::query_string;
use crate::test_support::review::{decode, design_operation, members, validate};

/// A ring revolve between the states `before` and `after`, and a pattern of the body that
/// `operation` made about the axis line of the ring sketch.
fn pattern(before: &[&str], after: &[&str], kind: &str, operation: &str) -> Vec<u8> {
    let axis = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
        "operationId":["Ring sketch.wireOp"],"sketchEntityId":"axis"});
    let body = json!({"entityType":"BODY","historyType":"CREATION","queryType":kind,
        "operationId":[operation],"disambiguationData":[{
            "disambiguationType":"ORIGINAL_DEPENDENCY","originals":[axis.clone()]}]});
    let picked = |query: &Value| {
        json!([{"btType":"BTMIndividualQuery-138","deterministicIds":[],
        "queryString":query_string(query)}])
    };
    members(&fixture("revolve"), |members| {
        let folder = "partstudios/studio";
        let first = format!("{folder}/bodydetails/1.json");
        let stored: Value = json::from_slice(&members[&first]).unwrap();
        for (at, ids) in [(1, before), (2, after)] {
            let mut state = stored.clone();
            state["bodies"] = ids
                .iter()
                .map(|id| {
                    let mut body = stored["bodies"][0].clone();
                    body["id"] = json!(id);
                    body["edges"][0]["id"] = json!(format!("{id}-edge"));
                    body
                })
                .collect();
            members.insert(
                format!("{folder}/bodydetails/{at}.json"),
                json::to_vec(&state).unwrap(),
            );
        }
        members.insert(
            format!("{folder}/bodydetails/index.json"),
            json::to_vec(&json!([1, 2])).unwrap(),
        );
        let path = format!("{folder}/features.json");
        let mut history: Value = json::from_slice(&members[&path]).unwrap();
        history["features"].as_array_mut().unwrap().push(json!({
        "btType":"BTMFeature-134","featureId":"Pattern","name":"Pattern",
        "featureType":"circularPattern","parameters":[
            {"parameterId":"patternType","value":"PART"},
            {"parameterId":"operationType","value":"NEW"},
            {"parameterId":"entities","queries":picked(&body)},
            {"parameterId":"axis","queries":picked(&axis)},
            {"parameterId":"angle","expression":"90 deg"},
            {"parameterId":"equalSpace","value":true},
            {"parameterId":"instanceCount","expression":"2"}
        ]}));
        history["rollbackIndex"] = json!(3);
        members.insert(path, json::to_vec(&history).unwrap());
    })
}

#[test]
fn a_query_takes_the_one_body_that_the_feature_it_names_made() {
    let none: &[&str] = &[];
    for (case, before, after, kind, operation, expected) in [
        (
            "one",
            none,
            &["body"][..],
            "SWEPT_BODY",
            "Ring.opRevolve",
            Some("body"),
        ),
        (
            "beside",
            &["old"],
            &["old", "body"],
            "SWEPT_BODY",
            "Ring.opRevolve",
            Some("body"),
        ),
        (
            "two",
            none,
            &["body", "twin"],
            "SWEPT_BODY",
            "Ring.opRevolve",
            None,
        ),
        (
            "no new body",
            &["body"],
            &["body"],
            "SWEPT_BODY",
            "Ring.opRevolve",
            None,
        ),
        (
            "other query",
            none,
            &["body"],
            "CAP_BODY",
            "Ring.opRevolve",
            None,
        ),
        (
            "no such feature",
            none,
            &["body"],
            "SWEPT_BODY",
            "Rim.opRevolve",
            None,
        ),
    ] {
        let result = decode(&pattern(before, after, kind, operation));
        let losses = &result.report().losses;
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::MadeBodyAssumed.matches(loss));
        assert_eq!(charged, expected.is_some(), "{case}: {losses:?}");
        let operation = design_operation(result.ir(), "Pattern");
        assert_eq!(operation["kind"] == "pattern", expected.is_some(), "{case}");
        if let Some(expected) = expected {
            let bodies = &operation["value"]["seeds"]["value"]["bodies"]["picks"]["value"];
            assert_eq!(
                bodies[0]["native"]["value"]["value"], expected,
                "{case}: {operation}"
            );
        }
        validate(result);
    }
}

#[test]
fn a_circular_pattern_turns_about_a_sketch_line() {
    let result = decode(&pattern(&[], &["body"], "SWEPT_BODY", "Ring.opRevolve"));
    let operation = design_operation(result.ir(), "Pattern");
    let axis = &operation["value"]["layout"]["value"]["axis"];
    assert_eq!(
        axis["inputs"][0]["reference"]["value"]["picks"]["value"][0]["target"],
        json!({"kind":"sketch_entity","value":id("entity", "Ring sketch/axis")}),
        "{operation}"
    );
    assert_eq!(
        axis["resolved"]["direction"],
        json!({"x":0.0,"y":1.0,"z":0.0})
    );
    validate(result);
}
