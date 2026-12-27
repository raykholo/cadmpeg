// SPDX-License-Identifier: Apache-2.0
//! An extrude that starts on the plane of an edge of an earlier body.
#![allow(clippy::indexing_slicing, clippy::panic)]
use cadmpeg_core::json;
use serde_json::Value;

use crate::test_support::fixture;
use crate::test_support::review::{decode, design_operation, validate};

use super::bundle::changed;

/// A full circle about the Z axis at height `z`, in metres.
fn circle(id: &str, z: f64) -> Value {
    let at = |x: f64| json!({"x":x,"y":0.0,"z":z});
    let along = json!({"x":0.0,"y":1.0,"z":0.0});
    json!({"id":id, "vertices":[],
        "curve":{"type":"CIRCLE","origin":{"x":0.0,"y":0.0,"z":z},
            "normal":{"x":0.0,"y":0.0,"z":1.0},"radius":0.002},
        "geometry":{"startPoint":at(0.002),"midPoint":at(-0.002),"endPoint":at(0.002),
            "startVector":along,"endVector":along}})
}

/// The plate with a second extrude in place of the fillet, started on `ids`.
fn started_on(ids: &[&str]) -> cadmpeg_ir::codec::DecodeResult {
    decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            let edges = value["bodies"][0]["edges"].as_array_mut().unwrap();
            edges.push(circle("low", 0.003));
            edges.push(circle("high", 0.004));
        }
        if path.ends_with("features.json") {
            let mut raised = value["features"][1].clone();
            raised["featureId"] = json!("Raised");
            let parameters = raised["parameters"].as_array_mut().unwrap();
            parameters.push(json!({"parameterId":"startOffset","value":true}));
            parameters.push(json!({"parameterId":"startOffsetBound","value":"ENTITY"}));
            parameters.push(json!({"parameterId":"startOffsetEntity","queries":[{
                "btType":"BTMIndividualQuery-138",
                "deterministicIds":ids,
                "queryString":"query = makeQuery(id + \"Plate.opExtrude\", \"SWEPT_EDGE\", EntityType.EDGE, {});"
            }]}));
            value["features"][2] = raised;
        }
    }))
}

fn assumed(result: &cadmpeg_ir::codec::DecodeResult) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/extrude.start-edge-assumed")
}

#[test]
fn a_start_on_an_edge_states_the_point_of_the_first_stored_edge() {
    for (ids, several) in [(&["low"][..], false), (&["low", "high"][..], true)] {
        let result = started_on(ids);
        let operation = design_operation(result.ir(), "Raised");
        assert_eq!(operation["kind"], "extrude", "{:?}", result.report().losses);
        let origin = &operation["value"]["origin"];
        assert_eq!(origin["kind"], "point", "{origin}");
        let input = &origin["value"]["inputs"][0];
        assert_eq!(input["role"]["relation"]["kind"], "coincident", "{origin}");
        let picks = &input["reference"]["value"]["picks"]["value"];
        assert_eq!(picks.as_array().map(Vec::len), Some(1), "{origin}");
        assert_eq!(picks[0]["native"]["value"]["value"], "low", "{origin}");
        assert_eq!(assumed(&result), several, "{ids:?}");
        validate(result);
    }
}

#[test]
fn a_start_on_an_edge_that_crosses_the_profile_plane_refuses() {
    let result = started_on(&["upright"]);
    let operation = design_operation(result.ir(), "Raised");
    assert_ne!(operation["kind"], "extrude", "{operation}");
    assert!(
        result.report().losses.iter().any(|loss| loss
            .message
            .contains("does not lie on a plane parallel to the profile")),
        "{:?}",
        result.report().losses
    );
}
