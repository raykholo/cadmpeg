// SPDX-License-Identifier: Apache-2.0
//! Edge queries without a deterministic id that name the sketch curves of a swept edge.
#![allow(clippy::indexing_slicing, clippy::panic)]
use std::fmt::Write as _;

use cadmpeg_core::json;
use serde_json::Value;

use crate::test_support::fixture;
use crate::test_support::review::{decode, design_operation, validate};

use super::bundle::changed;

/// The compact value stream of `value`.
fn compact(value: &Value) -> String {
    let mut out = String::new();
    match value {
        Value::String(text) => write!(out, "S{:x}${text}", text.len()).unwrap(),
        Value::Array(items) => {
            write!(out, "A{:x}", items.len()).unwrap();
            out.extend(items.iter().map(compact));
        }
        Value::Object(fields) => {
            write!(out, "M{:x}", fields.len()).unwrap();
            for (key, field) in fields {
                out.push_str(&compact(&json!(key)));
                out.push_str(&compact(field));
            }
        }
        other => panic!("{other}"),
    }
    out
}

fn query(value: &Value) -> Value {
    let literal = json!(format!("%{}", compact(value)));
    json!({
        "btType": "BTMIndividualQuery-138",
        "queryStatement": null,
        "deterministicIds": [],
        "queryString": format!("query=qCompressed(1.0,{literal},id);"),
    })
}

fn curve(entity: &str) -> Value {
    json!({
        "entityType": "EDGE",
        "historyType": "CREATION",
        "operationId": ["Base sketch.wireOp"],
        "queryType": "SKETCH_ENTITY",
        "sketchEntityId": entity,
    })
}

/// The edge that the plate extrude sweeps from the corner of `curves`.
fn swept(curves: &[&str]) -> Value {
    json!({
        "disambiguationData": [{
            "disambiguationType": "ORIGINAL_DEPENDENCY",
            "originals": curves.iter().map(|entity| curve(entity)).collect::<Vec<_>>(),
        }],
        "entityType": "EDGE",
        "historyType": "CREATION",
        "operationId": ["Plate.opExtrude"],
        "queryType": "SWEPT_EDGE",
    })
}

/// A vertical edge at the sketch point `(x, y)` from height `low` to height `high`, in metres.
fn upright(id: &str, [x, y]: [f64; 2], [low, high]: [f64; 2]) -> Value {
    let at = |z: f64| json!({"x": x, "y": y, "z": z});
    let along = json!({"x": 0.0, "y": 0.0, "z": 1.0});
    json!({"id": id, "vertices": [],
        "curve": {"type": "LINE", "origin": at(low), "direction": along},
        "geometry": {"startPoint": at(low), "midPoint": at(f64::midpoint(low, high)),
            "endPoint": at(high), "startVector": along, "endVector": along}})
}

/// The filleted plate whose fillet selects `selected`, with `more` edges in its input state.
fn filleted(selected: &Value, more: &[Value], suppressed: bool) -> cadmpeg_ir::codec::DecodeResult {
    decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["edges"]
                .as_array_mut()
                .unwrap()
                .extend(more.iter().cloned());
        }
        if path.ends_with("features.json") {
            let fillet = &mut value["features"][2];
            fillet["parameters"][0]["queries"] = json!([selected]);
            if suppressed {
                fillet["suppressed"] = json!(true);
            }
        }
    }))
}

fn losses(result: &cadmpeg_ir::codec::DecodeResult, code: &str) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.to_string() == code)
        .map(|loss| loss.message.clone())
        .collect()
}

/// The refusal of the fillet that selects `selected`.
fn refusal(selected: &Value, more: &[Value]) -> String {
    let result = filleted(selected, more, false);
    assert!(losses(&result, "onshape/history.swept-edge-assumed").is_empty());
    let all: Vec<_> = result
        .report()
        .losses
        .iter()
        .map(|loss| loss.message.clone())
        .collect();
    all.iter()
        .find(|loss| loss.contains("a query of entities states no deterministic id"))
        .unwrap_or_else(|| panic!("no refusal in {all:?}"))
        .clone()
}

#[test]
fn two_curves_select_the_edge_that_their_corner_sweeps_to() {
    let others = [
        upright("right-front", [0.02, 0.0], [0.0, 0.002]),
        upright("right-back", [0.02, 0.01], [0.0, 0.002]),
    ];
    for (curves, edge) in [
        (["line3", "line0"], "upright"),
        (["line0", "line1"], "right-front"),
        (["line2", "line1"], "right-back"),
    ] {
        for suppressed in [false, true] {
            let result = filleted(&query(&swept(&curves)), &others, suppressed);
            let operation = design_operation(result.ir(), "Corner round");
            assert_eq!(operation["kind"], "fillet", "{:?}", result.report().losses);
            let picks = &operation["value"]["sets"][0]["edges"]["picks"]["value"];
            assert_eq!(picks.as_array().map(Vec::len), Some(1), "{operation}");
            assert_eq!(picks[0]["native"]["value"]["value"], edge, "{operation}");
            let assumed = losses(&result, "onshape/history.swept-edge-assumed");
            assert_eq!(assumed.len(), 1, "{assumed:?}");
            assert!(assumed[0].contains("entities"), "{assumed:?}");
            assert!(
                losses(&result, "onshape/history.not-supported").is_empty(),
                "{:?}",
                result.report().losses
            );
            validate(result);
        }
    }
}

#[test]
fn two_edges_on_the_swept_line_refuse() {
    let above = upright("above", [0.0, 0.0], [0.003, 0.004]);
    let reason = refusal(&query(&swept(&["line3", "line0"])), &[above]);
    assert!(reason.contains("2 input edges lie where"), "{reason}");
}

#[test]
fn a_corner_without_a_stored_edge_refuses() {
    let reason = refusal(&query(&swept(&["line1", "line2"])), &[]);
    assert!(reason.contains("no input edge lies where"), "{reason}");
}

#[test]
fn curves_without_a_common_end_refuse() {
    let reason = refusal(&query(&swept(&["line0", "line2"])), &[]);
    assert!(reason.contains("share no end"), "{reason}");
}

// `line3` and a construction line between the same two points sweep two edges. The state holds
// one of them, which does not state the edge that the query means.
#[test]
fn curves_that_share_both_ends_refuse() {
    let selected = query(&swept(&["line3", "chord"]));
    let result = decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            let entities = value["features"][0]["entities"].as_array_mut().unwrap();
            let mut chord = entities
                .iter()
                .find(|entity| entity["entityId"] == "line3")
                .unwrap()
                .clone();
            chord["entityId"] = json!("chord");
            chord["isConstruction"] = json!(true);
            for key in ["startPointId", "endPointId"] {
                chord.as_object_mut().unwrap().remove(key);
            }
            entities.push(chord);
            value["features"][2]["parameters"][0]["queries"] = json!([selected]);
        }
    }));
    assert!(losses(&result, "onshape/history.swept-edge-assumed").is_empty());
    assert!(
        result
            .report()
            .losses
            .iter()
            .any(|loss| loss.message.contains("share both ends")),
        "{:?}",
        result.report().losses
    );
}

#[test]
fn a_cap_edge_query_refuses_by_its_form() {
    let mut cap = swept(&["line0", "line1"]);
    cap["queryType"] = json!("CAP_EDGE");
    let reason = refusal(&query(&cap), &[]);
    assert!(reason.contains("the CAP_EDGE query form"), "{reason}");
}

#[test]
fn an_unknown_form_refuses_by_its_name() {
    let mut unknown = swept(&["line3", "line0"]);
    unknown["queryType"] = json!("UNKNOWN_EDGE");
    let reason = refusal(&query(&unknown), &[]);
    assert!(reason.contains("the UNKNOWN_EDGE query form"), "{reason}");

    let mut text = query(&unknown);
    text["queryString"] = json!("query = qUnknown(id + \"Plate\");");
    let reason = refusal(&text, &[]);
    assert!(reason.contains("the qUnknown query form"), "{reason}");
}

#[test]
fn a_swept_edge_with_an_unsettled_field_or_original_refuses() {
    let mut extra = swept(&["line3", "line0"]);
    extra["isStart"] = json!("yes");
    let reason = refusal(&query(&extra), &[]);
    assert!(reason.contains("stores the field isStart"), "{reason}");

    let reason = refusal(&query(&swept(&["line3"])), &[]);
    assert!(
        reason.contains("does not name two sketch curves"),
        "{reason}"
    );
}
