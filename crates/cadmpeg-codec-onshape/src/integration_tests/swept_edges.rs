// SPDX-License-Identifier: Apache-2.0
//! Edge queries without a deterministic id that name the sketch curves of a swept edge.
#![allow(clippy::indexing_slicing, clippy::panic)]
use std::fmt::Write as _;

use cadmpeg_core::json;
use serde_json::Value;

use crate::test_support::fixture;
use crate::test_support::review::{decode, design_operation, members, validate};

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
        Value::Bool(value) => out.push(if *value { 'T' } else { 'F' }),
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

/// The refusal of the fillet in `result`.
fn fillet_refusal(result: &cadmpeg_ir::codec::DecodeResult) -> String {
    assert!(losses(result, "onshape/history.swept-edge-assumed").is_empty());
    let all: Vec<_> = result
        .report()
        .losses
        .iter()
        .map(|loss| loss.message.clone())
        .collect();
    all.iter()
        .find(|loss| {
            loss.contains("states no deterministic id, and its query string is not evaluated")
        })
        .unwrap_or_else(|| panic!("no refusal in {all:?}"))
        .clone()
}

/// The refusal of the fillet that selects `selected`.
fn refusal(selected: &Value, more: &[Value]) -> String {
    fillet_refusal(&filleted(selected, more, false))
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
fn a_curve_that_ends_on_a_line_selects_the_edge_at_that_end() {
    let bytes = changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["edges"]
                .as_array_mut()
                .unwrap()
                .push(upright("right-front", [0.02, 0.0], [0.0, 0.002]));
        }
        if path.ends_with("features.json") {
            // The right line starts 2 mm before the corner, so the front line ends on it.
            value["features"][0]["entities"][1]["startParam"] = json!(-0.002);
            value["features"][2]["parameters"][0]["queries"] =
                json!([query(&swept(&["line0", "line1"]))]);
        }
    });
    let result = decode(&bytes);
    let operation = design_operation(result.ir(), "Corner round");
    assert_eq!(operation["kind"], "fillet", "{:?}", result.report().losses);
    let picks = &operation["value"]["sets"][0]["edges"]["picks"]["value"];
    assert_eq!(
        picks[0]["native"]["value"]["value"], "right-front",
        "{operation}"
    );
}

#[test]
fn curves_without_a_common_end_refuse() {
    let reason = refusal(&query(&swept(&["line0", "line2"])), &[]);
    assert!(reason.contains("share no end"), "{reason}");
}

/// The edge of the plate extrude over `curves` at its start or its end.
fn capped(curves: &[&str], start: bool) -> Value {
    let mut cap = swept(curves);
    cap["queryType"] = json!("CAP_EDGE");
    cap["isStart"] = json!(start);
    cap
}

/// `edge` as the Boolean of `feature` copies it.
fn copied(edge: &Value, feature: &str) -> Value {
    json!({
        "derivedFrom": edge,
        "entityType": "EDGE",
        "historyType": "CREATION",
        "operationId": [format!("{feature}.boolean.opBoolean")],
        "queryType": "COPY",
    })
}

/// An edge over `line0` from `x` to the end of the line at height `z`, in metres.
fn level(id: &str, x: f64, z: f64) -> Value {
    let at = |x: f64| json!({"x": x, "y": 0.0, "z": z});
    let along = json!({"x": 1.0, "y": 0.0, "z": 0.0});
    json!({"id": id, "vertices": [],
        "curve": {"type": "LINE", "origin": at(x), "direction": along},
        "geometry": {"startPoint": at(x), "midPoint": at(f64::midpoint(x, 0.02)),
            "endPoint": at(0.02), "startVector": along, "endVector": along}})
}

#[test]
fn a_cap_edge_query_selects_the_edge_over_its_curve_at_the_named_end() {
    let edges = [level("bottom", 0.0, 0.0), level("top", 0.0, 0.002)];
    for (start, edge) in [(true, "bottom"), (false, "top")] {
        let cap = capped(&["line0"], start);
        for selected in [cap.clone(), copied(&cap, "Plate")] {
            let result = filleted(&query(&selected), &edges, false);
            let operation = design_operation(result.ir(), "Corner round");
            assert_eq!(operation["kind"], "fillet", "{:?}", result.report().losses);
            let picks = &operation["value"]["sets"][0]["edges"]["picks"]["value"];
            assert_eq!(picks.as_array().map(Vec::len), Some(1), "{operation}");
            assert_eq!(picks[0]["native"]["value"]["value"], edge, "{operation}");
            assert_eq!(
                losses(&result, "onshape/history.swept-edge-assumed").len(),
                1
            );
            validate(result);
        }
    }
}

#[test]
fn a_cap_edge_query_without_one_edge_at_its_end_refuses() {
    let start = query(&capped(&["line0"], true));
    for (edges, count) in [
        (vec![level("top", 0.0, 0.002)], 0),
        (vec![level("bottom", 0.0, 0.0), level("part", 0.01, 0.0)], 2),
    ] {
        let reason = refusal(&start, &edges);
        assert!(
            reason.contains(&format!("{count} input edges of the extrude lie over")),
            "{reason}"
        );
    }
    // An edge on the line of the curve, past its end.
    let mut beside = level("beside", 0.021, 0.0);
    for (key, x) in [
        ("startPoint", 0.021),
        ("midPoint", 0.025),
        ("endPoint", 0.029),
    ] {
        beside["geometry"][key]["x"] = json!(x);
    }
    let reason = refusal(&start, &[beside]);
    assert!(reason.contains("0 input edges of the extrude"), "{reason}");
    // The two curves are not on one line, so no edge lies over both.
    let reason = refusal(
        &query(&capped(&["line0", "line1"], true)),
        &[level("bottom", 0.0, 0.0)],
    );
    assert!(reason.contains("0 input edges of the extrude"), "{reason}");
}

#[test]
fn a_cap_edge_query_of_an_unsettled_form_refuses() {
    let mut unstated = swept(&["line0"]);
    unstated["queryType"] = json!("CAP_EDGE");
    let cap = capped(&["line0"], true);
    for (selected, why) in [
        (unstated, "does not say which end it names"),
        (copied(&cap, "Other"), "is copied by another feature"),
        (capped(&[], true), "names no sketch curve"),
    ] {
        let reason = refusal(&query(&selected), &[level("bottom", 0.0, 0.0)]);
        assert!(reason.contains(why), "{reason}");
    }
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

#[test]
fn curves_that_meet_at_two_corners_refuse() {
    let selected = query(&swept(&["line0", "line2"]));
    let result = decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            // line2 runs back along line0.
            value["features"][0]["entities"][2]["geometry"]["pntY"] = json!(0.0);
            value["features"][2]["parameters"][0]["queries"] = json!([selected.clone()]);
        }
    }));
    let reason = fillet_refusal(&result);
    assert!(reason.contains("meet at two corners"), "{reason}");
}

#[test]
fn a_sketch_with_an_assumed_in_plane_frame_refuses() {
    let selected = query(&swept(&["line3", "line0"]));
    let edited = changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/index.json") {
            *value = json!([3]);
        }
        if path.ends_with("features.json") {
            value["rollbackIndex"] = json!(4);
            let features = value["features"].as_array_mut().unwrap();
            // A sketch on a construction plane without a stored attachment matrix.
            features[0]["parameters"][0]["queries"] = json!([{
                "btType": "BTMIndividualCreatedByQuery-137", "featureId": "Raised"
            }]);
            features[2]["parameters"][0]["queries"] = json!([selected.clone()]);
            features.insert(
                0,
                json!({
                    "btType": "BTMFeature-134", "featureId": "Raised", "name": "Raised",
                    "featureType": "cPlane", "parameters": [
                        {"parameterId": "cplaneType", "value": "OFFSET"},
                        {"parameterId": "entities", "queries": [{
                            "btType": "BTMIndividualCreatedByQuery-137", "featureId": "Top"
                        }]},
                        {"parameterId": "offset", "expression": "7 mm"},
                        {"parameterId": "oppositeDirection", "value": false}
                    ]
                }),
            );
        }
    });
    let bytes = members(&edited, |members| {
        let state = members
            .remove("partstudios/studio/bodydetails/2.json")
            .unwrap();
        members.insert("partstudios/studio/bodydetails/3.json".to_owned(), state);
    });
    let result = decode(&bytes);
    assert!(!losses(&result, "onshape/sketch.plane-assumed").is_empty());
    let reason = fillet_refusal(&result);
    assert!(reason.contains("assumed in-plane frame"), "{reason}");
}

#[test]
fn an_edge_of_a_feature_that_is_not_an_extrude_refuses() {
    let selected = query(&swept(&["line3", "line0"]));
    let result = decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][1]["featureType"] = json!("revolve");
            value["features"][2]["parameters"][0]["queries"] = json!([selected.clone()]);
        }
    }));
    let reason = fillet_refusal(&result);
    assert!(reason.contains("not a standard extrude"), "{reason}");
}
