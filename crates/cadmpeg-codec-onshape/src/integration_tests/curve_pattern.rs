// SPDX-License-Identifier: Apache-2.0
//! Curve patterns: instances along sketch curves or body edges.
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use crate::test_support::{fixture, review};

const DIRECTION: &str = "onshape/pattern.path-direction-assumed";

fn sketch_edge(entity: &str) -> Value {
    let mut query = json!({});
    super::projection::replace_query(
        &mut query,
        &json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
            "operationId":["path-sketch.wireOp"],"sketchEntityId":entity}),
    );
    query
}

fn edge(id: &str) -> Value {
    json!({"deterministicIds":[id]})
}

fn line(id: &str, from: [f64; 3], to: [f64; 3]) -> Value {
    let point = |at: [f64; 3]| json!({"x":at[0],"y":at[1],"z":at[2]});
    let direction = point([to[0] - from[0], to[1] - from[1], to[2] - from[2]]);
    let middle = point(std::array::from_fn(|i| f64::midpoint(from[i], to[i])));
    json!({"id":id,"curve":{"type":"LINE","direction":direction,"origin":point(from)},
        "geometry":{"startPoint":point(from),"midPoint":middle,"endPoint":point(to)}})
}

/// The parameters of a part pattern of eight instances 8 mm apart along `path`.
fn parameters(path: &[Value]) -> Vec<Value> {
    vec![
        json!({"parameterId":"patternType","value":"PART"}),
        json!({"parameterId":"operationType","value":"NEW"}),
        json!({"parameterId":"entities","queries":[{"deterministicIds":["seed"]}]}),
        json!({"parameterId":"edges","queries":path}),
        json!({"parameterId":"spacingType","value":"DISTANCE"}),
        json!({"parameterId":"distance","expression":"8 mm"}),
        json!({"parameterId":"instanceCount","expression":"8"}),
        json!({"parameterId":"orientationType","value":"DEFAULT"}),
        json!({"parameterId":"lockedFaces","queries":[]}),
        json!({"parameterId":"skipInstances","value":false}),
        json!({"parameterId":"skippedInstances","items":[]}),
    ]
}

fn set(parameters: &mut Vec<Value>, row: Value) {
    parameters.retain(|known| known["parameterId"] != row["parameterId"]);
    parameters.push(row);
}

/// A base sketch, a path sketch, optionally the base extrude, and the pattern.
/// The state before a pattern without the extrude holds the body edges
/// `body_edges`.
fn decode(parameters: &[Value], extrude: bool, body_edges: &[Value]) -> DecodeResult {
    let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["edges"] = json!(body_edges);
        }
        if !path.ends_with("/features.json") {
            return;
        }
        let mut path_sketch = value["features"][0].clone();
        path_sketch["featureId"] = json!("path-sketch");
        path_sketch["name"] = json!("Path sketch");
        path_sketch["constraints"] = json!([]);
        path_sketch["entities"] = json!([
            {"btType":"BTMSketchCurveSegment-155","entityId":"z-line","startParam":0.0,"endParam":0.02,
             "geometry":{"btType":"BTCurveGeometryLine-117","dirX":1.0}},
            {"btType":"BTMSketchCurveSegment-155","entityId":"a-arc",
             "startParam":-std::f64::consts::FRAC_PI_2,"endParam":0.0,
             "geometry":{"btType":"BTCurveGeometryCircle-115","radius":0.01,
                "xCenter":0.02,"yCenter":0.01,"xDir":1.0,"yDir":0.0}},
            {"btType":"BTMSketchCurveSegment-155","entityId":"far","startParam":0.0,"endParam":0.01,
             "geometry":{"btType":"BTCurveGeometryLine-117","pntY":1.0,"dirX":1.0}},
            {"btType":"BTMSketchCurve-4","entityId":"ring",
             "geometry":{"btType":"BTCurveGeometryCircle-115","radius":0.01,
                "xCenter":0.0,"yCenter":0.0,"xDir":1.0,"yDir":0.0}}
        ]);
        let mut features = vec![value["features"][0].clone(), path_sketch];
        if extrude {
            features.push(value["features"][1].clone());
        }
        features.push(json!({"featureId":"Pattern","featureType":"curvePattern",
            "name":"Pattern","parameters":parameters}));
        value["rollbackIndex"] = json!(features.len());
        value["features"] = json!(features);
    });
    review::decode(&bytes)
}

fn pattern(result: &DecodeResult) -> Value {
    let operation = review::design_operation(result.ir(), "Pattern");
    assert_eq!(operation["kind"], "pattern", "{:?}", result.report().losses);
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == DIRECTION));
    operation["value"].clone()
}

fn refused(parameters: &[Value], body_edges: &[Value], reason: &str) {
    let result = decode(parameters, false, body_edges);
    let operation = review::design_operation(result.ir(), "Pattern");
    assert_eq!(review::family(&operation), Some("pattern"), "{operation}");
    let losses = &result.report().losses;
    assert!(
        losses.iter().any(|loss| loss.message.contains(reason)),
        "{reason}: {losses:?}"
    );
    assert!(!losses.iter().any(|loss| loss.code.to_string() == DIRECTION));
    review::validate(result);
}

fn entities(layout: &Value) -> Vec<String> {
    layout["path"]["picks"]["value"]
        .as_array()
        .unwrap()
        .iter()
        .map(|pick| pick["target"]["value"].as_str().unwrap().to_owned())
        .collect()
}

#[test]
fn a_curve_pattern_along_sketch_curves_runs_from_the_first_selected_curve() {
    for (selected, expected) in [
        (["z-line", "a-arc"], ["z-line", "a-arc"]),
        (["a-arc", "z-line"], ["a-arc", "z-line"]),
    ] {
        let path: Vec<_> = selected.into_iter().map(sketch_edge).collect();
        let result = decode(&parameters(&path), false, &[]);
        let value = pattern(&result);
        assert_eq!(value["seeds"]["kind"], "bodies");
        assert_eq!(value["seeds"]["join"], false);
        let layout = &value["layout"]["value"];
        assert_eq!(value["layout"]["kind"], "path");
        assert_eq!(layout["run"]["spacing"]["kind"], "pitch");
        assert_eq!(layout["run"]["sides"]["kind"], "one");
        assert_eq!(layout["orientation"]["kind"], "follow");
        assert_eq!(
            entities(layout),
            expected.map(|entity| format!("onshape:model:entity#path-sketch/{entity}"))
        );
        review::validate(result);
    }
}

#[test]
fn a_curve_pattern_takes_a_closed_sketch_curve_as_its_path() {
    let result = decode(&parameters(&[sketch_edge("ring")]), false, &[]);
    assert_eq!(
        entities(&pattern(&result)["layout"]["value"]),
        ["onshape:model:entity#path-sketch/ring"]
    );
    review::validate(result);
}

#[test]
fn a_curve_pattern_orders_body_edges_from_the_first_selected_edge() {
    let edges = [
        line("e-first", [0.0, 0.0, 0.0], [0.0, 0.0, 0.002]),
        line("e-second", [0.0, 0.0, 0.002], [0.0, 0.002, 0.002]),
    ];
    let result = decode(
        &parameters(&[edge("e-second"), edge("e-first")]),
        false,
        &edges,
    );
    let path = json::to_string(&pattern(&result)["layout"]["value"]["path"]).unwrap();
    assert!(path.find("e-second").unwrap() < path.find("e-first").unwrap());
    review::validate(result);
}

#[test]
fn a_curve_pattern_repeats_seed_faces_and_seed_features() {
    for (kind, seed, expected) in [
        (
            "FACE",
            json!({"parameterId":"faces","queries":[{"deterministicIds":["face"]}]}),
            "faces",
        ),
        (
            "FEATURE",
            json!({"parameterId":"instanceFunction","featureIds":["Plate"]}),
            "features",
        ),
    ] {
        let mut rows = parameters(&[sketch_edge("z-line")]);
        set(&mut rows, json!({"parameterId":"patternType","value":kind}));
        set(&mut rows, seed);
        set(
            &mut rows,
            json!({"parameterId":"reapplyFeatures","value":false}),
        );
        let result = decode(&rows, true, &[]);
        assert_eq!(pattern(&result)["seeds"]["kind"], expected);
        review::validate(result);
    }
}

#[test]
fn a_curve_pattern_add_joins_each_copy_to_its_one_seed() {
    for (scope, join) in [
        (vec![json!({"deterministicIds":["seed"]})], true),
        (Vec::new(), false),
    ] {
        let mut rows = parameters(&[sketch_edge("z-line")]);
        set(
            &mut rows,
            json!({"parameterId":"operationType","value":"ADD"}),
        );
        set(
            &mut rows,
            json!({"parameterId":"defaultScope","value":false}),
        );
        set(
            &mut rows,
            json!({"parameterId":"booleanScope","queries":scope}),
        );
        let result = decode(&rows, false, &[]);
        assert_eq!(pattern(&result)["seeds"]["join"], join);
        review::validate(result);
    }
}

#[test]
fn a_curve_pattern_refuses_what_it_cannot_state() {
    let base = || parameters(&[sketch_edge("z-line")]);
    for (row, reason) in [
        (
            json!({"parameterId":"spacingType","value":"OTHER"}),
            "spacingType OTHER is not read",
        ),
        (
            json!({"parameterId":"orientationType","value":"OTHER"}),
            "orientationType OTHER is not read",
        ),
        (
            json!({"parameterId":"skipInstances","value":true}),
            "skipped curve pattern instances are not read",
        ),
        (
            json!({"parameterId":"operationType","value":"REMOVE"}),
            "requires a cut",
        ),
    ] {
        let mut rows = base();
        set(&mut rows, row);
        refused(&rows, &[], reason);
    }
    let mut rows = base();
    set(
        &mut rows,
        json!({"parameterId":"operationType","value":"ADD"}),
    );
    set(
        &mut rows,
        json!({"parameterId":"defaultScope","value":false}),
    );
    set(
        &mut rows,
        json!({"parameterId":"booleanScope","queries":[{"deterministicIds":["other"]}]}),
    );
    refused(&rows, &[], "merge scope");
}

#[test]
fn a_curve_pattern_refuses_a_path_that_is_not_one_stored_chain() {
    refused(
        &parameters(&[sketch_edge("z-line"), sketch_edge("far")]),
        &[],
        "one open or closed chain",
    );
    let edges = [
        line("e-first", [0.0, 0.0, 0.0], [0.0, 0.0, 0.002]),
        line("e-apart", [0.0, 0.01, 0.0], [0.0, 0.01, 0.002]),
    ];
    refused(
        &parameters(&[edge("e-first"), edge("e-apart")]),
        &edges,
        "one open or closed chain",
    );
    refused(
        &parameters(&[edge("e-absent")]),
        &edges,
        "has no stored sample",
    );
}
