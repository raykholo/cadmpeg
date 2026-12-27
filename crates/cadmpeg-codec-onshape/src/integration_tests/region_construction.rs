// SPDX-License-Identifier: Apache-2.0
//! Region picks of synthetic bundles stored before a curve became construction geometry.
#![allow(clippy::indexing_slicing)]

use super::bundle::{changed, read};
use crate::test_support::fixture;
use crate::test_support::regions as region_fixture;
use crate::test_support::review;
use cadmpeg_core::json;
use serde_json::Value;

/// A square with a circle in it and one more construction line.
fn sketch(value: &mut Value, divider: bool, start: [f64; 2], along: [f64; 2]) {
    region_fixture::frame(value, divider);
    value["features"][0]["entities"]
        .as_array_mut()
        .unwrap()
        .push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":"cut",
            "isConstruction":true,"startParam":0.0,"endParam":0.01,
            "geometry":{"btType":"BTCurveGeometryLine-117","pntX":start[0],"pntY":start[1],
                "dirX":along[0],"dirY":along[1]}}),
        );
}

/// The stored face query of one region that `curve`, trimmed at the construction line, bounds.
fn query(value: &Value, curve: &str, first: &str, second: &str, cut_side: Option<i64>) -> Value {
    let native = value["features"][0]["featureId"].as_str().unwrap();
    let source = |name: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
            "operationId":[format!("{native}.wireOp")],"sketchEntityId":name})
    };
    let boundary = |name: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":[format!("{native}.imprint")],"derivedFrom":source(name)})
    };
    let vertex = |other: &str, order: i64| {
        json!({"entityType":"VERTEX","historyType":"CREATION","queryType":"INTERSECT",
            "operationId":[format!("{native}.imprint")],
            "derivedFrom":[source(curve),source(other)],
            "disambiguationData":[{"disambiguationType":"ORDER","order":order}]})
    };
    let mut trimmed = boundary(curve);
    trimmed["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY",
        "entities":[[vertex(first, 0),1],[vertex(second, 1),-1]]}]);
    let mut boundaries = vec![json!([trimmed, 1])];
    if let Some(side) = cut_side {
        boundaries.push(json!([boundary("cut"), side]));
    }
    json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{native}.imprint")],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":boundaries}]})
}

/// The extrude, the count of construction readings and all loss records.
fn extrude(bytes: &[u8]) -> (Value, usize, String) {
    let (model, report) = read(bytes).unwrap();
    let operation = review::design_operation(&model.ir, "raised-plate");
    let assumed = report
        .losses()
        .iter()
        .filter(|loss| loss.code.as_deref() == Some("onshape/sketch.region-construction-assumed"))
        .count();
    (operation, assumed, format!("{:?}", report.losses()))
}

fn entity(name: &str) -> String {
    crate::reader::id("entity", &format!("drawn-profile/{name}"))
}

/// Both halves of a circle that a construction line cuts, stored under one region id.
fn cut_circle(halves: &[i64]) -> Vec<u8> {
    changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        sketch(value, false, [0.005, 0.005], [0.0, 1.0]);
        let queries: Vec<_> = halves
            .iter()
            .map(|&side| {
                let mut stored = value["features"][1]["parameters"][2]["queries"][0].clone();
                stored["queryString"] = json!(region_fixture::query_string(&query(
                    value,
                    "hole",
                    "cut",
                    "cut",
                    Some(side)
                )));
                stored
            })
            .collect();
        value["features"][1]["parameters"][2]["queries"] = json!(queries);
    })
}

#[test]
fn a_circle_that_a_construction_line_cut_is_read_as_the_whole_disk() {
    let (operation, assumed, losses) = extrude(&cut_circle(&[1]));
    assert_eq!(operation["kind"], "extrude", "{losses}");
    assert_eq!(assumed, 1, "{losses}");
    let picks = operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    assert_eq!(picks.len(), 1);
    let region = &picks[0]["target"]["value"]["region"];
    let outer = region["outer"].as_array().unwrap();
    assert_eq!(outer.len(), 1);
    assert_eq!(outer[0]["entity"], entity("hole"));
    assert!(region["holes"].as_array().is_none_or(Vec::is_empty));
}

#[test]
fn two_stored_halves_with_one_id_become_one_region_and_one_loss() {
    let (one, ..) = extrude(&cut_circle(&[1]));
    let (both, assumed, losses) = extrude(&cut_circle(&[1, -1]));
    assert_eq!(assumed, 1, "{losses}");
    assert_eq!(both["value"]["profile"], one["value"]["profile"]);
}

#[test]
fn a_curve_that_two_present_regions_border_stays_refused() {
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        sketch(value, true, [0.005, -0.005], [0.0, 1.0]);
        let stored = query(value, "frame0", "frame3", "cut", None);
        value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
            json!(region_fixture::query_string(&stored));
    });
    let (_, assumed, losses) = extrude(&bytes);
    assert!(
        losses.contains("several present regions border the curves frame0"),
        "{losses}"
    );
    assert_eq!(assumed, 0, "{losses}");
}

#[test]
fn a_pick_of_construction_curves_only_stays_refused() {
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        sketch(value, false, [0.005, 0.005], [0.0, 1.0]);
        let mut stored = query(value, "hole", "cut", "cut", None);
        // Keep one boundary only, and name the construction line in it.
        stored["disambiguationData"][0]["entities"][0][0]["derivedFrom"]["sketchEntityId"] =
            json!("cut");
        value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
            json!(region_fixture::query_string(&stored));
    });
    let (_, assumed, losses) = extrude(&bytes);
    assert!(
        losses.contains("every boundary curve of the query is construction geometry"),
        "{losses}"
    );
    assert_eq!(assumed, 0, "{losses}");
}

#[test]
fn a_pick_without_a_construction_curve_is_unchanged() {
    let frame = |construction_line: bool| {
        changed(&fixture("default-plane-regions"), |path, value| {
            if !path.ends_with("features.json") {
                return;
            }
            if construction_line {
                sketch(value, false, [0.005, 0.005], [0.0, 1.0]);
            } else {
                region_fixture::frame(value, false);
            }
        })
    };
    let (plain, ..) = extrude(&frame(false));
    let (lined, assumed, losses) = extrude(&frame(true));
    assert_eq!(lined["kind"], "extrude", "{losses}");
    assert_eq!(lined["value"]["profile"], plain["value"]["profile"]);
    assert_eq!(assumed, 0, "{losses}");
}
