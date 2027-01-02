// SPDX-License-Identifier: Apache-2.0
//! Sketch region boundaries closed over the line arrangement of synthetic bundles.
#![allow(clippy::indexing_slicing)]

use super::bundle::{changed, read};
use crate::reader::Model;
use crate::test_support::fixture;
use crate::test_support::regions as region_fixture;
use crate::test_support::review;
use crate::test_support::Report;
use cadmpeg_core::json;
use serde_json::Value;

/// Read a frame whose region lists three of its four sides, with `more` lines in its sketch.
fn three_listed_sides(more: impl Fn(&mut Vec<Value>)) -> (Model, Report) {
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        region_fixture::frame(value, false);
        let entities = value["features"][0]["entities"].as_array_mut().unwrap();
        entities.pop();
        entities[0]["geometry"]["pntX"] = json!(-0.01);
        entities[0]["endParam"] = json!(0.04);
        entities[3]["geometry"]["pntY"] = json!(0.03);
        entities[3]["endParam"] = json!(0.04);
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":"stem",
            "startParam":0.0,"endParam":0.005,"geometry":{"btType":"BTCurveGeometryLine-117",
            "pntX":0.02,"pntY":0.01,"dirX":-1.0,"dirY":0.0}}),
        );
        more(entities);
        let native = value["features"][0]["featureId"].as_str().unwrap();
        let source = |name: &str| {
            json!({"entityType":"EDGE","historyType":"CREATION",
            "queryType":"SKETCH_ENTITY","operationId":[format!("{native}.wireOp")],
            "sketchEntityId":name})
        };
        let boundary = |name: &str| {
            json!({"entityType":"EDGE","historyType":"CREATION",
            "queryType":"IMPRINT","operationId":[format!("{native}.imprint")],
            "derivedFrom":source(name)})
        };
        let vertex = |name: &str| {
            json!({"entityType":"VERTEX","historyType":"CREATION",
            "queryType":"INTERSECT","operationId":[format!("{native}.imprint")],
            "derivedFrom":[source("frame0"),source(name)]})
        };
        let mut bottom = boundary("frame0");
        bottom["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY",
            "entities":[[vertex("frame3"),-1],[vertex("frame1"),1]]}]);
        let query = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":[format!("{native}.imprint")],"disambiguationData":[{
                "disambiguationType":"TOPOLOGY","entities":[[bottom,1],
                    [boundary("frame1"),1],[boundary("frame2"),1]]}]});
        value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
            json!(region_fixture::query_string(&query));
    });
    read(&bytes).unwrap()
}

#[test]
fn trimmed_listed_line_keeps_its_interval_when_an_unlisted_line_closes_the_boundary() {
    let (model, report) = three_listed_sides(|_| {});
    let operation = review::design_operation(&model.ir, "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
    assert!(report
        .losses()
        .iter()
        .any(|l| l.code.as_deref() == Some("onshape/sketch.region-boundary-inferred")));
    assert!(report
        .losses()
        .iter()
        .any(|l| l.code.as_deref() == Some("onshape/sketch.region-arrangement-assumed")));
    let outer = operation["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"]
        ["outer"]
        .as_array()
        .unwrap();
    assert_eq!(outer.len(), 4);
    let right = crate::reader::id("entity", "drawn-profile/frame1");
    let listed_right = outer
        .iter()
        .find(|edge| edge["entity"].as_str() == Some(right.as_str()))
        .unwrap();
    assert!(listed_right.get("fragment").is_none());
    assert!(outer
        .iter()
        .any(|edge| edge.get("fragment").is_some_and(|f| !f.is_null())));
}

/// A copy of the line `entities[at]`, drawn from its end to its start.
fn drawn_back(entities: &[Value], at: usize, name: &str) -> Value {
    let mut copy = entities[at].clone();
    copy["entityId"] = json!(name);
    let length = copy["endParam"].as_f64().unwrap();
    for (point, direction) in [("pntX", "dirX"), ("pntY", "dirY")] {
        let along = copy["geometry"][direction].as_f64().unwrap();
        let from = copy["geometry"][point].as_f64().unwrap();
        copy["geometry"][point] = json!(from + along * length);
        copy["geometry"][direction] = json!(-along);
    }
    copy
}

#[test]
fn a_line_drawn_twice_closes_the_boundary_once() {
    let region = |more: &dyn Fn(&mut Vec<Value>)| {
        let (model, report) = three_listed_sides(more);
        let operation = review::design_operation(&model.ir, "raised-plate");
        assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
        operation["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"].clone()
    };
    let once = region(&|_| {});
    // The side that closes the boundary, drawn again after the first copy.
    let again = |entities: &mut Vec<Value>| {
        let copy = drawn_back(entities, 3, "again");
        entities.push(copy);
    };
    assert_eq!(region(&again), once);
    // A listed side, drawn again before the listed copy.
    let before = |entities: &mut Vec<Value>| {
        let copy = drawn_back(entities, 1, "before");
        entities.insert(0, copy);
    };
    assert_eq!(region(&before), once);
}
