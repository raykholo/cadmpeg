// SPDX-License-Identifier: Apache-2.0
//! Region picks of synthetic bundles that name a curve which no stored file holds.
#![allow(clippy::indexing_slicing)]

use super::bundle::{changed, read};
use crate::test_support::fixture;
use crate::test_support::regions as region_fixture;
use crate::test_support::review;
use cadmpeg_core::json;
use serde_json::Value;

/// The stored face query of the region that borders `boundaries` on their sides.
fn query(value: &Value, boundaries: &[(&str, i64)]) -> Value {
    let native = value["features"][0]["featureId"].as_str().unwrap();
    let boundaries: Vec<_> = boundaries
        .iter()
        .map(|&(name, side)| {
            json!([{"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
                "operationId":[format!("{native}.imprint")],
                "derivedFrom":{"entityType":"EDGE","historyType":"CREATION",
                    "queryType":"SKETCH_ENTITY","operationId":[format!("{native}.wireOp")],
                    "sketchEntityId":name}},side])
        })
        .collect();
    json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{native}.imprint")],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":boundaries}]})
}

/// The extrude of a square, cut in two when `divider`, the count of missing-curve readings
/// and all loss records.
fn extrude(divider: bool, boundaries: &[(&str, i64)]) -> (Value, usize, String) {
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        region_fixture::frame(value, divider);
        value["features"][0]["entities"]
            .as_array_mut()
            .unwrap()
            .retain(|entity| entity["entityId"] != "hole");
        let stored = query(value, boundaries);
        value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
            json!(region_fixture::query_string(&stored));
    });
    let (model, report) = read(&bytes).unwrap();
    let operation = review::design_operation(&model.ir, "raised-plate");
    let assumed = report
        .losses()
        .iter()
        .filter(|loss| loss.code.as_deref() == Some("onshape/sketch.region-missing-entity-assumed"))
        .count();
    (operation, assumed, format!("{:?}", report.losses()))
}

fn assert_refused(divider: bool, boundaries: &[(&str, i64)]) {
    let (operation, assumed, losses) = extrude(divider, boundaries);
    assert_ne!(operation["kind"], "extrude", "{losses}");
    assert!(losses.contains("has no solved source curve"), "{losses}");
    assert_eq!(assumed, 0, "{losses}");
}

#[test]
fn a_query_with_one_missing_curve_selects_the_region_its_other_curves_border() {
    let (operation, assumed, losses) = extrude(
        false,
        &[("frame0", 1), ("frame1", 1), ("frame2", 1), ("gone", 1)],
    );
    assert_eq!(operation["kind"], "extrude", "{losses}");
    assert_eq!(assumed, 1, "{losses}");
    let picks = operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    assert_eq!(picks.len(), 1);
    let region = &picks[0]["target"]["value"]["region"];
    assert_eq!(region["outer"].as_array().unwrap().len(), 4);
}

#[test]
fn two_missing_curves_stay_refused() {
    assert_refused(
        false,
        &[("frame0", 1), ("frame1", 1), ("gone", 1), ("lost", 1)],
    );
}

#[test]
fn two_regions_that_fit_stay_refused() {
    assert_refused(true, &[("frame0", 1), ("frame2", 1), ("gone", 1)]);
}

#[test]
fn a_side_that_contradicts_the_others_stays_refused() {
    assert_refused(
        false,
        &[("frame0", 1), ("frame1", 1), ("frame2", -1), ("gone", 1)],
    );
}

#[test]
fn a_region_with_two_unlisted_curves_stays_refused() {
    assert_refused(false, &[("frame0", 1), ("frame1", 1), ("gone", 1)]);
}
