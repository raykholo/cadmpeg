// SPDX-License-Identifier: Apache-2.0
use super::*;

const FILLED: &str = "the selection fills the counters";

/// The feature over every region of a sketch of the text `content`.
fn every_region(content: &str, edit: impl Fn(&mut Value)) -> (Model, Report) {
    let bytes = filtered_region_bytes(|value| {
        value["features"][0]["entities"] = json!([{
            "btType":"BTMSketchTextEntity-1761", "entityId":"label", "isConstruction":false,
            "baselineStartX":0.002, "baselineStartY":0.003, "baselineDirectionX":0.01,
            "baselineDirectionY":0.0, "ascent":0.004, "text":content, "fontName":"Sans"}]);
        let query = &mut value["features"][1]["parameters"][2]["queries"][0];
        query["filterInnerLoops"] = json!(false);
        query["queryString"] = json!("query = qSketchRegion(id + \"drawn-profile\", false);");
        edit(value);
    });
    read(&bytes).unwrap()
}

#[test]
fn every_region_of_a_text_without_counters_selects_the_whole_sketch() {
    let (model, report) = every_region("17", |_| {});
    let operation = review::design_operation(&model.ir, "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
    assert_eq!(
        operation["value"]["profile"]["picks"]["value"][0]["target"]["kind"],
        "sketch"
    );
}

#[test]
fn every_region_of_a_text_with_counters_keeps_the_extrude_native() {
    // The last character has no known outline count.
    for content in ["10", "1@"] {
        let (model, report) = every_region(content, |_| {});
        assert!(filtered_refusal(&report, FILLED), "{:?}", report.losses());
        let operation = review::design_operation(&model.ir, "raised-plate");
        assert_eq!(operation["kind"], "unresolved", "{content}");
    }
}

#[test]
fn outer_regions_of_a_text_select_the_whole_sketch_where_each_character_has_an_id() {
    for (content, ids, expected) in [
        ("60", 2, "extrude"),
        ("6 B", 2, "extrude"),
        // A character of two outlines, and a count that the characters do not have.
        ("6i", 2, "unresolved"),
        ("60", 3, "unresolved"),
    ] {
        let (model, report) = every_region(content, |value| {
            let query = &mut value["features"][1]["parameters"][2]["queries"][0];
            query["filterInnerLoops"] = json!(true);
            query["queryString"] = json!("query = qSketchRegion(id + \"drawn-profile\", true);");
            let stored: Vec<_> = (0..ids).map(|at| format!("region{at}")).collect();
            query["deterministicIds"] = json!(stored);
        });
        let operation = review::design_operation(&model.ir, "raised-plate");
        assert_eq!(
            operation["kind"],
            expected,
            "{content} {ids}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn a_construction_text_or_a_thin_wall_fills_no_counter() {
    let construction: fn(&mut Value) =
        |value| value["features"][0]["entities"][0]["isConstruction"] = json!(true);
    let thin: fn(&mut Value) =
        |value| value["features"][1]["parameters"][0]["value"] = json!("THIN");
    for edit in [construction, thin] {
        let (_, report) = every_region("10", edit);
        assert!(!filtered_refusal(&report, FILLED), "{:?}", report.losses());
    }
}
