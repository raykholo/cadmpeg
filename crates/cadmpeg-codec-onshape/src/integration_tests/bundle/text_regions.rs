// SPDX-License-Identifier: Apache-2.0
use super::*;

fn label(name: &str, content: &str) -> Value {
    json!({"btType":"BTMSketchTextEntity-1761", "entityId":name, "isConstruction":false,
        "baselineStartX":0.002, "baselineStartY":0.003, "baselineDirectionX":0.01,
        "baselineDirectionY":0.0, "ascent":0.004,
        "parameters":[
            {"parameterId":"text", "value":content},
            {"parameterId":"fontName", "value":"Sans"},
            {"parameterId":"mirrorHorizontal", "value":false},
            {"parameterId":"mirrorVertical", "value":false}]})
}

/// The filtered region extrude over a sketch of `text` with `regions` stored ids.
fn text_extrude(content: &str, regions: usize, edit: impl Fn(&mut Vec<Value>)) -> (Model, Report) {
    let bytes = filtered_region_bytes(|value| {
        let entities = value["features"][0]["entities"].as_array_mut().unwrap();
        entities.clear();
        entities.push(label("label", content));
        edit(entities);
        let ids: Vec<_> = (0..regions).map(|i| format!("region{i}")).collect();
        value["features"][1]["parameters"][2]["queries"][0]["deterministicIds"] = json!(ids);
    });
    read(&bytes).unwrap()
}

fn assumed(report: &Report) -> bool {
    report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.region-text-outlines-assumed"))
}

fn assert_refused(content: &str, regions: usize, detail: &str, edit: impl Fn(&mut Vec<Value>)) {
    let (_, report) = text_extrude(content, regions, edit);
    assert!(filtered_refusal(&report, detail), "{:?}", report.losses());
    assert!(!assumed(&report), "{:?}", report.losses());
}

#[test]
fn one_id_per_outer_outline_of_a_text_selects_the_whole_sketch() {
    // A dotted letter has two outer outlines and a space has none.
    for (content, regions) in [("17", 2), ("Mi 4", 4)] {
        let (model, report) = text_extrude(content, regions, |_| {});
        let operation = review::design_operation(&model.ir, "raised-plate");
        assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
        assert_eq!(
            operation["value"]["profile"]["picks"]["value"][0]["target"]["kind"],
            "sketch"
        );
        assert!(assumed(&report), "{:?}", report.losses());
    }
}

#[test]
fn a_text_with_another_count_of_region_ids_keeps_the_extrude_native() {
    for regions in [1, 3] {
        assert_refused("17", regions, "one region for each outer outline", |_| {});
    }
}

#[test]
fn a_text_beside_a_curve_or_a_second_text_keeps_the_extrude_native() {
    assert_refused("17", 2, "other curves or a second text", |entities| {
        entities.push(
            json!({"btType":"BTMSketchCurve-4","entityId":"ring","geometry":{
            "btType":"BTCurveGeometryCircle-115","radius":0.001,"xCenter":0.05,
            "yCenter":0.05,"xDir":1.0}}),
        );
    });
    assert_refused("17", 3, "other curves or a second text", |entities| {
        entities.push(label("second", "3"));
    });
}

#[test]
fn a_mirrored_or_boxed_text_keeps_the_extrude_native() {
    assert_refused("17", 2, "does not state", |entities| {
        entities[0]["parameters"][2]["value"] = json!(true);
    });
    assert_refused("17", 2, "does not state", |entities| {
        entities[0]["controlBoxIds"] = json!(["box"]);
    });
}

#[test]
fn a_text_without_a_font_keeps_the_extrude_native() {
    assert_refused("17", 2, "outlines are not determined", |entities| {
        entities[0]["parameters"].as_array_mut().unwrap().remove(1);
    });
}

#[test]
fn a_text_with_a_character_of_unknown_outline_count_keeps_the_extrude_native() {
    assert_refused("1@", 2, "count of outer outlines is not known", |_| {});
}

/// The extrude of every region of a sketch of `content`, with `regions` stored ids.
fn every_region(content: &str, regions: usize, edit: impl Fn(&mut Value)) -> (Model, Report) {
    let bytes = filtered_region_bytes(|value| {
        let entities = value["features"][0]["entities"].as_array_mut().unwrap();
        entities.clear();
        entities.push(label("label", content));
        let ids: Vec<_> = (0..regions).map(|i| format!("region{i}")).collect();
        let query = &mut value["features"][1]["parameters"][2]["queries"][0];
        query["deterministicIds"] = json!(ids);
        query["filterInnerLoops"] = json!(false);
        query["queryString"] = json!("query = qSketchRegion(id + \"drawn-profile\", false);");
        edit(value);
    });
    read(&bytes).unwrap()
}

#[test]
fn every_region_of_a_text_without_counters_selects_the_whole_sketch() {
    // A whole selection may store no id.
    for regions in [2, 0] {
        let (model, report) = every_region("17", regions, |_| {});
        let operation = review::design_operation(&model.ir, "raised-plate");
        assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
        assert_eq!(
            operation["value"]["profile"]["picks"]["value"][0]["target"]["kind"],
            "sketch"
        );
        assert!(assumed(&report), "{:?}", report.losses());
    }
}

#[test]
fn every_region_of_a_text_with_counters_keeps_the_extrude_native() {
    // The ids count the outline of the zero and its counter.
    let (_, report) = every_region("10", 3, |_| {});
    assert!(
        filtered_refusal(&report, "fills the counters"),
        "{:?}",
        report.losses()
    );
    assert!(!assumed(&report), "{:?}", report.losses());
}

#[test]
fn every_region_of_a_mirrored_text_keeps_the_extrude_native() {
    let (_, report) = every_region("17", 2, |value| {
        value["features"][0]["entities"][0]["parameters"][2]["value"] = json!(true);
    });
    assert!(
        filtered_refusal(&report, "does not state"),
        "{:?}",
        report.losses()
    );
}

#[test]
fn a_thin_wall_on_a_text_with_counters_fills_none_of_them() {
    let (_, report) = every_region("10", 3, |value| {
        value["features"][1]["parameters"][0]["value"] = json!("THIN");
    });
    assert!(
        !filtered_refusal(&report, "fills the counters"),
        "{:?}",
        report.losses()
    );
}
