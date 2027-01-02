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

/// The query of the face on `side` of the curve `name` of the sketch `drawn-profile`.
fn beside(name: &str, side: i64, id: &str) -> Value {
    let stored = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":["drawn-profile.imprint"],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":[[
            {"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
                "operationId":["drawn-profile.imprint"],
                "derivedFrom":{"entityType":"EDGE","historyType":"CREATION",
                    "queryType":"SKETCH_ENTITY","operationId":["drawn-profile.wireOp"],
                    "sketchEntityId":name}},side]]}]});
    json!({"btType":"BTMIndividualQuery-138","deterministicIds":[id],
        "queryString":region_fixture::query_string(&stored)})
}

/// The extrude of `picks` in a sketch of the text `label`, which is `content`, and a square,
/// with the count of inferred boundaries.
fn picked(content: &str, picks: &[Value]) -> (Value, usize, String) {
    let bytes = filtered_region_bytes(|value| {
        let entities = value["features"][0]["entities"].as_array_mut().unwrap();
        entities.retain(|entity| entity["entityId"] != "hole");
        entities.push(json!({
            "btType":"BTMSketchTextEntity-1761", "entityId":"label", "isConstruction":false,
            "baselineStartX":0.032, "baselineStartY":0.003, "baselineDirectionX":0.01,
            "baselineDirectionY":0.0, "ascent":0.004, "text":content, "fontName":"Sans"}));
        value["features"][1]["parameters"][2]["queries"] = json!(picks);
    });
    let (model, report) = read(&bytes).unwrap();
    let inferred = report
        .losses()
        .iter()
        .filter(|loss| loss.code.as_deref() == Some("onshape/sketch.region-boundary-inferred"))
        .count();
    (
        review::design_operation(&model.ir, "raised-plate"),
        inferred,
        format!("{:?}", report.losses()),
    )
}

fn kinds(operation: &Value) -> Vec<&str> {
    operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap()
        .iter()
        .map(|pick| pick["target"]["kind"].as_str().unwrap())
        .collect()
}

#[test]
fn a_pick_in_a_sketch_with_a_text_selects_the_text_or_the_drawn_region() {
    let letter = || beside("label.sketch_text.stroke-0", -1, "letter");
    for content in ["A", "C\n"] {
        let (operation, inferred, losses) = picked(content, &[letter()]);
        assert_eq!(operation["kind"], "extrude", "{losses}");
        assert_eq!(kinds(&operation), ["sketch_entity"], "{losses}");
        assert_eq!(inferred, 1, "{losses}");
    }
    let (operation, _, losses) = picked("A", &[beside("frame0", 1, "square")]);
    assert_eq!(operation["kind"], "extrude", "{losses}");
    assert_eq!(kinds(&operation), ["sketch_region"], "{losses}");
    assert!(losses.contains("as if no letter divides them"), "{losses}");
    let (operation, _, losses) = picked("A", &[letter(), beside("frame0", 1, "square")]);
    assert_eq!(operation["kind"], "extrude", "{losses}");
    assert_eq!(
        kinds(&operation),
        ["sketch_region", "sketch_entity"],
        "{losses}"
    );
}

#[test]
fn a_pick_at_a_stroke_that_does_not_name_one_letter_stays_refused() {
    for (content, name, side) in [
        // Two characters, and one of two outer outlines.
        ("AB", "label.sketch_text.stroke-0", -1),
        ("i", "label.sketch_text.stroke-0", -1),
        // Another stroke, and the other side of the first one.
        ("A", "label.sketch_text.stroke-1", -1),
        ("A", "label.sketch_text.stroke-0", 1),
    ] {
        let (operation, _, losses) = picked(content, &[beside(name, side, "letter")]);
        assert_eq!(operation["kind"], "unresolved", "{content} {name}");
        assert!(losses.contains("has no solved source curve"), "{losses}");
    }
    let twice = ["one", "two"].map(|id| beside("label.sketch_text.stroke-0", -1, id));
    let (operation, _, losses) = picked("A", &twice);
    assert_eq!(operation["kind"], "unresolved", "{losses}");
    assert!(losses.contains("name the same letter"), "{losses}");
}
