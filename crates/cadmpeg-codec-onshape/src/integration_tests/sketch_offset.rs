// SPDX-License-Identifier: Apache-2.0
//! Sketch offsets, their group dimensions, and distances to round curves.
use cadmpeg_core::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use crate::reader::id;
use crate::test_support::projection::base_fixture;
use crate::test_support::review::{decode, edit, validate, wire};

/// Decodes the fixture with `entities` added to its sketch and `constraints`
/// as its constraints.
fn sketch(entities: &[Value], constraints: &[Value]) -> DecodeResult {
    decode(&edit(&base_fixture(), |path, value| {
        if path.ends_with("features.json") {
            let sketch = &mut value["features"][0];
            sketch["entities"]
                .as_array_mut()
                .unwrap()
                .extend(entities.iter().cloned());
            sketch["constraints"] = json!(constraints);
        }
    }))
}

/// A 10 mm line from (`x`, `y`) metres in the unit direction (`dx`, `dy`).
fn segment(name: &str, x: f64, y: f64, dx: f64, dy: f64) -> Value {
    json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":0.01,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":x,"pntY":y,"dirX":dx,"dirY":dy}})
}

fn circle(name: &str, x: f64, y: f64, radius: f64) -> Value {
    json!({"btType":"BTMSketchCurve-4","entityId":name,
        "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":x,"yCenter":y,"radius":radius}})
}

fn arc(name: &str, radius: f64, clockwise: bool) -> Value {
    json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":1.0,
        "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":0.2,"yCenter":0.2,
            "radius":radius,"xDir":1.0,"yDir":0.0,"clockwise":clockwise}})
}

fn text(parameter: &str, value: &str) -> Value {
    json!({"parameterId":parameter,"value":value})
}

fn row(kind: &str, name: &str, parameters: &[Value]) -> Value {
    json!({"constraintType":kind,"entityId":name,"parameters":parameters})
}

/// The distance dimension of an offset group.
fn group(source: &str, result: &str, length: &str, side: &str) -> Value {
    row(
        "DISTANCE",
        "group.distance",
        &[
            text("localFirst", source),
            text("localSecond", result),
            text("direction", "MINIMUM"),
            json!({"parameterId":"length","expression":length}),
            text("halfSpace0", side),
            text("sketchToolType", "OFFSET"),
        ],
    )
}

/// The record that holds `second` on `source` at the offset of `first` on
/// `master`.
fn record(
    name: &str,
    (master, first): (&str, &str),
    (source, second): (&str, &str),
    side: &str,
) -> Value {
    row(
        "OFFSET",
        name,
        &[
            text("localOffset", first),
            text("localSecondOffset", second),
            text("localMaster", master),
            text("localSecond", source),
            text("halfSpace2", side),
            text("sketchToolType", "OFFSET"),
        ],
    )
}

fn relation(result: &DecodeResult, name: &str) -> Value {
    let wire = wire(result);
    let rows = wire["design"]["sketch_constraints"].as_array().unwrap();
    rows.iter()
        .find(|row| row["id"] == id("constraint", &format!("drawn-profile/{name}")))
        .unwrap_or_else(|| panic!("{name}: {rows:?}"))["relation"]
        .clone()
}

fn offset(source: &str, result: &str, sign: &str) -> Value {
    let entity = |name: &str| id("entity", &format!("drawn-profile/{name}"));
    json!({"kind":"offset","value":{
        "pairs":[[entity(source), entity(result)]],
        "distance":{"kind":sign,"value":id("parameter", "drawn-profile/group.distance")}}})
}

fn losses(result: &DecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.to_string() == "onshape/sketch.constraint-not-supported")
        .map(|loss| loss.message.clone())
        .collect()
}

/// A line `base` with its offset `first` 5 mm to its left.
fn reference() -> [Value; 2] {
    [
        segment("base", 0.0, 0.02, 1.0, 0.0),
        segment("first", 0.0, 0.025, 1.0, 0.0),
    ]
}

/// Requires the record `second` to stay native for `reason`.
fn refused(entities: &[Value], second: &Value, reason: &str) {
    let mut all = reference().to_vec();
    all.extend_from_slice(entities);
    let result = sketch(
        &all,
        &[second.clone(), group("base", "first", "5 mm", "LEFT")],
    );
    assert_eq!(relation(&result, "second")["kind"], "native", "{reason}");
    let losses = losses(&result);
    assert!(
        losses.iter().any(|loss| loss.contains(reason)),
        "{reason}: {losses:?}"
    );
    validate(result);
}

#[test]
fn an_offset_group_states_one_signed_offset_for_each_pair() {
    let mut entities = reference().to_vec();
    entities.extend([
        segment("upright", 0.03, 0.0, 0.0, 1.0),
        segment("second", 0.035, 0.0, 0.0, 1.0),
        circle("ring", 0.1, 0.1, 0.01),
        circle("inner", 0.1, 0.1, 0.005),
        arc("turned", 0.01, true),
        arc("shrunk", 0.005, true),
    ]);
    // The records can precede the dimension of their group.
    let result = sketch(
        &entities,
        &[
            record("second", ("base", "first"), ("upright", "second"), "RIGHT"),
            record("inner", ("base", "first"), ("ring", "inner"), "LEFT"),
            record("shrunk", ("base", "first"), ("turned", "shrunk"), "RIGHT"),
            group("base", "first", "5 mm", "LEFT"),
        ],
    );
    assert_eq!(
        relation(&result, "group.distance"),
        offset("base", "first", "parameter")
    );
    assert_eq!(
        relation(&result, "second"),
        offset("upright", "second", "negated")
    );
    assert_eq!(
        relation(&result, "inner"),
        offset("ring", "inner", "parameter")
    );
    // A clockwise arc stores the side against its own sense.
    assert_eq!(
        relation(&result, "shrunk"),
        offset("turned", "shrunk", "parameter")
    );
    assert_eq!(losses(&result), Vec::<String>::new());
    validate(result);
}

#[test]
fn an_offset_that_the_solved_sketch_does_not_prove_stays_native() {
    let second = record("second", ("base", "first"), ("upright", "second"), "RIGHT");
    let upright = segment("upright", 0.03, 0.0, 0.0, 1.0);
    let at = |x: f64| segment("second", x, 0.0, 0.0, 1.0);
    refused(&[upright.clone(), at(0.036)], &second, "not the stated 5");
    refused(
        &[upright.clone(), at(0.025)],
        &second,
        "not on the stored side",
    );
    refused(
        &[upright.clone(), segment("second", 0.035, 0.0, 0.6, 0.8)],
        &second,
        "not parallel",
    );
    refused(
        &[
            circle("upright", 0.1, 0.1, 0.01),
            circle("second", 0.101, 0.1, 0.005),
        ],
        &second,
        "not concentric",
    );
    refused(
        &[upright, circle("second", 0.1, 0.1, 0.005)],
        &second,
        "from a line to a circle",
    );
}

#[test]
fn an_offset_record_without_two_local_pairs_stays_native() {
    let entities = [
        segment("upright", 0.03, 0.0, 0.0, 1.0),
        segment("second", 0.035, 0.0, 0.0, 1.0),
    ];
    let without = |parameter: &str| {
        let mut row = record("second", ("base", "first"), ("upright", "second"), "RIGHT");
        row["parameters"]
            .as_array_mut()
            .unwrap()
            .retain(|p| p["parameterId"] != parameter);
        row
    };
    refused(&entities, &without("localSecondOffset"), "of one curve");
    refused(&entities, &without("localSecond"), "names no curve");
    refused(&entities, &without("halfSpace2"), "stores no side");
    let mut outside = without("localSecond");
    outside["parameters"].as_array_mut().unwrap().push(json!({
        "parameterId":"externalSecond","queries":[{"deterministicIds":["elsewhere"]}]}));
    refused(&entities, &outside, "lies outside the sketch");

    // Without its dimension the group states no distance.
    let mut all = reference().to_vec();
    all.extend_from_slice(&entities);
    let result = sketch(
        &all,
        &[record(
            "second",
            ("base", "first"),
            ("upright", "second"),
            "RIGHT",
        )],
    );
    assert_eq!(relation(&result, "second")["kind"], "native");
    assert!(losses(&result)
        .iter()
        .any(|loss| loss.contains("does not have one distance dimension")));
    validate(result);
}

#[test]
fn a_distance_to_a_circle_is_stated_where_it_is_the_minimum() {
    let entities = [
        circle("ring", 0.1, 0.1, 0.005),
        circle("inner", 0.1, 0.1, 0.002),
        segment("stem", 0.1, 0.108, 0.0, 1.0),
    ];
    let distance = |name: &str, second: &str, length: &str| {
        row(
            "DISTANCE",
            name,
            &[
                text("localFirst", "ring"),
                text("localSecond", second),
                json!({"parameterId":"length","expression":length}),
                text("halfSpace0", "RIGHT"),
            ],
        )
    };
    let result = sketch(
        &entities,
        &[
            distance("point", "stem.start", "3 mm"),
            distance("rings", "inner", "3 mm"),
            distance("far", "stem.start", "13 mm"),
        ],
    );
    assert_eq!(relation(&result, "point")["kind"], "distance");
    assert_eq!(relation(&result, "rings")["kind"], "distance");
    assert_eq!(relation(&result, "far")["kind"], "native");
    validate(result);
}

#[test]
fn an_end_of_an_elliptical_arc_is_a_point_of_the_design() {
    let ellipse = json!({"btType":"BTMSketchCurveSegment-155","entityId":"oval",
        "startParam":0.0,"endParam":std::f64::consts::FRAC_PI_2,
        "geometry":{"btType":"BTCurveGeometryEllipse-1189","xCenter":0.05,"yCenter":0.05,
            "radius":0.006,"minorRadius":0.003,"xDir":1.0,"yDir":0.0,"clockwise":false}});
    let result = sketch(
        &[ellipse, segment("stem", 0.05, 0.053, 0.0, 1.0)],
        &[row(
            "COINCIDENT",
            "joined",
            &[
                text("localFirst", "oval.end"),
                text("localSecond", "stem.start"),
            ],
        )],
    );
    assert_eq!(relation(&result, "joined")["kind"], "coincident");
    let wire = wire(&result);
    let end = format!("{}.end", id("entity", "drawn-profile/oval"));
    let point = wire["design"]["sketch_entities"]
        .as_array()
        .unwrap()
        .iter()
        .find(|entity| entity["id"] == end.as_str())
        .unwrap();
    let at = &point["definition"]["value"]["value"];
    assert!((at["u"].as_f64().unwrap() - 50.0).abs() < 1e-9, "{at}");
    assert!((at["v"].as_f64().unwrap() - 53.0).abs() < 1e-9, "{at}");
    validate(result);
}
