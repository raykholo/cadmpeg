// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use serde_json::Value;

use crate::reader::id;
use crate::test_support::projection::changed;

fn entity(name: &str) -> String {
    id("entity", &format!("drawn-profile/{name}"))
}

fn operand(name: &str) -> Value {
    json!({"kind":"entity","value":entity(name)})
}

fn constraint(result: &cadmpeg_ir::codec::DecodeResult, name: &str) -> Value {
    let id = id("constraint", &format!("drawn-profile/{name}"));
    let wire = crate::test_support::review::wire(result);
    wire["design"]["sketch_constraints"]
        .as_array()
        .unwrap()
        .iter()
        .find(|row| row["id"] == id)
        .unwrap_or_else(|| panic!("{}", wire["design"]["sketch_constraints"]))
        .clone()
}

fn point(name: &str, x: f64, y: f64) -> Value {
    json!({"btType":"BTMSketchPoint-158","entityId":name,"x":x,"y":y,"isConstruction":true})
}

fn circle(name: &str, x: f64, y: f64) -> Value {
    json!({"btType":"BTMSketchCurve-4","entityId":name,
        "geometry":{"btType":"BTCurveGeometryCircle-115","radius":0.002,
            "xCenter":x,"yCenter":y,"xDir":1.0,"yDir":0.0}})
}

fn line(name: &str, start: [f64; 2], direction: [f64; 2], length: f64) -> Value {
    json!({"btType":"BTMSketchCurveSegment-155","entityId":name,
        "startPointId":format!("{name}.start"),"endPointId":format!("{name}.end"),
        "startParam":0.0,"endParam":length,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":start[0],"pntY":start[1],
            "dirX":direction[0],"dirY":direction[1]}})
}

fn row(name: &str, value: &str) -> Value {
    json!({"parameterId":name,"value":value})
}

fn number(name: &str, expression: &str) -> Value {
    json!({"parameterId":name,"expression":expression,"value":0.0})
}

/// A circle and its copies a quarter turn apart about `hub`, listed
/// counterclockwise, with the circles' centers as the second element.
fn turned(names: [&str; 4], open: bool, count: &str) -> Value {
    let mut parameters = vec![
        number("patterng", "2.0"),
        number("patternc1", count),
        json!({"parameterId":"openPattern","value":open}),
        row("localPivot", "hub"),
    ];
    for (instance, name) in names.into_iter().enumerate() {
        parameters.push(row(&format!("localInstance0,{instance}"), name));
        let center = if name.is_empty() {
            String::new()
        } else {
            format!("{name}.center")
        };
        parameters.push(row(&format!("localInstance1,{instance}"), &center));
    }
    json!({"constraintType":"CIRCULAR_PATTERN","entityId":"turn","parameters":parameters})
}

fn circles(pattern: &Value) -> cadmpeg_ir::codec::DecodeResult {
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let entities = sketch["entities"].as_array_mut().unwrap();
        entities.extend([
            point("hub", 0.1, 0.1),
            circle("east", 0.12, 0.1),
            circle("north", 0.1, 0.12),
            circle("west", 0.08, 0.1),
            circle("south", 0.1, 0.08),
            circle("astray", 0.1, 0.13),
        ]);
        sketch["constraints"] = json!([pattern.clone()]);
    });
    crate::test_support::review::decode(&bytes)
}

#[test]
fn a_full_turn_of_copies_is_a_circular_pattern() {
    for (stored, stated) in [
        (
            ["east", "north", "west", "south"],
            ["north", "west", "south"],
        ),
        // Onshape can list the instances clockwise.
        (
            ["east", "south", "west", "north"],
            ["north", "west", "south"],
        ),
    ] {
        let result = circles(&turned(stored, false, "4.0"));
        let instances = stated
            .iter()
            .zip(1..)
            .map(|(name, index)| json!({"index":[index],"entities":[entity(name)]}))
            .collect::<Vec<_>>();
        assert_eq!(
            constraint(&result, "turn")["relation"],
            json!({"kind":"pattern","value":{
                "seeds":[entity("east")],
                "layout":{"kind":"circular","value":{
                    "center":operand("hub"),
                    "spacing":{"kind":"fit","value":{"count":{"kind":"literal","value":4}}}}},
                "instances":instances}})
        );
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_circular_pattern_that_the_sketch_does_not_prove_stays_native() {
    for (pattern, reason) in [
        (
            turned(["east", "astray", "west", "south"], false, "4.0"),
            "the copies are not the seed turned about the center",
        ),
        (
            turned(["east", "north", "west", "south"], true, "4.0"),
            "the angle of an open circular pattern is not read yet",
        ),
        (
            turned(["", "north", "west", "south"], false, "4.0"),
            "a pattern row names no sketch entity",
        ),
        (
            turned(["east", "north", "west", "south"], false, "#copies"),
            "patternc1 is an expression",
        ),
        (
            turned(["east", "north", "west", "south"], false, "5.0"),
            "a pattern row is missing",
        ),
        (
            turned(["east", "north", "north", "south"], false, "4.0"),
            "a sketch entity is in two pattern instances",
        ),
    ] {
        let result = circles(&pattern);
        assert_eq!(constraint(&result, "turn")["relation"]["kind"], "native");
        assert!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.message.contains(reason)),
            "{reason}"
        );
        crate::test_support::review::validate(result);
    }
}

/// A line and two copies `step` metres apart along the x axis, with the
/// direction line drawn from `from` toward `toward` along that axis.
fn stepped(
    step: f64,
    toward: f64,
    directions: &str,
    extra: Option<&Value>,
) -> cadmpeg_ir::codec::DecodeResult {
    let mut parameters = vec![
        number("patterng", "1.0"),
        number("patternc1", "3"),
        number("patternc2", directions),
        row("localDirection1", "rail"),
    ];
    for (instance, name) in ["tick", "tick1", "tick2"].into_iter().enumerate() {
        parameters.push(row(&format!("localInstance0,{instance},0"), name));
    }
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let entities = sketch["entities"].as_array_mut().unwrap();
        entities.extend([
            line("tick", [0.2, 0.2], [0.0, 1.0], 0.005),
            line("tick1", [0.2 + step, 0.2], [0.0, 1.0], 0.005),
            line("tick2", [0.2 + 2.0 * step, 0.2], [0.0, 1.0], 0.005),
            line("rail", [0.2, 0.19], [toward, 0.0], 0.02),
        ]);
        let mut constraints = vec![json!({"constraintType":"LINEAR_PATTERN",
            "entityId":"march","parameters":parameters.clone()})];
        constraints.extend(extra.cloned());
        sketch["constraints"] = Value::Array(constraints);
    });
    crate::test_support::review::decode(&bytes)
}

#[test]
fn copies_in_equal_steps_along_a_line_are_a_linear_pattern() {
    for (toward, reversed) in [(1.0, false), (-1.0, true)] {
        let result = stepped(0.02, toward, "1.0", None);
        let relation = constraint(&result, "march")["relation"].clone();
        assert_eq!(relation["kind"], "pattern", "{relation}");
        let value = &relation["value"];
        assert_eq!(value["seeds"], json!([entity("tick")]));
        assert_eq!(
            value["instances"],
            json!([
                {"index":[1],"entities":[entity("tick1")]},
                {"index":[2],"entities":[entity("tick2")]}
            ])
        );
        let axis = &value["layout"]["value"]["directions"][0];
        let mut along = json!({"line":operand("rail")});
        if reversed {
            along["reversed"] = json!(true);
        }
        assert_eq!(axis["direction"], json!({"kind":"along","value":along}));
        let pitch = axis["spacing"]["value"]["pitch"]["value"].as_f64().unwrap();
        assert!((pitch - 20.0).abs() < 1e-9, "{pitch}");
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "sketch.pattern-pitch-assumed"));
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_linear_pattern_with_a_held_copy_or_a_second_direction_stays_native() {
    let dimension = json!({"constraintType":"LENGTH","entityId":"span","parameters":[
        {"parameterId":"localFirst","value":"rail"},
        {"parameterId":"length","expression":"20 mm"}]});
    let outside = json!({"constraintType":"COINCIDENT","entityId":"tied","parameters":[
        {"parameterId":"externalFirst","queries":[{"deterministicIds":["JHD"]}]},
        {"parameterId":"localSecond","value":"tick2"}]});
    let held = "a dimension or outside geometry holds the pattern";
    for (directions, extra, reason) in [
        ("1.0", Some(dimension), held),
        ("1.0", Some(outside), held),
        ("2.0", None, "a second linear pattern direction"),
    ] {
        let result = stepped(0.02, 1.0, directions, extra.as_ref());
        assert_eq!(constraint(&result, "march")["relation"]["kind"], "native");
        assert!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.message.contains(reason)),
            "{reason}"
        );
        crate::test_support::review::validate(result);
    }
}
