// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;

use crate::reader::id;
use crate::test_support::projection::changed;

#[test]
fn an_unread_constraint_is_native_with_its_curves_and_parameters() {
    let bytes = changed(|response| {
        response["features"][0]["constraints"] = json!([
            {"constraintType":"PIERCE","entityId":"pierce","parameters":[
                {"parameterId":"localFirst","value":"line0.end"},
                {"parameterId":"localSecond","value":"outline.side1"},
                {"parameterId":"externalFirst","queries":[{"deterministicIds":["JHD"]}]}]},
            {"constraintType":"LENGTH","entityId":"driven","drivenDimension":true,"parameters":[
                {"parameterId":"localFirst","value":"outline.side0"},
                {"parameterId":"length","expression":"20 mm"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let wire = crate::test_support::review::wire(&result);
    let native = wire["design"]["features"][0]["id"].as_str().unwrap();
    let native = native.rsplit_once('#').unwrap().1;
    let constraint = |name: &str| {
        wire["design"]["sketch_constraints"]
            .as_array()
            .unwrap()
            .iter()
            .find(|row| row["id"] == id("constraint", &format!("{native}/{name}")))
            .unwrap_or_else(|| panic!("{}", wire["design"]["sketch_constraints"]))
            .clone()
    };
    let curve =
        |name: &str| json!({"kind":"entity","value":id("entity", &format!("{native}/{name}"))});
    let pierce = constraint("pierce");
    assert_eq!(pierce["relation"]["kind"], "native");
    assert_eq!(pierce["relation"]["value"]["kind"], "onshape:PIERCE");
    assert_eq!(
        pierce["relation"]["value"]["operands"],
        json!([curve("outline.side0.end"), curve("outline.side1")])
    );
    assert_eq!(
        pierce["native_options"]["onshape:externalFirst"]["value"]["picks"]["value"][0]["native"]
            ["value"],
        json!({"kind":"text","value":"JHD"})
    );
    let driven = constraint("driven");
    assert_eq!(driven["relation"]["value"]["kind"], "onshape:LENGTH");
    assert_eq!(
        driven["relation"]["value"]["operands"],
        json!([curve("outline.side0")])
    );
    assert_eq!(
        driven["native_options"]["onshape:length"]["value"]["value"],
        "20 mm"
    );
    assert!(wire["design"]["features"][0].get("unstated").is_none());
    crate::test_support::review::validate(result);
}

#[test]
fn a_constraint_no_relation_holds_leaves_its_sketch_unstated_in_part() {
    let bytes = changed(|response| {
        response["features"][0]["constraints"] = json!([
            {"constraintType":"PIERCE","parameters":[
                {"parameterId":"localFirst","value":"outline.side0"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let wire = crate::test_support::review::wire(&result);
    assert_eq!(wire["design"]["features"][0]["unstated"], "members");
    crate::test_support::review::validate(result);
}

fn constraint(result: &cadmpeg_ir::codec::DecodeResult, name: &str) -> serde_json::Value {
    let wire = crate::test_support::review::wire(result);
    let id = id("constraint", &format!("drawn-profile/{name}"));
    wire["design"]["sketch_constraints"]
        .as_array()
        .unwrap()
        .iter()
        .find(|row| row["id"] == id)
        .unwrap_or_else(|| panic!("{id} is not stated"))
        .clone()
}

fn wave(poles: [f64; 8], first_knot: f64) -> serde_json::Value {
    json!({
        "btType":"BTMSketchCurveSegment-155","entityId":"wave","startPointId":"wave.start","endPointId":"wave.end",
        "startParam":0.0,"endParam":2.0,
        "geometry":{"btType":"BTCurveGeometrySpline-118","isPeriodic":false,"isRational":false,"dimension":2,"degree":3,
            "controlPointCount":4,"controlPoints":poles,
            "knots":[first_knot,0.0,0.0,0.0,2.0,2.0,2.0,2.0]}})
}

#[test]
fn a_relation_at_a_spline_end_names_its_outer_pole() {
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let poles = [0.02, 0.0, 0.025, 0.005, 0.03, 0.0, 0.035, 0.005];
        sketch["entities"]
            .as_array_mut()
            .unwrap()
            .push(wave(poles, 0.0));
        sketch["constraints"] = json!([
            {"constraintType":"COINCIDENT","entityId":"joined","parameters":[
                {"parameterId":"localFirst","value":"line0.end"},
                {"parameterId":"localSecond","value":"wave.start"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let point = |name: &str| json!({"kind":"entity","value":id("entity", &format!("drawn-profile/{name}"))});
    assert_eq!(
        constraint(&result, "joined")["relation"],
        json!({"kind":"coincident","value":{"a":point("outline.side0.end"),"b":point("wave.start")}})
    );
    crate::test_support::review::validate(result);
}

#[test]
fn a_relation_at_a_spline_end_keeps_its_other_operand_and_its_dimension() {
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let poles = [0.0, 0.03, 0.005, 0.035, 0.01, 0.03, 0.015, 0.035];
        sketch["entities"]
            .as_array_mut()
            .unwrap()
            .push(wave(poles, -1.0));
        sketch["constraints"] = json!([
            {"constraintType":"COINCIDENT","entityId":"joined","parameters":[
                {"parameterId":"localFirst","value":"line0.end"},
                {"parameterId":"localSecond","value":"wave.start"}]},
            {"constraintType":"DISTANCE","entityId":"apart","parameters":[
                {"parameterId":"localFirst","value":"wave.start"},
                {"parameterId":"localSecond","value":"line0.end"},
                {"parameterId":"distance","expression":"30 mm"},
                {"parameterId":"direction","value":"MINIMUM"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let end = json!({"kind":"entity","value":id("entity", "drawn-profile/outline.side0.end")});
    let wave = json!({"kind":"text","value":{"kind":"literal","value":"wave.start"}});
    let joined = constraint(&result, "joined");
    assert_eq!(
        joined["relation"],
        json!({"kind":"native","value":{"kind":"onshape:COINCIDENT","operands":[end],"values":[]}})
    );
    assert_eq!(
        joined["native_options"],
        json!({"onshape:localSecond":wave})
    );
    let apart = constraint(&result, "apart");
    assert_eq!(
        apart["relation"],
        json!({"kind":"native","value":{"kind":"onshape:DISTANCE","operands":[end],"values":[
            {"kind":"length","value":{"kind":"parameter","value":id("parameter", "drawn-profile/apart")}}]}})
    );
    assert_eq!(
        apart["native_options"],
        json!({"onshape:localFirst":wave,
            "onshape:direction":{"kind":"text","value":{"kind":"literal","value":"MINIMUM"}}})
    );
    crate::test_support::review::validate(result);
}

#[test]
fn stored_length_quantities_and_point_axes_are_typed() {
    for (direction, axis) in [
        ("MINIMUM", "aligned"),
        ("HORIZONTAL", "horizontal"),
        ("VERTICAL", "vertical"),
    ] {
        let bytes = changed(|response| {
            response["features"][0]["constraints"] = json!([
                {"constraintType":"DISTANCE","entityId":"spacing","parameters":[
                    {"parameterId":"localFirst","value":"line0.start"},
                    {"parameterId":"localSecond","value":if direction == "VERTICAL" { "line1.end" } else { "line0.end" }},
                    {"parameterId":"length","expression":if direction == "VERTICAL" { "10 mm" } else { "20 mm" }},
                    {"parameterId":"direction","value":direction}]},
                {"constraintType":"HORIZONTAL","entityId":"axis","parameters":[
                    {"parameterId":"localFirst","value":"line0.start"},
                    {"parameterId":"localSecond","value":"line0.end"}]}
            ]);
        });
        let result = crate::test_support::review::decode(&bytes);
        let distance = constraint(&result, "spacing");
        assert_eq!(distance["relation"]["kind"], "distance");
        assert_eq!(distance["relation"]["value"]["along"]["kind"], axis);
        assert_eq!(
            constraint(&result, "axis")["relation"]["kind"],
            "horizontal"
        );
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_point_and_line_midpoint_is_typed_and_a_line_point_is_native() {
    for (point, expected) in [("middle-point", "midpoint"), ("outline.side0", "native")] {
        let bytes = changed(|response| {
            response["features"][0]["entities"]
                .as_array_mut()
                .unwrap()
                .push(json!({
                    "btType":"BTMSketchPoint-158","entityId":"middle-point","x":0.02,"y":0.005
                }));
            response["features"][0]["constraints"] = json!([
                {"constraintType":"MIDPOINT","entityId":"middle","parameters":[
                    {"parameterId":"localEntity1","value":point},
                    {"parameterId":"localEntity2","value":"outline.side1"}]}
            ]);
        });
        let result = crate::test_support::review::decode(&bytes);
        assert_eq!(constraint(&result, "middle")["relation"]["kind"], expected);
        crate::test_support::review::validate(result);
    }
}

#[test]
fn origin_constraints_accept_either_coincident_operand_order() {
    for (kind, external, local, expected) in [
        ("COINCIDENT", "externalFirst", "localSecond", "coincident"),
        ("HORIZONTAL", "externalSecond", "localFirst", "horizontal"),
        ("VERTICAL", "externalSecond", "localFirst", "vertical"),
    ] {
        let bytes = changed(|response| {
            response["features"][0]["constraints"] = json!([
                {"constraintType":kind,"entityId":"at-origin","parameters":[
                    {"parameterId":local,"value":"line0.start"},
                    {"parameterId":external,"queries":[{"queryString":"qOrigin(EntityType.VERTEX)"}]}]}
            ]);
        });
        let result = crate::test_support::review::decode(&bytes);
        assert_eq!(
            constraint(&result, "at-origin")["relation"]["kind"],
            expected
        );
        crate::test_support::review::validate(result);
    }
}

#[test]
fn ellipse_diameters_and_invalid_radial_carriers_stay_native() {
    let bytes = changed(|response| {
        response["features"][0]["constraints"] = json!([
            {"constraintType":"MAJOR_DIAMETER","entityId":"major","parameters":[
                {"parameterId":"localFirst","value":"outline.side0"},
                {"parameterId":"length","expression":"20 mm"}]},
            {"constraintType":"MINOR_DIAMETER","entityId":"minor","parameters":[
                {"parameterId":"localFirst","value":"outline.side0"},
                {"parameterId":"length","expression":"10 mm"}]},
            {"constraintType":"RADIUS","entityId":"bad-radius","parameters":[
                {"parameterId":"localFirst","value":"outline.side0"},
                {"parameterId":"length","expression":"10 mm"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    for name in ["major", "minor", "bad-radius"] {
        assert_eq!(constraint(&result, name)["relation"]["kind"], "native");
    }
    crate::test_support::review::validate(result);
}

#[test]
fn an_unstated_distance_keeps_its_decoded_quantity() {
    let bytes = changed(|response| {
        response["features"][0]["constraints"] = json!([
            {"constraintType":"DISTANCE","entityId":"unknown-axis","parameters":[
                {"parameterId":"localFirst","value":"line0.start"},
                {"parameterId":"localSecond","value":"line0.end"},
                {"parameterId":"length","expression":"20 mm"},
                {"parameterId":"direction","value":"OTHER"}]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let row = constraint(&result, "unknown-axis");
    assert_eq!(row["relation"]["kind"], "native");
    assert_eq!(
        row["relation"]["value"]["values"],
        json!([
            {"kind":"length","value":{"kind":"parameter","value":id("parameter", "drawn-profile/unknown-axis")}}
        ])
    );
    crate::test_support::review::validate(result);
}

fn line(
    entity: &str,
    start: [f64; 2],
    direction: [f64; 2],
    construction: bool,
) -> serde_json::Value {
    json!({
        "btType":"BTMSketchCurveSegment-155","entityId":entity,"isConstruction":construction,
        "startParam":0.0,"endParam":0.01,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":start[0],"pntY":start[1],
            "dirX":direction[0],"dirY":direction[1]}
    })
}

fn coincident(name: &str, first: &str, second: &str) -> serde_json::Value {
    json!({"constraintType":"COINCIDENT","entityId":name,"parameters":[
        {"parameterId":"localFirst","value":first},
        {"parameterId":"localSecond","value":second}]})
}

fn drawn(name: &str) -> serde_json::Value {
    json!({"kind":"entity","value":id("entity", &format!("drawn-profile/{name}"))})
}

#[test]
fn a_curve_with_no_point_ids_names_its_points_by_its_own_id() {
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let entities = sketch["entities"].as_array_mut().unwrap();
        entities.push(line("across", [0.1, 0.0], [1.0, 0.0], false));
        entities.push(line("upward", [0.11, 0.0], [0.0, 1.0], false));
        // Clockwise from (0.21, 0.1): that point is its counterclockwise end.
        entities.push(json!({
            "btType":"BTMSketchCurveSegment-155","entityId":"bend",
            "startParam":0.0,"endParam":std::f64::consts::FRAC_PI_2,
            "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":0.2,"yCenter":0.1,
                "xDir":1.0,"yDir":0.0,"radius":0.01,"clockwise":true}
        }));
        entities.push(json!({
            "btType":"BTMSketchCurve-4","entityId":"round",
            "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":0.3,"yCenter":0.1,"radius":0.01}
        }));
        for (entity, x) in [("on-bend", 0.21), ("on-round", 0.3)] {
            entities.push(json!({"btType":"BTMSketchPoint-158","entityId":entity,"x":x,"y":0.1}));
        }
        sketch["constraints"] = json!([
            coincident("corner", "across.end", "upward.start"),
            coincident("turn", "bend.start", "on-bend"),
            coincident("middle", "round.center", "on-round"),
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    for (name, a, b) in [
        ("corner", "across.end", "upward.start"),
        ("turn", "bend.end", "on-bend"),
        ("middle", "round.center", "on-round"),
    ] {
        assert_eq!(
            constraint(&result, name)["relation"],
            json!({"kind":"coincident","value":{"a":drawn(a),"b":drawn(b)}})
        );
    }
    crate::test_support::review::validate(result);
}

#[test]
fn a_stored_point_id_wins_over_the_spelling_of_another_curve() {
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let first = sketch["entities"][0].as_object_mut().unwrap();
        first.remove("startPointId");
        first.remove("endPointId");
        sketch["entities"][1]["startPointId"] = json!("outline.side0.end");
        sketch["constraints"] = json!([coincident("named", "outline.side0.end", "line2.end")]);
    });
    let result = crate::test_support::review::decode(&bytes);
    assert_eq!(
        constraint(&result, "named")["relation"]["value"]["a"],
        drawn("outline.side1.start")
    );
}

fn centerline(second: &str, direction: &str) -> serde_json::Value {
    json!({"constraintType":"CENTERLINE_DIMENSION","entityId":"across-axis","parameters":[
        {"parameterId":"localFirst","value":"axis"},
        {"parameterId":"localSecond","value":second},
        {"parameterId":"direction","value":direction},
        {"parameterId":"length","expression":"30 mm"}]})
}

fn centerline_bytes(second: &str, direction: &str) -> Vec<u8> {
    changed(|response| {
        let sketch = &mut response["features"][0];
        sketch["entities"].as_array_mut().unwrap().push(line(
            "axis",
            [0.0, -0.005],
            [1.0, 0.0],
            true,
        ));
        sketch["constraints"] = json!([centerline(second, direction)]);
    })
}

#[test]
fn a_centerline_dimension_is_the_doubled_distance_to_the_line() {
    // The point is 15 mm from the line.
    let result = crate::test_support::review::decode(&centerline_bytes("line1.end", "MINIMUM"));
    assert_eq!(
        constraint(&result, "across-axis")["relation"],
        json!({"kind":"distance","value":{
            "a":drawn("outline.side1.end"),"b":drawn("axis"),
            "along":{"kind":"aligned"},"doubled":true,
            "value":{"kind":"parameter","value":id("parameter", "drawn-profile/across-axis")}}})
    );
    crate::test_support::review::validate(result);
}

#[test]
fn a_centerline_dimension_of_another_form_stays_native() {
    for (second, direction) in [("outline.side2", "MINIMUM"), ("line1.end", "HORIZONTAL")] {
        let result = crate::test_support::review::decode(&centerline_bytes(second, direction));
        let row = constraint(&result, "across-axis");
        assert_eq!(row["relation"]["kind"], "native");
        assert_eq!(
            row["relation"]["value"]["kind"],
            "onshape:CENTERLINE_DIMENSION"
        );
        let reason = if direction == "MINIMUM" {
            "a centerline dimension needs one point and one line"
        } else {
            "a directed centerline dimension is not supported yet"
        };
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.message.contains(reason)));
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_dimension_to_an_operand_outside_the_sketch_says_so() {
    for (query, reason) in [
        (
            json!({"deterministicIds":["JHD"]}),
            "a dimension operand points outside the sketch",
        ),
        (
            json!({"queryString":"qOrigin(EntityType.VERTEX)"}),
            "the solved sketch measures",
        ),
    ] {
        let bytes = changed(|response| {
            response["features"][0]["constraints"] = json!([
                {"constraintType":"DISTANCE","entityId":"outward","parameters":[
                    {"parameterId":"externalFirst","queries":[query.clone()]},
                    {"parameterId":"localSecond","value":"line1.end"},
                    {"parameterId":"length","expression":"30 mm"}]}
            ]);
        });
        let result = crate::test_support::review::decode(&bytes);
        assert_eq!(
            constraint(&result, "outward")["relation"]["value"]["kind"],
            "onshape:DISTANCE"
        );
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.message.contains(reason)));
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_mirror_about_a_sketch_line_is_symmetric() {
    let line = |name: &str, x: f64, direction: f64| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,
            "startPointId":format!("{name}.start"),"endPointId":format!("{name}.end"),
            "startParam":0.0,"endParam":0.01,
            "geometry":{"btType":"BTCurveGeometryLine-117","pntX":x,"pntY":0.03,
                "dirX":direction,"dirY":0.0}})
    };
    let mirror = |name: &str, first: &str, second: &str, about: &str| {
        json!({"constraintType":"MIRROR","entityId":name,"parameters":[
            {"parameterId":"localFirst","value":first},
            {"parameterId":"localSecond","value":second},
            {"parameterId":about,"value":"axis"}]})
    };
    let bytes = changed(|response| {
        let sketch = &mut response["features"][0];
        let entities = sketch["entities"].as_array_mut().unwrap();
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":"axis",
            "startPointId":"axis.start","endPointId":"axis.end","startParam":0.0,"endParam":0.01,
            "isConstruction":true,"geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.0,
                "pntY":0.03,"dirX":0.0,"dirY":1.0}}),
        );
        entities.push(line("right", 0.005, 1.0));
        entities.push(line("left", -0.005, -1.0));
        sketch["constraints"] = json!([
            mirror("curves", "right", "left", "localMirror"),
            mirror("points", "right.end", "left.end", "localMirror"),
            mirror("mixed", "right", "left.end", "localMirror"),
            mirror("outside", "right", "left", "externalMirror"),
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let entity = |name: &str| json!({"kind":"entity","value":id("entity", &format!("drawn-profile/{name}"))});
    for (name, a, b) in [
        ("curves", "right", "left"),
        ("points", "right.end", "left.end"),
    ] {
        assert_eq!(
            constraint(&result, name)["relation"],
            json!({"kind":"symmetric","value":{"a":entity(a),"b":entity(b),"about":entity("axis")}})
        );
    }
    for name in ["mixed", "outside"] {
        assert_eq!(constraint(&result, name)["relation"]["kind"], "native");
    }
    for reason in [
        "a sketch mirror pairs two points or two curves of one kind",
        "the mirror line lies outside the sketch",
    ] {
        assert!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.message.contains(reason)),
            "{reason}"
        );
    }
    crate::test_support::review::validate(result);
}

#[test]
fn origin_coincident_on_tilted_offset_plane_keeps_typed_relation() {
    let d = std::f64::consts::FRAC_1_SQRT_2;
    let base = super::projection::face_sketch_bundle([d, d, 0.0], true);
    let bytes = crate::test_support::projection::rewritten(&base, |name, bytes| {
        if name.ends_with("bodydetails/2.json") {
            let mut value: serde_json::Value =
                cadmpeg_core::serde_erase::json::from_slice(bytes).unwrap();
            value["bodies"][0]["faces"][0]["surface"]["origin"] = json!([0.01 * d, 0.01 * d, 0.0]);
            *bytes = cadmpeg_core::serde_erase::json::to_vec(&value).unwrap();
        } else if name.ends_with("features.json") {
            let mut response: serde_json::Value =
                cadmpeg_core::serde_erase::json::from_slice(bytes).unwrap();
            response["features"][2]["plane"] = json!({
                "origin": {"x": 0.01 * d + 1e-10 * d, "y": 0.01 * d - 1e-10 * d, "z": 0.0},
                "normal": {"x": d, "y": d, "z": 0.0},
                "x": {"x": d, "y": -d, "z": 0.0}
            });
            response["features"][2]["constraints"] = json!([
                {"constraintType": "COINCIDENT", "entityId": "on-origin", "parameters": [
                    {"parameterId": "localFirst", "value": "line0.start"},
                    {"parameterId": "externalSecond", "queries": [{"deterministicIds": ["IB"]}]}
                ]}
            ]);
            *bytes = cadmpeg_core::serde_erase::json::to_vec(&response).unwrap();
        }
    });
    let result = crate::test_support::review::decode(&bytes);
    let wire = crate::test_support::review::wire(&result);
    let target = id("constraint", "side-sketch/on-origin");
    let row = wire["design"]["sketch_constraints"]
        .as_array()
        .unwrap()
        .iter()
        .find(|row| row["id"] == target)
        .unwrap_or_else(|| panic!("{}", wire["design"]["sketch_constraints"]));
    assert_eq!(row["relation"]["kind"], "coincident", "{row}");
    crate::test_support::review::validate(result);
}

#[test]
fn horizontal_to_model_origin_on_offset_face_does_not_target_sketch_origin() {
    let base = super::projection::face_sketch_bundle([0.0, 0.0, 1.0], true);
    let bytes = crate::test_support::projection::rewritten(&base, |name, bytes| {
        if name.ends_with("bodydetails/2.json") {
            let mut value: serde_json::Value =
                cadmpeg_core::serde_erase::json::from_slice(bytes).unwrap();
            value["bodies"][0]["faces"][0]["surface"]["origin"] = json!([0.01, 0.02, 0.005]);
            *bytes = cadmpeg_core::serde_erase::json::to_vec(&value).unwrap();
        } else if name.ends_with("features.json") {
            let mut response: serde_json::Value =
                cadmpeg_core::serde_erase::json::from_slice(bytes).unwrap();
            response["features"][2]["plane"] = json!({
                "origin": {"x": 0.01, "y": 0.02, "z": 0.005},
                "normal": {"x": 0.0, "y": 0.0, "z": 1.0},
                "x": {"x": 1.0, "y": 0.0, "z": 0.0}
            });
            response["features"][2]["constraints"] = json!([
                {"constraintType": "HORIZONTAL", "entityId": "horiz-origin", "parameters": [
                    {"parameterId": "localFirst", "value": "line0.start"},
                    {"parameterId": "externalSecond", "queries": [{"queryString": "qOrigin(EntityType.VERTEX)"}]}
                ]}
            ]);
            *bytes = cadmpeg_core::serde_erase::json::to_vec(&response).unwrap();
        }
    });
    let result = crate::test_support::review::decode(&bytes);
    let wire = crate::test_support::review::wire(&result);
    let target = id("constraint", "side-sketch/horiz-origin");
    let row = wire["design"]["sketch_constraints"]
        .as_array()
        .unwrap()
        .iter()
        .find(|row| row["id"] == target)
        .unwrap_or_else(|| panic!("{}", wire["design"]["sketch_constraints"]));
    assert_ne!(
        row["relation"]["value"]["b"],
        json!({"kind": "frame", "value": "origin"}),
        "{row}"
    );
    crate::test_support::review::validate(result);
}

#[test]
fn repeated_endpoint_id_keeps_sketch_geometry() {
    let bytes = changed(|response| {
        response["features"][0]["entities"][1]["startPointId"] = json!("line0.start");
        response["features"][0]["constraints"] = json!([
            {"constraintType":"COINCIDENT","entityId":"dup-coincident","parameters":[
                {"parameterId":"localFirst","value":"line0.start"},
                {"parameterId":"localSecond","value":"line2.start"}
            ]},
            {"constraintType":"HORIZONTAL","entityId":"unrelated-horiz","parameters":[
                {"parameterId":"localFirst","value":"outline.side0"}
            ]}
        ]);
    });
    let result = crate::test_support::review::decode(&bytes);
    let wire = crate::test_support::review::wire(&result);
    assert!(
        wire["design"]["sketch_entities"].as_array().unwrap().len() >= 4,
        "sketch geometry must be kept despite repeated endpoint id"
    );
    assert!(
        result.report().losses.iter().any(|loss| {
            loss.code.to_string() == "onshape/record.malformed"
                && loss.message.contains("line0.start")
        }),
        "expected record.malformed loss for line0.start: {:?}",
        result.report().losses
    );
    assert_eq!(
        constraint(&result, "dup-coincident")["relation"]["kind"],
        "native"
    );
    assert_eq!(
        constraint(&result, "unrelated-horiz")["relation"]["kind"],
        "horizontal"
    );
    crate::test_support::review::validate(result);
}
