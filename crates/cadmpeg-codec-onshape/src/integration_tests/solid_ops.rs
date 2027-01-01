// SPDX-License-Identifier: Apache-2.0
//! Solid feature stored parameter forms.
use crate::test_support::{fixture, review};
use cadmpeg_core::json;
use serde_json::Value;

fn selected(key: &str) -> Value {
    json!({"parameterId": key, "queries": [
        {"btType": "BTMIndividualQuery-138", "deterministicIds": ["selected"]}
    ]})
}

fn operation(kind: &str, parameters: &Value) -> Value {
    let result = review::decode(&review::plate_bundle(kind, parameters));
    let operation = review::design_operation(result.ir(), "Corner round");
    review::validate(result);
    operation
}

#[test]
fn delete_selected_bodies() {
    let op = operation(
        "deleteBodies",
        &json!([
            selected("entities"), {"parameterId":"compositePartOption","value":"DELETE"},
            {"parameterId":"nonCompositeEntities","queries":[]}
        ]),
    );
    assert_eq!(op["kind"], "delete_bodies");
    assert_eq!(op["value"]["retain"], "delete_selected");
}

#[test]
fn translate_components_moves_or_copies_one_part() {
    for copy in [false, true] {
        let op = operation(
            "transform",
            &json!([
                selected("entities"), {"parameterId":"transformType","value":"TRANSLATION_3D"},
                {"parameterId":"dx","expression":"2 mm"},
                {"parameterId":"dy","expression":"3 mm"},
                {"parameterId":"dz","expression":"-4 mm"},
                {"parameterId":"makeCopy","value":copy}
            ]),
        );
        assert_eq!(op["kind"], "transform_bodies");
        assert_eq!(
            op["value"]["transformation"]["steps"][0]["kind"],
            "components"
        );
        assert_eq!(
            op["value"]["transformation"]["steps"][0]["value"]["delta"],
            json!([{"kind":"literal","value":2.0},{"kind":"literal","value":3.0},{"kind":"literal","value":-4.0}])
        );
        assert_eq!(
            op["value"]["mode"]["kind"],
            if copy { "copy" } else { "move" }
        );
    }
}

#[test]
fn mirror_parts_and_faces() {
    for kind in ["PART", "FACE"] {
        let op = operation(
            "mirror",
            &json!([
                selected(if kind == "PART" { "entities" } else { "faces" }),
                selected("mirrorPlane"), {"parameterId":"patternType","value":kind},
                {"parameterId":"operationType","value":"NEW"}
            ]),
        );
        assert_eq!(op["kind"], "pattern");
        assert_eq!(
            op["value"]["seeds"]["kind"],
            if kind == "PART" { "bodies" } else { "faces" }
        );
        assert_eq!(op["value"]["layout"]["kind"], "mirror");
    }
}

#[test]
fn thicken_symmetric_total_thickness() {
    let op = operation(
        "thicken",
        &json!([
            selected("entities"), {"parameterId":"midplane","value":true},
            {"parameterId":"keepTools","value":false},
            {"parameterId":"thickness","expression":"6 mm"},
            {"parameterId":"operationType","value":"NEW"}
        ]),
    );
    assert_eq!(op["kind"], "thicken");
    assert_eq!(
        op["value"]["thickness"],
        json!({"kind":"symmetric","value":{"kind":"literal","value":6.0}})
    );
}

#[test]
fn thicken_offsets_swap_with_opposite_direction() {
    for reverse in [false, true] {
        let op = operation(
            "thicken",
            &json!([
                selected("entities"), {"parameterId":"midplane","value":false},
                {"parameterId":"keepTools","value":false},
                {"parameterId":"oppositeDirection","value":reverse},
                {"parameterId":"thickness1","expression":"2 mm"},
                {"parameterId":"thickness2","expression":"1 mm"},
                {"parameterId":"operationType","value":"NEW"}
            ]),
        );
        assert_eq!(op["kind"], "thicken");
        assert_eq!(op["value"]["thickness"]["kind"], "offsets");
        assert_eq!(
            op["value"]["thickness"]["value"]["outside"]["value"],
            if reverse { 1.0 } else { 2.0 }
        );
        assert_eq!(
            op["value"]["thickness"]["value"]["inside"]["value"],
            if reverse { 2.0 } else { 1.0 }
        );
    }
}

#[test]
fn unsupported_solid_forms_keep_parameters_and_named_losses() {
    for (kind, code) in [
        ("draft", "draft.form-unsupported"),
        ("rib", "rib.form-unsupported"),
        ("enclose", "enclose.cells-unresolved"),
        ("transform", "transform.form-unsupported"),
        ("mirror", "mirror.form-unsupported"),
        ("deleteBodies", "delete-bodies.form-unsupported"),
        ("thicken", "thicken.form-unsupported"),
    ] {
        let result = review::decode(&review::plate_bundle(
            kind,
            &json!([
                selected("entities"),
                {"parameterId":"transformType","value":"OTHER"},
                {"parameterId":"patternType","value":"OTHER"},
                {"parameterId":"compositePartOption","value":"DISSOLVE"},
                {"parameterId":"keepTools","value":true}
            ]),
        ));
        assert!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code.to_string() == format!("onshape/{code}")),
            "{kind}"
        );
        let op = review::design_operation(result.ir(), "Corner round");
        assert_eq!(op["kind"], "unresolved");
        assert!(!op["value"]["native_options"]
            .as_object()
            .unwrap()
            .is_empty());
        review::validate(result);
    }
}

#[test]
fn rotate_about_a_straight_input_edge() {
    let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            value["features"][2]["featureType"] = json!("transform");
            value["features"][2]["parameters"] = json!([
                selected("entities"),
                {"parameterId":"transformType","value":"ROTATION"},
                {"parameterId":"transformAxis","queries":[{"deterministicIds":["upright"]}]},
                {"parameterId":"angle","expression":"90 deg"},
                {"parameterId":"oppositeDirection","value":true},
                {"parameterId":"makeCopy","value":false}
            ]);
        }
    });
    let result = review::decode(&bytes);
    let op = review::design_operation(result.ir(), "Corner round");
    assert_eq!(op["kind"], "transform_bodies");
    let step = &op["value"]["transformation"]["steps"][0];
    assert_eq!(step["kind"], "rotate");
    let angle = step["value"]["angle"]["value"].as_f64().unwrap();
    assert!((angle + std::f64::consts::FRAC_PI_2).abs() < 1e-12);
    review::validate(result);
}

#[test]
fn expression_dimensions_keep_owned_bindings() {
    for (kind, parameters, path) in [
        (
            "transform",
            json!([
                selected("entities"), {"parameterId":"transformType","value":"TRANSLATION_3D"},
                {"parameterId":"dx","expression":"#gap * 2"},
                {"parameterId":"dy","expression":"0 mm"},
                {"parameterId":"dz","expression":"0 mm"},
                {"parameterId":"makeCopy","value":false}
            ]),
            "/value/transformation/steps/0/value/delta/0",
        ),
        (
            "thicken",
            json!([
                selected("entities"), {"parameterId":"midplane","value":true},
                {"parameterId":"keepTools","value":false},
                {"parameterId":"thickness","expression":"#gap * 2"},
                {"parameterId":"operationType","value":"NEW"}
            ]),
            "/value/thickness/value",
        ),
    ] {
        let bytes = crate::test_support::projection::with_variables(
            &review::plate_bundle(kind, &parameters),
            &[crate::test_support::projection::variable(
                "gap-variable",
                "gap",
                "LENGTH",
                "lengthValue",
                "3 mm",
            )],
            |_| {},
        );
        let result = review::decode(&bytes);
        let op = review::design_operation(result.ir(), "Corner round");
        let dimension = op.pointer(path).unwrap();
        assert_eq!(dimension["kind"], "parameter");
        assert!(dimension["value"].as_str().is_some());
        review::validate(result);
    }
}

#[test]
fn missing_and_malformed_solid_controls_remain_unresolved() {
    for control in [None, Some(json!("false"))] {
        let mut parameters = json!([
            selected("entities"), {"parameterId":"transformType","value":"TRANSLATION_3D"},
            {"parameterId":"dx","expression":"2 mm"},
            {"parameterId":"dy","expression":"3 mm"},
            {"parameterId":"dz","expression":"4 mm"}
        ]);
        if let Some(value) = control {
            parameters
                .as_array_mut()
                .unwrap()
                .push(json!({"parameterId":"makeCopy","value":value}));
        }
        let result = review::decode(&review::plate_bundle("transform", &parameters));
        assert_eq!(
            review::design_operation(result.ir(), "Corner round")["kind"],
            "unresolved"
        );
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.to_string() == "onshape/history.design-operation-unresolved"));
        assert!(!result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.to_string() == "onshape/transform.form-unsupported"));
        review::validate(result);
    }
}

#[test]
fn expression_rotation_encodes_reverse_once() {
    for reverse in [false, true] {
        let bytes = crate::test_support::projection::with_variables(
            &review::plate_bundle(
                "transform",
                &json!([
                    selected("entities"), {"parameterId":"transformType","value":"ROTATION"},
                    {"parameterId":"transformAxis","queries":[{"deterministicIds":["upright"]}]},
                    {"parameterId":"angle","expression":"#turn * 2"},
                    {"parameterId":"oppositeDirection","value":reverse},
                    {"parameterId":"makeCopy","value":false}
                ]),
            ),
            &[crate::test_support::projection::variable(
                "turn-variable",
                "turn",
                "ANGLE",
                "angleValue",
                "45 deg",
            )],
            |_| {},
        );
        let result = review::decode(&bytes);
        let op = review::design_operation(result.ir(), "Corner round");
        let step = &op["value"]["transformation"]["steps"][0]["value"];
        assert_eq!(
            step["angle"]["kind"],
            if reverse { "negated" } else { "parameter" }
        );
        assert!(step["axis"]["inputs"]
            .as_array()
            .unwrap()
            .iter()
            .all(|input| input["reversed"].is_null()));
        review::validate(result);
    }
}

#[test]
fn rows_of_the_other_modes_leave_nothing_unstated() {
    let unused = |key: &str| json!({"parameterId":key,"queries":[]});
    let transform = |kind: &str| {
        json!([
            selected("entities"), {"parameterId":"transformType","value":kind},
            {"parameterId":"transformAxis","queries":[{"deterministicIds":["upright"]}]},
            {"parameterId":"oppositeDirection","value":false},
            {"parameterId":"angle","expression":"30 deg"},
            {"parameterId":"dx","expression":"2 mm"}, {"parameterId":"dy","expression":"3 mm"},
            {"parameterId":"dz","expression":"4 mm"}, {"parameterId":"distance","expression":"25 mm"},
            {"parameterId":"uniform","value":true}, {"parameterId":"scale","expression":"1"},
            {"parameterId":"secondaryAxisType","value":"PLUS_X"},
            unused("transformLine"), unused("scalePoint"), unused("baseConnector"),
            {"parameterId":"makeCopy","value":false}
        ])
    };
    let mirror = |kind: &str| {
        json!([
            {"parameterId":"patternType","value":kind},
            {"parameterId":"operationType","value":"NEW"},
            selected("entities"), selected("faces"), selected("mirrorPlane"),
            {"parameterId":"instanceFunction","featureIds":[]},
            {"parameterId":"defaultScope","value":false}, unused("booleanScope")
        ])
    };
    for (kind, rows, unread) in [
        ("transform", transform("ROTATION"), false),
        ("transform", transform("TRANSLATION_3D"), false),
        ("mirror", mirror("PART"), false),
        ("mirror", mirror("FACE"), false),
        ("mirror", mirror("PART"), true),
    ] {
        let mut rows = rows;
        if unread {
            let other = json!({"parameterId":"otherSetting","value":true});
            rows.as_array_mut().unwrap().push(other);
        }
        let result = review::decode(&review::plate_bundle(kind, &rows));
        let operation = review::design_operation(result.ir(), "Corner round");
        assert_ne!(operation["kind"], "unresolved", "{rows}");
        let unprojected = crate::loss::OnshapeLossCode::DesignParameterUnprojected;
        assert_eq!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| unprojected.matches(loss)),
            unread,
            "{rows}"
        );
        review::validate(result);
    }
}

#[test]
fn feature_mirror_seeds_plane_refusals_and_replay() {
    for mode in [
        "typed",
        "unused scope",
        "later",
        "plane",
        "boolean",
        "scope",
        "reapply",
        "unread",
    ] {
        let mut seed_id = Value::Null;
        let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
            if !path.ends_with("/features.json") {
                return;
            }
            seed_id = value["features"][1]["featureId"].clone();
            let seed = if mode == "later" {
                let mut later = value["features"][1].clone();
                later["featureId"] = json!("LaterExtrude");
                later["name"] = json!("Later extrude");
                value["features"].as_array_mut().unwrap().push(later);
                json!("LaterExtrude")
            } else {
                seed_id.clone()
            };
            let mut parameters = json!([
                {"parameterId":"patternType","value":"FEATURE"},
                {"parameterId":"instanceFunction","featureIds":[seed]},
                {"parameterId":"operationType","value":if mode == "boolean" {"ADD"} else {"NEW"}},
                {"parameterId":"reapplyFeatures","value":mode == "reapply"},
                selected("mirrorPlane")
            ]);
            if mode == "plane" {
                parameters[4]["queries"] = json!([]);
            }
            if mode == "scope" {
                parameters
                    .as_array_mut()
                    .unwrap()
                    .push(selected("booleanScope"));
            }
            if mode == "unused scope" {
                parameters.as_array_mut().unwrap().extend([
                    json!({"parameterId":"defaultScope","value":false}),
                    json!({"parameterId":"booleanScope","queries":[]}),
                ]);
            }
            if mode == "unread" {
                parameters.as_array_mut().unwrap().push(json!({"parameterId":"featurePatternScope","queries":[{"deterministicIds":["selected"]}]}));
            }
            value["features"][2]["featureType"] = json!("mirror");
            value["features"][2]["parameters"] = parameters;
        });
        let result = review::decode(&bytes);
        let op = review::design_operation(result.ir(), "Corner round");
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.to_string() == "onshape/history.not-supported"));
        if matches!(mode, "typed" | "unused scope" | "unread") {
            assert_eq!(op["kind"], "pattern");
            assert_eq!(op["value"]["seeds"]["kind"], "features");
            assert!(op["value"]["seeds"]
                .to_string()
                .contains(&crate::reader::id("feature", seed_id.as_str().unwrap())));
            assert_eq!(op["value"]["layout"]["kind"], "mirror");
            assert!(op["value"]["layout"]["value"]["plane"]["inputs"]
                .to_string()
                .contains("selected"));
            assert!(!result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code.to_string() == "onshape/mirror.form-unsupported"));
            if mode == "unread" {
                assert!(result
                    .report()
                    .losses
                    .iter()
                    .any(|loss| loss.code.to_string()
                        == "onshape/history.parameter-not-projected"
                        && loss.message.contains("featurePatternScope")));
            }
        } else {
            assert_eq!(op["kind"], "unresolved", "{mode}");
        }
        if mode == "later" {
            let codes: Vec<_> = result
                .report()
                .losses
                .iter()
                .map(|loss| loss.code.to_string())
                .collect();
            assert!(
                codes
                    .iter()
                    .any(|code| code == "onshape/history.design-operation-unresolved"),
                "{codes:?}"
            );
            assert!(
                !codes
                    .iter()
                    .any(|code| code == "onshape/mirror.form-unsupported"),
                "{codes:?}"
            );
        }
        review::validate(result);
    }
}

#[test]
fn mirror_plane_frames_follow_plane_equations() {
    for (name, normal, axis) in [
        ("Top", [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        ("Front", [0.0, -1.0, 0.0], [1.0, 0.0, 0.0]),
        ("Right", [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        ("dummy", [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        ("offset", [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        ("face", [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
    ] {
        let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
            if path.ends_with("bodydetails/2.json") && name == "face" {
                value["bodies"][0]["faces"] = json!([{"id":"support-face","loops":[],
                    "surface":{"type":"PLANE","origin":[0.0,0.0,0.007],"normal":[0.0,0.0,1.0]}}]);
            }
            if !path.ends_with("features.json") {
                return;
            }
            let plane = if name == "face" {
                json!({"deterministicIds":["support-face"]})
            } else if name == "dummy" {
                json!({"queryString":"query=dummyQuery(id+\"Top.planeOp\",EntityType.FACE);","deterministicIds":["synthetic-plane"]})
            } else if name == "offset" {
                json!({"featureId":name})
            } else {
                json!({"queryString":format!("query=qCreatedBy(makeId(\"{name}\"), EntityType.FACE);"),"deterministicIds":["synthetic-plane"]})
            };
            value["features"][2]["featureType"] = json!("mirror");
            value["features"][2]["parameters"] = json!([
                selected("entities"), {"parameterId":"patternType","value":"PART"},
                {"parameterId":"operationType","value":"NEW"},
                {"parameterId":"mirrorPlane","queries":[plane]}
            ]);
            if name == "offset" {
                value["features"][1] = json!({"btType":"BTMFeature-134","featureId":"offset","name":"Offset",
                    "featureType":"cPlane","parameters":[
                    {"parameterId":"cplaneType","value":"OFFSET"},
                    {"parameterId":"entities","queries":[{"featureId":"Top"}]},
                    {"parameterId":"offset","expression":"7 mm"},
                    {"parameterId":"oppositeDirection","value":false}]});
            }
        });
        let result = review::decode(&bytes);
        let op = review::design_operation(result.ir(), "Corner round");
        assert_eq!(op["kind"], "pattern", "{name}");
        let frame = &op["value"]["layout"]["value"]["plane"]["resolved"];
        let point = |v: [f64; 3]| json!({"x":v[0],"y":v[1],"z":v[2]});
        assert_eq!(
            frame["origin"],
            point([
                0.0,
                0.0,
                if name == "offset" || name == "face" {
                    7.0
                } else {
                    0.0
                }
            ]),
            "{name}"
        );
        assert_eq!(frame["normal"], point(normal), "{name}");
        assert_eq!(frame["x_axis"], point(axis), "{name}");
        review::validate(result);
    }
}

#[test]
fn mirror_plane_without_a_source_reference_is_an_unsupported_form() {
    for query in [json!({}), json!({"queryString": ""})] {
        let bytes = review::plate_bundle(
            "mirror",
            &json!([
                selected("entities"), {"parameterId":"patternType","value":"PART"},
                {"parameterId":"operationType","value":"NEW"},
                {"parameterId":"mirrorPlane","queries":[query]}
            ]),
        );
        let result = review::decode(&bytes);
        let codes: Vec<_> = result
            .report()
            .losses
            .iter()
            .map(|loss| loss.code.to_string())
            .collect();
        assert!(
            codes.contains(&"onshape/mirror.form-unsupported".to_owned()),
            "{query}: {codes:?}"
        );
        assert!(
            !codes.contains(&"onshape/history.design-operation-unresolved".to_owned()),
            "{query}: {codes:?}"
        );
        review::validate(result);
    }
}

#[test]
fn mirror_unknown_plane_keeps_named_refusal() {
    let bytes = review::plate_bundle(
        "mirror",
        &json!([
            selected("entities"), {"parameterId":"patternType","value":"PART"},
            {"parameterId":"operationType","value":"NEW"},
            {"parameterId":"mirrorPlane","queries":[{"queryType":"SYNTHETIC_UNKNOWN","deterministicIds":["selected"]}]}
        ]),
    );
    let result = review::decode(&bytes);
    assert_eq!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "pattern"
    );
    let op = review::design_operation(result.ir(), "Corner round");
    assert!(op["value"]["layout"]["value"]["plane"]["resolved"].is_null());
    assert!(op["value"]["layout"]["value"]["plane"]["inputs"]
        .to_string()
        .contains("selected"));
    assert!(result
        .report()
        .losses
        .iter()
        .any(
            |loss| loss.code.to_string() == "onshape/mirror.plane-unresolved"
                && loss.message.contains("SYNTHETIC_UNKNOWN")
        ));
    review::validate(result);
}

/// The plate bundle with a part mirror in place of the fillet. The state before
/// it holds the plate body, with a planar face `flat` and a round face `round`.
fn part_mirror(body: &str, plane: &Value, operation: &str) -> Vec<u8> {
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            let feature = &mut value["features"][2];
            feature["featureType"] = json!("mirror");
            feature["parameters"] = json!([
                {"parameterId":"patternType","value":"PART"},
                {"parameterId":"operationType","value":operation},
                {"parameterId":"entities","queries":[{"deterministicIds":[body]}]},
                {"parameterId":"mirrorPlane","queries":[plane]}
            ]);
        } else if path.ends_with("/bodydetails/2.json") {
            value["bodies"][0]["faces"] = json!([
                {"id":"flat","surface":{"type":"PLANE"},"loops":[]},
                {"id":"round","surface":{"type":"CYLINDER"},"loops":[]}
            ]);
        }
    })
}

#[test]
fn a_new_body_part_mirror_is_read_with_its_seed_producer() {
    let default = json!({"queryType":"DUMMY","entityType":"FACE","historyType":"CREATION",
        "operationId":["Top.planeOp"],"deterministicIds":["top"]});
    let face = json!({"deterministicIds":["flat"]});
    // The id of a default plane names no face of the input state.
    let plain = json!({"queryString":"query=qCreatedBy(makeId(\"Right\"), EntityType.FACE);",
        "deterministicIds":["right"]});
    for plane in [default, face, plain] {
        let result = review::decode(&part_mirror("body", &plane, "NEW"));
        assert!(!result.report().losses.iter().any(|loss| {
            loss.code.local_code() == "history.not-supported"
                && loss.message.ends_with("; subject: Corner round")
        }));
        let op = review::design_operation(result.ir(), "Corner round");
        assert_eq!(op["kind"], "pattern");
        assert_eq!(op["value"]["layout"]["kind"], "mirror");
        assert!(op["value"]["seeds"]
            .to_string()
            .contains(&crate::reader::id("feature", "Plate")));
        review::validate(result);
    }
}

#[test]
fn part_mirrors_outside_the_proven_form_stay_unread() {
    let flat = json!({"deterministicIds":["flat"]});
    for (body, plane, operation) in [
        ("absent", flat.clone(), "NEW"),
        ("body", json!({"deterministicIds":["round"]}), "NEW"),
        ("body", json!({"deterministicIds":["absent"]}), "NEW"),
        ("body", flat, "ADD"),
    ] {
        let result = review::decode(&part_mirror(body, &plane, operation));
        assert!(
            result.report().losses.iter().any(|loss| {
                loss.code.local_code() == "history.not-supported"
                    && loss.message.ends_with("; subject: Corner round")
            }),
            "{body} {plane} {operation}"
        );
        review::validate(result);
    }
}

/// The plate bundle whose extrude ends at the sketch vertex `vertex`.
fn to_vertex(vertex: &str, offset: bool) -> Vec<u8> {
    review::edit(&fixture("plate-fillet"), |path, value| {
        if !path.ends_with("/features.json") {
            return;
        }
        let rows = value["features"][1]["parameters"].as_array_mut().unwrap();
        for row in rows.iter_mut() {
            if row["parameterId"] == "endBound" {
                row["value"] = json!("UP_TO_VERTEX");
            }
        }
        rows.push(json!({"parameterId":"hasOffset","value":offset}));
        rows.push(json!({"parameterId":"endBoundEntityVertex","queries":[
            {"queryType":"SKETCH_ENTITY","entityType":"VERTEX","historyType":"CREATION",
             "operationId":["Base sketch.wireOp"],"sketchEntityId":vertex,
             "deterministicIds":["corner"]}]}));
    })
}

#[test]
fn an_extrude_ends_at_the_end_of_a_sketch_curve() {
    let result = review::decode(&to_vertex("line0.end", false));
    assert!(!result.report().losses.iter().any(|loss| {
        matches!(
            loss.code.local_code(),
            "history.not-supported" | "history.design-operation-unresolved"
        ) && loss.message.ends_with("; subject: Plate")
    }));
    let op = review::design_operation(result.ir(), "Plate");
    assert_eq!(op["kind"], "extrude");
    let end = &op["value"]["span"]["end"];
    assert_eq!(end["kind"], "to_point");
    assert!(end["value"].to_string().contains("line0.end"));
    review::validate(result);
}

#[test]
fn an_unknown_or_offset_limiting_vertex_stays_unread() {
    for (vertex, offset) in [("line9.end", false), ("line0.end", true)] {
        let result = review::decode(&to_vertex(vertex, offset));
        assert_eq!(
            review::design_operation(result.ir(), "Plate")["kind"],
            "unresolved",
            "{vertex} {offset}"
        );
        review::validate(result);
    }
}

#[test]
fn a_mirror_on_a_construction_plane_picks_the_plane_feature() {
    let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        value["features"][1] = json!({"btType":"BTMFeature-134","featureId":"offset","name":"Offset",
            "featureType":"cPlane","parameters":[
            {"parameterId":"cplaneType","value":"OFFSET"},
            {"parameterId":"entities","queries":[{"featureId":"Top"}]},
            {"parameterId":"offset","expression":"7 mm"},
            {"parameterId":"oppositeDirection","value":false}]});
        value["features"][2]["featureType"] = json!("mirror");
        value["features"][2]["parameters"] = json!([
            selected("entities"), {"parameterId":"patternType","value":"PART"},
            {"parameterId":"operationType","value":"NEW"},
            {"parameterId":"mirrorPlane","queries":[{
                "queryString":"query=dummyQuery(id+\"offset.planeOp\",EntityType.FACE);",
                "deterministicIds":["synthetic-plane"]}]}
        ]);
    });
    let result = review::decode(&bytes);
    let op = review::design_operation(result.ir(), "Corner round");
    let inputs = op["value"]["layout"]["value"]["plane"]["inputs"].to_string();
    assert!(
        inputs.contains(&crate::reader::id("feature", "offset")),
        "{inputs}"
    );
    assert!(!inputs.contains("synthetic-plane"), "{inputs}");
    review::validate(result);
}
