// SPDX-License-Identifier: Apache-2.0
use super::*;

#[test]
fn plain_created_body_scope_requires_one_proven_body() {
    for ambiguous in [false, true] {
        let bytes = changed(&two_body_scope("REMOVE", &["body"]), |path, value| {
            if path.ends_with("features.json") {
                let producer = value["features"][1]["featureId"]
                    .as_str()
                    .unwrap()
                    .to_owned();
                value["features"][2]["parameters"][5]["queries"] = json!([{
                    "queryString": format!("query=qCreatedBy(makeId(\"{producer}\"),EntityType.BODY);")
                }]);
            }
            if !ambiguous && path.ends_with("bodydetails/2.json") {
                value["bodies"].as_array_mut().unwrap().truncate(1);
            }
        });
        let (model, report) = read(&bytes).unwrap();
        if ambiguous {
            assert!(
                report
                    .losses()
                    .iter()
                    .any(|loss| loss.detail.contains("more than one entity")),
                "{:?}",
                report.losses()
            );
        } else {
            assert_eq!(
                design_kinds(&model),
                ["sketch", "extrude", "extrude"],
                "{:?}",
                report.losses()
            );
            let operation = review::design_operation(&model.ir, "scoped");
            assert_eq!(
                operation["value"]["output"]["boolean"]["targets"]["kind"],
                "selected"
            );
        }
    }
}

/// `two_body_scope` with a fillet between the producer of the bodies and the cut
/// whose scope is the query for the bodies that the producer created.
fn filleted_scope(second_changes: bool, bodies: usize, stored: &[&str]) -> Vec<u8> {
    let source = two_body_scope("REMOVE", &["body"]);
    let mut state = Value::Null;
    let _ = changed(&source, |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"].as_array_mut().unwrap().truncate(bodies);
            state = value.clone();
        }
    });
    let bytes = changed(&source, |path, value| {
        if path.ends_with("features.json") {
            let producer = value["features"][1]["featureId"]
                .as_str()
                .unwrap()
                .to_owned();
            let mut cut = value["features"][2].take();
            cut["parameters"][5]["queries"] = json!([{
                "queryString": format!("query=qCreatedBy(makeId(\"{producer}\"),EntityType.BODY);"),
                "deterministicIds": stored,
            }]);
            value["features"][2] = json!({"btType":"BTMFeature-134","featureType":"fillet",
                "featureId":"rounded","name":"Rounded","suppressed":false,"parameters":[]});
            value["features"].as_array_mut().unwrap().insert(3, cut);
        }
        if path.ends_with("bodydetails/2.json") {
            *value = state.clone();
        }
    });
    if second_changes {
        let last = state["bodies"].as_array().unwrap().len() - 1;
        state["bodies"][last]["name"] = json!("Changed");
    }
    crate::test_support::review::members(&bytes, |members| {
        let path = members
            .keys()
            .find(|path| path.ends_with("bodydetails/2.json"))
            .unwrap()
            .replace("2.json", "3.json");
        members.insert(path.replace("3.json", "index.json"), b"[2,3]".to_vec());
        members.insert(path, serde_json::to_vec(&state).unwrap());
    })
}

#[test]
fn a_created_body_keeps_its_creator_when_a_later_feature_changes_it() {
    for second_changes in [false, true] {
        let (_, report) = read(&filleted_scope(second_changes, 2, &[])).unwrap();
        assert!(
            report
                .losses()
                .iter()
                .any(|loss| loss.detail.contains("more than one entity")),
            "{:?}",
            report.losses()
        );
    }
    let (model, report) = read(&filleted_scope(true, 1, &["body"])).unwrap();
    let operation = review::design_operation(&model.ir, "scoped");
    assert_eq!(
        operation["value"]["output"]["boolean"]["targets"]["kind"],
        "selected",
        "{:?}",
        report.losses()
    );
}

#[test]
fn a_created_body_query_refuses_a_stored_id_of_another_body() {
    let (_, report) = read(&filleted_scope(true, 1, &["second"])).unwrap();
    assert!(
        report
            .losses()
            .iter()
            .any(|loss| loss.detail.contains("name another entity")),
        "{:?}",
        report.losses()
    );
}

#[test]
fn plain_created_face_requires_one_proven_face() {
    for ambiguous in [false, true] {
        let bytes = changed(&fixture("plate-fillet"), |path, value| {
            if path.ends_with("features.json") {
                let producer = value["features"][1]["featureId"]
                    .as_str()
                    .unwrap()
                    .to_owned();
                let mut sketch = value["features"][0].clone();
                sketch["featureId"] = json!("face-sketch");
                sketch["name"] = json!("Face sketch");
                sketch["parameters"][0]["queries"] = json!([{
                    "queryString": format!("query=qCreatedBy(makeId(\"{producer}\"),EntityType.FACE);")
                }]);
                sketch["plane"] = json!({
                    "origin": {"x":0.0,"y":0.0,"z":0.0},
                    "normal": {"x":0.0,"y":0.0,"z":1.0},
                    "x": {"x":1.0,"y":0.0,"z":0.0}
                });
                value["features"][2] = sketch;
            }
            if path.ends_with("bodydetails/2.json") {
                let face = |id: &str, z: f64| {
                    json!({"id":id, "loops":[], "surface":{
                        "type":"PLANE", "origin":{"x":0.0,"y":0.0,"z":z},
                        "normal":{"x":0.0,"y":0.0,"z":1.0}
                    }})
                };
                let mut faces = vec![face("bottom", 0.0)];
                if ambiguous {
                    faces.push(face("top", 0.002));
                }
                value["bodies"][0]["faces"] = json!(faces);
            }
        });
        let (model, report) = read(&bytes).unwrap();
        if ambiguous {
            assert!(
                report
                    .losses()
                    .iter()
                    .any(|loss| loss.detail.contains("more than one entity")),
                "{:?}",
                report.losses()
            );
        } else {
            assert_eq!(
                design_kinds(&model),
                ["sketch", "extrude", "sketch"],
                "{:?}",
                report.losses()
            );
        }
    }
}
