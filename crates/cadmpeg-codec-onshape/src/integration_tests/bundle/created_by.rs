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
