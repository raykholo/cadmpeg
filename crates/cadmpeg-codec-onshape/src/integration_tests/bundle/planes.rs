// SPDX-License-Identifier: Apache-2.0
use super::*;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::unknown::part::Cause;

fn sketch_frame(model: &Model) -> Value {
    sketch_frame_named(model, "Base sketch")
}

fn sketch_frame_named(model: &Model, name: &str) -> Value {
    let id = crate::reader::id("sketch", name);
    let sketch = model
        .ir
        .design
        .sketches
        .iter()
        .find(|sketch| sketch.id.as_str() == id)
        .unwrap();
    let cadmpeg_ir::design::ops::sketch::SketchPlane::Placed(plane) = &sketch.plane else {
        panic!("a placed sketch");
    };
    json::to_value(plane.resolved.as_ref().unwrap()).unwrap()
}

fn assert_frame(model: &Model, expected: &Value) {
    let frame = sketch_frame(model);
    for key in ["origin", "z_axis", "x_axis"] {
        assert_eq!(frame[key], expected[key], "frame {key}");
    }
}

fn offset_bundle(flipped: bool, kind: &str) -> Vec<u8> {
    changed(&fixture("unsupported"), |path, value| {
        if path.ends_with("features.json") {
            let features = value["features"].as_array_mut().unwrap();
            features.truncate(2);
            features[0]["parameters"][0]["queries"] = json!([{
                "btType":"BTMIndividualCreatedByQuery-137", "featureId":"raised-datum"
            }]);
            features.insert(
                0,
                json!({
                    "btType":"BTMFeature-134", "featureId":"raised-datum", "name":"Raised datum",
                    "featureType":"cPlane", "parameters":[
                        {"parameterId":"cplaneType","value":kind},
                        {"parameterId":"entities","queries":[{
                            "btType":"BTMIndividualCreatedByQuery-137","featureId":"Top"
                        }]},
                        {"parameterId":"offset","expression":"7 mm"},
                        {"parameterId":"oppositeDirection","value":flipped}
                    ]
                }),
            );
        }
    })
}

#[test]
fn offset_datum_and_attached_sketch_have_resolved_frames() {
    let height = 7.0;
    let (model, report) = read(&offset_bundle(false, "OFFSET")).unwrap();
    assert_eq!(
        design_kinds(&model),
        ["datum", "sketch", "extrude"],
        "{:?}",
        report.losses()
    );
    let datum = review::design_operation(&model.ir, "raised-datum");
    assert_eq!(datum["kind"], "datum");
    assert_eq!(
        datum["value"]["element"]["value"]["inputs"][0]["value"]["value"]["value"],
        height
    );
    assert_frame(
        &model,
        &json!({"origin":{"x":0.0,"y":0.0,"z":height},
        "z_axis":{"x":0.0,"y":0.0,"z":1.0}, "x_axis":{"x":1.0,"y":0.0,"z":0.0}}),
    );
    let sketch = model
        .ir
        .design
        .sketches
        .iter()
        .find(|sketch| sketch.id.as_str() == crate::reader::id("sketch", "Base sketch"))
        .unwrap();
    let cadmpeg_ir::design::ops::sketch::SketchPlane::Placed(plane) = &sketch.plane else {
        panic!("a placed sketch")
    };
    let support = json::to_value(&plane.inputs).unwrap();
    assert_eq!(
        support[0]["reference"]["value"]["picks"]["value"][0]["target"],
        json!({"kind":"feature","value":"onshape:model:feature#raised-datum"})
    );
    assert!(
        report
            .losses()
            .iter()
            .all(|loss| !loss.code.as_deref().is_some_and(
                |code| code.starts_with("onshape/") && code != "onshape/sketch.plane-assumed"
            )),
        "{:?}",
        report.losses()
    );
}

#[test]
fn flipped_offset_plane_has_negative_distance() {
    let (model, _) = read(&offset_bundle(true, "OFFSET")).unwrap();
    let datum = review::design_operation(&model.ir, "raised-datum");
    assert_eq!(datum["kind"], "datum");
    assert_eq!(
        datum["value"]["element"]["value"]["inputs"][0]["value"]["value"]["value"],
        -7.0
    );
    assert_frame(
        &model,
        &json!({"origin":{"x":0.0,"y":0.0,"z":-7.0},
        "z_axis":{"x":0.0,"y":0.0,"z":1.0}, "x_axis":{"x":1.0,"y":0.0,"z":0.0}}),
    );
}

#[test]
fn display_extent_is_a_datum_setting_and_not_a_loss() {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][0]["parameters"]
                .as_array_mut()
                .unwrap()
                .push(json!({
                    "btType":"BTMParameterQuantity-147", "parameterId":"size",
                    "expression":"123 mm", "value":0.0, "units":""
                }));
        }
    });
    let (model, report) = read(&bytes).unwrap();
    let datum = review::design_operation(&model.ir, "raised-datum");
    assert!(datum["value"]["source_settings"]
        .to_string()
        .contains("123 mm"));
    assert!(report
        .losses()
        .iter()
        .all(|loss| !review::names_parameter(&loss.detail, "size")));
}

#[test]
fn unsupported_plane_type_keeps_native_with_named_loss() {
    for kind in ["LINE_ANGLE", "TANGENT_PLANE", "SYNTHETIC_UNKNOWN"] {
        let (model, report) = read(&offset_bundle(false, kind)).unwrap();
        let datum = review::design_operation(&model.ir, "raised-datum");
        assert_eq!(datum["kind"], "unresolved");
        assert_eq!(datum["value"]["family"], "datum");
        assert!(report.losses().iter().any(|loss| loss.code.as_deref()
            == Some("onshape/plane.not-supported")
            && loss.detail.contains(kind)
            && loss.detail.contains("oriented in-plane frame")));
    }
}

#[test]
fn offset_from_planar_face_requires_attachment_orientation_proof() {
    for orientation in [true, false] {
        let bytes = changed(&fixture("plate-fillet"), |path, value| {
            if path.ends_with("bodydetails/2.json") {
                value["bodies"][0]["faces"] = json!([{"id":"support-face","orientation":orientation,"loops":[],
                    "surface":{"type":"PLANE","origin":{"x":0.0,"y":0.0,"z":0.003},
                    "normal":{"x":0.0,"y":0.0,"z":1.0}}}]);
            }
            if path.ends_with("features.json") {
                value["features"][2] = json!({"btType":"BTMFeature-134", "featureId":"face-datum",
                    "featureType":"cPlane","parameters":[
                    {"parameterId":"cplaneType","value":"OFFSET"},
                    {"parameterId":"offset","expression":"7 mm"},
                    {"parameterId":"entities","queries":[{"deterministicIds":["support-face"]}]}]});
                let mut sketch = value["features"][0].clone();
                sketch["featureId"] = json!("upper-sketch");
                sketch["parameters"][0]["queries"] = json!([{"featureId":"face-datum"}]);
                value["features"].as_array_mut().unwrap().push(sketch);
                value["rollbackIndex"] = json!(4);
            }
        });
        let (model, report) = read(&bytes).unwrap();
        assert_eq!(model.ir.design.sketches.len(), 1);
        let frame = sketch_frame(&model);
        assert_eq!(frame["z_axis"], json!({"x":0.0,"y":0.0,"z":1.0}));
        assert_eq!(frame["x_axis"], json!({"x":1.0,"y":0.0,"z":0.0}));
        assert!(report.losses().iter().any(|loss| loss.code.as_deref()
            == Some("onshape/plane.not-supported")
            && loss.detail.contains("ONSHAPE-009")));
    }
}

fn face_datum_bundle(opposite: bool, stored: &Value) -> Vec<u8> {
    changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["faces"] = json!([{"id":"support-face","orientation":false,"loops":[],
                "surface":{"type":"PLANE","origin":{"x":0.0,"y":0.0,"z":0.003},
                "normal":{"x":0.0,"y":0.0,"z":1.0}}}]);
        }
        if path.ends_with("features.json") {
            value["features"][2] = json!({"btType":"BTMFeature-134", "featureId":"face-datum",
                "featureType":"cPlane","parameters":[
                {"parameterId":"cplaneType","value":"OFFSET"},
                {"parameterId":"offset","expression":"7 mm"},
                {"parameterId":"oppositeDirection","value":opposite},
                {"parameterId":"entities","queries":[{"deterministicIds":["support-face"]}]}]});
            let mut sketch = value["features"][0].clone();
            sketch["featureId"] = json!("upper-sketch");
            sketch["parameters"][0]["queries"] = json!([{"featureId":"face-datum"}]);
            sketch["plane"] = stored.clone();
            value["features"].as_array_mut().unwrap().push(sketch);
            value["rollbackIndex"] = json!(4);
        }
    })
}

#[test]
fn offset_from_planar_face_is_proved_by_the_stored_attachment_of_a_sketch_on_it() {
    let upward = json!({"origin":{"x":0.0,"y":0.0,"z":0.010},
        "normal":{"x":0.0,"y":0.0,"z":1.0}, "x":{"x":0.0,"y":1.0,"z":0.0}});
    let (model, report) = read(&face_datum_bundle(false, &upward)).unwrap();
    assert_eq!(
        design_kinds(&model)[2..],
        ["datum", "sketch"],
        "{:?}",
        report.losses()
    );
    assert_axis_assumed_only(&report);
    let datum = review::design_operation(&model.ir, "face-datum");
    assert_eq!(datum["kind"], "datum");
    assert_eq!(
        datum["value"]["element"]["value"]["inputs"][0]["value"]["value"]["value"],
        7.0
    );
    let frame = sketch_frame_named(&model, "upper-sketch");
    assert_eq!(frame["origin"]["z"], 10.0);
    assert_eq!(frame["x_axis"], json!({"x":0.0,"y":1.0,"z":0.0}));

    let downward = json!({"origin":{"x":0.0,"y":0.0,"z":0.010},
        "normal":{"x":0.0,"y":0.0,"z":-1.0}, "x":{"x":1.0,"y":0.0,"z":0.0}});
    let (model, report) = read(&face_datum_bundle(true, &downward)).unwrap();
    assert_axis_assumed_only(&report);
    let datum = review::design_operation(&model.ir, "face-datum");
    assert_eq!(datum["kind"], "datum");
    assert_eq!(
        datum["value"]["element"]["value"]["inputs"][0]["value"]["value"]["value"],
        -7.0
    );
}

/// `face_datum_bundle` with a flipped plane on a face at 3 mm whose surface normal is +z.
fn flipped_face_bundle(offset: &str, orientation: bool, stored: &Value) -> Vec<u8> {
    changed(&face_datum_bundle(false, stored), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["faces"][0]["orientation"] = json!(orientation);
        }
        if path.ends_with("features.json") {
            let parameters = value["features"][2]["parameters"].as_array_mut().unwrap();
            parameters[1]["expression"] = json!(offset);
            parameters.push(json!({"parameterId":"flipNormal","value":true}));
        }
    })
}

fn attachment(height: f64, normal: f64) -> Value {
    json!({"origin":{"x":0.0,"y":0.0,"z":height},
        "normal":{"x":0.0,"y":0.0,"z":normal}, "x":{"x":1.0,"y":0.0,"z":0.0}})
}

#[test]
fn flipped_plane_on_a_face_opposes_the_outward_face_normal() {
    // Orientation `false` reverses the surface normal, so the outward normal is -z.
    for (orientation, normal) in [(false, 1.0), (true, -1.0)] {
        let bytes = flipped_face_bundle("0 mm", orientation, &attachment(0.003, normal));
        let (model, report) = read(&bytes).unwrap();
        assert_eq!(design_kinds(&model)[2..], ["datum", "sketch"]);
        assert_axis_assumed_only(&report);
        assert!(report
            .losses()
            .iter()
            .any(|loss| loss.detail.contains("ONSHAPE-008")));
        let datum = review::design_operation(&model.ir, "face-datum");
        let plane = &datum["value"]["element"]["value"];
        let input = &plane["inputs"][0];
        assert!(input.get("reversed").is_none());
        let support = &input["reference"]["value"];
        assert_eq!(
            support["after"],
            json!([{"kind":"flip","value":{"kind":"literal","value":true}}])
        );
        assert_eq!(support["resolved"]["normal"]["z"], normal);
        assert_eq!(plane["resolved"]["normal"]["z"], normal);
        let frame = sketch_frame_named(&model, "upper-sketch");
        assert_eq!(frame["origin"]["z"], 3.0);
        assert_eq!(frame["z_axis"]["z"], normal);
    }
}

#[test]
fn flipped_plane_on_a_face_without_proof_stays_native() {
    for (offset, orientation, stored, reason) in [
        // The attachment normal is the outward face normal.
        (
            "0 mm",
            false,
            attachment(0.003, -1.0),
            "not opposite to the outward face normal",
        ),
        (
            "0 mm",
            true,
            attachment(0.003, 1.0),
            "not opposite to the outward face normal",
        ),
        ("7 mm", false, attachment(0.010, 1.0), "non-zero offset"),
    ] {
        let (model, report) = read(&flipped_face_bundle(offset, orientation, &stored)).unwrap();
        assert_eq!(
            review::design_operation(&model.ir, "face-datum")["kind"],
            "unresolved"
        );
        assert!(
            report.losses().iter().any(|loss| loss.code.as_deref()
                == Some("onshape/plane.not-supported")
                && loss.detail.contains(reason)),
            "{reason}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn flipped_plane_on_a_default_plane_stays_native() {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if path.ends_with("features.json") {
            let parameters = value["features"][0]["parameters"].as_array_mut().unwrap();
            parameters[2]["expression"] = json!("0 mm");
            parameters.push(json!({"parameterId":"flipNormal","value":true}));
        }
    });
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(
        review::design_operation(&model.ir, "raised-datum")["kind"],
        "unresolved"
    );
    assert!(report.losses().iter().any(|loss| loss.code.as_deref()
        == Some("onshape/plane.not-supported")
        && loss.detail.contains("without a planar face support")));
}

/// The plane resolves, and its only ONSHAPE-009 charge names the assumed in-plane axis.
fn assert_axis_assumed_only(report: &Report) {
    let charged = |code: &str| {
        report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some(code))
    };
    assert!(
        charged("onshape/plane.in-plane-axis-assumed"),
        "{:?}",
        report.losses()
    );
    assert!(
        !charged("onshape/plane.not-supported"),
        "{:?}",
        report.losses()
    );
}

#[test]
fn offset_from_planar_face_with_a_rotated_sketch_axis_charges_the_assumed_axis() {
    // A sketch's stored x axis keeps its in-plane rotation, so it cannot prove the
    // datum plane's own in-plane axis.
    let rotated = json!({"origin":{"x":0.002,"y":-0.001,"z":0.010},
        "normal":{"x":0.0,"y":0.0,"z":1.0},
        "x":{"x":std::f64::consts::FRAC_1_SQRT_2,"y":std::f64::consts::FRAC_1_SQRT_2,"z":0.0}});
    let (model, report) = read(&face_datum_bundle(false, &rotated)).unwrap();
    assert_eq!(
        review::design_operation(&model.ir, "face-datum")["kind"],
        "datum"
    );
    assert_axis_assumed_only(&report);
    assert!(report.losses().iter().any(|loss| loss.code.as_deref()
        == Some("onshape/plane.in-plane-axis-assumed")
        && loss.detail.contains("ONSHAPE-009")));
}

#[test]
fn offset_from_planar_face_with_a_contradicting_attachment_stays_unproved() {
    // The stored normal and the signed offset place the plane on the other side.
    let contradicting = json!({"origin":{"x":0.0,"y":0.0,"z":0.010},
        "normal":{"x":0.0,"y":0.0,"z":-1.0}, "x":{"x":1.0,"y":0.0,"z":0.0}});
    let (_, report) = read(&face_datum_bundle(false, &contradicting)).unwrap();
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.detail.contains("ONSHAPE-009")));
}

#[test]
fn dummy_plane_query_with_an_unlisted_face_id_places_the_sketch_on_its_plane() {
    for (plane, height) in [("raised-datum", 7.0), ("Top", 0.0)] {
        let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
            if path.ends_with("features.json") {
                value["features"][1]["parameters"][0]["queries"] = json!([{
                    "btType":"BTMIndividualQuery-138", "queryStatement":null,
                    "queryString":format!("query=dummyQuery(id+\"{plane}.planeOp\",EntityType.FACE);"),
                    "deterministicIds":["plane-sheet-not-in-rollback"]
                }]);
            }
        });
        let (model, report) = read(&bytes).unwrap();
        assert_eq!(
            design_kinds(&model),
            ["datum", "sketch", "extrude"],
            "{plane}: {:?}",
            report.losses()
        );
        assert_eq!(sketch_frame(&model)["origin"]["z"], height, "{plane}");
        assert!(
            report
                .losses()
                .iter()
                .all(|loss| !loss.detail.contains("no rollback producer")
                    && !loss.detail.contains("sketch face is absent")),
            "{plane}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn plain_created_plane_matches_dummy_and_follows_offset() {
    for height in [7, 13] {
        let make = |plain: bool| {
            changed(&offset_bundle(false, "OFFSET"), |path, value| {
                if path.ends_with("features.json") {
                    value["features"][0]["parameters"][2]["expression"] =
                        json!(format!("{height} mm"));
                    value["features"][1]["parameters"][0]["queries"] = json!([{
                        "queryString": if plain {
                            "query=qCreatedBy(makeId(\"raised-datum\"),EntityType.FACE);"
                        } else {
                            "query=dummyQuery(id+\"raised-datum.planeOp\",EntityType.FACE);"
                        },
                        "deterministicIds": ["unstored-plane-face"]
                    }]);
                }
            })
        };
        let (plain, report) = read(&make(true)).unwrap();
        let (dummy, _) = read(&make(false)).unwrap();
        let compressed = changed(&make(true), |path, value| {
            if path.ends_with("features.json") {
                value["features"][1]["parameters"][0]["queries"][0]["queryString"] =
                    json!("query=qCompressed(1.0,\"%M4Sa$entityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdA1S14$raised-datum.planeOpS9$queryTypeS5$DUMMY\",id);");
            }
        });
        let (compressed, _) = read(&compressed).unwrap();
        assert_eq!(sketch_frame(&plain), sketch_frame(&compressed));
        assert_eq!(
            design_kinds(&plain),
            ["datum", "sketch", "extrude"],
            "{:?}",
            report.losses()
        );
        assert_eq!(sketch_frame(&plain), sketch_frame(&dummy));
        assert_eq!(
            sketch_frame(&plain)["origin"]["z"],
            json!(f64::from(height))
        );
    }
}

#[test]
fn plain_created_plane_requires_an_earlier_unsuppressed_plane() {
    for case in ["unknown", "later", "suppressed"] {
        let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
            if !path.ends_with("features.json") {
                return;
            }
            value["features"][1]["parameters"][0]["queries"] = json!([{
                "queryString": format!("query=qCreatedBy(makeId(\"{}\"),EntityType.FACE);",
                    if case == "unknown" { "missing" } else { "raised-datum" })
            }]);
            if case == "suppressed" {
                value["features"][0]["suppressed"] = json!(true);
            }
            if case == "later" {
                value["features"].as_array_mut().unwrap().swap(0, 1);
            }
        });
        let (model, report) = read(&bytes).unwrap();
        assert!(
            !design_kinds(&model).iter().any(|kind| kind == "sketch"),
            "{case}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn compressed_created_plane_query_retains_stored_sketch_attachment() {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][1]["parameters"][0]["queries"] = json!([{
                "btType":"BTMIndividualQuery-138", "deterministicIds":["datum-pick"],
                "queryString":"query=qCompressed(1.0,\"%M4Sa$entityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdA1S14$raised-datum.planeOpS9$queryTypeS5$DUMMY\",id);"
            }]);
            value["features"][1]["plane"] = json!({
                "origin":{"x":0.002,"y":0.0,"z":0.007},
                "normal":{"x":0.0,"y":0.0,"z":1.0},
                "x":{"x":0.0,"y":1.0,"z":0.0}
            });
        }
    });
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(
        design_kinds(&model),
        ["datum", "sketch", "extrude"],
        "{:?}",
        report.losses()
    );
    assert_frame(
        &model,
        &json!({
            "origin":{"x":2.0,"y":0.0,"z":7.0},
            "z_axis":{"x":0.0,"y":0.0,"z":1.0},
            "x_axis":{"x":0.0,"y":1.0,"z":0.0}
        }),
    );
    assert!(
        report.losses().iter().all(|loss| !loss
            .code
            .as_deref()
            .is_some_and(|code| code.starts_with("onshape/"))),
        "{:?}",
        report.losses()
    );
}

fn matrix_bundle(matrix: &Value) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new_append(Cursor::new(offset_bundle(false, "OFFSET"))).unwrap();
    zip.start_file(
        "partstudios/studio/sketches.json",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    let response = json!({"sketches":[{"featureId":"Base sketch", "sketchMatrix":matrix}]});
    zip.write_all(&json::to_vec(&response).unwrap()).unwrap();
    zip.finish().unwrap().into_inner()
}

#[test]
fn sketch_response_matrix_places_sketch_on_created_datum() {
    let bytes = matrix_bundle(&json!([
        0.0, -1.0, 0.0, 0.002, 1.0, 0.0, 0.0, 0.003, 0.0, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0
    ]));
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(
        design_kinds(&model),
        ["datum", "sketch", "extrude"],
        "{:?}",
        report.losses()
    );
    assert_frame(
        &model,
        &json!({
        "origin":{"x":2.0,"y":3.0,"z":7.0},
        "z_axis":{"x":0.0,"y":0.0,"z":1.0},
        "x_axis":{"x":0.0,"y":1.0,"z":0.0}}),
    );
}

#[test]
fn malformed_optional_matrix_retains_the_support_frame_with_named_assumption() {
    let (model, report) = read(&matrix_bundle(&json!([1.0, 0.0, 0.0]))).unwrap();
    assert_eq!(design_kinds(&model), ["datum", "sketch", "extrude"]);
    assert_eq!(sketch_frame(&model)["origin"]["z"], 7.0);
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.plane-assumed")));
}

#[test]
fn top_sketch_ignores_contradictory_optional_matrix() {
    let bytes = changed(
        &matrix_bundle(&json!([
            1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0
        ])),
        |path, value| {
            if path.ends_with("features.json") {
                value["features"][1]["parameters"][0]["queries"] = json!([{"featureId":"Top"}]);
            }
        },
    );
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(design_kinds(&model), ["datum", "sketch", "extrude"]);
    assert_frame(
        &model,
        &json!({
        "origin":{"x":0.0,"y":0.0,"z":0.0},
        "z_axis":{"x":0.0,"y":0.0,"z":1.0}, "x_axis":{"x":1.0,"y":0.0,"z":0.0}}),
    );
    assert!(!report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.plane-assumed")));
}

#[test]
fn refused_matrices_keep_created_plane_support_and_charge_assumption() {
    for matrix in [
        json!([1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 1e-7, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0]),
        json!([1.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0]),
        json!([1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.009, 0.0, 0.0, 0.0, 1.0]),
    ] {
        let (model, report) = read(&matrix_bundle(&matrix)).unwrap();
        assert_eq!(design_kinds(&model), ["datum", "sketch", "extrude"]);
        assert_frame(
            &model,
            &json!({
            "origin":{"x":0.0,"y":0.0,"z":7.0},
            "z_axis":{"x":0.0,"y":0.0,"z":1.0},"x_axis":{"x":1.0,"y":0.0,"z":0.0}}),
        );
        assert!(report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/sketch.plane-assumed")));
    }
}

#[test]
fn plane_flags_require_native_construction() {
    for flag in ["flipNormal", "flipAlignment"] {
        let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
            if path.ends_with("features.json") {
                value["features"][0]["parameters"]
                    .as_array_mut()
                    .unwrap()
                    .push(json!({"parameterId":flag,"value":true}));
            }
        });
        let (_, report) = read(&bytes).unwrap();
        assert!(report.losses().iter().any(|loss| loss.code.as_deref()
            == Some("onshape/plane.not-supported")
            && loss.detail.contains(flag)));
    }
}

#[test]
fn unresolved_plane_operands_charge_history_loss() {
    for quantity in [true, false] {
        let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
            if path.ends_with("features.json") {
                if quantity {
                    value["features"][0]["parameters"][2] =
                        json!({"parameterId":"offset","value":7.0});
                } else {
                    value["features"][0]["parameters"][1]["queries"] =
                        json!([{"featureId":"missing-datum"}]);
                }
            }
        });
        let (_, report) = read(&bytes).unwrap();
        assert!(report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/history.not-supported")));
        assert!(!report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/plane.not-supported")));
    }
}

#[test]
fn native_sketch_clears_plane_assumption() {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][1]["entities"] = Value::Null;
        }
    });
    let (_, report) = read(&bytes).unwrap();
    assert!(!report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.plane-assumed")));
}

#[test]
fn unreadable_and_stale_sketch_responses_are_given_up_and_duplicates_kept() {
    for (data, duplicate) in [
        (b"{malformed".to_vec(), false),
        (
            json::to_vec(&json!({"microversionId":"stale", "sketches":[]})).unwrap(),
            false,
        ),
        (
            json::to_vec(
                &json!({"sketches":[{"featureId":"Base sketch"},{"featureId":"Base sketch"}]}),
            )
            .unwrap(),
            true,
        ),
    ] {
        let mut zip =
            zip::ZipWriter::new_append(Cursor::new(offset_bundle(false, "OFFSET"))).unwrap();
        zip.start_file(
            "partstudios/studio/sketches.json",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        zip.write_all(&data).unwrap();
        let bytes = zip.finish().unwrap().into_inner();
        let (model, report) = read(&bytes).unwrap();
        assert_eq!(design_kinds(&model), ["datum", "sketch", "extrude"]);
        let decoded = crate::test_support::review::decode(&bytes);
        let asset = decoded.ir().model.assets.iter().find(|asset| {
            asset
                .name
                .as_ref()
                .is_some_and(|name| name.as_str() == "partstudios/studio/sketches.json")
        });
        let given_up = decoded
            .report()
            .losses
            .iter()
            .filter(|loss| {
                loss.code == cadmpeg_ir::unknown::part::record_unreadable_kind()
                    && loss
                        .message
                        .starts_with("part archive-entry \"partstudios/studio/sketches.json\"")
            })
            .count();
        if duplicate {
            let cadmpeg_ir::assets::AssetContent::Embedded { data: retained } =
                &asset.expect("the sketch response stays an asset").content
            else {
                panic!("embedded asset required")
            };
            assert_eq!(retained.as_bytes(), data);
            assert_eq!(given_up, 0);
            assert!(report.losses().iter().any(|loss| loss.code.as_deref()
                == Some("onshape/sketch.plane-assumed")
                && loss.detail.contains("identity repeats")));
        } else {
            assert!(asset.is_none());
            assert_eq!(given_up, 1);
            assert!(report
                .losses()
                .iter()
                .any(|loss| loss.detail.contains("onshape/member.unreadable: ")
                    && loss.detail.contains("omitted the member")));
        }
        assert!(report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/sketch.plane-assumed")));
    }
}

/// The support plane's frame that an unusable stored matrix leaves in place.
fn assert_support_frame_kept(model: &Model, case: &str) {
    assert_eq!(
        design_kinds(model),
        ["datum", "sketch", "extrude"],
        "{case}"
    );
    assert_frame(
        model,
        &json!({
        "origin":{"x":0.0,"y":0.0,"z":7.0},
        "z_axis":{"x":0.0,"y":0.0,"z":1.0},"x_axis":{"x":1.0,"y":0.0,"z":0.0}}),
    );
}

/// Whether `report` states `code` as `charge` with `detail`.
fn has_loss(report: &Report, code: &str, detail: &str, charge: Charge) -> bool {
    report
        .losses()
        .iter()
        .any(|loss| loss.states(code, charge) && loss.detail.contains(detail))
}

#[test]
fn malformed_stored_matrices_keep_the_support_frame_with_named_assumption() {
    let valid = [
        0.0, -1.0, 0.0, 0.002, 1.0, 0.0, 0.0, 0.003, 0.0, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0,
    ];
    for case in [
        "nonorthogonal",
        "scaled",
        "projective",
        "null",
        "string",
        "overflow",
        "missing-matrix",
        "wrong-id",
    ] {
        let mut matrix = json!(valid);
        match case {
            "nonorthogonal" => matrix[0] = json!(0.5),
            "scaled" => matrix[4] = json!(2.0),
            "projective" => matrix[12] = json!(0.1),
            "null" => matrix[3] = Value::Null,
            "string" => matrix[3] = json!("0.002"),
            "overflow" => matrix[3] = json!(f64::MAX),
            _ => {}
        }
        let mut row = json!({"featureId":"Base sketch","sketchMatrix":matrix});
        match case {
            "missing-matrix" => {
                row.as_object_mut().unwrap().remove("sketchMatrix");
            }
            "wrong-id" => row["featureId"] = json!("another-sketch"),
            _ => {}
        }
        let mut zip =
            zip::ZipWriter::new_append(Cursor::new(offset_bundle(false, "OFFSET"))).unwrap();
        zip.start_file(
            "partstudios/studio/sketches.json",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        zip.write_all(&json::to_vec(&json!({"sketches":[row]})).unwrap())
            .unwrap();
        let (model, report) = read(&zip.finish().unwrap().into_inner()).unwrap();
        assert_support_frame_kept(&model, case);
        assert!(
            has_loss(
                &report,
                "onshape/sketch.plane-assumed",
                "assumed the support",
                Charge::Note
            ),
            "{case}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn absent_sketch_response_keeps_the_support_frame_with_named_assumption() {
    let (model, report) = read(&offset_bundle(false, "OFFSET")).unwrap();
    assert_support_frame_kept(&model, "absent");
    assert!(has_loss(
        &report,
        "onshape/sketch.plane-assumed",
        "assumed the support",
        Charge::Note
    ));
}

#[test]
fn sketch_response_microversion_must_match_the_bundle() {
    let mut zip = zip::ZipWriter::new_append(Cursor::new(offset_bundle(false, "OFFSET"))).unwrap();
    zip.start_file(
        "partstudios/studio/sketches.json",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    let matrix = [
        0.0, -1.0, 0.0, 0.002, 1.0, 0.0, 0.0, 0.003, 0.0, 0.0, 1.0, 0.007, 0.0, 0.0, 0.0, 1.0,
    ];
    let response = json!({"sourceMicroversion":"another-microversion",
        "sketches":[{"featureId":"Base sketch","sketchMatrix":matrix}]});
    zip.write_all(&json::to_vec(&response).unwrap()).unwrap();
    let (model, report) = read(&zip.finish().unwrap().into_inner()).unwrap();
    assert_support_frame_kept(&model, "wrong-microversion");
    // cadmpeg reports a stale member as unreadable and retains its bytes.
    assert!(has_loss(
        &report,
        "onshape/member.unreadable",
        "microversion",
        Charge::GivenUp(Cause::Unreadable)
    ));
}

#[test]
fn sketch_response_row_count_is_bounded() {
    let mut zip = zip::ZipWriter::new_append(Cursor::new(offset_bundle(false, "OFFSET"))).unwrap();
    zip.start_file(
        "partstudios/studio/sketches.json",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    let response = json!({"sketches":vec![json!({}); crate::reader::ROWS + 1]});
    zip.write_all(&json::to_vec(&response).unwrap()).unwrap();
    let (model, report) = read(&zip.finish().unwrap().into_inner()).unwrap();
    assert_support_frame_kept(&model, "row-limit");
    assert!(has_loss(
        &report,
        "onshape/sketch.plane-assumed",
        "row limit",
        Charge::Note
    ));
}

#[test]
fn optional_sketch_response_preserves_existing_default_plane_output() {
    let baseline = crate::test_support::review::decode(&fixture("default-plane-regions"));
    let bytes =
        crate::test_support::review::members(&fixture("default-plane-regions"), |members| {
            let response: Value =
                json::from_slice(&members["partstudios/studio/features.json"]).unwrap();
            let native = response["features"][0]["featureId"].clone();
            members.insert(
                "partstudios/studio/sketches.json".into(),
                json::to_vec(&json!({
                "sketches":[{"featureId":native,"sketchMatrix":[
                    1.0,0.0,0.0,0.0, 0.0,1.0,0.0,0.0,
                    0.0,0.0,1.0,0.0, 0.0,0.0,0.0,1.0]}]}))
                .unwrap(),
            );
        });
    let updated = crate::test_support::review::decode(&bytes);
    // The response member itself is retained as an asset; everything else is unchanged.
    let mut expected = crate::test_support::review::wire(&baseline);
    let mut actual = crate::test_support::review::wire(&updated);
    expected["model"]["assets"] = json!([]);
    actual["model"]["assets"] = json!([]);
    assert_eq!(expected, actual);
    crate::test_support::review::validate(updated);
}

#[test]
fn accounting_reports_only_the_unused_datum_control() {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if path.ends_with("features.json") {
            value["features"][0]["parameters"]
                .as_array_mut()
                .unwrap()
                .extend([
                    json!({"parameterId":"futureFlag","value":true}),
                    json!({"parameterId":"flipNormal","value":false}),
                ]);
        }
    });
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(
        review::design_operation(&model.ir, "raised-datum")["kind"],
        "datum"
    );
    let losses: Vec<_> = report
        .losses()
        .iter()
        .filter(|loss| {
            loss.code.as_deref() == Some("onshape/history.parameter-not-projected")
                && loss.detail.ends_with("; subject: Raised datum")
        })
        .map(|loss| loss.detail.as_str())
        .collect();
    assert_eq!(
        losses,
        ["parameter futureFlag has no projected design field; subject: Raised datum"]
    );
}

#[test]
fn construction_plane_constraints_resolve_stored_entity_kinds() {
    for (kind, ids, relations) in [
        (
            "PLANE_POINT",
            vec!["plane-a", "point-a"],
            vec!["parallel", "coincident"],
        ),
        (
            "LINE_POINT",
            vec!["line-a", "point-a"],
            vec!["perpendicular", "coincident"],
        ),
        (
            "CURVE_POINT",
            vec!["line-a", "point-a"],
            vec!["perpendicular", "coincident"],
        ),
        (
            "THREE_POINT",
            vec!["point-a", "point-b", "point-c"],
            vec!["coincident", "coincident", "coincident"],
        ),
        ("MID_PLANE", vec!["plane-a", "plane-b"], vec!["midway"]),
    ] {
        let bytes = changed(&fixture("plate-fillet"), |path, value| {
            if path.ends_with("bodydetails/2.json") {
                value["bodies"][0]["faces"] = json!([
                    {"id":"plane-a","orientation":true,"loops":[],
                     "surface":{"type":"PLANE","origin":{"x":0.0,"y":0.0,"z":0.0},"normal":{"x":0.0,"y":0.0,"z":1.0}}},
                    {"id":"plane-b","orientation":true,"loops":[],
                     "surface":{"type":"PLANE","origin":{"x":0.0,"y":0.0,"z":0.01},"normal":{"x":0.0,"y":0.0,"z":1.0}}}
                ]);
                value["bodies"][0]["vertices"] = json!([
                    {"id":"point-a"}, {"id":"point-b"}, {"id":"point-c"}
                ]);
                value["bodies"][0]["edges"] = json!([
                    {"id":"line-a","vertices":["point-a","point-b"],
                     "curve":{"type":"LINE","origin":{"x":0.0,"y":0.0,"z":0.0},"direction":{"x":1.0,"y":0.0,"z":0.0}}},
                    {"id":"line-b","vertices":["point-b","point-c"],
                     "curve":{"type":"LINE","origin":{"x":0.0,"y":0.0,"z":0.0},"direction":{"x":0.0,"y":1.0,"z":0.0}}}
                ]);
            }
            if path.ends_with("features.json") {
                value["features"][2] = json!({"btType":"BTMFeature-134","featureId":"constructed-plane",
                    "featureType":"cPlane","parameters":[
                    {"parameterId":"cplaneType","value":kind},
                    {"parameterId":"entities","queries":[{"deterministicIds":ids}]},
                    {"parameterId":"size","expression":"123 mm"}]});
            }
        });
        let (model, report) = read(&bytes).unwrap();
        let operation = review::design_operation(&model.ir, "constructed-plane");
        assert_eq!(operation["kind"], "datum", "{kind}: {:?}", report.losses());
        let plane = &operation["value"]["element"]["value"];
        let inputs = plane["inputs"].as_array().unwrap();
        assert_eq!(inputs.len(), relations.len());
        for (input, relation) in inputs.iter().zip(relations) {
            assert_eq!(input["role"]["relation"]["kind"], relation);
            assert_eq!(input["reference"]["kind"], "picks");
        }
        // The vertices store no position, so only the mid plane has a value.
        assert_eq!(plane.get("resolved").is_some(), kind == "MID_PLANE");
        let unresolved = report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/plane.frame-unresolved"));
        assert_eq!(unresolved, kind != "MID_PLANE");
        assert!(operation["value"]["source_settings"]
            .to_string()
            .contains("123 mm"));
        assert!(report
            .losses()
            .iter()
            .all(|loss| !review::names_parameter(&loss.detail, "size")));
        crate::test_support::review::validate(crate::test_support::review::decode(&bytes));
    }
}

#[test]
fn an_extrude_datum_bound_keeps_the_plane_feature_without_a_body_face() {
    let plain = "query=dummyQuery(id+\"raised-datum.planeOp\",EntityType.FACE);";
    // The compressed form joins the operation id from the feature id and `planeOp`.
    let compressed = "query=qCompressed(1.0,\"%B5$QueryM4Sa$entityTypeBa$EntityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdB2$IdA1Sc.7$raised-datumplaneOpS9$queryTypeS5$DUMMY\",id);";
    for (height, query) in [(7.0, plain), (11.0, compressed)] {
        let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
            if !path.ends_with("features.json") {
                return;
            }
            value["features"][0]["parameters"][2]["expression"] = json!(format!("{height} mm"));
            let extrude = &mut value["features"][2];
            extrude["featureId"] = json!("bounded");
            let parameters = extrude["parameters"].as_array_mut().unwrap();
            for parameter in parameters.iter_mut() {
                if parameter["parameterId"] == "endBound" {
                    parameter["value"] = json!("UP_TO_SURFACE");
                }
            }
            parameters.push(json!({"parameterId":"endBoundEntityFace","queries":[{
                "queryString":query,
                "deterministicIds":["unlisted-plane-face"]
            }]}));
        });
        let (model, report) = read(&bytes).unwrap();
        assert_eq!(
            design_kinds(&model),
            ["datum", "sketch", "extrude"],
            "{:?}",
            report.losses()
        );
        let operation = review::design_operation(&model.ir, "bounded");
        assert_eq!(operation["kind"], "extrude");
        let end = &operation["value"]["span"]["end"];
        assert_eq!(end["kind"], "to_plane", "{end}");
        let input = &end["value"]["inputs"][0];
        assert_eq!(input["role"]["relation"]["kind"], "coincident", "{end}");
        assert!(
            input.to_string().contains(
                r#""kind":"datum","value":{"feature":"onshape:model:feature#raised-datum"}"#
            ),
            "{end}"
        );
        assert_eq!(sketch_frame(&model)["origin"]["z"], height);
        review::validate(review::decode(&bytes));
    }
}

fn plane_bound_extrude(rows: &Value, bound: &str) -> Value {
    plane_bound_extrude_from(
        rows,
        bound,
        "query=dummyQuery(id+\"raised-datum.planeOp\",EntityType.FACE);",
    )
}

fn plane_bound_extrude_from(rows: &Value, bound: &str, query: &str) -> Value {
    let bytes = changed(&offset_bundle(false, "OFFSET"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        let extrude = &mut value["features"][2];
        extrude["featureId"] = json!("bounded");
        let parameters = extrude["parameters"].as_array_mut().unwrap();
        for row in rows.as_array().unwrap() {
            parameters.retain(|parameter| parameter["parameterId"] != row["parameterId"]);
            parameters.push(row.clone());
        }
        parameters.push(json!({"parameterId":bound,"queries":[{
            "queryString":query,
            "deterministicIds":["unlisted-plane-face"]
        }]}));
    });
    let (model, _) = read(&bytes).unwrap();
    review::validate(review::decode(&bytes));
    review::design_operation(&model.ir, "bounded")
}

#[test]
fn an_extrude_start_on_a_datum_states_the_plane() {
    let operation = plane_bound_extrude(
        &json!([
            {"parameterId":"startOffset","value":true},
            {"parameterId":"startOffsetBound","value":"ENTITY"}
        ]),
        "startOffsetEntity",
    );
    let origin = &operation["value"]["origin"];
    assert_eq!(origin["kind"], "plane", "{operation}");
    assert!(
        origin
            .to_string()
            .contains("onshape:model:feature#raised-datum"),
        "{origin}"
    );
}

#[test]
fn an_offset_from_a_datum_bound_keeps_the_offset_and_the_native_plane() {
    let operation = plane_bound_extrude(
        &json!([
            {"parameterId":"endBound","value":"UP_TO_SURFACE"},
            {"parameterId":"hasOffset","value":true},
            {"parameterId":"offsetDistance","expression":"1 mm"},
            {"parameterId":"offsetOppositeDirection","value":false}
        ]),
        "endBoundEntityFace",
    );
    let end = &operation["value"]["span"]["end"];
    assert_eq!(end["kind"], "to_geometry", "{operation}");
    assert!(!end["value"]["offset"].is_null(), "{end}");
    let target = end["value"]["target"].to_string();
    assert!(target.contains("raised-datum"), "{target}");
    assert!(target.contains(r#""kind":"native""#), "{target}");
}

#[test]
fn a_compressed_datum_query_bounds_and_starts_an_extrude() {
    // The operation id joins two strings; their lengths are hexadecimal.
    let query = "query=qCompressed(1.0,\"%B5$QueryM4Sa$entityTypeBa$EntityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdB2$IdA1Sc.7$raised-datumplaneOpS9$queryTypeS5$DUMMY\",id);";

    let bounded = plane_bound_extrude_from(
        &json!([{"parameterId":"endBound","value":"UP_TO_SURFACE"}]),
        "endBoundEntityFace",
        query,
    );
    let end = &bounded["value"]["span"]["end"];
    assert_eq!(end["kind"], "to_plane", "{bounded}");
    assert!(
        end.to_string()
            .contains("onshape:model:feature#raised-datum"),
        "{end}"
    );

    let started = plane_bound_extrude_from(
        &json!([
            {"parameterId":"startOffset","value":true},
            {"parameterId":"startOffsetBound","value":"ENTITY"}
        ]),
        "startOffsetEntity",
        query,
    );
    let origin = &started["value"]["origin"];
    assert_eq!(origin["kind"], "plane", "{started}");
    assert!(
        origin
            .to_string()
            .contains("onshape:model:feature#raised-datum"),
        "{origin}"
    );
}
