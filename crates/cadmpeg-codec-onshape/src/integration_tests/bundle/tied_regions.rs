// SPDX-License-Identifier: Apache-2.0
use super::*;

fn tied_strip(value: &mut Value, regions: usize, keep_hole: bool, edit: impl Fn(&mut Vec<Value>)) {
    let entities = value["features"][0]["entities"].as_array_mut().unwrap();
    if !keep_hole {
        entities.pop();
    }
    for (i, (x, y, dx, dy, length)) in [
        (0.0, 0.0, 1.0, 0.0, 0.03),
        (0.03, 0.0, 0.0, 1.0, 0.005),
        (0.03, 0.005, -1.0, 0.0, 0.03),
        (0.0, 0.005, 0.0, -1.0, 0.005),
    ]
    .into_iter()
    .enumerate()
    {
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":format!("strip{i}"),
            "startParam":0.0,"endParam":length,"geometry":{"btType":"BTCurveGeometryLine-117",
            "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}),
        );
    }
    edit(entities);
    let ids: Vec<_> = (0..regions).map(|i| format!("region{i}")).collect();
    value["features"][1]["parameters"][2]["queries"][0]["deterministicIds"] = json!(ids);
}

fn tied_target(report: &Report, model: &Model) -> String {
    let operation = review::design_operation(&model.ir, "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
    operation["value"]["profile"]["picks"]["value"][0]["target"]["kind"]
        .as_str()
        .unwrap()
        .to_owned()
}

/// One use of a sketch entity in a ring, with its fragment index and count.
type Use = (String, Option<(u64, u64)>);

/// The outer ring of each selected region as `(entity, fragment)` uses.
fn outlines(report: &Report, model: &Model) -> Vec<Vec<Use>> {
    let operation = review::design_operation(&model.ir, "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
    operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap()
        .iter()
        .map(|pick| {
            assert_eq!(pick["target"]["kind"], "sketch_region");
            let region = &pick["target"]["value"]["region"];
            assert!(region["holes"].as_array().is_none_or(Vec::is_empty));
            region["outer"]
                .as_array()
                .unwrap()
                .iter()
                .map(|usage| {
                    assert_eq!(usage["reversed"], false, "{usage}");
                    let fragment = usage.get("fragment").map(|fragment| {
                        (
                            fragment["index"].as_u64().unwrap(),
                            fragment["count"].as_u64().unwrap(),
                        )
                    });
                    (usage["entity"].as_str().unwrap().to_owned(), fragment)
                })
                .collect()
        })
        .collect()
}

fn uses(expected: &[(&str, Option<(u64, u64)>)]) -> Vec<Use> {
    expected
        .iter()
        .map(|(name, fragment)| {
            let entity = crate::reader::id("entity", &format!("drawn-profile/{name}"));
            (entity, *fragment)
        })
        .collect()
}

#[test]
fn tied_source_loops_with_one_id_per_bounded_face_select_the_outline_of_the_faces() {
    let bytes = filtered_region_bytes(|value| tied_strip(value, 3, false, |_| {}));
    let (model, report) = read(&bytes).unwrap();
    // The strip bottom and the frame left line each cover a whole side, so no use of a
    // shorter line that runs along them remains.
    assert_eq!(
        outlines(&report, &model),
        [uses(&[
            ("strip0", None),
            ("strip1", None),
            ("strip2", Some((0, 2))),
            ("frame1", Some((1, 2))),
            ("frame2", None),
            ("frame3", None),
        ])]
    );
    assert!(!filtered_refusal(&report, "tied source-loop"));
    assert!(
        report
            .losses()
            .iter()
            .any(|loss| loss.code.as_deref() == Some("onshape/sketch.region-tied-loops-assumed")),
        "{:?}",
        report.losses()
    );
}

/// A second square that meets the frame at its upper right corner.
fn corner_square(entities: &mut Vec<Value>) {
    entities.truncate(4);
    for (i, (x, y, dx, dy)) in [
        (0.02, 0.02, 1.0, 0.0),
        (0.03, 0.02, 0.0, 1.0),
        (0.03, 0.03, -1.0, 0.0),
        (0.02, 0.03, 0.0, -1.0),
    ]
    .into_iter()
    .enumerate()
    {
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":format!("corner{i}"),
            "startParam":0.0,"endParam":0.01,"geometry":{"btType":"BTCurveGeometryLine-117",
            "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}),
        );
    }
}

#[test]
fn tied_faces_that_meet_at_a_point_select_one_region_each() {
    let bytes = filtered_region_bytes(|value| tied_strip(value, 2, false, corner_square));
    let (model, report) = read(&bytes).unwrap();
    let mut found = outlines(&report, &model);
    found.sort();
    let square = |name: &str| -> Vec<(String, Option<(u64, u64)>)> {
        (0..4)
            .map(|i| {
                let entity = crate::reader::id("entity", &format!("drawn-profile/{name}{i}"));
                (entity, None)
            })
            .collect()
    };
    let mut expected = [square("frame"), square("corner")];
    expected.sort();
    assert_eq!(found.len(), 2);
    for (ring, mut square) in found.into_iter().zip(expected) {
        // A ring can begin at any corner.
        let start = square
            .iter()
            .position(|usage| Some(usage) == ring.first())
            .unwrap();
        square.rotate_left(start);
        assert_eq!(ring, square);
    }
}

#[test]
fn tied_source_loops_with_an_arc_select_the_sketch() {
    let bytes = filtered_region_bytes(|value| {
        tied_strip(value, 4, false, |entities| {
            entities.push(
                json!({"btType":"BTMSketchCurveSegment-155","entityId":"cap",
                "startParam":0.0,"endParam":std::f64::consts::PI,"geometry":{
                "btType":"BTCurveGeometryCircle-115","radius":0.01,"xCenter":0.01,
                "yCenter":0.02,"xDir":1.0}}),
            );
        });
    });
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(tied_target(&report, &model), "sketch");
}

#[test]
fn tied_source_loops_with_another_id_count_keep_the_extrude_native() {
    for regions in [2, 4] {
        let bytes = filtered_region_bytes(|value| tied_strip(value, regions, false, |_| {}));
        let (_, report) = read(&bytes).unwrap();
        assert!(
            filtered_refusal(&report, "do not match the bounded faces"),
            "{:?}",
            report.losses()
        );
    }
}

#[test]
fn a_dangling_line_bounds_no_region_of_tied_source_loops() {
    let dangling = filtered_region_bytes(|value| {
        tied_strip(value, 3, false, |entities| {
            entities.push(
                json!({"btType":"BTMSketchCurveSegment-155","entityId":"dangling",
                "startParam":0.0,"endParam":0.003,"geometry":{"btType":"BTCurveGeometryLine-117",
                "pntX":0.01,"pntY":0.02,"dirX":0.0,"dirY":-1.0}}),
            );
        });
    });
    let (model, report) = read(&dangling).unwrap();
    let operation = review::design_operation(&model.ir, "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", report.losses());
    let picks = &operation["value"]["profile"]["picks"]["value"];
    assert_eq!(picks.as_array().unwrap().len(), 3);
    let line = crate::reader::id("entity", "drawn-profile/dangling");
    assert!(!picks.to_string().contains(&line), "{picks}");
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.region-boundary-inferred")));
}

#[test]
fn tied_source_loops_around_another_loop_keep_the_extrude_native() {
    let bytes = filtered_region_bytes(|value| tied_strip(value, 4, true, |_| {}));
    let (_, report) = read(&bytes).unwrap();
    assert!(
        filtered_refusal(&report, "one loop inside another"),
        "{:?}",
        report.losses()
    );
}

#[test]
fn tied_source_loops_in_separate_nets_select_the_sketch() {
    let bytes = filtered_region_bytes(|value| {
        tied_strip(value, 4, false, |entities| {
            for (i, (x, y, dx, dy)) in [
                (0.1, 0.0, 1.0, 0.0),
                (0.11, 0.0, 0.0, 1.0),
                (0.11, 0.01, -1.0, 0.0),
                (0.1, 0.01, 0.0, -1.0),
            ]
            .into_iter()
            .enumerate()
            {
                entities.push(json!({"btType":"BTMSketchCurveSegment-155",
                    "entityId":format!("apart{i}"),"startParam":0.0,"endParam":0.01,
                    "geometry":{"btType":"BTCurveGeometryLine-117",
                    "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}));
            }
        });
    });
    let (model, report) = read(&bytes).unwrap();
    assert_eq!(tied_target(&report, &model), "sketch");
}

#[test]
fn tied_source_loops_bridged_to_an_inner_loop_keep_the_extrude_native() {
    let bytes = filtered_region_bytes(|value| {
        let entities = value["features"][0]["entities"].as_array_mut().unwrap();
        entities.pop();
        let side = 0.01;
        let diagonal = 0.005 * std::f64::consts::SQRT_2;
        let half = std::f64::consts::FRAC_1_SQRT_2;
        for (i, (x, y, dx, dy, length)) in [
            (0.005, 0.005, 1.0, 0.0, side),
            (0.015, 0.005, 0.0, 1.0, side),
            (0.015, 0.015, -1.0, 0.0, side),
            (0.005, 0.015, 0.0, -1.0, side),
            (0.0, 0.0, half, half, diagonal),
        ]
        .into_iter()
        .enumerate()
        {
            entities.push(json!({"btType":"BTMSketchCurveSegment-155",
                "entityId":format!("inner{i}"),"startParam":0.0,"endParam":length,
                "geometry":{"btType":"BTCurveGeometryLine-117",
                "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}));
        }
        value["features"][1]["parameters"][2]["queries"][0]["deterministicIds"] =
            json!(["region0", "region1"]);
    });
    let (_, report) = read(&bytes).unwrap();
    assert!(
        filtered_refusal(&report, "bounds no face"),
        "{:?}",
        report.losses()
    );
    assert!(!report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/sketch.region-tied-loops-assumed")));
}

/// Two squares that share the corner at (20 mm, 20 mm).
fn two_squares() -> Vec<Value> {
    let mut entities = Vec::new();
    for (name, low) in [("lower", 0.01), ("upper", 0.02)] {
        let high = low + 0.01;
        for (i, (x, y, dx, dy)) in [
            (low, low, 1.0, 0.0),
            (high, low, 0.0, 1.0),
            (high, high, -1.0, 0.0),
            (low, high, 0.0, -1.0),
        ]
        .into_iter()
        .enumerate()
        {
            entities.push(json!({"btType":"BTMSketchCurveSegment-155",
                "entityId":format!("{name}{i}"),"startParam":0.0,"endParam":0.01,
                "geometry":{"btType":"BTCurveGeometryLine-117",
                "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}));
        }
    }
    entities
}

fn two_squares_query(sketch: &str) -> Value {
    json!([{"btType":"BTMIndividualSketchRegionQuery-140",
        "featureId":sketch,"filterInnerLoops":true,
        "deterministicIds":["first","second"],
        "queryString":format!("query = qSketchRegion(id + \"{sketch}\", true);")}])
}

#[test]
fn a_thin_wall_over_tied_source_loops_takes_every_solid_curve() {
    let bytes = crate::test_support::review::edit(
        &crate::integration_tests::projection::stored_thin(true, false, false),
        |path, response| {
            if !path.ends_with("features.json") {
                return;
            }
            response["features"][0]["entities"] = Value::Array(two_squares());
            let parameters = response["features"][1]["parameters"]
                .as_array_mut()
                .unwrap();
            for parameter in parameters {
                if parameter["parameterId"] == "midplane" {
                    parameter["value"] = json!(true);
                } else if parameter["parameterId"] == "wallShape" {
                    parameter["queries"] = two_squares_query("Base sketch");
                }
            }
        },
    );
    let result = crate::test_support::review::decode(&bytes);
    let operation = crate::test_support::review::design_operation(result.ir(), "Plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", result.report().losses);
    assert_eq!(
        operation["value"]["profile"]["picks"]["value"]
            .as_array()
            .unwrap()
            .len(),
        8
    );
}

/// The operation of the feature `native` of `name`, whose sketch `sketch` also draws the two
/// squares. `edit` changes the feature that follows the sketch.
fn over_two_squares(
    name: &str,
    sketch: usize,
    native: &str,
    edit: impl Fn(&mut Value, Value),
) -> Value {
    let bytes = review::edit(&fixture(name), |path, response| {
        if !path.ends_with("features.json") {
            return;
        }
        let features = response["features"].as_array_mut().unwrap();
        features.truncate(sketch + 2);
        let stored = &mut features[sketch];
        stored["constraints"] = json!([]);
        let entities = stored["entities"].as_array_mut().unwrap();
        entities.retain(|entity| {
            entity["isConstruction"] == true || entity["btType"] == "BTMSketchPoint-158"
        });
        entities.extend(two_squares());
        let query = two_squares_query(stored["featureId"].as_str().unwrap());
        edit(&mut features[sketch + 1], query);
        response["rollbackIndex"] = json!(sketch + 2);
    });
    let result = review::decode(&bytes);
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/sketch.region-tied-loops-assumed"));
    let operation = review::design_operation(result.ir(), native);
    assert_ne!(
        operation["kind"],
        "unresolved",
        "{:?}",
        result.report().losses
    );
    // An extruded sheet states a wall side that the validation refuses for each profile.
    if operation["kind"] != "sheet_metal" {
        review::validate(result);
    }
    operation
}

fn as_surface(feature: &mut Value, query: Value) {
    review::parameter(feature, "bodyType")["value"] = json!("SURFACE");
    review::parameter(feature, "operationType")["parameterId"] = json!("surfaceOperationType");
    let profile = review::parameter(feature, "entities");
    profile["parameterId"] = json!("surfaceEntities");
    profile["queries"] = query;
}

#[test]
fn features_that_take_curves_or_points_of_tied_source_loops_take_the_sketch() {
    let extrude = over_two_squares("plate-fillet", 0, "Plate", as_surface);
    let revolve = over_two_squares("revolve", 0, "Ring", as_surface);
    let loft = over_two_squares("plate-fillet", 0, "Plate", |feature, query| {
        feature["featureType"] = json!("loft");
        let item = json!({"parameters":[{"parameterId":"wireProfileEntities","queries":query}]});
        feature["parameters"] = json!([
            {"parameterId":"bodyType","value":"SURFACE"},
            {"parameterId":"surfaceOperationType","value":"NEW"},
            {"parameterId":"wireProfilesArray","items":[item.clone(),item]},
        ]);
    });
    let flange = over_two_squares("plate-fillet", 0, "Plate", |feature, query| {
        feature["featureType"] = json!("sheetMetalStart");
        feature["parameters"] = json!([
            {"parameterId":"sketchCurves","queries":query},
            {"parameterId":"process","value":"EXTRUDE"},
            {"parameterId":"oppositeDirection","value":false},
            {"parameterId":"oppositeExtrudeDirection","value":false},
            {"parameterId":"symmetric","value":false},
            {"parameterId":"endBound","value":"BLIND"},
            {"parameterId":"depth","expression":"20 mm"},
            {"parameterId":"hasSecondDirection","value":false},
            {"parameterId":"thickness","expression":"1 mm"},
        ]);
    });
    let hole = over_two_squares("hole", 2, "Bore", |feature, query| {
        review::parameter(feature, "entities")["queries"] = query;
    });
    for (kind, operation) in [
        ("extrude", extrude),
        ("revolve", revolve),
        ("loft", loft),
        ("sheet_metal", flange),
        ("hole", hole),
    ] {
        assert_eq!(operation["kind"], kind);
        let text = operation.to_string();
        assert!(text.contains(r#""kind":"sketch""#), "{text}");
        assert!(!text.contains("sketch_region"), "{text}");
    }
}
