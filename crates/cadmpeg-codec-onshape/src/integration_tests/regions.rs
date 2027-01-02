// SPDX-License-Identifier: Apache-2.0
//! Sketch-region boundaries resolved by exact conic intersection and stored tangency.
#![allow(clippy::indexing_slicing, clippy::panic)]
use cadmpeg_core::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use super::projection::replace_query;
use crate::loss::OnshapeLossCode;
use crate::reader::query;
use crate::test_support::projection::{base_fixture, changed, selected, with_variables};
use crate::test_support::review;

#[test]
fn exact_conic_intersections_map_closed_lenses_and_refuse_missing_intervals() {
    for elliptical in [false, true] {
        for missing in [false, true] {
            let bytes = changed(|response| {
                response["features"][0]["constraints"] = json!([]);
                let angle = if elliptical {
                    (1.0_f64 / 3.0).acos()
                } else {
                    std::f64::consts::PI / 3.0
                };
                let geometry = |x| {
                    if elliptical {
                        json!({"btType":"BTCurveGeometryEllipse-1189","xCenter":x,"yCenter":0.0,"radius":0.003,"minorRadius":0.002,"xDir":1.0,"yDir":0.0,"clockwise":false})
                    } else {
                        json!({"btType":"BTCurveGeometryCircle-115","xCenter":x,"yCenter":0.0,"radius":0.002,"xDir":1.0,"yDir":0.0,"clockwise":false})
                    }
                };
                response["features"][0]["entities"] = json!([
                    {"btType":"BTMSketchCurveSegment-155","entityId":"left","startParam":-angle,"endParam":angle,"geometry":geometry(-0.001)},
                    {"btType":"BTMSketchCurveSegment-155","entityId":"right","startParam":std::f64::consts::PI-angle,"endParam":std::f64::consts::PI+angle,"geometry":geometry(0.001)}]);
                if missing {
                    response["features"][0]["entities"][1]
                        .as_object_mut()
                        .unwrap()
                        .remove("endParam");
                }
                let mut query = query::resolved(selected(response)).unwrap();
                let edge = query["disambiguationData"][0]["entities"][0][0].clone();
                let edges: Vec<_> = ["left", "right"]
                    .into_iter()
                    .map(|name| {
                        let mut edge = edge.clone();
                        edge["derivedFrom"]["sketchEntityId"] = json!(name);
                        json!([edge, 1])
                    })
                    .collect();
                query["disambiguationData"][0]["entities"] = json!(edges);
                replace_query(selected(response), &query);
            });
            let result = review::decode(&bytes);
            let _ = review::design_operation(result.ir(), "raised-plate");
            if !missing {
                assert!(
                    !result
                        .report()
                        .losses
                        .iter()
                        .any(|loss| loss.code.to_string() == "onshape/history.not-supported"),
                    "{:?}",
                    result.report().losses
                );
            }
            if missing {
                let reason = if elliptical {
                    "the sketch-region source curve has no resolved boundary parameter range"
                } else {
                    "the directed sketch-region boundary is open or ambiguous"
                };
                assert!(
                    result
                        .report()
                        .losses
                        .iter()
                        .any(|l| l.code.to_string() == "onshape/history.not-supported"
                            && l.message.contains(reason)),
                    "{:?}",
                    result.report().losses
                );
            }
            review::validate(result);
        }
    }
}

#[test]
fn a_roundoff_contact_resolves_without_its_tangency_and_a_conflicting_one_refuses() {
    for datum in ["present", "absent", "contradictory"] {
        let bytes = changed(|response| {
            let top = if datum == "contradictory" {
                0.0011
            } else {
                0.001 + 8e-18
            };
            response["features"][0]["entities"] = json!([
                {"btType":"BTMSketchCurveSegment-155","entityId":"right","startParam":-std::f64::consts::FRAC_PI_2,"endParam":std::f64::consts::FRAC_PI_2,"geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":0.001,"yCenter":0.0,"radius":0.001,"xDir":1.0,"yDir":0.0}},
                {"btType":"BTMSketchCurveSegment-155","entityId":"top","startParam":0.0,"endParam":0.002,"geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.001,"pntY":top,"dirX":-1.0,"dirY":0.0}},
                {"btType":"BTMSketchCurveSegment-155","entityId":"left","startParam":std::f64::consts::FRAC_PI_2,"endParam":3.0*std::f64::consts::FRAC_PI_2,"geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":-0.001,"yCenter":0.0,"radius":0.001,"xDir":1.0,"yDir":0.0}},
                {"btType":"BTMSketchCurveSegment-155","entityId":"bottom","startParam":0.0,"endParam":0.002,"geometry":{"btType":"BTCurveGeometryLine-117","pntX":-0.001,"pntY":-0.001,"dirX":1.0,"dirY":0.0}}
            ]);
            response["features"][0]["constraints"] = if datum == "absent" {
                json!([])
            } else {
                json!([("right","top"),("right","bottom"),("left","top"),("left","bottom")].into_iter().enumerate().map(|(i,(a,b))| json!({"entityId":format!("tangent-{i}"),"constraintType":"TANGENT","parameters":[{"parameterId":"localFirst","value":a},{"parameterId":"localSecond","value":b}]})).collect::<Vec<_>>())
            };
            let mut query = query::resolved(selected(response)).unwrap();
            let template = query["disambiguationData"][0]["entities"][0][0].clone();
            query["disambiguationData"][0]["entities"] = json!(["right", "top", "left", "bottom"]
                .into_iter()
                .map(|name| {
                    let mut edge = template.clone();
                    edge["derivedFrom"]["sketchEntityId"] = json!(name);
                    json!([edge, 1])
                })
                .collect::<Vec<_>>());
            replace_query(selected(response), &query);
        });
        let result = review::decode(&bytes);
        let _ = review::design_operation(result.ir(), "raised-plate");
        // A constraint states intent. The carriers touch within the rounding of their stored
        // coordinates with it and without it.
        assert_eq!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code.to_string() == "onshape/history.not-supported"),
            datum == "contradictory",
            "{datum}: {:?}",
            result.report().losses
        );
        review::validate(result);
    }
}

#[test]
fn an_arc_whose_end_angle_is_below_its_start_bounds_a_region() {
    let bytes = changed(|response| {
        let angle = std::f64::consts::FRAC_PI_3;
        let arc = |name: &str, x: f64, start: f64, end: f64| {
            json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":start,"endParam":end,
            "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":x,"yCenter":0.0,"radius":0.002,"xDir":1.0,"yDir":0.0}})
        };
        response["features"][0]["constraints"] = json!([]);
        response["features"][0]["entities"] = json!([
            arc("left", -0.001, -angle, angle),
            arc(
                "right",
                0.001,
                std::f64::consts::PI - angle,
                angle - std::f64::consts::PI
            ),
        ]);
        let mut query = query::resolved(selected(response)).unwrap();
        let template = query["disambiguationData"][0]["entities"][0][0].clone();
        query["disambiguationData"][0]["entities"] = json!(["left", "right"]
            .into_iter()
            .map(|name| {
                let mut edge = template.clone();
                edge["derivedFrom"]["sketchEntityId"] = json!(name);
                json!([edge, 1])
            })
            .collect::<Vec<_>>());
        replace_query(selected(response), &query);
    });
    let result = review::decode(&bytes);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let target = &pad["value"]["profile"]["picks"]["value"][0]["target"];
    assert_eq!(
        target["kind"],
        "sketch_region",
        "{pad} {:?}",
        result.report().losses
    );
    let outer = target["value"]["region"]["outer"].as_array().unwrap();
    assert_eq!(outer.len(), 2);
    assert!(outer.iter().all(|usage| usage.get("fragment").is_none()));
    review::validate(result);
}

fn overlap_faces(response: &mut Value, reach: f64) -> [Value; 2] {
    let line = |name: &str, point: [f64; 2], direction: [f64; 2], length: f64| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":length,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":point[0],"pntY":point[1],
        "dirX":direction[0],"dirY":direction[1]}})
    };
    response["features"][0]["constraints"] = json!([]);
    response["features"][0]["entities"] = json!([
        line("a_bottom", [0.0, 0.0], [1.0, 0.0], 0.004),
        line("a_right", [0.004, 0.0], [0.0, 1.0], reach),
        line("a_top", [0.004, 0.004], [-1.0, 0.0], 0.004),
        line("a_left", [0.0, 0.004], [0.0, -1.0], 0.004),
        line("b_bottom", [0.002, 0.002], [1.0, 0.0], 0.004),
        line("b_right", [0.006, 0.002], [0.0, 1.0], 0.004),
        line("b_top", [0.006, 0.006], [-1.0, 0.0], 0.004),
        line("b_left", [0.002, 0.006], [0.0, -1.0], 0.004),
    ]);
    let template = query::resolved(selected(response)).unwrap();
    let operation = template["operationId"][0]
        .as_str()
        .unwrap()
        .strip_suffix(".imprint")
        .unwrap()
        .to_owned();
    let source = |name: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
        "operationId":[format!("{operation}.wireOp")],"sketchEntityId":name})
    };
    let vertex = |own: &str, other: &str, side: i64| {
        json!([{"entityType":"VERTEX","historyType":"CREATION","queryType":"INTERSECT",
        "operationId":[format!("{operation}.imprint")],
        "derivedFrom":[source(own),source(other)]},side])
    };
    let edge = |own: &str, ends: Option<[&str; 2]>, side: i64| {
        let mut edge = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{operation}.imprint")],"derivedFrom":source(own)});
        if let Some([first, second]) = ends {
            edge["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY",
            "entities":[vertex(own, first, -1), vertex(own, second, 1)]}]);
        }
        json!([edge, side])
    };
    let face = |edges: Vec<Value>| {
        let mut face = template.clone();
        face["disambiguationData"][0]["entities"] = json!(edges);
        face
    };
    [
        face(vec![
            edge("b_bottom", Some(["b_left", "a_right"]), 1),
            edge("a_right", Some(["b_bottom", "a_top"]), 1),
            edge("a_top", Some(["a_right", "b_left"]), 1),
            edge("b_left", Some(["a_top", "b_bottom"]), 1),
        ]),
        face(vec![
            edge("a_bottom", None, 1),
            edge("a_right", Some(["a_bottom", "b_bottom"]), 1),
            edge("b_bottom", Some(["b_left", "a_right"]), -1),
            edge("b_left", Some(["a_top", "b_bottom"]), -1),
            edge("a_top", Some(["b_left", "a_left"]), 1),
            edge("a_left", None, 1),
        ]),
    ]
}

fn assert_region_picks(result: &DecodeResult, outer_lengths: &[usize]) {
    assert!(
        !result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.to_string() == "onshape/history.not-supported"),
        "{:?}",
        result.report().losses
    );
    let pad = review::design_operation(result.ir(), "raised-plate");
    let picks = pad["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    let lengths: Vec<_> = picks
        .iter()
        .map(|pick| {
            assert_eq!(pick["target"]["kind"], "sketch_region", "{pad}");
            pick["target"]["value"]["region"]["outer"]
                .as_array()
                .unwrap()
                .len()
        })
        .collect();
    assert_eq!(lengths, outer_lengths, "{pad}");
}

#[test]
fn lines_trimmed_at_intersections_bound_a_region_of_whole_pieces() {
    let bytes = changed(|response| {
        let [overlap, _] = overlap_faces(response, 0.004);
        replace_query(selected(response), &overlap);
    });
    let result = review::decode(&bytes);
    assert_region_picks(&result, &[4]);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    let mut entities: Vec<_> = region["outer"]
        .as_array()
        .unwrap()
        .iter()
        .map(|usage| {
            assert_eq!(usage["fragment"]["count"], 2, "{usage}");
            usage["entity"]
                .as_str()
                .unwrap()
                .rsplit('/')
                .next()
                .unwrap()
        })
        .collect();
    entities.sort_unstable();
    assert_eq!(entities, ["a_right", "a_top", "b_bottom", "b_left"]);
    assert!(region["holes"].as_array().is_none_or(Vec::is_empty));
    review::validate(result);
}

#[test]
fn one_query_that_unions_trimmed_regions_selects_each_of_them() {
    let bytes = changed(|response| {
        let faces = overlap_faces(response, 0.004);
        let query = selected(response);
        query["deterministicIds"] = json!(["first", "second"]);
        replace_query(query, &json!({"queryType":"UNION","subqueries":faces}));
    });
    let result = review::decode(&bytes);
    assert_region_picks(&result, &[4, 6]);
    review::validate(result);
}

#[test]
fn a_line_trim_vertex_that_misses_its_partner_segment_refuses_the_region() {
    let bytes = changed(|response| {
        let [overlap, _] = overlap_faces(response, 0.001);
        replace_query(selected(response), &overlap);
    });
    let result = review::decode(&bytes);
    assert!(
        region_refused(&result, "solved line crossing"),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

#[test]
fn a_line_trim_vertex_that_does_not_name_its_boundary_line_refuses_the_region() {
    let bytes = changed(|response| {
        let [mut overlap, _] = overlap_faces(response, 0.004);
        let first_vertex = &mut overlap["disambiguationData"][0]["entities"][0][0]
            ["disambiguationData"][0]["entities"][0][0];
        first_vertex["derivedFrom"][0]["sketchEntityId"] = json!("a_top");
        replace_query(selected(response), &overlap);
    });
    let result = review::decode(&bytes);
    assert!(
        region_refused(&result, "intersection trimming is not supported"),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

#[test]
fn one_query_that_unions_a_holed_region_and_its_island_selects_both() {
    let bytes = changed(|response| {
        response["features"][0]["constraints"] = json!([]);
        response["features"][0]["entities"] = json!([
            {"btType":"BTMSketchCurveSegment-155","entityId":"bottom","startParam":0.0,"endParam":0.01,
                "geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.0,"pntY":0.0,"dirX":1.0,"dirY":0.0}},
            {"btType":"BTMSketchCurveSegment-155","entityId":"right","startParam":0.0,"endParam":0.01,
                "geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.01,"pntY":0.0,"dirX":0.0,"dirY":1.0}},
            {"btType":"BTMSketchCurveSegment-155","entityId":"top","startParam":0.0,"endParam":0.01,
                "geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.01,"pntY":0.01,"dirX":-1.0,"dirY":0.0}},
            {"btType":"BTMSketchCurveSegment-155","entityId":"left","startParam":0.0,"endParam":0.01,
                "geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.0,"pntY":0.01,"dirX":0.0,"dirY":-1.0}},
            {"btType":"BTMSketchCurve-4","entityId":"hole","geometry":{
                "btType":"BTCurveGeometryCircle-115","xCenter":0.005,"yCenter":0.005,
                "radius":0.002,"xDir":1.0,"yDir":0.0}},
        ]);
        let template = query::resolved(selected(response)).unwrap();
        let operation = template["operationId"][0]
            .as_str()
            .unwrap()
            .strip_suffix(".imprint")
            .unwrap()
            .to_owned();
        let edge = |name: &str, side: i64| {
            json!([{"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":[format!("{operation}.imprint")],
            "derivedFrom":{"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
            "operationId":[format!("{operation}.wireOp")],"sketchEntityId":name}},side])
        };
        let face = |edges: Vec<Value>| {
            let mut face = template.clone();
            face["disambiguationData"][0]["entities"] = json!(edges);
            face
        };
        let faces = [
            face(vec![
                edge("bottom", 1),
                edge("right", 1),
                edge("top", 1),
                edge("left", 1),
                edge("hole", -1),
            ]),
            face(vec![edge("hole", 1)]),
        ];
        let query = selected(response);
        query["deterministicIds"] = json!(["plate", "disc"]);
        replace_query(query, &json!({"queryType":"UNION","subqueries":faces}));
    });
    let result = review::decode(&bytes);
    let pad = review::design_operation(result.ir(), "raised-plate");
    assert_region_picks(&result, &[4, 1]);
    let picks = pad["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    assert_eq!(
        picks[0]["target"]["value"]["region"]["holes"]
            .as_array()
            .unwrap()
            .len(),
        1,
        "{pad}"
    );
    review::validate(result);
}

#[test]
fn a_region_query_that_omits_a_boundary_edge_closes_along_the_curve_its_vertices_name() {
    let bytes = changed(|response| {
        let [mut overlap, _] = overlap_faces(response, 0.004);
        let entities = overlap["disambiguationData"][0]["entities"]
            .as_array_mut()
            .unwrap();
        assert_eq!(entities.len(), 4);
        entities.remove(2);
        replace_query(selected(response), &overlap);
    });
    let result = review::decode(&bytes);
    assert_region_picks(&result, &[4]);
    assert!(
        result
            .report()
            .losses
            .iter()
            .any(|loss| OnshapeLossCode::RegionBoundaryInferred.matches(loss)),
        "{:?}",
        result.report().losses
    );
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    let mut entities: Vec<_> = region["outer"]
        .as_array()
        .unwrap()
        .iter()
        .map(|usage| {
            usage["entity"]
                .as_str()
                .unwrap()
                .rsplit('/')
                .next()
                .unwrap()
        })
        .collect();
    entities.sort_unstable();
    assert_eq!(entities, ["a_right", "a_top", "b_bottom", "b_left"]);
    review::validate(result);
}

fn plain_picks(response: &mut Value, ids: &[&str], faces: &[&Value]) {
    let template = selected(response).clone();
    let queries: Vec<Value> = ids
        .iter()
        .zip(faces)
        .map(|(id, face)| {
            let mut query = template.clone();
            query["btType"] = json!("BTMIndividualQuery-138");
            query["deterministicIds"] = json!([id]);
            super::projection::replace_query_plain(&mut query, face);
            query
        })
        .collect();
    response["features"][1]["parameters"][2]["queries"] = Value::Array(queries);
}

#[test]
fn plain_picks_of_one_sketch_select_the_regions_the_compressed_pick_selects() {
    let compressed = changed(|response| {
        let faces = overlap_faces(response, 0.004);
        let query = selected(response);
        query["deterministicIds"] = json!(["first", "second"]);
        replace_query(query, &json!({"queryType":"UNION","subqueries":faces}));
    });
    let plain = changed(|response| {
        let [first, second] = overlap_faces(response, 0.004);
        plain_picks(response, &["first", "second"], &[&first, &second]);
    });
    let (compressed, plain) = (review::decode(&compressed), review::decode(&plain));
    assert_region_picks(&plain, &[4, 6]);
    let profile = |result: &DecodeResult| {
        review::design_operation(result.ir(), "raised-plate")["value"]["profile"].clone()
    };
    assert_eq!(profile(&plain), profile(&compressed));
    review::validate(plain);
}

#[test]
fn plain_picks_of_one_region_under_two_ids_refuse() {
    let bytes = changed(|response| {
        let [first, _] = overlap_faces(response, 0.004);
        plain_picks(response, &["first", "second"], &[&first, &first]);
    });
    let result = review::decode(&bytes);
    assert!(
        result.report().losses.iter().any(|loss| loss
            .message
            .contains("different sketch-region ids describe the same boundary")),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

fn plate_face(response: &mut Value, listed: &Value, side: i64) -> Value {
    let line = |name: &str, point: [f64; 2], direction: [f64; 2]| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":0.01,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":point[0],"pntY":point[1],
        "dirX":direction[0],"dirY":direction[1]}})
    };
    response["features"][0]["constraints"] = json!([]);
    response["features"][0]["entities"] = json!([
        line("bottom", [0.0, 0.0], [1.0, 0.0]),
        line("right", [0.01, 0.0], [0.0, 1.0]),
        line("top", [0.01, 0.01], [-1.0, 0.0]),
        line("left", [0.0, 0.01], [0.0, -1.0]),
        {"btType":"BTMSketchCurve-4","entityId":"hole","geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":0.005,"yCenter":0.005,
            "radius":0.002,"xDir":1.0,"yDir":0.0}},
    ]);
    let mut face = query::resolved(selected(response)).unwrap();
    let operation = face["operationId"][0]
        .as_str()
        .unwrap()
        .strip_suffix(".imprint")
        .unwrap()
        .to_owned();
    let mut edge = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{operation}.imprint")],
        "derivedFrom":{"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
        "operationId":[format!("{operation}.wireOp")],"sketchEntityId":"bottom"}});
    if let Some(name) = listed.as_str() {
        edge["derivedFrom"]["sketchEntityId"] = json!(name);
    } else {
        edge["derivedFrom"] = listed.clone();
    }
    face["disambiguationData"][0]["entities"] = json!([[edge, side]]);
    face
}

/// The plate sketch and a copy of it on `plane`, 50 mm aside. The extrude picks the plate of each.
fn plates_of_two_sketches(plane: &str) -> Vec<u8> {
    let mut first = json!(null);
    let _ = changed(|response| {
        plate_face(response, &json!("bottom"), 1);
        first = response["features"][0].clone();
    });
    first["featureId"] = json!("first-profile");
    first["name"] = json!("first-profile");
    for entity in first["entities"].as_array_mut().unwrap() {
        let geometry = &mut entity["geometry"];
        for key in ["pntX", "xCenter"] {
            if let Some(at) = geometry[key].as_f64() {
                geometry[key] = json!(at + 0.05);
            }
        }
    }
    let query = &mut first["parameters"][0]["queries"][0]["queryString"];
    let moved = query.as_str().unwrap().replace("S3.7$Topplane", plane);
    *query = json!(moved);
    with_variables(&base_fixture(), &[first], |response| {
        response["rollbackIndex"] = json!(3);
        let here = plate_face(response, &json!("bottom"), 1);
        let mut aside = here.clone();
        let edge = &mut aside["disambiguationData"][0]["entities"][0][0];
        edge["operationId"] = json!(["first-profile.imprint"]);
        edge["derivedFrom"]["operationId"] = json!(["first-profile.wireOp"]);
        aside["operationId"] = json!(["first-profile.imprint"]);
        plain_picks(response, &["here", "aside"], &[&here, &aside]);
    })
}

#[test]
fn an_extrude_takes_regions_of_two_sketches_in_one_plane() {
    let result = review::decode(&plates_of_two_sketches("S3.7$Topplane"));
    assert_region_picks(&result, &[4, 4]);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let sketches: Vec<_> = pad["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap()
        .iter()
        .map(|pick| pick["target"]["value"]["sketch"].clone())
        .collect();
    assert_ne!(sketches[0], sketches[1]);
    review::validate(result);
    let result = review::decode(&plates_of_two_sketches("S5.7$Frontplane"));
    assert!(
        region_refused(&result, "regions from multiple sketches"),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

fn region_refused(result: &DecodeResult, reason: &str) -> bool {
    result.report().losses.iter().any(|l| {
        l.code.to_string() == "onshape/history.not-supported" && l.message.contains(reason)
    })
}

fn has_loss(result: &DecodeResult, code: OnshapeLossCode) -> bool {
    result.report().losses.iter().any(|loss| code.matches(loss))
}

#[test]
fn a_region_query_that_lists_one_whole_loop_edge_selects_the_face_inside_the_loop() {
    for side in [1_i64, -1] {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!("bottom"), side);
            replace_query(selected(response), &face);
        });
        let result = review::decode(&bytes);
        if side < 0 {
            assert!(
                region_refused(
                    &result,
                    "the directed sketch-region side lies outside its source loop"
                ),
                "{:?}",
                result.report().losses
            );
            continue;
        }
        let pad = review::design_operation(result.ir(), "raised-plate");
        assert_region_picks(&result, &[4]);
        let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
        assert_eq!(region["holes"].as_array().unwrap().len(), 1, "{pad}");
        assert!(
            has_loss(&result, OnshapeLossCode::RegionBoundaryInferred),
            "{:?}",
            result.report().losses
        );
        review::validate(result);
    }
}

/// The region ends at the hole, so a loop inside the hole does not bound it.
/// Two plates share the edge `middle`, so the sketch curves form no separate loops.
#[test]
fn one_listed_edge_selects_the_face_on_its_side_where_the_source_loops_do_not_give_it() {
    let line = |name: &str, [x, y]: [f64; 2], [u, v]: [f64; 2]| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":0.01,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":x,"pntY":y,"dirX":u,"dirY":v}})
    };
    let plates = json!([
        line("bottom", [0.0, 0.0], [1.0, 0.0]),
        line("middle", [0.01, 0.0], [0.0, 1.0]),
        line("top", [0.01, 0.01], [-1.0, 0.0]),
        line("left", [0.0, 0.01], [0.0, -1.0]),
        line("bottom2", [0.01, 0.0], [1.0, 0.0]),
        line("right2", [0.02, 0.0], [0.0, 1.0]),
        line("top2", [0.02, 0.01], [-1.0, 0.0]),
    ]);
    for (listed, side, face_edge, other) in [
        ("middle", 1, "left", "right2"),
        ("middle", -1, "right2", "left"),
        ("top2", 1, "right2", "left"),
    ] {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!(listed), side);
            response["features"][0]["entities"] = plates.clone();
            replace_query(selected(response), &face);
        });
        let result = review::decode(&bytes);
        assert_region_picks(&result, &[4]);
        let pad = review::design_operation(result.ir(), "raised-plate");
        let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
        let bounds = |name: &str| {
            region["outer"].as_array().unwrap().iter().any(|edge| {
                let entity = edge["entity"].as_str().unwrap();
                entity.ends_with(&format!("/{name}"))
            })
        };
        assert!(
            bounds(face_edge) && !bounds(other),
            "{listed} {side}: {pad}"
        );
        assert!(
            has_loss(&result, OnshapeLossCode::RegionArrangementAssumed),
            "{:?}",
            result.report().losses
        );
        review::validate(result);
    }
}

/// The line `diagonal` divides a square inside the listed circle, so the source loops have ties.
/// The arrangement cannot read a sketch that also has an ellipse; the circle alone would then
/// hide what lies inside it, so the reader refuses.
#[test]
fn a_whole_circle_keeps_the_holes_inside_it_where_the_source_loops_have_ties() {
    let line = |name: &str, [x, y]: [f64; 2], [u, v]: [f64; 2], length: f64| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":length,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":x,"pntY":y,"dirX":u,"dirY":v}})
    };
    let circle = |name: &str, radius: f64| {
        json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":0.005,"yCenter":0.005,
            "radius":radius,"xDir":1.0,"yDir":0.0}})
    };
    let half = std::f64::consts::FRAC_1_SQRT_2;
    let square = [
        line("bottom", [0.004, 0.004], [1.0, 0.0], 0.002),
        line("right", [0.006, 0.004], [0.0, 1.0], 0.002),
        line("top", [0.006, 0.006], [-1.0, 0.0], 0.002),
        line("left", [0.004, 0.006], [0.0, -1.0], 0.002),
        line("diagonal", [0.004, 0.004], [half, half], 0.002 / half),
    ];
    for ellipse in [false, true] {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!("rim"), 1);
            let mut entities = square.to_vec();
            entities.push(circle("rim", 0.004));
            if ellipse {
                entities.push(
                    json!({"btType":"BTMSketchCurve-4","entityId":"oval","geometry":{
                    "btType":"BTCurveGeometryEllipse-1189","xCenter":0.02,"yCenter":0.005,
                    "radius":0.002,"minorRadius":0.001,"xDir":1.0,"yDir":0.0}}),
                );
            }
            response["features"][0]["entities"] = json!(entities);
            replace_query(selected(response), &face);
        });
        let result = review::decode(&bytes);
        if ellipse {
            assert!(
                region_refused(&result, "which this reading does not cover"),
                "{:?}",
                result.report().losses
            );
            continue;
        }
        assert_region_picks(&result, &[1]);
        let pad = review::design_operation(result.ir(), "raised-plate");
        let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
        let holes = region["holes"].as_array().unwrap();
        assert_eq!(holes.len(), 1, "{pad}");
        assert_eq!(holes[0].as_array().unwrap().len(), 4, "{pad}");
        assert!(
            has_loss(&result, OnshapeLossCode::RegionArrangementAssumed),
            "{:?}",
            result.report().losses
        );
        review::validate(result);
    }
}

#[test]
fn a_loop_inside_a_hole_does_not_change_the_face_of_a_whole_loop_edge_query() {
    let bytes = changed(|response| {
        let face = plate_face(response, &json!("bottom"), 1);
        let entities = response["features"][0]["entities"].as_array_mut().unwrap();
        entities.push(
            json!({"btType":"BTMSketchCurve-4","entityId":"island","geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":0.005,"yCenter":0.005,
            "radius":0.001,"xDir":1.0,"yDir":0.0}}),
        );
        replace_query(selected(response), &face);
    });
    let result = review::decode(&bytes);
    assert_region_picks(&result, &[4]);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    let holes = region["holes"].as_array().unwrap();
    assert_eq!(holes.len(), 1, "{pad}");
    assert!(
        holes[0][0]["entity"].as_str().unwrap().ends_with("/hole"),
        "{pad}"
    );
    review::validate(result);
}

#[test]
fn isolated_curves_inside_the_face_of_a_whole_loop_edge_query_do_not_refuse_it() {
    let bytes = changed(|response| {
        let face = plate_face(response, &json!("bottom"), 1);
        let entities = response["features"][0]["entities"].as_array_mut().unwrap();
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":"free-arc",
            "startParam":0.0,"endParam":1.5 * std::f64::consts::PI,
            "geometry":{"btType":"BTCurveGeometryCircle-115",
            "xCenter":0.0075,"yCenter":0.0075,"radius":0.001,"xDir":1.0}}),
        );
        entities.push(
            json!({"btType":"BTMSketchCurveSegment-155","entityId":"free-line",
            "startParam":0.0,"endParam":0.002,"geometry":{"btType":"BTCurveGeometryLine-117",
            "pntX":0.001,"pntY":0.0085,"dirX":1.0,"dirY":0.0}}),
        );
        replace_query(selected(response), &face);
    });
    let result = review::decode(&bytes);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    assert_eq!(region["holes"].as_array().unwrap().len(), 1, "{pad}");
    assert!(
        has_loss(&result, OnshapeLossCode::RegionBoundaryInferred),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

#[test]
fn a_region_query_without_ids_selects_no_region_beside_one_with_ids() {
    for named in [true, false] {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!("bottom"), 1);
            let first = selected(response);
            replace_query(first, &face);
            first["deterministicIds"] = json!(["plate"]);
            let mut empty = first.clone();
            empty["deterministicIds"] = json!([]);
            let queries = response["features"][1]["parameters"][2]["queries"]
                .as_array_mut()
                .unwrap();
            if named {
                queries.push(empty);
            } else {
                queries[0] = empty;
            }
        });
        let result = review::decode(&bytes);
        // Where no query stores an id, the response states no resolution at all.
        assert_region_picks(&result, &[4]);
        for (code, expected) in [
            (OnshapeLossCode::RegionQueryEmpty, named),
            (OnshapeLossCode::RegionIdsAbsentAssumed, !named),
        ] {
            assert_eq!(
                has_loss(&result, code),
                expected,
                "{:?}",
                result.report().losses
            );
        }
        review::validate(result);
    }
}

#[test]
fn a_second_description_of_a_decoded_id_that_cannot_be_read_is_not_checked() {
    for same_id in [true, false] {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!("bottom"), 1);
            let first = selected(response);
            replace_query(first, &face);
            first["deterministicIds"] = json!(["plate"]);
            let mut second = first.clone();
            second["queryString"] = json!(
                "query=makeQuery(id+\"F_1.opExtrude\",\"CAP_FACE\",EntityType.FACE,{\"disambiguationData\":[originalSetDisambiguation([])]});"
            );
            second["deterministicIds"] = json!([if same_id { "plate" } else { "other" }]);
            response["features"][1]["parameters"][2]["queries"]
                .as_array_mut()
                .unwrap()
                .push(second);
        });
        let result = review::decode(&bytes);
        if same_id {
            assert_region_picks(&result, &[4]);
            assert!(
                has_loss(&result, OnshapeLossCode::RegionAlternateUnread),
                "{:?}",
                result.report().losses
            );
            review::validate(result);
        } else {
            assert!(
                region_refused(&result, "the sketch-region query is a script outside"),
                "{:?}",
                result.report().losses
            );
        }
    }
}

#[test]
fn a_circle_listed_with_one_intersection_vertex_names_the_face_inside_its_loop() {
    for case in ["outside", "inside", "ordered"] {
        let bytes = changed(|response| {
            let circle = |name: &str, radius: f64| {
                json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
                    "btType":"BTCurveGeometryCircle-115","xCenter":0.005,"yCenter":0.005,
                    "radius":radius,"xDir":1.0,"yDir":0.0}})
            };
            let direction = if case == "inside" { -1.0 } else { 1.0 };
            response["features"][0]["entities"] = json!([
                circle("disc", 0.004),
                circle("inner", 0.001),
                {"btType":"BTMSketchCurveSegment-155","entityId":"stub","startParam":0.0,"endParam":0.002,
                "geometry":{"btType":"BTCurveGeometryLine-117","pntX":0.009,"pntY":0.005,
                "dirX":direction,"dirY":0.0}},
            ]);
            response["features"][0]["constraints"] = json!([]);
            let mut face = query::resolved(selected(response)).unwrap();
            let operation = face["operationId"][0]
                .as_str()
                .unwrap()
                .strip_suffix(".imprint")
                .unwrap()
                .to_owned();
            let source = |name: &str| {
                json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
                "operationId":[format!("{operation}.wireOp")],"sketchEntityId":name})
            };
            let mut vertex = json!({"entityType":"VERTEX","historyType":"CREATION",
                "queryType":"INTERSECT","operationId":[format!("{operation}.imprint")],
                "derivedFrom":[source("disc"), source("stub")]});
            if case == "ordered" {
                vertex["disambiguationData"] = json!([{"disambiguationType":"ORDER","order":0}]);
            }
            let edge = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
                "operationId":[format!("{operation}.imprint")],"derivedFrom":source("disc"),
                "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":[[vertex, -1]]}]});
            face["disambiguationData"][0]["entities"] = json!([[edge, 1]]);
            replace_query(selected(response), &face);
        });
        let result = review::decode(&bytes);
        match case {
            "ordered" => assert!(
                region_refused(
                    &result,
                    "the sketch-region intersection trimming is not supported yet"
                ),
                "{:?}",
                result.report().losses
            ),
            _ => {
                assert_region_picks(&result, &[1]);
                let pad = review::design_operation(result.ir(), "raised-plate");
                let region =
                    &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
                assert_eq!(region["holes"].as_array().unwrap().len(), 1, "{pad}");
                assert!(
                    has_loss(&result, OnshapeLossCode::RegionBoundaryInferred),
                    "{:?}",
                    result.report().losses
                );
                review::validate(result);
            }
        }
    }
}

#[test]
fn a_region_query_that_lists_one_edge_of_no_closed_loop_refuses_with_its_reason() {
    let bytes = changed(|response| {
        let face = plate_face(response, &json!("bottom"), 1);
        let entities = response["features"][0]["entities"].as_array_mut().unwrap();
        entities.retain(|entity| entity["entityId"] != "left");
        replace_query(selected(response), &face);
    });
    let result = review::decode(&bytes);
    assert!(
        region_refused(&result, "lies on no closed source loop"),
        "{:?}",
        result.report().losses
    );
}

#[test]
fn an_edge_between_several_regions_selects_as_many_as_it_has_ids() {
    // The divider splits the plate, so the bottom borders two regions and the left side one.
    type Case = (
        &'static [&'static str],
        &'static [&'static str],
        Option<&'static [usize]>,
    );
    let cases: [Case; 5] = [
        (&["one", "two"], &[], Some(&[4, 4])),
        (&["one", "two", "three"], &[], None),
        (&["one"], &[], None),
        (&["one"], &["left"], Some(&[4, 4])),
        (&["one"], &["left", "right"], None),
    ];
    for (ids, others, expected) in cases {
        let bytes = changed(|response| {
            let named: Vec<_> = others
                .iter()
                .map(|name| plate_face(response, &json!(name), 1))
                .collect();
            let bottom = plate_face(response, &json!("bottom"), 1);
            response["features"][0]["entities"]
                .as_array_mut()
                .unwrap()
                .push(
                    json!({"btType":"BTMSketchCurveSegment-155","entityId":"divider",
                    "startParam":0.0,"endParam":0.01,"geometry":{
                    "btType":"BTCurveGeometryLine-117","pntX":0.002,"pntY":0.0,
                    "dirX":0.0,"dirY":1.0}}),
                );
            let first = selected(response);
            replace_query(first, &bottom);
            first["deterministicIds"] = json!(ids);
            let template = first.clone();
            let queries = response["features"][1]["parameters"][2]["queries"]
                .as_array_mut()
                .unwrap();
            for (name, face) in others.iter().zip(&named) {
                let mut query = template.clone();
                replace_query(&mut query, face);
                query["deterministicIds"] = json!([name]);
                queries.push(query);
            }
        });
        let result = review::decode(&bytes);
        assert_eq!(
            has_loss(&result, OnshapeLossCode::RegionSharedEdgeAssumed),
            expected.is_some(),
            "{ids:?} {others:?} {:?}",
            result.report().losses
        );
        if let Some(lengths) = expected {
            assert_region_picks(&result, lengths);
            review::validate(result);
        } else {
            assert!(region_refused(&result, ""), "{ids:?} {others:?}");
        }
    }
}

#[test]
fn a_whole_sketch_pick_beside_single_picks_selects_as_many_regions_as_ids() {
    // The divider and the circle make three regions; the disc lies in a hole of the right one.
    type Case = (
        bool,
        &'static [&'static str],
        &'static str,
        &'static str,
        bool,
        usize,
    );
    let cases: [Case; 7] = [
        (true, &["left", "right"], "hole", "disc", true, 3),
        (true, &["left", "right"], "left", "left", true, 2),
        (true, &["left", "right"], "left", "other", false, 0),
        (true, &["left"], "hole", "disc", false, 0),
        (true, &["left", "right", "disc"], "hole", "disc", false, 0),
        (false, &["left", "right", "disc"], "hole", "disc", true, 3),
        (false, &["left", "right"], "hole", "disc", false, 0),
    ];
    for (filter, ids, edge, name, read, count) in cases {
        let bytes = changed(|response| {
            let face = plate_face(response, &json!(edge), 1);
            response["features"][0]["entities"]
                .as_array_mut()
                .unwrap()
                .push(
                    json!({"btType":"BTMSketchCurveSegment-155","entityId":"divider",
                    "startParam":0.0,"endParam":0.01,"geometry":{
                    "btType":"BTCurveGeometryLine-117","pntX":0.002,"pntY":0.0,
                    "dirX":0.0,"dirY":1.0}}),
                );
            let sketch = response["features"][0]["featureId"]
                .as_str()
                .unwrap()
                .to_owned();
            let first = selected(response);
            replace_query(first, &face);
            first["deterministicIds"] = json!([name]);
            response["features"][1]["parameters"][2]["queries"]
                .as_array_mut()
                .unwrap()
                .push(json!({"btType":"BTMIndividualSketchRegionQuery-140",
                    "featureId":sketch,"filterInnerLoops":filter,"deterministicIds":ids,
                    "queryString":format!("query=qSketchRegion(id+\"{sketch}\",{filter});")}));
        });
        let result = review::decode(&bytes);
        let case = format!("{filter} {ids:?} {edge} {name}");
        assert_eq!(
            has_loss(&result, OnshapeLossCode::RegionBoundaryInferred),
            read,
            "{case} {:?}",
            result.report().losses
        );
        if read {
            let pad = review::design_operation(result.ir(), "raised-plate");
            let picks = &pad["value"]["profile"]["picks"]["value"];
            assert_eq!(picks.as_array().unwrap().len(), count, "{case}");
            review::validate(result);
        } else {
            assert!(region_refused(&result, ""), "{case}");
        }
    }
}

#[test]
fn a_filtered_whole_sketch_takes_the_regions_that_touch_its_outside() {
    // Three rows of three squares. The middle square touches the outside nowhere.
    let ids = |count: usize| (0..count).map(|id| format!("r{id}")).collect::<Vec<_>>();
    // Nine ids name every region, and seven ids match neither reading.
    let cases = [
        (8, true, Some(8)),
        (0, true, Some(8)),
        (9, true, None),
        (7, true, Some(0)),
        (9, false, None),
    ];
    for (stored, filter, regions) in cases {
        let bytes = changed(|response| {
            let mut lines = Vec::new();
            for at in 0..4 {
                for (name, along) in [("column", false), ("row", true)] {
                    let place = 0.01 * f64::from(at);
                    let (x, y) = if along { (0.0, place) } else { (place, 0.0) };
                    let (dx, dy) = if along { (1.0, 0.0) } else { (0.0, 1.0) };
                    lines.push(json!({"btType":"BTMSketchCurveSegment-155",
                        "entityId":format!("{name}{at}"),"startParam":0.0,"endParam":0.03,
                        "geometry":{"btType":"BTCurveGeometryLine-117",
                        "pntX":x,"pntY":y,"dirX":dx,"dirY":dy}}));
                }
            }
            response["features"][0]["entities"] = json!(lines);
            let sketch = response["features"][0]["featureId"]
                .as_str()
                .unwrap()
                .to_owned();
            response["features"][1]["parameters"][2]["queries"] = json!([{"btType":"BTMIndividualSketchRegionQuery-140",
                    "featureId":sketch,"filterInnerLoops":filter,"deterministicIds":ids(stored),
                    "queryString":format!("query=qSketchRegion(id+\"{sketch}\",{filter});")}]);
        });
        let result = review::decode(&bytes);
        let pad = review::design_operation(result.ir(), "raised-plate");
        let case = format!("{stored} {filter} {pad} {:?}", result.report().losses);
        let picks = &pad["value"]["profile"]["picks"]["value"];
        let inferred = has_loss(&result, OnshapeLossCode::RegionBoundaryInferred);
        match regions {
            Some(0) => assert_ne!(pad["kind"], "extrude", "{case}"),
            Some(count) => {
                assert_eq!(picks.as_array().unwrap().len(), count, "{case}");
                assert!(inferred, "{case}");
            }
            None => {
                assert_eq!(pad["kind"], "extrude", "{case}");
                assert!(!inferred, "{case}");
            }
        }
        review::validate(result);
    }
}

#[test]
fn a_vertex_without_an_order_names_a_piece_of_a_circle_in_a_divided_loop() {
    // The divider meets the circle once at each end, and the loop of the circle alone does not
    // say which half the pick means.
    for (tag, half) in [(-1_i64, 0), (1, 1)] {
        let bytes = changed(|response| {
            let mut face = plate_face(response, &json!("hole"), 1);
            let native = response["features"][0]["featureId"]
                .as_str()
                .unwrap()
                .to_owned();
            let source = |name: &str| {
                json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
                    "operationId":[format!("{native}.wireOp")],"sketchEntityId":name})
            };
            let entities = response["features"][0]["entities"].as_array_mut().unwrap();
            for (name, x) in [("first", 0.003), ("second", 0.005)] {
                entities.push(json!({"btType":"BTMSketchCurveSegment-155","entityId":name,
                    "startParam":0.0,"endParam":0.002,"geometry":{
                    "btType":"BTCurveGeometryLine-117","pntX":x,"pntY":0.005,
                    "dirX":1.0,"dirY":0.0}}));
            }
            face["disambiguationData"][0]["entities"][0][0]["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY","entities":[[
                    {"entityType":"VERTEX","historyType":"CREATION","queryType":"INTERSECT",
                    "operationId":[format!("{native}.imprint")],
                    "derivedFrom":[source("hole"),source("second")]},tag]]}]);
            replace_query(selected(response), &face);
        });
        let result = review::decode(&bytes);
        let pad = review::design_operation(result.ir(), "raised-plate");
        let picks = &pad["value"]["profile"]["picks"]["value"];
        assert_eq!(picks.as_array().map(Vec::len), Some(1), "{tag} {pad}");
        let outer = &picks[0]["target"]["value"]["region"]["outer"];
        let arc = outer
            .as_array()
            .unwrap()
            .iter()
            .find(|usage| usage["entity"].as_str().unwrap().ends_with("hole"))
            .unwrap();
        assert_eq!(arc["fragment"]["index"], half, "{tag} {arc}");
        assert_eq!(arc["fragment"]["count"], 2, "{tag} {arc}");
        assert_eq!(outer.as_array().unwrap().len(), 3, "{tag} {outer}");
        review::validate(result);
    }
}
