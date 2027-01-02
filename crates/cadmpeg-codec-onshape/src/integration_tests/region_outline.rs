// SPDX-License-Identifier: Apache-2.0
//! Region picks that only the outline of the new body can read.
#![allow(clippy::indexing_slicing)]

use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

use crate::loss::OnshapeLossCode;
use crate::test_support::fixture;
use crate::test_support::regions::query_string;
use crate::test_support::review::{decode, design_operation, edit, members, validate};

const SKETCH: &str = "drawn-profile";

fn curve(name: &str) -> Value {
    json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
        "operationId":[format!("{SKETCH}.wireOp")],"sketchEntityId":name})
}

/// The plate of 20 mm by 10 mm with a line across it at 12 mm. The pick lists only the lower
/// side, which two regions border. `before` and `state` are the bodies around the feature.
fn bundle(kind: &str, operation: &str, before: Option<&Value>, state: &Value) -> Vec<u8> {
    let base = edit(&fixture("default-plane-regions"), |path, value| {
        if path.ends_with("bodydetails/index.json") {
            *value = json!([0, 1, 2]);
        }
        if !path.ends_with("/features.json") {
            return;
        }
        value["features"][0]["entities"]
            .as_array_mut()
            .unwrap()
            .push(json!({
            "btType":"BTMSketchCurveSegment-155","entityId":"across","startParam":0.0,
            "endParam":0.01,"geometry":{"btType":"BTCurveGeometryLine-117",
            "pntX":0.012,"pntY":0.0,"dirX":0.0,"dirY":1.0}}));
        let side = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":[format!("{SKETCH}.imprint")],"derivedFrom":curve("outline.side0")});
        let region = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":[format!("{SKETCH}.imprint")],"disambiguationData":[{
            "disambiguationType":"TOPOLOGY","entities":[[side,1]]}]});
        let feature = &mut value["features"][1];
        feature["parameters"][1]["value"] = json!(operation);
        feature["parameters"][2]["queries"][0]["queryString"] = json!(query_string(&region));
        if kind == "revolve" {
            feature["featureType"] = json!("revolve");
            let rows = feature["parameters"].as_array_mut().unwrap();
            rows.truncate(3);
            rows.push(json!({"parameterId":"revolveType","value":"FULL"}));
            rows.push(json!({"parameterId":"axis","queries":[{
                "btType":"BTMIndividualQuery-138","deterministicIds":["line"],
                "queryString":query_string(&curve("outline.side3"))}]}));
        }
    });
    members(&base, |members| {
        let path = |at: usize| format!("partstudios/studio/bodydetails/{at}.json");
        let mut after: Value = json::from_slice(&members[&path(1)]).unwrap();
        if let Some(before) = before {
            after["bodies"] = json!([before]);
            members.insert(path(1), json::to_vec(&after).unwrap());
        }
        after["bodies"] = json!([state]);
        members.insert(path(2), json::to_vec(&after).unwrap());
    })
}

fn at(x: f64, y: f64, z: f64) -> Value {
    json!({"x":x / 1000.0,"y":y / 1000.0,"z":z / 1000.0})
}

fn solid(faces: &[Value], edges: &[Value]) -> Value {
    json!({"btType":"BTExportModelBody-1272","id":"made","type":"SOLID",
        "consumedByComposite":false,"vertices":[],"faces":faces,"edges":edges})
}

/// A block from `from` to `to` along the lower side, 10 mm wide and 5 mm high.
fn block(from: f64, to: f64) -> Value {
    slabs(&[(from, to, 0.0), (from, to, 5.0)])
}

/// A body 10 mm wide with a level face from the first to the second position along the lower side
/// at each height. The upright faces are left out.
fn slabs(levels: &[(f64, f64, f64)]) -> Value {
    let mut faces = Vec::new();
    let mut edges = Vec::new();
    for (level, &(from, to, height)) in levels.iter().enumerate() {
        let corners = [[from, 0.0], [to, 0.0], [to, 10.0], [from, 10.0]];
        let mut ring = Vec::new();
        for (index, [x, y]) in corners.into_iter().enumerate() {
            let [u, v] = corners[(index + 1) % 4];
            let name = format!("edge{level}{index}");
            ring.push(json!({"edgeId":name,"orientation":true}));
            edges.push(json!({"id":name,"vertices":[],
                "curve":{"type":"LINE","origin":at(x, y, height),
                    "direction":{"x":(u - x) / (u - x).hypot(v - y),
                        "y":(v - y) / (u - x).hypot(v - y),"z":0.0}},
                "geometry":{"btType":"BTExportModelEdgeGeometry-1125",
                    "startPoint":at(x, y, height),"endPoint":at(u, v, height),
                    "midPoint":at(f64::midpoint(x, u), f64::midpoint(y, v), height)}}));
        }
        faces.push(json!({"id":format!("level{level}"),"orientation":true,
            "area":(to - from) * 10.0e-6,"loops":[{"coedges":ring}],
            "surface":{"type":"PLANE","origin":at(0.0, 0.0, height),
                "normal":{"x":0.0,"y":0.0,"z":1.0}}}));
    }
    solid(&faces, &edges)
}

/// A cylinder about the left side of the plate.
fn round(radius: f64) -> Value {
    let pi = std::f64::consts::PI;
    let rims = [0.0, 10.0].map(|y| {
        json!({"id":format!("rim{y}"),"vertices":[],
            "curve":{"type":"CIRCLE","origin":at(0.0, y, 0.0),"radius":radius / 1000.0,
                "normal":{"x":0.0,"y":1.0,"z":0.0}},
            "geometry":{"btType":"BTExportModelArcEdgeGeometry-1257",
                "startPoint":at(radius, y, 0.0),"endPoint":at(radius, y, 0.0),
                "midPoint":at(-radius, y, 0.0)}})
    });
    let end = |y: f64| {
        json!({"id":format!("end{y}"),"orientation":true,
            "area":pi * radius * radius * 1e-6,
            "loops":[{"coedges":[{"edgeId":format!("rim{y}"),"orientation":true}]}],
            "surface":{"type":"PLANE","origin":at(3.0, y, 1.0),
                "normal":{"x":0.0,"y":1.0,"z":0.0}}})
    };
    let wall = json!({"id":"wall","orientation":true,"area":2.0 * pi * radius * 10.0e-6,
        "loops":[{"coedges":[{"edgeId":"rim0","orientation":true}]},
            {"coedges":[{"edgeId":"rim10","orientation":false}]}],
        "surface":{"type":"CYLINDER","origin":at(0.0, 4.0, 0.0),"radius":radius / 1000.0,
            "axis":{"x":0.0,"y":-1.0,"z":0.0}}});
    solid(&[end(0.0), end(10.0), wall], &rims)
}

#[test]
fn a_pick_that_several_regions_fit_follows_the_outline_of_the_new_body() {
    // The regions lie on either side of the line across the plate.
    let cases = [
        ("left", "extrude", block(0.0, 12.0), Some(1)),
        ("right", "extrude", block(12.0, 20.0), Some(1)),
        ("both", "extrude", block(0.0, 20.0), Some(2)),
        ("short", "extrude", block(0.0, 11.0), None),
        ("left", "revolve", round(12.0), Some(1)),
        ("both", "revolve", round(20.0), Some(2)),
        ("short", "revolve", round(11.0), None),
    ];
    for (case, kind, state, expected) in cases {
        validate(assert_regions(
            &bundle(kind, "NEW", None, &state),
            expected,
            &format!("{kind} {case}"),
        ));
    }
}

// The input bodies state no upright faces, so the model holds no input solid and is not validated.
#[test]
fn a_pick_that_several_regions_fit_follows_the_material_that_the_step_changes() {
    let plate = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 0.0)]);
    let stepped = |edge: f64, height: f64| {
        slabs(&[(0.0, 20.0, -5.0), (0.0, edge, height), (edge, 20.0, 0.0)])
    };
    let cases = [
        ("boss", "ADD", stepped(12.0, 3.0), Some(1)),
        ("pocket", "REMOVE", stepped(12.0, -2.0), Some(1)),
        (
            "whole boss",
            "ADD",
            slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 3.0)]),
            Some(2),
        ),
        // The step changes a part of a region, no material, or material of the other operation.
        ("part", "REMOVE", stepped(6.0, -2.0), None),
        ("short", "REMOVE", stepped(11.5, -2.0), None),
        ("same", "ADD", plate.clone(), None),
        ("against", "ADD", stepped(12.0, -2.0), None),
    ];
    for (case, operation, state, expected) in cases {
        assert_regions(
            &bundle("extrude", operation, Some(&plate), &state),
            expected,
            case,
        );
    }
    // The right region holds material before and after, so the bodies do not show whether the pick
    // names it. Each id of the pick names one region.
    let hidden = bundle(
        "extrude",
        "ADD",
        Some(&block(12.0, 20.0)),
        &block(0.0, 20.0),
    );
    for (ids, expected) in [
        (vec!["left"], Some(1)),
        (vec!["left", "right"], Some(2)),
        (vec!["left", "right", "gone"], None),
    ] {
        let picked = edit(&hidden, |path, value| {
            if path.ends_with("/features.json") {
                let queries = &mut value["features"][1]["parameters"][2]["queries"];
                let mut query = queries[0].clone();
                *queries = ids
                    .iter()
                    .map(|id| {
                        query["deterministicIds"] = json!([id]);
                        query.clone()
                    })
                    .collect();
            }
        });
        assert_regions(&picked, expected, &format!("hidden {ids:?}"));
    }
}

/// The plate with a line across it and a circle in its left part, and a filtered pick of the
/// whole sketch that stores four ids. Its curves close three regions, two of them at the outside.
fn whole_bundle(operation: &str, before: Option<&Value>, state: &Value) -> Vec<u8> {
    edit(
        &bundle("extrude", operation, before, state),
        |path, value| {
            if path.ends_with("/features.json") {
                value["features"][0]["entities"]
                    .as_array_mut()
                    .unwrap()
                    .push(json!({
                    "btType":"BTMSketchCurve-4","entityId":"hub","geometry":{
                    "btType":"BTCurveGeometryCircle-115","xCenter":0.006,"yCenter":0.005,
                    "radius":0.002,"xDir":1.0,"yDir":0.0}}));
                value["features"][1]["parameters"][2]["queries"] = json!([{
                    "btType":"BTMIndividualSketchRegionQuery-140","featureId":SKETCH,
                    "filterInnerLoops":true,"deterministicIds":["a","b","c","d"],
                    "queryString":format!("query = qSketchRegion(id + \"{SKETCH}\", true);")}]);
            }
        },
    )
}

#[test]
fn a_whole_sketch_whose_ids_fit_no_count_follows_the_bodies() {
    for (case, state, expected) in [
        ("left", block(0.0, 12.0), Some(2)),
        ("both", block(0.0, 20.0), Some(3)),
        ("short", block(0.0, 11.0), None),
        ("aside", block(30.0, 40.0), None),
    ] {
        assert_regions(&whole_bundle("NEW", None, &state), expected, case);
    }
    let plate = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 0.0)]);
    let boss = slabs(&[(0.0, 20.0, -5.0), (0.0, 12.0, 3.0), (12.0, 20.0, 0.0)]);
    assert_regions(&whole_bundle("ADD", Some(&plate), &boss), Some(2), "boss");
    // The right region holds material before and after, so the pick can take it or not.
    let hidden = whole_bundle("ADD", Some(&block(12.0, 20.0)), &block(0.0, 20.0));
    assert_regions(&hidden, None, "hidden");
}

// The disc holds material before and after the step. The filtered query cannot name it, so it does
// not fill up the number of the ids.
#[test]
fn a_filtered_pick_does_not_take_an_inner_region_to_fill_its_ids() {
    let raised = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 3.0)]);
    let before = hubbed(0.0, 3.0);
    let bytes = edit(
        &whole_bundle("ADD", Some(&before), &raised),
        |path, value| {
            if path.ends_with("/features.json") {
                value["features"][1]["parameters"][2]["queries"][0]["deterministicIds"] =
                    json!(["a", "b", "c"]);
            }
        },
    );
    assert_regions(&bytes, Some(2), "disc");
}

// No point of a region 0.008 mm wide lies clear of both its sides, so the bodies do not show it.
#[test]
fn a_region_too_narrow_to_sample_counts_by_the_ids() {
    let plate = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 0.0)]);
    let boss = slabs(&[(0.0, 20.0, -5.0), (0.0, 12.0, 3.0), (12.0, 20.0, 0.0)]);
    for (ids, expected) in [
        (json!(["a"]), Some(1)),
        (json!(["a", "b"]), Some(2)),
        // The line borders three regions.
        (json!(["a", "b", "c", "d"]), None),
    ] {
        let bytes = edit(
            &bundle("extrude", "ADD", Some(&plate), &boss),
            |path, value| {
                if path.ends_with("/features.json") {
                    let entities = value["features"][0]["entities"].as_array_mut().unwrap();
                    let mut beside = entities.last().unwrap().clone();
                    beside["entityId"] = json!("beside");
                    beside["geometry"]["pntX"] = json!(0.012_008);
                    entities.push(beside);
                    value["features"][1]["parameters"][2]["queries"][0]["deterministicIds"] =
                        ids.clone();
                }
            },
        );
        assert_regions(&bytes, expected, &format!("{ids}"));
    }
}

/// The plate with its left part at the height `around` and a disc in that part at `hub`.
fn hubbed(around: f64, hub: f64) -> Value {
    let mut body = slabs(&[(0.0, 20.0, -5.0), (0.0, 12.0, around), (12.0, 20.0, 0.0)]);
    for (name, height) in [("rim", around), ("top", hub)] {
        body["edges"].as_array_mut().unwrap().push(json!({
            "id":name,"vertices":[],
            "curve":{"type":"CIRCLE","origin":at(6.0, 5.0, height),"radius":0.002,
                "normal":{"x":0.0,"y":0.0,"z":1.0}},
            "geometry":{"btType":"BTExportModelArcEdgeGeometry-1257",
                "startPoint":at(8.0, 5.0, height),"endPoint":at(8.0, 5.0, height),
                "midPoint":at(4.0, 5.0, height)}}));
    }
    let ring = |name: &str| json!({"coedges":[{"edgeId":name,"orientation":true}]});
    let faces = body["faces"].as_array_mut().unwrap();
    faces[1]["loops"].as_array_mut().unwrap().push(ring("rim"));
    faces.push(
        json!({"id":"disc","orientation":true,"area":std::f64::consts::PI * 4.0e-6,
        "loops":[ring("top")],"surface":{"type":"PLANE","origin":at(0.0, 0.0, hub),
            "normal":{"x":0.0,"y":0.0,"z":1.0}}}),
    );
    body
}

#[test]
fn a_whole_circle_picked_alone_takes_the_side_that_the_bodies_show() {
    let plate = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 0.0)]);
    let picked = |state: &Value| {
        edit(&whole_bundle("ADD", Some(&plate), state), |path, value| {
            if path.ends_with("/features.json") {
                let circle = json!({"entityType":"EDGE","historyType":"CREATION",
                        "queryType":"IMPRINT","operationId":[format!("{SKETCH}.imprint")],
                        "derivedFrom":curve("hub")});
                let region = json!({"entityType":"FACE","historyType":"CREATION",
                        "queryType":"IMPRINT","operationId":[format!("{SKETCH}.imprint")],
                        "disambiguationData":[{"disambiguationType":"TOPOLOGY",
                            "entities":[[circle,1]]}]});
                value["features"][1]["parameters"][2]["queries"] = json!([{
                        "btType":"BTMIndividualQuery-138","deterministicIds":["a"],
                        "queryString":query_string(&region)}]);
            }
        })
    };
    for (case, state, turned, assumed) in [
        ("around", hubbed(3.0, 0.0), true, false),
        ("hub", hubbed(0.0, 3.0), false, false),
        // One query names one region, so the bodies do not show its side.
        ("both", hubbed(3.0, 3.0), false, true),
        ("against", hubbed(-2.0, 0.0), false, true),
    ] {
        let result = decode(&picked(&state));
        let losses = &result.report().losses;
        let side = losses
            .iter()
            .any(|loss| OnshapeLossCode::RegionRingSideAssumed.matches(loss));
        assert_eq!(side, assumed, "{case}: {losses:?}");
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::RegionResultAssumed.matches(loss));
        assert_eq!(charged, turned, "{case}: {losses:?}");
        let operation = design_operation(result.ir(), "raised-plate");
        let picks = operation["value"]["profile"]["picks"]["value"]
            .as_array()
            .unwrap();
        assert_eq!(picks.len(), 1, "{case}");
        let region = &picks[0]["target"]["value"]["region"];
        let holes = region["holes"].as_array().unwrap().len();
        assert_eq!(holes, usize::from(turned), "{case}: {region}");
    }
}

#[test]
fn a_line_picked_alone_takes_the_side_that_the_bodies_show() {
    let plate = slabs(&[(0.0, 20.0, -5.0), (0.0, 20.0, 0.0)]);
    for (case, [left, right], turned) in [
        ("left", [3.0, 0.0], false),
        ("right", [0.0, 3.0], true),
        // One query names one region, so the bodies do not show its side.
        ("both", [3.0, 3.0], false),
        ("against", [0.0, -2.0], false),
    ] {
        let state = slabs(&[(0.0, 20.0, -5.0), (0.0, 12.0, left), (12.0, 20.0, right)]);
        let bytes = edit(
            &bundle("extrude", "ADD", Some(&plate), &state),
            |path, value| {
                if path.ends_with("/features.json") {
                    let line = json!({"entityType":"EDGE","historyType":"CREATION",
                        "queryType":"IMPRINT","operationId":[format!("{SKETCH}.imprint")],
                        "derivedFrom":curve("across")});
                    let region = json!({"entityType":"FACE","historyType":"CREATION",
                        "queryType":"IMPRINT","operationId":[format!("{SKETCH}.imprint")],
                        "disambiguationData":[{"disambiguationType":"TOPOLOGY",
                            "entities":[[line,1]]}]});
                    value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
                        json!(query_string(&region));
                }
            },
        );
        let result = decode(&bytes);
        let losses = &result.report().losses;
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::RegionResultAssumed.matches(loss));
        assert_eq!(charged, turned, "{case}: {losses:?}");
        let operation = design_operation(result.ir(), "raised-plate");
        let picks = operation["value"]["profile"]["picks"]["value"]
            .as_array()
            .unwrap();
        assert_eq!(picks.len(), 1, "{case}");
        let outer = picks[0]["target"]["value"]["region"]["outer"]
            .as_array()
            .unwrap();
        let across = outer
            .iter()
            .find(|used| used["entity"].as_str().unwrap().ends_with("/across"))
            .unwrap();
        assert_eq!(across["reversed"], json!(turned), "{case}: {outer:?}");
    }
}

/// Whether the pick reads as `expected` regions from the stored bodies, or refuses.
fn assert_regions(
    bytes: &[u8],
    expected: Option<usize>,
    case: &str,
) -> cadmpeg_ir::codec::DecodeResult {
    let result = decode(bytes);
    let losses = &result.report().losses;
    let charged = losses
        .iter()
        .any(|loss| OnshapeLossCode::RegionResultAssumed.matches(loss));
    assert_eq!(charged, expected.is_some(), "{case}: {losses:?}");
    let operation = design_operation(result.ir(), "raised-plate");
    let picks = operation["value"]["profile"]["picks"]["value"].as_array();
    let regions = picks.map(|picks| {
        picks
            .iter()
            .filter(|pick| !pick["target"]["value"]["region"].is_null())
            .count()
    });
    assert_eq!(regions.filter(|count| *count > 0), expected, "{case}");
    result
}
