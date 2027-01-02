// SPDX-License-Identifier: Apache-2.0
//! Region picks of synthetic bundles that list one edge of a boundary that closes no source loop.
#![allow(clippy::indexing_slicing)]

use super::bundle::changed;
use crate::loss::OnshapeLossCode;
use crate::test_support::fixture;
use crate::test_support::regions::query_string;
use crate::test_support::review;
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

/// A line between two points in millimetres.
fn line(name: &str, from: [f64; 2], to: [f64; 2]) -> Value {
    let [dx, dy] = [to[0] - from[0], to[1] - from[1]];
    let length = dx.hypot(dy);
    json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,
        "endParam":length / 1000.0,"geometry":{"btType":"BTCurveGeometryLine-117",
        "pntX":from[0] / 1000.0,"pntY":from[1] / 1000.0,"dirX":dx / length,"dirY":dy / length}})
}

/// The stored edge that `name`, trimmed at `vertices`, gives a region of the sketch `native`.
fn listed(native: &str, name: &str, vertices: &[(&str, u64, i64)]) -> Value {
    let source = |name: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
            "operationId":[format!("{native}.wireOp")],"sketchEntityId":name})
    };
    let mut edge = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{native}.imprint")],"derivedFrom":source(name)});
    if !vertices.is_empty() {
        let vertices: Vec<_> = vertices
            .iter()
            .map(|&(other, order, side)| {
                json!([{"entityType":"VERTEX","historyType":"CREATION","queryType":"INTERSECT",
                    "operationId":[format!("{native}.imprint")],
                    "derivedFrom":[source(name),source(other)],
                    "disambiguationData":[{"disambiguationType":"ORDER","order":order}]}, side])
            })
            .collect();
        edge["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY","entities":vertices}]);
    }
    edge
}

fn region(native: &str, edge: &Value, side: i64) -> Value {
    region_beside(native, &json!([[edge, side]]))
}

/// The face query of the region that borders each stored edge on its side.
fn region_beside(native: &str, boundaries: &Value) -> Value {
    json!(query_string(
        &json!({"entityType":"FACE","historyType":"CREATION",
        "queryType":"IMPRINT","operationId":[format!("{native}.imprint")],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":boundaries}]})
    ))
}

/// The base sketch with `entities`, and an extrude of the region that `edge` names.
fn picked(entities: &Value, edge: &Value, side: i64) -> DecodeResult {
    review::decode(&changed(
        &fixture("default-plane-regions"),
        |path, value| {
            if path.ends_with("features.json") {
                value["features"][0]["constraints"] = json!([]);
                value["features"][0]["entities"] = entities.clone();
                value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
                    region("drawn-profile", edge, side);
            }
        },
    ))
}

fn refused(result: &DecodeResult, reason: &str) -> bool {
    result.report().losses.iter().any(|loss| {
        OnshapeLossCode::HistoryNotSupported.matches(loss) && loss.message.contains(reason)
    })
}

fn has(result: &DecodeResult, code: OnshapeLossCode) -> bool {
    result.report().losses.iter().any(|loss| code.matches(loss))
}

/// The outer uses of the one region that `feature` extrudes: the native curve, and whether the
/// use is a part of the curve.
fn outer(result: &DecodeResult, feature: &str) -> Vec<(String, bool)> {
    let operation = review::design_operation(result.ir(), feature);
    assert_eq!(operation["kind"], "extrude", "{:?}", result.report().losses);
    let picks = operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    assert_eq!(picks.len(), 1);
    let mut uses: Vec<_> = picks[0]["target"]["value"]["region"]["outer"]
        .as_array()
        .unwrap()
        .iter()
        .map(|usage| {
            let entity = usage["entity"].as_str().unwrap().to_owned();
            (entity, usage.get("fragment").is_some_and(|f| !f.is_null()))
        })
        .collect();
    uses.sort();
    uses
}

fn named(sketch: &str, uses: &[(&str, bool)]) -> Vec<(String, bool)> {
    let mut uses: Vec<_> = uses
        .iter()
        .map(|&(name, part)| {
            let entity = crate::reader::id("entity", &format!("{sketch}/{name}"));
            (entity, part)
        })
        .collect();
    uses.sort();
    uses
}

// A half circle whose two ends lie on the middle of a longer line. The region is the half disk:
// the whole arc and the middle part of the line.
#[test]
fn an_arc_that_ends_on_a_line_bounds_a_region_with_a_part_of_the_line() {
    let entities = json!([
        line("base", [0.0, 0.0], [20.0, 0.0]),
        {"btType":"BTMSketchCurveSegment-155","entityId":"bow","startParam":0.0,
            "endParam":std::f64::consts::PI,"geometry":{"btType":"BTCurveGeometryCircle-115",
            "xCenter":0.01,"yCenter":0.0,"radius":0.005,"xDir":1.0,"yDir":0.0}},
    ]);
    let edge = listed("drawn-profile", "bow", &[]);
    let result = picked(&entities, &edge, 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named("drawn-profile", &[("base", true), ("bow", false)])
    );
    assert!(has(&result, OnshapeLossCode::RegionBoundaryInferred));
    assert!(has(&result, OnshapeLossCode::RegionArrangementAssumed));
    assert!(!has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
    review::validate(result);
    // Outside the arc there is no bounded region.
    let result = picked(&entities, &edge, -1);
    assert!(
        refused(&result, "no bounded region lies on the stated side"),
        "{:?}",
        result.report().losses
    );
}

// Circles of radius 2 about (-1, 0) and (1, 0) cross at (0, ±√3): at 60 and 300 degrees of the
// left circle. Its part from 300 through 0 to 60 degrees lies inside the right circle, so the
// region on its inner side is the lens.
#[test]
fn a_part_of_one_of_two_crossing_circles_names_the_lens() {
    let circle = |name: &str, x: f64| {
        json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":x,"yCenter":0.0,"radius":0.002,
            "xDir":1.0,"yDir":0.0}})
    };
    let entities = json!([circle("left", -0.001), circle("right", 0.001)]);
    let edge = listed(
        "drawn-profile",
        "left",
        &[("right", 1, -1), ("right", 0, 1)],
    );
    let result = picked(&entities, &edge, 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named("drawn-profile", &[("left", true), ("right", true)])
    );
    review::validate(result);
}

// A circle of radius 10 about the origin, the arc `east` of radius 4 about (-7.2, 5.4) and the
// arc `west` of radius 12 about (-11.2, -6.6). Both arcs start at (-4, 3) and each crosses the
// circle once, so the three bound one curved triangle. The vertices store no order, and a side of
// `-1` marks the vertex at which the kept part of its curve starts, counterclockwise.
#[test]
fn three_trimmed_arcs_are_kept_from_the_minus_one_vertex_to_the_one_vertex() {
    let arc = |name: &str, center: [f64; 2], radius: f64, span: [f64; 2]| {
        json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":span[0],
            "endParam":span[1],"geometry":{"btType":"BTCurveGeometryCircle-115",
            "xCenter":center[0],"yCenter":center[1],"radius":radius,"xDir":1.0,"yDir":0.0}})
    };
    let third = std::f64::consts::FRAC_PI_3;
    let turn = 0.8_f64.atan2(0.6);
    let entities = json!([
        {"btType":"BTMSketchCurve-4","entityId":"rim","geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":0.0,"yCenter":0.0,"radius":0.01,
            "xDir":1.0,"yDir":0.0}},
        arc("east", [-0.0072, 0.0054], 0.004, [turn - std::f64::consts::FRAC_PI_2, turn + third]),
        arc("west", [-0.0112, -0.0066], 0.012, [turn, turn + 0.7]),
    ]);
    let source = |name: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
            "operationId":["drawn-profile.wireOp"],"sketchEntityId":name})
    };
    // `own` is kept from its vertex on `from` to its vertex on `to`.
    let trimmed = |own: &str, from: &str, to: &str, tags: [i64; 2]| {
        let vertex = |other: &str, tag: i64| {
            json!([{"entityType":"VERTEX","historyType":"CREATION","queryType":"INTERSECT",
                "operationId":["drawn-profile.imprint"],
                "derivedFrom":[source(own),source(other)]},tag])
        };
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":["drawn-profile.imprint"],"derivedFrom":source(own),
            "disambiguationData":[{"disambiguationType":"TOPOLOGY",
                "entities":[vertex(from, tags[0]), vertex(to, tags[1])]}]})
    };
    let decode = |tags: [i64; 2]| {
        let query = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
            "operationId":["drawn-profile.imprint"],"disambiguationData":[{
                "disambiguationType":"TOPOLOGY","entities":[
                    [trimmed("east", "west", "rim", tags), 1],
                    [trimmed("rim", "east", "west", tags), 1],
                    [trimmed("west", "east", "rim", tags), -1]]}]});
        review::decode(&changed(
            &fixture("default-plane-regions"),
            |path, value| {
                if path.ends_with("features.json") {
                    value["features"][0]["constraints"] = json!([]);
                    value["features"][0]["entities"] = entities.clone();
                    value["features"][1]["parameters"][2]["queries"][0]["queryString"] =
                        json!(query_string(&query));
                }
            },
        ))
    };
    let result = decode([-1, 1]);
    assert_eq!(
        outer(&result, "raised-plate"),
        named(
            "drawn-profile",
            &[("east", true), ("rim", true), ("west", true)]
        )
    );
    assert!(!has(&result, OnshapeLossCode::RegionArcSenseAssumed));
    review::validate(result);
    // The other way round, a kept part leaves its stored arc.
    let result = decode([1, -1]);
    assert!(
        refused(&result, "not a solved ellipse endpoint"),
        "{:?}",
        result.report().losses
    );
    // Two vertices on one side state no interval.
    let result = decode([1, 1]);
    assert!(
        refused(
            &result,
            "the sketch-region intersection trimming is not supported yet"
        ),
        "{:?}",
        result.report().losses
    );
}

/// Three sides over a longer base line. The left side starts `gap` above the base.
fn bay(gap: f64, divider: bool) -> Value {
    let mut entities = vec![
        line("base", [-5.0, 0.0], [25.0, 0.0]),
        line("left", [0.0, 10.0], [0.0, gap]),
        line("top", [20.0, 10.0], [0.0, 10.0]),
        line("right", [20.0, 0.0], [20.0, 10.0]),
    ];
    if divider {
        entities.push(line("divider", [10.0, 0.0], [10.0, 10.0]));
    }
    json!(entities)
}

#[test]
fn one_listed_edge_that_two_regions_border_is_refused() {
    let edge = listed("drawn-profile", "base", &[]);
    let result = picked(&bay(0.0, false), &edge, 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named(
            "drawn-profile",
            &[
                ("base", true),
                ("left", false),
                ("right", false),
                ("top", false)
            ]
        )
    );
    let result = picked(&bay(0.0, true), &edge, 1);
    assert!(
        refused(&result, "more than one region borders the listed edge"),
        "{:?}",
        result.report().losses
    );
}

#[test]
fn a_boundary_with_a_gap_is_refused_with_the_width_of_the_gap() {
    let edge = listed("drawn-profile", "base", &[]);
    for (width, reason) in [
        (0.05, "a gap of 0.050000 mm"),
        (0.0005, "a gap of 0.000500 mm"),
    ] {
        let result = picked(&bay(width, false), &edge, 1);
        assert!(refused(&result, reason), "{:?}", result.report().losses);
    }
}

/// How the sketch on the body face is stored.
#[derive(Clone, Copy, PartialEq)]
enum OnFace {
    /// One line across the face.
    Divider,
    /// The line across the face and a line along the lower face edge.
    Traced,
    /// `Divider` in a sketch that does not take the face edges.
    NotImprinted,
    /// `Divider`, with a later extrude of the whole sketch.
    AlsoWhole,
    /// `Divider`, with a later loft whose sections take the region.
    AlsoLoft,
    /// `Divider`, where only the sections of a loft take the region.
    OnlyLoft,
    /// `Divider` with an extrude to both sides of the sketch.
    TwoSided,
    /// Lines that close a region inside the face and run past its corners.
    Closed,
    /// `Closed` on a face with one edge whose curve is not read.
    ClosedUnread,
    /// `Closed` on a face that stores no loops.
    ClosedLoopless,
    /// `Closed` on a cap face that the plane query names without a stored id.
    ClosedCap,
    /// `Closed` with a line across the region that ends 0.0001 mm before `divider`.
    ClosedShort,
    /// A rectangle from x = 2 mm to x = 30 mm with the circles `near` at x = 6 mm on the face and
    /// `far` at x = 26 mm beside it.
    Overhang,
    /// A trapezoid whose line `bottom` covers the lower face edge and runs the way of the edge.
    Seated,
    /// The circle `far` of radius 3 mm about (10, 1) mm, which leaves the face at the lower edge.
    Overlap,
    /// The triangle with the corners (5, 5), (10, -1) and (15, 5) mm, whose tip leaves the face at
    /// the lower edge.
    Pointed,
    /// `Seated` with `bottom` from the end of the face edge to its start.
    SeatedAgainst,
}

/// A sketch on the 20 mm by 10 mm face `side` at z = 5 mm, with a line at x = 8 mm across the
/// face, and an extrude of the region that the line bounds on `side_of_line`.
fn on_face(form: OnFace, side_of_line: i64) -> DecodeResult {
    let edge = listed("side-sketch", "divider", &[]);
    on_face_with(form, &region("side-sketch", &edge, side_of_line))
}

/// `on_face` with an extrude of the region that `query` names.
fn on_face_with(form: OnFace, query: &Value) -> DecodeResult {
    review::decode(&on_face_bytes(form, query))
}

fn on_face_bytes(form: OnFace, query: &Value) -> Vec<u8> {
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        let mut sketch = value["features"][0].clone();
        sketch["featureId"] = json!("side-sketch");
        sketch["name"] = json!("side-sketch");
        sketch["constraints"] = json!([]);
        let mut entities = if matches!(
            form,
            OnFace::Closed
                | OnFace::ClosedUnread
                | OnFace::ClosedLoopless
                | OnFace::ClosedCap
                | OnFace::ClosedShort
        ) {
            let mut cut = line("cut", [6.0, 1.0], [6.0, 9.0]);
            cut["isConstruction"] = json!(true);
            vec![
                cut,
                line("divider", [8.0, 2.0], [8.0, 8.0]),
                line("top", [8.0, 8.0], [3.0, 8.0]),
                line("left", [4.0, 1.0], [4.0, 9.0]),
                line("bottom", [8.0, 2.0], [3.0, 2.0]),
            ]
        } else if form == OnFace::Overhang {
            let circle = |name: &str, x: f64| {
                let mut circle = bore(name);
                circle["geometry"]["xCenter"] = json!(x / 1000.0);
                circle["geometry"]["yCenter"] = json!(0.005);
                circle
            };
            vec![
                line("bottom", [2.0, 2.0], [30.0, 2.0]),
                line("right", [30.0, 2.0], [30.0, 8.0]),
                line("top", [30.0, 8.0], [2.0, 8.0]),
                line("left", [2.0, 8.0], [2.0, 2.0]),
                circle("near", 6.0),
                circle("far", 26.0),
            ]
        } else if form == OnFace::Overlap {
            let mut circle = bore("far");
            circle["geometry"]["radius"] = json!(0.003);
            circle["geometry"]["yCenter"] = json!(0.001);
            vec![circle]
        } else if form == OnFace::Pointed {
            vec![
                line("left", [5.0, 5.0], [10.0, -1.0]),
                line("right", [10.0, -1.0], [15.0, 5.0]),
                line("top", [15.0, 5.0], [5.0, 5.0]),
            ]
        } else if matches!(form, OnFace::Seated | OnFace::SeatedAgainst) {
            let ends = [[0.0, 0.0], [20.0, 0.0]];
            let [from, to] = if form == OnFace::Seated {
                ends
            } else {
                [ends[1], ends[0]]
            };
            vec![
                line("bottom", from, to),
                line("right", [20.0, 0.0], [16.0, 4.0]),
                line("top", [16.0, 4.0], [4.0, 4.0]),
                line("left", [4.0, 4.0], [0.0, 0.0]),
            ]
        } else {
            vec![line("divider", [8.0, 0.0], [8.0, 10.0])]
        };
        if form == OnFace::Traced {
            entities.push(line("traced", [0.0, 0.0], [20.0, 0.0]));
        }
        if form == OnFace::ClosedShort {
            entities.push(line("short", [4.0, 5.0], [7.9999, 5.0]));
        }
        sketch["entities"] = json!(entities);
        sketch["parameters"][0]["queries"][0] = json!({"deterministicIds":["side"],
            "queryString":query_string(&json!({"entityType":"FACE","historyType":"CREATION",
                "queryType":"SWEPT_FACE","operationId":["raised-plate.opExtrude"]}))});
        if form == OnFace::ClosedCap {
            sketch["parameters"][0]["queries"][0] = json!({
                "queryString":query_string(&json!({"entityType":"FACE","historyType":"CREATION",
                    "queryType":"CAP_FACE","isStart":false,
                    "operationId":["raised-plate.opExtrude"]}))});
            sketch["plane"] = json!({"origin":{"x":0.0,"y":0.0,"z":0.005},
                "normal":{"x":0.0,"y":0.0,"z":1.0},"x":{"x":1.0,"y":0.0,"z":0.0}});
        }
        sketch["parameters"][1]["value"] = json!(form == OnFace::NotImprinted);
        let mut boss = value["features"][1].clone();
        boss["featureId"] = json!("boss");
        boss["name"] = json!("boss");
        boss["parameters"][2]["queries"][0]["queryString"] = query.clone();
        if form == OnFace::TwoSided {
            boss["parameters"].as_array_mut().unwrap().extend([
                json!({"parameterId":"hasSecondDirection","value":true}),
                json!({"parameterId":"secondDirectionBound","value":"BLIND"}),
                json!({"parameterId":"secondDirectionDepth","expression":"3 mm"}),
                json!({"parameterId":"secondDirectionOppositeDirection","value":true}),
                json!({"parameterId":"secondDirectionOppositeExtrudeDirection","value":true}),
            ]);
        }
        let mut whole = boss.clone();
        whole["featureId"] = json!("whole");
        whole["name"] = json!("whole");
        whole["parameters"][2]["queries"] = json!([{
            "btType":"BTMIndividualSketchRegionQuery-140","featureId":"side-sketch"}]);
        let section = json!({"parameters":[{"parameterId":"sheetProfileEntities",
            "queries":boss["parameters"][2]["queries"]}]});
        let mut loft = boss.clone();
        loft["featureId"] = json!("loft");
        loft["name"] = json!("loft");
        loft["featureType"] = json!("loft");
        loft["parameters"] = json!([{"parameterId":"bodyType","value":"SOLID"},
            {"parameterId":"operationType","value":"NEW"},
            {"parameterId":"sheetProfilesArray","items":[section.clone(), section]}]);
        let features = value["features"].as_array_mut().unwrap();
        features.push(sketch);
        if form != OnFace::OnlyLoft {
            features.push(boss);
        }
        if matches!(form, OnFace::AlsoLoft | OnFace::OnlyLoft) {
            features.push(loft);
        }
        if form == OnFace::AlsoWhole {
            features.push(whole);
        }
    });
    let point = |[x, y]: [f64; 2]| json!({"x":x / 1000.0,"y":y / 1000.0,"z":0.005});
    let corners: [[f64; 2]; 4] = [[0.0, 0.0], [20.0, 0.0], [20.0, 10.0], [0.0, 10.0]];
    let mut edges: Vec<_> = (0..4)
        .map(|i| {
            let ([a, b], [c, d]) = (corners[i], corners[(i + 1) % 4]);
            let length = (c - a).hypot(d - b);
            json!({"id":format!("rim{i}"),"curve":{"type":"LINE","direction":{
                "x":(c - a) / length,"y":(d - b) / length,"z":0.0}},
                "geometry":{"startPoint":point([a, b]),"endPoint":point([c, d]),
                    "midPoint":point([f64::midpoint(a, c), f64::midpoint(b, d)])},
                "vertices":[format!("corner{i}"),format!("corner{}", (i + 1) % 4)]})
        })
        .collect();
    if form == OnFace::ClosedUnread {
        edges[1]["curve"] = json!({"type":"OTHER"});
    }
    let vertices: Vec<_> = (0..4)
        .map(|i| json!({"id":format!("corner{i}"),"point":point(corners[i])}))
        .collect();
    let coedges: Vec<_> = (0..4)
        .map(|i| json!({"edgeId":format!("rim{i}"),"orientation":true}))
        .collect();
    let loops = if form == OnFace::ClosedLoopless {
        json!([])
    } else {
        json!([{"type":"OUTER","coedges":coedges}])
    };
    let state = json!({"btType":"BTExportModelBodiesResponse-734",
        "microversionId":{"theId":"synthetic-microversion"},
        "bodies":[{"id":"body","vertices":vertices,"edges":edges,"faces":[{"id":"side","orientation":true,
            "loops":loops,
            "surface":{"type":"PLANE","origin":point([0.0, 0.0]),
                "normal":{"x":0.0,"y":0.0,"z":1.0}}}]}]});
    let mut matrix = json!({"sketches":[{"featureId":"side-sketch","sketchMatrix":[
        1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.005, 0.0, 0.0, 0.0, 1.0]}]});
    if matches!(
        form,
        OnFace::Closed
            | OnFace::ClosedUnread
            | OnFace::ClosedLoopless
            | OnFace::ClosedCap
            | OnFace::ClosedShort
    ) {
        // Without this list the file does not show that it holds no curve `gone`.
        matrix["sketches"][0]["entities"] = json!([]);
    }
    review::members(&bytes, |members| {
        let mut put = |name: &str, value: &Value| {
            members.insert(
                format!("partstudios/studio/{name}"),
                json::to_vec(value).unwrap(),
            );
        };
        put("bodydetails/index.json", &json!([0, 1, 2, 3, 4]));
        for at in 2..5 {
            put(&format!("bodydetails/{at}.json"), &state);
        }
        put("sketches.json", &matrix);
    })
}

/// A solid with a level face inside each outline, at its height in millimetres. The upright faces
/// are left out.
fn levels(id: &str, outlines: &[(&str, f64, &[[f64; 2]])]) -> Value {
    let [mut vertices, mut edges, mut faces] = [vec![], vec![], vec![]];
    for &(face, height, corners) in outlines {
        let at = |[x, y]: [f64; 2]| json!({"x":x / 1000.0,"y":y / 1000.0,"z":height / 1000.0});
        let mut coedges = Vec::new();
        let mut area = 0.0;
        for (i, &[a, b]) in corners.iter().enumerate() {
            let next = (i + 1) % corners.len();
            let [c, d] = corners[next];
            let length = (c - a).hypot(d - b);
            area += (a * d - c * b) / 2.0e6;
            vertices.push(json!({"id":format!("{face}-corner{i}"),"point":at([a, b])}));
            coedges.push(json!({"edgeId":format!("{face}{i}"),"orientation":true}));
            edges.push(json!({"id":format!("{face}{i}"),
                "vertices":[format!("{face}-corner{i}"),format!("{face}-corner{next}")],
                "curve":{"type":"LINE","origin":at([a, b]),"direction":{
                    "x":(c - a) / length,"y":(d - b) / length,"z":0.0}},
                "geometry":{"btType":"BTExportModelEdgeGeometry-1125",
                    "startPoint":at([a, b]),"endPoint":at([c, d]),
                    "midPoint":at([f64::midpoint(a, c), f64::midpoint(b, d)])}}));
        }
        faces.push(json!({"id":face,"orientation":true,"area":area,
            "loops":[{"type":"OUTER","coedges":coedges}],
            "surface":{"type":"PLANE","origin":at([0.0, 0.0]),
                "normal":{"x":0.0,"y":0.0,"z":1.0}}}));
    }
    json!({"btType":"BTExportModelBody-1272","id":id,"type":"SOLID","consumedByComposite":false,
        "vertices":vertices,"edges":edges,"faces":faces})
}

// The lower edge of the face divides the triangle, and the step changes only the part on the
// face. No sample point of the whole triangle lies in the tip beside the face. The query lists
// the two sides that both parts border.
#[test]
fn stored_bodies_do_not_overrule_a_face_edge_that_divides_the_region() {
    let sides: Vec<_> = ["left", "right"]
        .iter()
        .map(|name| json!([listed("side-sketch", name, &[]), 1]))
        .collect();
    let query = region_beside("side-sketch", &json!(sides));
    let bytes = on_face_bytes(OnFace::Pointed, &query);
    let plate: &[[f64; 2]] = &[[0.0, 0.0], [20.0, 0.0], [20.0, 10.0], [0.0, 10.0]];
    // The sides of the triangle cross y = 0 at 5/6 mm beside its tip.
    let [from, to] = [[10.0 - 5.0 / 6.0, 0.0], [10.0 + 5.0 / 6.0, 0.0]];
    let part: &[[f64; 2]] = &[from, to, [15.0, 5.0], [5.0, 5.0]];
    let rest: &[[f64; 2]] = &[
        [0.0, 0.0],
        from,
        [5.0, 5.0],
        [15.0, 5.0],
        to,
        [20.0, 0.0],
        [20.0, 10.0],
        [0.0, 10.0],
    ];
    let base = levels("body", &[("under", 0.0, plate), ("side", 5.0, plate)]);
    let stepped = |height: f64| {
        json!([levels(
            "body",
            &[
                ("under", 0.0, plate),
                ("rest", 5.0, rest),
                ("step", height, part)
            ]
        )])
    };
    let made = levels("made", &[("start", 5.0, part), ("end", 8.0, part)]);
    for (operation, after) in [
        ("ADD", stepped(8.0)),
        ("REMOVE", stepped(3.0)),
        ("NEW", json!([base.clone(), made])),
    ] {
        for unread in [false, true] {
            let bytes = review::members(&bytes, |members| {
                let mut edit = |name: &str, change: &dyn Fn(&mut Value)| {
                    let member = members
                        .get_mut(&format!("partstudios/studio/{name}"))
                        .unwrap();
                    let mut value = json::from_slice(member).unwrap();
                    change(&mut value);
                    *member = json::to_vec(&value).unwrap();
                };
                for at in 2..5 {
                    edit(&format!("bodydetails/{at}.json"), &|state| {
                        state["bodies"] = if at == 4 {
                            after.clone()
                        } else {
                            json!([base])
                        };
                        if at == 2 && unread {
                            state["bodies"][0]["edges"][5]["curve"] = json!({"type":"OTHER"});
                        }
                    });
                }
                edit("features.json", &|history| {
                    let parameters = &mut history["features"][3]["parameters"];
                    parameters[1]["value"] = json!(operation);
                    // The step removes the material below the sketch.
                    parameters.as_array_mut().unwrap().push(json!({
                        "parameterId":"oppositeDirection","value":operation == "REMOVE"}));
                });
            });
            let result = review::decode(&bytes);
            let case = format!("{operation} {unread} {:?}", result.report().losses);
            // No material lies in the tip, so a cut does not show whether its region is selected.
            // The query stores one id, and the part on the face is one region.
            let shown = !unread;
            assert_eq!(
                has(&result, OnshapeLossCode::RegionResultAssumed),
                shown,
                "{case}"
            );
            if shown {
                assert_eq!(
                    outer(&result, "boss"),
                    named(
                        "side-sketch",
                        &[
                            ("left", true),
                            ("right", true),
                            ("top", false),
                            ("face-edge/side0", true),
                        ]
                    ),
                    "{case}"
                );
            } else {
                let step = review::design_operation(result.ir(), "boss");
                assert_ne!(step["kind"], "extrude", "{case}");
            }
        }
    }
}

// The sketch states its plane and not which stored face it lies on. One flat face lies in that
// plane. Where the step adds material over the whole triangle, no edge of the face matters. Where
// it does so on one side of such an edge only, nothing shows that this is an edge of the sketched
// face.
#[test]
fn an_unknown_sketched_face_leaves_a_region_that_no_edge_in_its_plane_divides() {
    let sides: Vec<_> = ["left", "right"]
        .iter()
        .map(|name| json!([listed("side-sketch", name, &[]), 1]))
        .collect();
    let query = region_beside("side-sketch", &json!(sides));
    let bytes = on_face_bytes(OnFace::Pointed, &query);
    let triangle: &[[f64; 2]] = &[[10.0, -1.0], [15.0, 5.0], [5.0, 5.0]];
    let part: &[[f64; 2]] = &[
        [10.0 - 5.0 / 6.0, 0.0],
        [10.0 + 5.0 / 6.0, 0.0],
        [15.0, 5.0],
        [5.0, 5.0],
    ];
    // A sketch on a region of the sketch `host` stores the id of the region. The face that carries
    // `host` has another id after it. The plane query can also store the id of another face.
    for (bottom, used, id, refused) in [
        (-5.0, triangle, None, false),
        (0.0, triangle, None, false),
        (0.0, part, None, true),
        (0.0, triangle, Some("region"), false),
        (0.0, part, Some("region"), true),
        (0.0, triangle, Some("under"), true),
    ] {
        let plate: &[[f64; 2]] = &[[0.0, bottom], [20.0, bottom], [20.0, 10.0], [0.0, 10.0]];
        let base = levels("body", &[("under", 0.0, plate), ("other", 5.0, plate)]);
        let made = levels("made", &[("start", 5.0, used), ("end", 10.0, used)]);
        let bytes = review::members(&bytes, |members| {
            let hosted = id == Some("region");
            let path = |at: usize| format!("partstudios/studio/bodydetails/{at}.json");
            let mut state: Value = json::from_slice(&members[&path(4)]).unwrap();
            let last = if hosted { 5 } else { 4 };
            for at in 2..=last {
                state["bodies"] = if at == last {
                    json!([base, made])
                } else if hosted && at == 2 {
                    json!([levels(
                        "body",
                        &[("under", 0.0, plate), ("old", 5.0, plate)]
                    )])
                } else {
                    json!([base])
                };
                members.insert(path(at), json::to_vec(&state).unwrap());
            }
            members.insert(
                "partstudios/studio/bodydetails/index.json".to_owned(),
                json::to_vec(&(0..=last).collect::<Vec<_>>()).unwrap(),
            );
            let member = members.get_mut("partstudios/studio/features.json").unwrap();
            let mut history: Value = json::from_slice(member).unwrap();
            history["features"][3]["parameters"][1]["value"] = json!("ADD");
            let sketch = &mut history["features"][2];
            sketch["parameters"][0]["queries"][0] = json!({
                "queryString":query_string(&json!({"entityType":"FACE","historyType":"CREATION",
                    "queryType":"CAP_FACE","isStart":false,
                    "operationId":["raised-plate.opExtrude"]}))});
            if let Some(id) = id {
                sketch["parameters"][0]["queries"][0]["deterministicIds"] = json!([id]);
            }
            sketch["plane"] = json!({"origin":{"x":0.0,"y":0.0,"z":0.005},
                "normal":{"x":0.0,"y":0.0,"z":1.0},"x":{"x":1.0,"y":0.0,"z":0.0}});
            if hosted {
                let mut host = sketch.clone();
                host["featureId"] = json!("host");
                host["name"] = json!("host");
                host["parameters"][0]["queries"][0] =
                    json!({"btType":"BTMIndividualQuery-138","deterministicIds":["old"]});
                sketch["parameters"][0]["queries"][0] = json!({
                    "btType":"BTMIndividualQuery-138","deterministicIds":["region"],
                    "queryString":query_string(&json!({"entityType":"FACE",
                        "historyType":"CREATION","queryType":"IMPRINT",
                        "operationId":["host.imprint"]}))});
                history["features"].as_array_mut().unwrap().insert(2, host);
                history["rollbackIndex"] = json!(5);
            }
            *member = json::to_vec(&history).unwrap();
        });
        let result = review::decode(&bytes);
        let case = format!("{bottom} {id:?} {refused} {:?}", result.report().losses);
        let assumed = has(&result, OnshapeLossCode::RegionResultAssumed);
        assert_eq!(assumed, !refused, "{case}");
        let step = review::design_operation(result.ir(), "boss");
        if refused {
            assert_ne!(step["kind"], "extrude", "{case}");
        } else {
            assert_eq!(
                outer(&result, "boss"),
                named(
                    "side-sketch",
                    &[("left", false), ("right", false), ("top", false)]
                ),
                "{case}"
            );
        }
    }
}

/// The curves of the side sketch that are projections of body edges.
fn projected(result: &DecodeResult) -> Vec<Value> {
    let sketch = crate::reader::id("sketch", "side-sketch");
    result
        .ir()
        .design
        .sketch_entities
        .iter()
        .filter(|entity| entity.sketch.as_str() == sketch)
        .map(|entity| json::to_value(&entity.definition).unwrap())
        .filter(|definition| definition.to_string().contains("\"project\""))
        .collect()
}

// The sections of a loft are read after the sketches are stated, so they can use only the face
// edges that an earlier reading added to the sketch.
#[test]
fn a_loft_section_takes_only_the_face_edges_that_the_sketch_states() {
    let late = |result: &DecodeResult| {
        result.report().losses.iter().any(|loss| {
            OnshapeLossCode::LoftNotSupported.matches(loss)
                && loss
                    .message
                    .contains("the design already states the sketch without them")
        })
    };
    let result = on_face(OnFace::AlsoLoft, 1);
    assert!(!late(&result), "{:?}", result.report().losses);
    let loft = review::design_operation(result.ir(), "loft");
    assert_eq!(loft["kind"], "loft", "{:?}", result.report().losses);
    assert_eq!(projected(&result).len(), 3);
    review::validate(result);
    let result = on_face(OnFace::OnlyLoft, 1);
    assert!(late(&result), "{:?}", result.report().losses);
    assert!(projected(&result).is_empty());
    review::validate(result);
}

// The history refuses the second side before it reads the region; the design states both.
#[test]
fn a_two_sided_extrude_takes_the_face_edges_that_close_its_region() {
    let result = on_face(OnFace::TwoSided, 1);
    let boss = review::design_operation(result.ir(), "boss");
    assert_eq!(boss["kind"], "extrude", "{:?}", result.report().losses);
    assert_eq!(projected(&result).len(), 3);
    review::validate(result);
}

// The line cuts the lower and the upper face edge, so on its left the region has the left face
// edge whole and a part of the two edges; on its right it has the right face edge whole.
#[test]
fn a_line_across_the_sketched_face_bounds_a_region_with_the_face_edges() {
    for (side, whole) in [(1, "face-edge/rim3"), (-1, "face-edge/rim1")] {
        let result = on_face(OnFace::Divider, side);
        let expected = named(
            "side-sketch",
            &[
                ("divider", false),
                ("face-edge/rim0", true),
                ("face-edge/rim2", true),
                (whole, false),
            ],
        );
        assert_eq!(outer(&result, "boss"), expected);
        assert!(has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
        let projected = projected(&result);
        assert_eq!(projected.len(), 3, "{projected:?}");
        let edge = whole.strip_prefix("face-edge/").unwrap();
        assert!(
            projected
                .iter()
                .any(|definition| definition.to_string().contains(&format!("\"{edge}\""))),
            "{projected:?}"
        );
        review::validate(result);
    }
}

// The right edge of the face at x = 20 mm divides the rectangle. The space around `near` lies on
// the face and the space around `far` beside it.
#[test]
fn a_face_edge_divides_the_region_around_a_circle() {
    for (circle, end) in [("near", "left"), ("far", "right")] {
        let query = region("side-sketch", &listed("side-sketch", circle, &[]), -1);
        let result = on_face_with(OnFace::Overhang, &query);
        let expected = named(
            "side-sketch",
            &[
                ("bottom", true),
                ("top", true),
                (end, false),
                ("face-edge/rim1", true),
            ],
        );
        assert_eq!(outer(&result, "boss"), expected, "{circle}");
        assert!(has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
        assert_eq!(projected(&result).len(), 1, "{circle}");
        review::validate(result);
    }
}

/// The lower line of the rectangle states one end. The right edge of the face divides the line, so
/// the end tells on which side of that edge the region lies.
#[test]
fn a_stated_end_names_the_part_that_a_face_edge_divides() {
    for (end, side) in [("left", -1), ("right", 1)] {
        let mut edge = listed("side-sketch", "bottom", &[(end, 0, side)]);
        edge["disambiguationData"][0]["entities"][0][0]
            .as_object_mut()
            .unwrap()
            .remove("disambiguationData");
        let result = on_face_with(OnFace::Overhang, &region("side-sketch", &edge, 1));
        let expected = named(
            "side-sketch",
            &[
                ("bottom", true),
                ("top", true),
                (end, false),
                ("face-edge/rim1", true),
            ],
        );
        assert_eq!(outer(&result, "boss"), expected, "{end}");
        assert!(has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
        review::validate(result);
    }
}

/// The line runs up through a ring and the disc inside it, and meets the inner circle at y = 0 and
/// y = 10 mm. The order counts the two points along the line for both ends of a part.
#[test]
fn the_order_of_two_points_on_a_line_counts_along_the_line() {
    let circle = |name: &str, radius: f64| {
        let mut circle = bore(name);
        circle["geometry"]["radius"] = json!(radius);
        circle
    };
    let entities = json!([
        circle("inner", 0.005),
        circle("outer", 0.008),
        line("cut", [10.0, -10.0], [10.0, 20.0]),
    ]);
    let disc = named("drawn-profile", &[("cut", true), ("inner", true)]);
    let ring = named(
        "drawn-profile",
        &[
            ("cut", true),
            ("cut", true),
            ("inner", true),
            ("outer", true),
        ],
    );
    for (order, side, expected) in [(0, -1, &disc), (0, 1, &ring), (1, -1, &ring), (1, 1, &disc)] {
        let edge = listed("drawn-profile", "cut", &[("inner", order, side)]);
        let result = picked(&entities, &edge, -1);
        assert_eq!(outer(&result, "raised-plate"), *expected, "{order} {side}");
        assert!(has(&result, OnshapeLossCode::RegionCrossingOrderAssumed));
        review::validate(result);
    }
}

/// The circle meets the lower face edge at 199.5 and 340.5 degrees. The order counts the two
/// points along the circle, for a part that starts at the vertex and for one that ends there.
#[test]
fn a_vertex_on_a_face_edge_names_a_part_of_a_circle() {
    for (order, side, below) in [(0, -1, true), (0, 1, false), (1, -1, false), (1, 1, true)] {
        let mut edge = listed("side-sketch", "far", &[("far", order, side)]);
        edge["disambiguationData"][0]["entities"][0][0]["derivedFrom"][0] = json!({
            "entityType":"EDGE","historyType":"CREATION","queryType":"SWEPT_EDGE",
            "operationId":["raised-plate.opExtrude"]});
        let result = on_face_with(OnFace::Overlap, &region("side-sketch", &edge, 1));
        assert_eq!(
            outer(&result, "boss"),
            named("side-sketch", &[("far", true), ("face-edge/rim0", true)])
        );
        let boss = review::design_operation(result.ir(), "boss");
        let region = &boss["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
        let arc = region["outer"]
            .as_array()
            .unwrap()
            .iter()
            .find(|usage| usage["entity"].as_str().unwrap().ends_with("/far"))
            .unwrap();
        let start = arc["fragment"]["ends"][0]["u"].as_f64().unwrap();
        assert_eq!(start < 10.0, below, "{order} {side}: {arc}");
        assert!(has(&result, OnshapeLossCode::RegionCrossingOrderAssumed));
        assert!(has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
        review::validate(result);
    }
}

/// The line `wall` divides a rectangle, so the whole lower line borders two regions. A query
/// without an id takes both, and one id can name only one of them.
#[test]
fn a_whole_line_without_an_id_names_each_region_beside_it() {
    let entities = json!([
        line("bottom", [0.0, 0.0], [20.0, 0.0]),
        line("right", [20.0, 0.0], [20.0, 10.0]),
        line("top", [20.0, 10.0], [0.0, 10.0]),
        line("left", [0.0, 10.0], [0.0, 0.0]),
        line("wall", [8.0, 0.0], [8.0, 10.0]),
    ]);
    let query = region("drawn-profile", &listed("drawn-profile", "bottom", &[]), 1);
    let decode = |ids: &Value| {
        review::decode(&changed(
            &fixture("default-plane-regions"),
            |path, value| {
                if path.ends_with("features.json") {
                    value["features"][0]["constraints"] = json!([]);
                    value["features"][0]["entities"] = entities.clone();
                    let pick = &mut value["features"][1]["parameters"][2]["queries"][0];
                    pick["queryString"] = query.clone();
                    pick["deterministicIds"] = ids.clone();
                }
            },
        ))
    };
    let result = decode(&json!([]));
    let operation = review::design_operation(result.ir(), "raised-plate");
    assert_eq!(operation["kind"], "extrude", "{:?}", result.report().losses);
    let picks = operation["value"]["profile"]["picks"]["value"]
        .as_array()
        .unwrap();
    let mut outlines: Vec<String> = picks
        .iter()
        .map(|pick| pick["target"]["value"]["region"]["outer"].to_string())
        .collect();
    outlines.sort();
    outlines.dedup();
    assert_eq!(outlines.len(), 2);
    for (side, count) in [("/left", 1), ("/right", 1), ("/wall", 2), ("/bottom", 2)] {
        let held = outlines
            .iter()
            .filter(|outer| outer.contains(&format!("{side}\"")))
            .count();
        assert_eq!(held, count, "{side}");
    }
    assert!(has(&result, OnshapeLossCode::RegionSharedEdgeAssumed));
    review::validate(result);
    let result = decode(&json!(["region-pick"]));
    assert!(!has(&result, OnshapeLossCode::RegionSharedEdgeAssumed));
    assert_ne!(
        review::design_operation(result.ir(), "raised-plate")["kind"],
        "extrude"
    );
}

/// The line at x = 8 mm divides the face. The query names one side of it by the end edge of the
/// outline that the face keeps. The stored face edges run counterclockwise.
#[test]
fn an_edge_of_the_sketched_face_names_the_region_beside_it() {
    let end_edge = |curve: &str| {
        json!({"entityType":"EDGE","historyType":"CREATION","queryType":"CAP_EDGE",
            "isStart":false,"operationId":["raised-plate.opExtrude"],
            "disambiguationData":[{"disambiguationType":"ORIGINAL_DEPENDENCY","originals":[
                {"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
                    "operationId":["drawn-profile.wireOp"],"sketchEntityId":curve}]}]})
    };
    let beside = |curve: &str, trim: bool, side: i64| {
        let mut edge = listed("side-sketch", "divider", &[]);
        if trim {
            edge["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY","entities":[]}]);
        }
        edge["derivedFrom"] = end_edge(curve);
        region("side-sketch", &edge, side)
    };
    for (curve, edge) in [("outline.side1", "rim1"), ("outline.side3", "rim3")] {
        let result = on_face_with(OnFace::Divider, &beside(curve, false, 1));
        let expected = named(
            "side-sketch",
            &[
                ("divider", false),
                ("face-edge/rim0", true),
                ("face-edge/rim2", true),
                (&format!("face-edge/{edge}"), false),
            ],
        );
        assert_eq!(outer(&result, "boss"), expected, "{curve}");
        assert!(has(&result, OnshapeLossCode::RegionFaceEdgeAssumed));
        assert!(has(&result, OnshapeLossCode::RegionArrangementAssumed));
        review::validate(result);
    }
    // The lower edge is merged with a longer history, and `divider` cuts it at x = 8 mm.
    for (ends_there, whole) in [(1, "face-edge/rim3"), (-1, "face-edge/rim1")] {
        let mut edge = listed("side-sketch", "divider", &[("divider", 0, ends_there)]);
        let merged = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"MERGE",
            "operationId":["raised-plate.boolean.opBoolean"],"derivedFrom":[
                {"entityType":"EDGE","historyType":"CREATION","queryType":"SWEPT_EDGE",
                    "operationId":["raised-plate.opExtrude"]},
                end_edge("outline.side0")]});
        edge["derivedFrom"] = merged.clone();
        let vertex = &mut edge["disambiguationData"][0]["entities"][0][0];
        vertex["derivedFrom"][0] = merged;
        vertex.as_object_mut().unwrap().remove("disambiguationData");
        let result = on_face_with(OnFace::Divider, &region("side-sketch", &edge, 1));
        let expected = named(
            "side-sketch",
            &[
                ("divider", false),
                ("face-edge/rim0", true),
                ("face-edge/rim2", true),
                (whole, false),
            ],
        );
        assert_eq!(outer(&result, "boss"), expected, "{ends_there}");
        review::validate(result);
    }
    let part = "a part of an edge of the sketched face";
    for (form, query, reason) in [
        (
            OnFace::Divider,
            beside("outline.side1", false, -1),
            "no bounded region lies on the stated side of the face edge",
        ),
        (OnFace::Divider, beside("outline.side0", false, 1), part),
        (OnFace::Divider, beside("outline.side1", true, 1), part),
        (
            OnFace::Divider,
            beside("outline.gone", false, 1),
            "has no resolved geometry",
        ),
        (
            OnFace::Traced,
            beside("outline.side0", false, 1),
            "a sketch curve covers the face edge",
        ),
        (
            OnFace::NotImprinted,
            beside("outline.side1", false, 1),
            "no edge of the sketched face runs along",
        ),
    ] {
        let result = on_face_with(form, &query);
        assert!(refused(&result, reason), "{:?}", result.report().losses);
    }
}

/// The side of a listed line that covers a face edge counts along the edge.
#[test]
fn a_line_on_a_face_edge_takes_its_side_from_the_edge() {
    for (form, assumed) in [(OnFace::Seated, false), (OnFace::SeatedAgainst, true)] {
        let query = region("side-sketch", &listed("side-sketch", "bottom", &[]), 1);
        let result = on_face_with(form, &query);
        let sides = ["bottom", "left", "right", "top"].map(|name| (name, false));
        assert_eq!(outer(&result, "boss"), named("side-sketch", &sides));
        assert_eq!(
            has(&result, OnshapeLossCode::RegionArrangementAssumed),
            assumed,
            "{:?}",
            result.report().losses
        );
        review::validate(result);
    }
}

#[test]
fn a_closed_region_with_a_curve_that_ends_short_of_its_boundary_is_refused() {
    let result = on_face(OnFace::ClosedShort, 1);
    assert!(
        refused(&result, "ends too close to another curve"),
        "{:?}",
        result.report().losses
    );
}

#[test]
fn a_sketch_line_along_a_face_edge_takes_the_place_of_the_edge() {
    let result = on_face(OnFace::Traced, 1);
    assert_eq!(
        outer(&result, "boss"),
        named(
            "side-sketch",
            &[
                ("divider", false),
                ("face-edge/rim2", true),
                ("face-edge/rim3", false),
                ("traced", true),
            ]
        )
    );
    assert_eq!(projected(&result).len(), 2);
    review::validate(result);
}

#[test]
fn a_sketch_that_does_not_take_the_face_edges_keeps_the_region_refused() {
    let result = on_face(OnFace::NotImprinted, 1);
    assert!(
        refused(&result, "lies on no closed source loop"),
        "{:?}",
        result.report().losses
    );
    assert!(projected(&result).is_empty());
}

#[test]
fn the_whole_of_a_sketch_that_states_face_edges_is_refused() {
    let result = on_face(OnFace::AlsoWhole, 1);
    assert_eq!(outer(&result, "boss").len(), 4);
    assert!(
        refused(&result, "the whole sketch would gain those edges"),
        "{:?}",
        result.report().losses
    );
}

/// The circle `far` of radius 3 mm about (10, 5) mm, inside the face, picked alone. `edit` changes
/// the members.
fn hole(edit: impl Fn(&str, &mut Value)) -> DecodeResult {
    let query = region("side-sketch", &listed("side-sketch", "far", &[]), 1);
    let bytes = on_face_bytes(OnFace::Overlap, &query);
    review::decode(&changed(&bytes, |path, value| {
        if path.ends_with("features.json") {
            value["features"][2]["entities"][0]["geometry"]["yCenter"] = json!(0.005);
        }
        edit(path, value);
    }))
}

// The rest of the face lies around the circle, so its one query can name either side.
#[test]
fn a_circle_alone_on_a_face_has_a_region_on_each_side() {
    let features = |change: fn(&mut Vec<Value>)| {
        hole(move |path, value| {
            if path.ends_with("features.json") {
                change(value["features"].as_array_mut().unwrap());
            }
        })
    };
    let on_face = features(|_| {});
    assert_eq!(
        outer(&on_face, "boss"),
        named("side-sketch", &[("far", false)])
    );
    assert!(has(&on_face, OnshapeLossCode::RegionRingSideAssumed));
    review::validate(on_face);
    let alone = features(|features| features[2]["parameters"][1]["value"] = json!(true));
    assert_eq!(
        outer(&alone, "boss"),
        named("side-sketch", &[("far", false)])
    );
    assert!(!has(&alone, OnshapeLossCode::RegionRingSideAssumed));
    review::validate(alone);
    let loft = features(|features| {
        let section = json!({"parameters":[{"parameterId":"sheetProfileEntities",
            "queries":features[3]["parameters"][2]["queries"]}]});
        features[3]["featureType"] = json!("loft");
        features[3]["parameters"] = json!([{"parameterId":"bodyType","value":"SOLID"},
            {"parameterId":"operationType","value":"NEW"},
            {"parameterId":"sheetProfilesArray","items":[section.clone(), section]}]);
    });
    assert!(has(&loft, OnshapeLossCode::RegionRingSideAssumed));
}

// The arrangement holds no ellipse, so it does not show whether a face edge divides the region.
#[test]
fn a_region_that_no_arrangement_compares_with_the_face_edges_is_charged() {
    let oval = |path: &str, value: &mut Value| {
        if path.ends_with("features.json") {
            value["features"][2]["entities"]
                .as_array_mut()
                .unwrap()
                .push(
                    json!({"btType":"BTMSketchCurve-4","entityId":"oval","geometry":{
                    "btType":"BTCurveGeometryEllipse-1189","xCenter":0.004,"yCenter":0.005,
                    "radius":0.002,"minorRadius":0.001,"xDir":1.0,"yDir":0.0}}),
                );
        }
    };
    let read = hole(oval);
    assert_eq!(
        outer(&read, "boss"),
        named("side-sketch", &[("far", false)])
    );
    assert!(has(&read, OnshapeLossCode::RegionArrangementAssumed));
    review::validate(read);
    let unread = hole(|path, value| {
        oval(path, value);
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["edges"][1]["curve"] = json!({"type":"OTHER"});
        }
    });
    assert!(
        refused(&unread, "can divide the region and are not used"),
        "{:?}",
        unread.report().losses
    );
}

#[test]
fn a_closed_region_on_a_face_with_an_unread_edge_is_refused() {
    let result = on_face(OnFace::Closed, 1);
    assert_eq!(outer(&result, "boss").len(), 4);
    review::validate(result);
    for form in [
        OnFace::ClosedUnread,
        OnFace::ClosedLoopless,
        OnFace::ClosedCap,
    ] {
        let result = on_face(form, 1);
        assert!(
            refused(&result, "can divide the region and are not used"),
            "{:?}",
            result.report().losses
        );
    }
}

// The pick also names `cut`, which is construction geometry, or `gone`, which no file holds.
#[test]
fn a_pick_beside_a_changed_curve_is_refused_on_a_face_with_an_unread_edge() {
    for (other, code) in [
        ("cut", OnshapeLossCode::RegionConstructionAssumed),
        ("gone", OnshapeLossCode::RegionMissingEntityAssumed),
    ] {
        let boundaries: Vec<_> = [("divider", 1), ("top", 1), ("bottom", -1), (other, 1)]
            .into_iter()
            .map(|(name, side)| json!([listed("side-sketch", name, &[]), side]))
            .collect();
        let query = region_beside("side-sketch", &json!(boundaries));
        let result = on_face_with(OnFace::Closed, &query);
        assert_eq!(outer(&result, "boss").len(), 4, "{other}");
        assert!(has(&result, code), "{other}");
        review::validate(result);
        let result = on_face_with(OnFace::ClosedUnread, &query);
        assert_ne!(
            review::design_operation(result.ir(), "boss")["kind"],
            "extrude",
            "{other}"
        );
        assert!(!has(&result, code), "{other}");
    }
}

/// A circle of radius 2 about (10, 5), inside the 20 by 10 region of `bay` on the base.
fn bore(name: &str) -> Value {
    json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
        "btType":"BTCurveGeometryCircle-115","xCenter":0.01,"yCenter":0.005,"radius":0.002,
        "xDir":1.0,"yDir":0.0}})
}

#[test]
fn a_circle_drawn_twice_inside_the_arranged_region_is_one_hole() {
    let mut entities = bay(0.0, false);
    let curves = entities.as_array_mut().unwrap();
    curves.extend([bore("bore"), bore("again")]);
    let result = picked(&entities, &listed("drawn-profile", "base", &[]), 1);
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    assert_eq!(
        region["holes"].as_array().map(Vec::len),
        Some(1),
        "{:?}",
        result.report().losses
    );
    review::validate(result);
}

// The line y = 3 mm touches the circle `bore` of radius 3 mm and crosses the circle `rim` of
// radius 4 mm. Below the line the region between the circles meets itself where the line touches.
#[test]
fn a_region_that_meets_itself_at_a_point_is_one_walk() {
    let circle = |name: &str, radius: f64| {
        json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
            "btType":"BTCurveGeometryCircle-115","xCenter":0.0,"yCenter":0.0,
            "radius":radius / 1000.0,"xDir":1.0,"yDir":0.0}})
    };
    let entities = json!([
        circle("rim", 4.0),
        circle("bore", 3.0),
        line("cut", [-10.0, 3.0], [10.0, 3.0]),
    ]);
    let edge = listed("drawn-profile", "rim", &[("cut", 0, -1)]);
    let result = picked(&entities, &edge, 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named(
            "drawn-profile",
            &[("bore", false), ("cut", true), ("cut", true), ("rim", true)]
        )
    );
    let pad = review::design_operation(result.ir(), "raised-plate");
    let region = &pad["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"];
    assert!(region["holes"].as_array().is_none_or(Vec::is_empty));
    review::validate(result);
    // The inside of the circle is a region of its own.
    let result = picked(&entities, &listed("drawn-profile", "bore", &[]), 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named("drawn-profile", &[("bore", false)])
    );
    review::validate(result);
}
