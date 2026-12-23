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
    json!(query_string(
        &json!({"entityType":"FACE","historyType":"CREATION",
        "queryType":"IMPRINT","operationId":[format!("{native}.imprint")],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":[[edge, side]]}]})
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
    let entities = json!([line("base", [0.0, 0.0], [20.0, 0.0]), bow([10.0, 0.0], 5.0),]);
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
        &[("right", 1, 1), ("right", 0, -1)],
    );
    let result = picked(&entities, &edge, 1);
    assert_eq!(
        outer(&result, "raised-plate"),
        named("drawn-profile", &[("left", true), ("right", true)])
    );
    review::validate(result);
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
    /// `Divider`, with a later feature of the whole sketch.
    AlsoWhole(Whole),
    /// A half disk inside the face, whose straight side is part of a longer line.
    Inside,
    /// `Inside`, where the upper face edge is a curve that is not a line or a circle.
    InsideUnread,
    /// `Inside`, where the face stores no loops.
    InsideLoopless,
}

/// How a later feature names the whole sketch.
#[derive(Clone, Copy, PartialEq)]
enum Whole {
    /// An extrude with a sketch-region query.
    Region,
    /// An extrude with a query string that calls `qSketchRegion`.
    Text,
    /// An extrude with a unique-vertices query.
    Vertices,
    /// A loft whose sections hold a sketch-region query each.
    LoftSection,
}

/// A half circle of radius `radius` about `center`, above it.
fn bow([x, y]: [f64; 2], radius: f64) -> Value {
    json!({"btType":"BTMSketchCurveSegment-155","entityId":"bow","startParam":0.0,
        "endParam":std::f64::consts::PI,"geometry":{"btType":"BTCurveGeometryCircle-115",
        "xCenter":x / 1000.0,"yCenter":y / 1000.0,"radius":radius / 1000.0,
        "xDir":1.0,"yDir":0.0}})
}

/// A sketch on the 20 mm by 10 mm face `side` at z = 5 mm, with a line at x = 8 mm across the
/// face or a half circle inside it, and an extrude of the region that this curve bounds on
/// `side_of_line`.
fn on_face(form: OnFace, side_of_line: i64) -> DecodeResult {
    let inside = matches!(
        form,
        OnFace::Inside | OnFace::InsideUnread | OnFace::InsideLoopless
    );
    let bytes = changed(&fixture("default-plane-regions"), |path, value| {
        if !path.ends_with("features.json") {
            return;
        }
        let mut sketch = value["features"][0].clone();
        sketch["featureId"] = json!("side-sketch");
        sketch["name"] = json!("side-sketch");
        sketch["constraints"] = json!([]);
        let mut entities = if inside {
            vec![bow([10.0, 4.0], 3.0), line("base", [5.0, 4.0], [15.0, 4.0])]
        } else {
            vec![line("divider", [8.0, 0.0], [8.0, 10.0])]
        };
        if form == OnFace::Traced {
            entities.push(line("traced", [0.0, 0.0], [20.0, 0.0]));
        }
        sketch["entities"] = json!(entities);
        sketch["parameters"][0]["queries"][0] = json!({"deterministicIds":["side"],
            "queryString":query_string(&json!({"entityType":"FACE","historyType":"CREATION",
                "queryType":"SWEPT_FACE","operationId":["raised-plate.opExtrude"]}))});
        sketch["parameters"][1]["value"] = json!(form == OnFace::NotImprinted);
        let mut boss = value["features"][1].clone();
        boss["featureId"] = json!("boss");
        boss["name"] = json!("boss");
        boss["parameters"][2]["queries"][0]["queryString"] = region(
            "side-sketch",
            &listed("side-sketch", if inside { "bow" } else { "divider" }, &[]),
            side_of_line,
        );
        let mut whole = boss.clone();
        whole["featureId"] = json!("whole");
        whole["name"] = json!("whole");
        if let OnFace::AlsoWhole(named) = form {
            let query = match named {
                Whole::Region | Whole::LoftSection => json!({
                    "btType":"BTMIndividualSketchRegionQuery-140","featureId":"side-sketch"}),
                Whole::Text => json!({"btType":"BTMIndividualQuery-138",
                    "queryString":"query = qSketchRegion(id + \"side-sketch\", false);"}),
                Whole::Vertices => json!({
                    "btType":"BTMIndividualSketchUniqueVerticesQuery-1472",
                    "featureId":"side-sketch"}),
            };
            if named == Whole::LoftSection {
                let section = json!({"parameters":[
                    {"parameterId":"sheetProfileEntities","queries":[query]}]});
                whole["featureType"] = json!("loft");
                whole["parameters"] = json!([
                    {"parameterId":"bodyType","value":"SOLID"},
                    {"parameterId":"operationType","value":"NEW"},
                    {"parameterId":"sheetProfilesArray","items":[section.clone(), section]}]);
            } else {
                whole["parameters"][2]["queries"] = json!([query]);
            }
        }
        let features = value["features"].as_array_mut().unwrap();
        features.extend([sketch, boss]);
        if matches!(form, OnFace::AlsoWhole(_)) {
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
    if form == OnFace::InsideUnread {
        edges[2]["curve"] = json!({"type":"OTHER"});
    }
    let vertices: Vec<_> = (0..4)
        .map(|i| json!({"id":format!("corner{i}"),"point":point(corners[i])}))
        .collect();
    let coedges: Vec<_> = (0..4)
        .map(|i| json!({"edgeId":format!("rim{i}"),"orientation":true}))
        .collect();
    let loops = if form == OnFace::InsideLoopless {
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
    let matrix = json!({"sketches":[{"featureId":"side-sketch","sketchMatrix":[
        1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.005, 0.0, 0.0, 0.0, 1.0]}]});
    let bytes = review::members(&bytes, |members| {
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
    });
    review::decode(&bytes)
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

// The whole sketch has a reading without the face edges, so the region gives way to it, also where
// the region comes first in the history.
#[test]
fn a_region_that_needs_face_edges_gives_way_to_a_selection_of_the_whole_sketch() {
    for (named, kind) in [
        (Whole::Region, "extrude"),
        (Whole::Text, "extrude"),
        (Whole::Vertices, "extrude"),
        (Whole::LoftSection, "loft"),
    ] {
        let result = on_face(OnFace::AlsoWhole(named), 1);
        assert!(
            refused(&result, "the whole sketch would gain those edges"),
            "{:?}",
            result.report().losses
        );
        assert!(projected(&result).is_empty());
        for code in [
            OnshapeLossCode::RegionFaceEdgeAssumed,
            OnshapeLossCode::RegionBoundaryInferred,
            OnshapeLossCode::RegionArrangementAssumed,
        ] {
            assert!(!has(&result, code), "{:?}", result.report().losses);
        }
        let whole = review::design_operation(result.ir(), "whole");
        assert_eq!(whole["kind"], kind, "{:?}", result.report().losses);
    }
}

// The half disk lies inside the face, so the face edges do not change it. Where one of them is
// unread, the region stays and the loss names the edges.
#[test]
fn a_region_that_the_sketch_curves_close_uses_no_face_edge() {
    for (form, unread) in [
        (OnFace::Inside, false),
        (OnFace::InsideUnread, true),
        (OnFace::InsideLoopless, true),
    ] {
        let result = on_face(form, 1);
        assert_eq!(
            outer(&result, "boss"),
            named("side-sketch", &[("base", true), ("bow", false)])
        );
        assert!(projected(&result).is_empty());
        assert_eq!(
            has(&result, OnshapeLossCode::RegionFaceEdgeAssumed),
            unread,
            "{:?}",
            result.report().losses
        );
        // A plane face without loops is not a valid stored state.
        if form != OnFace::InsideLoopless {
            review::validate(result);
        }
    }
}

/// A circle of radius 2 about (10, 5), inside the 20 by 10 region of `bay` on the base.
fn bore(name: &str) -> Value {
    json!({"btType":"BTMSketchCurve-4","entityId":name,"geometry":{
        "btType":"BTCurveGeometryCircle-115","xCenter":0.01,"yCenter":0.005,"radius":0.002,
        "xDir":1.0,"yDir":0.0}})
}

#[test]
fn a_circle_inside_the_arranged_region_is_a_hole() {
    let mut entities = bay(0.0, false);
    entities.as_array_mut().unwrap().push(bore("bore"));
    let result = picked(&entities, &listed("drawn-profile", "base", &[]), 1);
    assert_eq!(outer(&result, "raised-plate").len(), 4);
    let operation = review::design_operation(result.ir(), "raised-plate");
    let holes =
        &operation["value"]["profile"]["picks"]["value"][0]["target"]["value"]["region"]["holes"];
    let holes = holes.as_array().unwrap();
    assert_eq!(holes.len(), 1);
    assert_eq!(
        holes[0][0]["entity"],
        crate::reader::id("entity", "drawn-profile/bore")
    );
    review::validate(result);
}

#[test]
fn a_circle_drawn_twice_inside_the_arranged_region_is_refused() {
    let mut entities = bay(0.0, false);
    let curves = entities.as_array_mut().unwrap();
    curves.extend([bore("bore"), bore("again")]);
    let result = picked(&entities, &listed("drawn-profile", "base", &[]), 1);
    assert!(
        refused(&result, "two sketch curves lie on one another"),
        "{:?}",
        result.report().losses
    );
}
