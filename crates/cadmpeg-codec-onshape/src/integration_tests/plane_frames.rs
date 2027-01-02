// SPDX-License-Identifier: Apache-2.0
//! The resolved frames of construction planes on selected references.

use cadmpeg_core::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use crate::loss::OnshapeLossCode;
use crate::test_support::{fixture, review};

type Vector = [f64; 3];

const SIN_60: f64 = 0.866_025_403_784_438_6;

fn metres(v: Vector) -> Value {
    let [x, y, z] = v.map(|n| n / 1000.0);
    json!({"x": x, "y": y, "z": z})
}

fn direction([x, y, z]: Vector) -> Value {
    json!({"x": x, "y": y, "z": z})
}

fn face(id: &str, origin: Vector, normal: Vector, orientation: bool) -> Value {
    json!({"id": id, "orientation": orientation, "loops": [], "surface": {
        "type": "PLANE", "origin": metres(origin), "normal": direction(normal)}})
}

fn vertex(id: &str, point: Vector) -> Value {
    json!({"id": id, "point": metres(point)})
}

fn line(id: &str, origin: Vector, along: Vector) -> Value {
    json!({"id": id, "vertices": [], "curve": {
        "type": "LINE", "origin": metres(origin), "direction": direction(along)}})
}

/// The attachment frame that a sketch stores.
fn attachment(origin: Vector, normal: Vector, x: Vector) -> Value {
    json!({"origin": metres(origin), "normal": direction(normal), "x": direction(x)})
}

fn plane_row(kind: &str, queries: &Value) -> Value {
    json!({"btType": "BTMFeature-134", "featureId": "built", "name": "Built",
        "featureType": "cPlane", "parameters": [
            {"parameterId": "cplaneType", "value": kind},
            {"parameterId": "entities", "queries": queries}]})
}

fn ids(ids: &[&str]) -> Value {
    json!([{"btType": "BTMIndividualQuery-138", "deterministicIds": ids}])
}

/// A sketch on the plane feature `plane`, with the frame it stores.
fn sketch_on(plane: &str, features: &Value, stored: Option<&Value>) -> Value {
    let mut sketch = features[0].clone();
    sketch["featureId"] = json!("upper-sketch");
    sketch["name"] = json!("Upper sketch");
    sketch["parameters"][0]["queries"] = json!([{
        "queryString": format!("query=dummyQuery(id+\"{plane}.planeOp\",EntityType.FACE);")}]);
    if let Some(stored) = stored {
        sketch["plane"] = stored.clone();
    }
    sketch
}

/// A plate, then the features that `after` makes from the feature rows. The state before the
/// first of them holds the entities of `body`.
fn bundle(body: &Value, after: impl Fn(&Value) -> Vec<Value>) -> Vec<u8> {
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            for key in ["faces", "edges", "vertices"] {
                value["bodies"][0][key] = body.get(key).cloned().unwrap_or_else(|| json!([]));
            }
        }
        if path.ends_with("/features.json") {
            let rows = after(&value["features"]);
            let features = value["features"].as_array_mut().unwrap();
            features.truncate(2);
            features.extend(rows);
            value["rollbackIndex"] = json!(features.len());
        }
    })
}

/// The plate, the construction plane, and a sketch on it when `stored` gives its frame.
fn built(kind: &str, queries: &Value, body: &Value, stored: Option<&Value>) -> DecodeResult {
    review::decode(&bundle(body, |features| {
        let mut rows = vec![plane_row(kind, queries)];
        if stored.is_some() {
            rows.push(sketch_on("built", features, stored));
        }
        rows
    }))
}

#[test]
fn a_sketch_on_a_mirrored_plane_keeps_its_stored_frame() {
    let normal = [-1.0, 0.0, 0.0];
    let stored = attachment([-12.0, 0.0, 0.0], normal, [0.0, 1.0, 0.0]);
    let decode = |plane: &str, seed: &str, stored: Option<&Value>| {
        review::decode(&bundle(&json!({}), |features| {
            let mut offset = plane_row(
                "OFFSET",
                &json!([{"queryString": "query=dummyQuery(id+\"Right.planeOp\",EntityType.FACE);"}]),
            );
            offset["parameters"]
                .as_array_mut()
                .unwrap()
                .push(json!({"parameterId": "offset", "expression": "12 mm"}));
            let mirror = json!({"btType": "BTMFeature-134", "featureId": "Mirrored",
                "name": "Mirrored", "featureType": "mirror", "parameters": [
                    {"parameterId": "patternType", "value": "FEATURE"},
                    {"parameterId": "operationType", "value": "NEW"},
                    {"parameterId": "instanceFunction", "featureIds": [seed]},
                    {"parameterId": "mirrorPlane", "queries": [{
                        "queryString": "query=dummyQuery(id+\"Right.planeOp\",EntityType.FACE);"}]}]});
            let mut sketch = sketch_on(plane, features, stored);
            sketch["parameters"][0]["queries"][0]["deterministicIds"] = json!([]);
            vec![offset, mirror, sketch]
        }))
    };
    let result = decode("Mirrored.1.built", "built", Some(&stored));
    let operation = review::design_operation(result.ir(), "upper-sketch");
    assert_eq!(operation["kind"], "sketch", "{:?}", result.report().losses);
    let id = crate::reader::id("sketch", "upper-sketch");
    let sketch = result
        .ir()
        .design
        .sketches
        .iter()
        .find(|sketch| sketch.id.as_str() == id)
        .unwrap();
    let cadmpeg_ir::design::ops::sketch::SketchPlane::Placed(plane) = &sketch.plane else {
        panic!("a placed sketch");
    };
    let frame =
        cadmpeg_core::serde_erase::json::to_value(plane.resolved.as_ref().unwrap()).unwrap();
    assert_vector(&frame["origin"], [-12.0, 0.0, 0.0]);
    assert_vector(&frame["z_axis"], normal);
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| OnshapeLossCode::SketchFaceProducerUnresolved.matches(loss)));
    for (plane, seed, stored) in [
        ("Mirrored.1.built", "built", None),
        ("Mirrored.1.built", "other", Some(&stored)),
        ("Missing.1.built", "built", Some(&stored)),
    ] {
        let result = decode(plane, seed, stored);
        let operation = review::design_operation(result.ir(), "upper-sketch");
        assert_ne!(operation["kind"], "sketch", "{plane} of {seed}");
    }
}

fn resolved(result: &DecodeResult, native: &str) -> Value {
    let operation = review::design_operation(result.ir(), native);
    assert_eq!(operation["kind"], "datum", "{:?}", result.report().losses);
    operation["value"]["element"]["value"]["resolved"].clone()
}

fn assert_vector(actual: &Value, expected: Vector) {
    for (axis, expected) in ["x", "y", "z"].into_iter().zip(expected) {
        assert!(
            (actual[axis].as_f64().unwrap() - expected).abs() < 1e-9,
            "{axis}: {actual} is not {expected}"
        );
    }
}

fn assert_plane(plane: &Value, origin: Vector, normal: Vector, x_axis: Vector) {
    assert_vector(&plane["origin"], origin);
    assert_vector(&plane["normal"], normal);
    assert_vector(&plane["x_axis"], x_axis);
}

fn charged(result: &DecodeResult, code: OnshapeLossCode, detail: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| code.matches(loss) && loss.message.contains(detail))
}

fn parallel_faces() -> Value {
    json!({"faces": [
        face("lower", [0.0, 0.0, 2.0], [0.0, 0.0, 1.0], true),
        face("upper", [5.0, 7.0, 10.0], [0.0, 0.0, -1.0], true)]})
}

/// Two planes that meet at 60 degrees in the line through (4, 0, 2) along y.
fn inclined_faces() -> Value {
    json!({"faces": [
        face("level", [0.0, 0.0, 2.0], [0.0, 0.0, 1.0], true),
        face("steep", [4.0, 9.0, 2.0], [-SIN_60, 0.0, 0.5], true)]})
}

#[test]
fn a_mid_plane_of_parallel_planes_lies_halfway_with_the_first_normal() {
    let result = built(
        "MID_PLANE",
        &ids(&["lower", "upper"]),
        &parallel_faces(),
        None,
    );
    let plane = resolved(&result, "built");
    assert_vector(&plane["origin"], [0.0, 0.0, 6.0]);
    assert_vector(&plane["normal"], [0.0, 0.0, 1.0]);
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameAssumed,
        "ONSHAPE-046"
    ));
    review::validate(result);
}

#[test]
fn a_stored_sketch_frame_decides_the_sense_of_a_mid_plane() {
    for sense in [1.0, -1.0] {
        let stored = attachment([1.0, 2.0, 6.0], [0.0, 0.0, sense], [0.0, 1.0, 0.0]);
        let result = built(
            "MID_PLANE",
            &ids(&["lower", "upper"]),
            &parallel_faces(),
            Some(&stored),
        );
        assert_plane(
            &resolved(&result, "built"),
            [1.0, 2.0, 6.0],
            [0.0, 0.0, sense],
            [0.0, 1.0, 0.0],
        );
        assert_eq!(
            review::design_operation(result.ir(), "upper-sketch")["kind"],
            "sketch"
        );
        assert!(charged(
            &result,
            OnshapeLossCode::PlaneAxisAssumed,
            "stored frame"
        ));
        assert!(!charged(&result, OnshapeLossCode::PlaneFrameAssumed, ""));
        review::validate(result);
    }
}

#[test]
fn a_sketch_frame_off_the_mid_plane_leaves_no_plane_value() {
    let stored = attachment([0.0, 0.0, 7.0], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]);
    let result = built(
        "MID_PLANE",
        &ids(&["lower", "upper"]),
        &parallel_faces(),
        Some(&stored),
    );
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "not on the plane"
    ));
    review::validate(result);
}

#[test]
fn a_stored_sketch_frame_selects_the_bisector_of_two_inclined_planes() {
    // The normals are 60 degrees apart, so the bisector normals are at 30 and 120 degrees
    // from the first normal.
    for normal in [[-0.5, 0.0, SIN_60], [SIN_60, 0.0, 0.5]] {
        let stored = attachment([4.0, 3.0, 2.0], normal, [0.0, 1.0, 0.0]);
        let result = built(
            "MID_PLANE",
            &ids(&["level", "steep"]),
            &inclined_faces(),
            Some(&stored),
        );
        assert_plane(
            &resolved(&result, "built"),
            [4.0, 3.0, 2.0],
            normal,
            [0.0, 1.0, 0.0],
        );
        review::validate(result);
    }
    // The plane at 45 degrees through the same line bisects nothing.
    let half = std::f64::consts::FRAC_1_SQRT_2;
    let stored = attachment([4.0, 3.0, 2.0], [half, 0.0, half], [0.0, 1.0, 0.0]);
    let result = built(
        "MID_PLANE",
        &ids(&["level", "steep"]),
        &inclined_faces(),
        Some(&stored),
    );
    assert!(resolved(&result, "built").is_null());
}

#[test]
fn a_mid_plane_of_inclined_planes_without_a_sketch_names_the_missing_bisector() {
    let result = built(
        "MID_PLANE",
        &ids(&["level", "steep"]),
        &inclined_faces(),
        None,
    );
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "two bisector planes"
    ));
    review::validate(result);
}

#[test]
fn a_plane_through_three_points_contains_them() {
    let body = json!({"vertices": [
        vertex("a", [1.0, 2.0, 3.0]), vertex("b", [11.0, 2.0, 3.0]), vertex("c", [1.0, 12.0, 13.0])]});
    let result = built("THREE_POINT", &ids(&["a", "b", "c"]), &body, None);
    // (10, 0, 0) x (0, 10, 10) = (0, -100, 100).
    let half = std::f64::consts::FRAC_1_SQRT_2;
    assert_plane(
        &resolved(&result, "built"),
        [1.0, 2.0, 3.0],
        [0.0, -half, half],
        [1.0, 0.0, 0.0],
    );
    assert!(charged(&result, OnshapeLossCode::PlaneFrameAssumed, ""));
    review::validate(result);
}

#[test]
fn collinear_points_state_no_plane() {
    let body = json!({"vertices": [
        vertex("a", [0.0, 0.0, 1.0]), vertex("b", [10.0, 10.0, 1.0]), vertex("c", [30.0, 30.0, 1.0])]});
    let result = built("THREE_POINT", &ids(&["a", "b", "c"]), &body, None);
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "lie on one line"
    ));
    assert!(!charged(&result, OnshapeLossCode::PlaneFrameAssumed, ""));
    review::validate(result);
}

#[test]
fn a_plane_through_a_point_is_parallel_to_the_selected_face() {
    // The stored orientation of the face reverses its surface normal.
    for (orientation, normal) in [(true, 1.0), (false, -1.0)] {
        let body = json!({
            "faces": [face("base", [0.0, 0.0, 2.0], [0.0, 0.0, 1.0], orientation)],
            "vertices": [vertex("tip", [3.0, 4.0, 9.0])]});
        for order in [["base", "tip"], ["tip", "base"]] {
            let result = built("PLANE_POINT", &ids(&order), &body, None);
            let plane = resolved(&result, "built");
            assert_vector(&plane["origin"], [3.0, 4.0, 9.0]);
            assert_vector(&plane["normal"], [0.0, 0.0, normal]);
            review::validate(result);
        }
    }
}

#[test]
fn a_plane_through_a_point_is_normal_to_the_selected_line() {
    let body = json!({
        "edges": [line("rail", [0.0, 0.0, 0.0], [0.0, 3.0, 4.0])],
        "vertices": [vertex("tip", [1.0, 2.0, 3.0])]});
    let result = built("LINE_POINT", &ids(&["rail", "tip"]), &body, None);
    let plane = resolved(&result, "built");
    assert_vector(&plane["origin"], [1.0, 2.0, 3.0]);
    assert_vector(&plane["normal"], [0.0, 0.6, 0.8]);
    review::validate(result);
}

/// The plane through the line along x at height 2, and a level face.
fn about_rail(angle: &str, order: &[&str], rail: Vector, stored: Option<&Value>) -> DecodeResult {
    let body = json!({
        "faces": [face("level", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0], true)],
        "edges": [line("rail", [0.0, 0.0, 2.0], rail)]});
    review::decode(&bundle(&body, |features| {
        let mut plane = plane_row("LINE_ANGLE", &ids(order));
        plane["parameters"].as_array_mut().unwrap().push(
            json!({"btType": "BTMParameterQuantity-147", "parameterId": "angle",
                "expression": angle}),
        );
        let mut rows = vec![plane];
        if stored.is_some() {
            rows.push(sketch_on("built", features, stored));
        }
        rows
    }))
}

#[test]
fn a_plane_through_a_line_without_an_angle_follows_the_selected_plane() {
    for order in [["rail", "level"], ["level", "rail"]] {
        let result = about_rail("0 deg", &order, [1.0, 0.0, 0.0], None);
        assert_plane(
            &resolved(&result, "built"),
            [0.0, 0.0, 2.0],
            [0.0, 0.0, 1.0],
            [1.0, 0.0, 0.0],
        );
        assert!(charged(&result, OnshapeLossCode::PlaneFrameAssumed, ""));
        review::validate(result);
    }
    // A line that rises out of the selected plane stays in the plane.
    let result = about_rail("0 deg", &["rail", "level"], [0.8, 0.0, 0.6], None);
    assert_plane(
        &resolved(&result, "built"),
        [0.0, 0.0, 2.0],
        [-0.6, 0.0, 0.8],
        [0.8, 0.0, 0.6],
    );
    let result = about_rail("0 deg", &["rail", "level"], [0.0, 0.0, 1.0], None);
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "perpendicular to the selected plane"
    ));
}

#[test]
fn a_stored_sketch_frame_selects_the_side_of_a_plane_at_an_angle() {
    for side in [1.0, -1.0] {
        let normal = [0.0, -side * SIN_60, 0.5];
        let stored = attachment([7.0, 0.0, 2.0], normal, [1.0, 0.0, 0.0]);
        let result = about_rail("60 deg", &["rail", "level"], [1.0, 0.0, 0.0], Some(&stored));
        let plane = resolved(&result, "built");
        assert_vector(&plane["normal"], normal);
        let operation = review::design_operation(result.ir(), "built");
        let relations: Vec<_> = operation["value"]["element"]["value"]["inputs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|input| {
                input["role"]["relation"]["kind"]
                    .as_str()
                    .unwrap()
                    .to_owned()
            })
            .collect();
        assert_eq!(relations, ["coincident", "angle"]);
        review::validate(result);
    }
    let result = about_rail("60 deg", &["rail", "level"], [1.0, 0.0, 0.0], None);
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "two planes through the line"
    ));
    // A frame at another angle contradicts the references.
    let stored = attachment([7.0, 0.0, 2.0], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]);
    let result = about_rail("60 deg", &["rail", "level"], [1.0, 0.0, 0.0], Some(&stored));
    assert!(resolved(&result, "built").is_null());
}

#[test]
fn a_curve_point_plane_takes_the_stored_tangent_at_the_selected_end() {
    // A quarter circle about the origin from (5, 0, 0) to (0, 5, 0).
    let half = 5.0 * std::f64::consts::FRAC_1_SQRT_2;
    let body = json!({
        "edges": [{"id": "arc", "vertices": ["first", "last"],
            "curve": {"type": "CIRCLE", "origin": metres([0.0; 3]),
                "normal": direction([0.0, 0.0, 1.0]), "radius": 0.005},
            "geometry": {"startPoint": metres([5.0, 0.0, 0.0]), "endPoint": metres([0.0, 5.0, 0.0]),
                "midPoint": metres([half, half, 0.0]),
                "startVector": direction([0.0, 1.0, 0.0]), "endVector": direction([-1.0, 0.0, 0.0])}}],
        "vertices": [{"id": "first"}, {"id": "last"}]});
    let result = built("CURVE_POINT", &ids(&["arc", "last"]), &body, None);
    let plane = resolved(&result, "built");
    assert_vector(&plane["origin"], [0.0, 5.0, 0.0]);
    assert_vector(&plane["normal"], [-1.0, 0.0, 0.0]);
    review::validate(result);
}

#[test]
fn default_planes_and_sketch_points_are_references() {
    // The sketch line `line0` runs from (0, 0) to (20, 0) mm on the Top plane.
    let point = "query=qCompressed(1.0,\"%M5Sa$entityTypeS6$VERTEXSb$historyTypeS8$CREATIONSb$operationIdA1S12$Base sketch.wireOpS9$queryTypeSd$SKETCH_ENTITYSe$sketchEntityIdS9$line0.end\",id);";
    let queries = json!([
        {"btType": "BTMIndividualQuery-138",
         "queryString": "query=dummyQuery(id+\"Front.planeOp\",EntityType.FACE);",
         "deterministicIds": ["front-sheet"]},
        {"btType": "BTMIndividualQuery-138", "queryString": point,
         "deterministicIds": ["sketch-vertex"]}]);
    let result = built("PLANE_POINT", &queries, &json!({}), None);
    assert_plane(
        &resolved(&result, "built"),
        [20.0, 0.0, 0.0],
        [0.0, -1.0, 0.0],
        [1.0, 0.0, 0.0],
    );
    review::validate(result);
}

#[test]
fn a_mid_plane_of_a_default_plane_and_an_offset_plane_lies_halfway() {
    let result = review::decode(&bundle(&json!({}), |_| {
        vec![
            json!({"btType": "BTMFeature-134", "featureId": "raised", "name": "Raised",
                "featureType": "cPlane", "parameters": [
                    {"parameterId": "cplaneType", "value": "OFFSET"},
                    {"parameterId": "entities", "queries": [{
                        "btType": "BTMIndividualCreatedByQuery-137", "featureId": "Top"}]},
                    {"parameterId": "offset", "expression": "8 mm"}]}),
            plane_row(
                "MID_PLANE",
                &json!([
                    {"btType": "BTMIndividualCreatedByQuery-137", "featureId": "Top"},
                    {"queryString": "query=dummyQuery(id+\"raised.planeOp\",EntityType.FACE);"}]),
            ),
        ]
    }));
    assert_plane(
        &resolved(&result, "built"),
        [0.0, 0.0, 4.0],
        [0.0, 0.0, 1.0],
        [1.0, 0.0, 0.0],
    );
    let operation = review::design_operation(result.ir(), "built");
    let picks = &operation["value"]["element"]["value"]["inputs"][0]["reference"]["value"]["picks"]
        ["value"];
    assert_eq!(picks[0]["target"]["kind"], "principal");
    assert_eq!(picks[1]["target"]["kind"], "datum");
    review::validate(result);
}

#[test]
fn a_stored_sketch_frame_states_the_plane_of_unlisted_references() {
    let queries = json!([
        {"queryType": "CAP_FACE", "entityType": "FACE", "deterministicIds": ["unlisted-a"]},
        {"queryType": "CAP_FACE", "entityType": "FACE", "deterministicIds": ["unlisted-b"]}]);
    let stored = attachment([1.0, 2.0, 6.0], [0.0, 0.0, -1.0], [0.0, 1.0, 0.0]);
    let result = built("MID_PLANE", &queries, &json!({}), Some(&stored));
    assert_plane(
        &resolved(&result, "built"),
        [1.0, 2.0, 6.0],
        [0.0, 0.0, -1.0],
        [0.0, 1.0, 0.0],
    );
    review::validate(result);
    let result = built("MID_PLANE", &queries, &json!({}), None);
    assert!(resolved(&result, "built").is_null());
    assert!(charged(
        &result,
        OnshapeLossCode::PlaneFrameUnresolved,
        "absent from the state"
    ));
}

#[test]
fn an_offset_from_a_plane_of_assumed_sense_needs_a_stored_side() {
    let offset = json!({"btType": "BTMFeature-134", "featureId": "shifted", "name": "Shifted",
        "featureType": "cPlane", "parameters": [
            {"parameterId": "cplaneType", "value": "OFFSET"},
            {"parameterId": "entities", "queries": [{
                "queryString": "query=dummyQuery(id+\"built.planeOp\",EntityType.FACE);"}]},
            {"parameterId": "offset", "expression": "3 mm"}]});
    // The mid plane is at 6 mm with the assumed normal +z, so the offset plane is at 9 mm.
    for (height, proved) in [(Some(9.0), true), (Some(3.0), false), (None, false)] {
        let result = review::decode(&bundle(&parallel_faces(), |features| {
            let mut rows = vec![
                plane_row("MID_PLANE", &ids(&["lower", "upper"])),
                offset.clone(),
            ];
            if let Some(height) = height {
                let stored = attachment([0.0, 0.0, height], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]);
                rows.push(sketch_on("shifted", features, Some(&stored)));
            }
            rows
        }));
        if proved {
            assert_vector(&resolved(&result, "shifted")["origin"], [0.0, 0.0, 9.0]);
            assert!(charged(
                &result,
                OnshapeLossCode::PlaneAxisAssumed,
                "those of its support plane"
            ));
        } else {
            assert_eq!(
                review::design_operation(result.ir(), "shifted")["kind"],
                "unresolved"
            );
            assert!(charged(
                &result,
                OnshapeLossCode::PlaneNotSupported,
                "offset side"
            ));
        }
        review::validate(result);
    }
}

#[test]
fn a_one_sided_split_refuses_a_tool_plane_of_assumed_sense() {
    for both in [true, false] {
        let bytes = bundle(&parallel_faces(), |_| {
            vec![
                plane_row("MID_PLANE", &ids(&["lower", "upper"])),
                json!({"btType": "BTMFeature-134", "featureId": "cut", "name": "Cut",
                    "featureType": "splitPart", "parameters": [
                        {"parameterId": "splitType", "value": "PART"},
                        {"parameterId": "targets", "queries": [{"deterministicIds": ["body"]}]},
                        {"parameterId": "tool", "queries": [{
                            "queryString": "query=dummyQuery(id+\"built.planeOp\",EntityType.FACE);",
                            "deterministicIds": ["plane-sheet"]}]},
                        {"parameterId": "keepBothSides", "value": both},
                        {"parameterId": "keepFront", "value": true}]}),
            ]
        });
        // The plane changes no body, so the state before the split is the same.
        let bytes = review::members(&bytes, |members| {
            let folder = "partstudios/studio/bodydetails";
            let state = members[&format!("{folder}/2.json")].clone();
            members.insert(format!("{folder}/3.json"), state);
            members.insert(format!("{folder}/index.json"), b"[2,3]".to_vec());
        });
        let result = review::decode(&bytes);
        assert_eq!(
            review::design_operation(result.ir(), "cut")["kind"] == "split",
            both,
            "{:?}",
            result.report().losses
        );
        review::validate(result);
    }
}
