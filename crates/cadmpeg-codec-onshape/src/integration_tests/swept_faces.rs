// SPDX-License-Identifier: Apache-2.0
//! Face queries without a deterministic id that name the sketch curve of a swept face.
#![allow(clippy::indexing_slicing)]
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

use super::bundle::changed;
use crate::loss::OnshapeLossCode;
use crate::test_support::fixture;
use crate::test_support::regions::query_string;
use crate::test_support::review::{decode, design_operation, validate};

/// A level or upright face at `origin`, in millimetres.
fn flat(id: &str, origin: [f64; 3], normal: [f64; 3]) -> Value {
    let [x, y, z] = origin.map(|part| part / 1000.0);
    let [nx, ny, nz] = normal;
    json!({"id":id,"orientation":true,"loops":[],"surface":{"type":"PLANE",
        "origin":{"x":x,"y":y,"z":z},"normal":{"x":nx,"y":ny,"z":nz}}})
}

/// The plate with a shell that removes the face that the plate extrude swept from `curve`.
fn shelled(curve: &str, operation: &str, faces: &[Value]) -> cadmpeg_ir::codec::DecodeResult {
    shelled_from(curve, operation, "extrude", faces)
}

/// `shelled` with a plate feature of the type `kind`.
fn shelled_from(
    curve: &str,
    operation: &str,
    kind: &str,
    faces: &[Value],
) -> cadmpeg_ir::codec::DecodeResult {
    let query = json!({"entityType":"FACE","historyType":"CREATION","queryType":"SWEPT_FACE",
        "operationId":[operation],"disambiguationData":[{
            "disambiguationType":"ORIGINAL_DEPENDENCY","originals":[{"entityType":"EDGE",
                "historyType":"CREATION","queryType":"SKETCH_ENTITY",
                "operationId":["Base sketch.wireOp"],"sketchEntityId":curve}]}]});
    decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["faces"] = json!(faces);
        }
        if path.ends_with("features.json") {
            value["features"][1]["featureType"] = json!(kind);
            value["features"][2] = json!({"btType":"BTMFeature-134","featureId":"Wall",
                "featureType":"shell","name":"Wall","parameters":[
                    {"parameterId":"entities","queries":[{"btType":"BTMIndividualQuery-138",
                        "deterministicIds":[],"queryString":query_string(&query)}]},
                    {"parameterId":"thickness","expression":"2 mm"}]});
        }
    }))
}

/// The plane of a second sketch on a region of the base sketch, and the plane of the base sketch.
/// A sketch that the model does not hold gives null.
fn on_region(suppressed: bool) -> [Value; 2] {
    let region = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":["Base sketch.imprint"]});
    let result = decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("features.json") {
            let features = value["features"].as_array_mut().unwrap();
            let mut second = features[0].clone();
            features[0]["suppressed"] = json!(suppressed);
            second["featureId"] = json!("Second sketch");
            second["name"] = json!("Second sketch");
            for parameter in second["parameters"].as_array_mut().unwrap() {
                if parameter["parameterId"] == "sketchPlane" {
                    parameter["queries"] = json!([{"btType":"BTMIndividualQuery-138",
                        "deterministicIds":["region"],"queryString":query_string(&region)}]);
                }
            }
            features.push(second);
            let count = features.len();
            value["rollbackIndex"] = json!(count);
        }
    }));
    ["Second sketch", "Base sketch"].map(|name| {
        let owner = crate::reader::id("feature", name);
        let sketches = &result.ir().design.sketches;
        let sketch = sketches
            .iter()
            .find(|sketch| sketch.owner.as_str() == owner);
        sketch.map_or(Value::Null, |sketch| json::to_value(&sketch.plane).unwrap())
    })
}

#[test]
fn a_sketch_on_a_region_lies_on_the_plane_of_its_host() {
    let [second, base] = on_region(false);
    assert!(base.is_object(), "{base}");
    assert_eq!(second, base);
    let [second, base] = on_region(true);
    assert!(base.is_object(), "{base}");
    assert_ne!(second, base);
}

#[test]
fn a_sketch_curve_selects_the_face_that_it_sweeps_to() {
    let top = flat("top", [0.0, 0.0, 2.0], [0.0, 0.0, 1.0]);
    let bottom = flat("bottom", [0.0, 0.0, 0.0], [0.0, 0.0, -1.0]);
    let front = flat("front", [7.0, 0.0, 1.0], [0.0, -1.0, 0.0]);
    let right = flat("right", [20.0, 3.0, 1.0], [1.0, 0.0, 0.0]);
    let twin = flat("twin", [2.0, 0.0, 1.0], [0.0, 1.0, 0.0]);
    let whole = [top.clone(), bottom.clone(), front.clone(), right.clone()];
    let cases: [(&str, &str, &[Value], Option<&str>); 5] = [
        ("line0", "Plate.opExtrude", &whole, Some("front")),
        ("line1", "Plate.opExtrude", &whole, Some("right")),
        // No face lies over the curve, two do, or the named feature is no revolve.
        ("line2", "Plate.opExtrude", &whole, None),
        ("line0", "Plate.opExtrude", &[front, twin, bottom], None),
        ("line0", "Plate.opRevolve", &whole, None),
    ];
    for (curve, operation, faces, expected) in cases {
        let result = shelled(curve, operation, faces);
        let losses = &result.report().losses;
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::SweptFaceAssumed.matches(loss));
        assert_eq!(
            charged,
            expected.is_some(),
            "{curve} {operation}: {losses:?}"
        );
        let wall = design_operation(result.ir(), "Wall");
        let picks = &wall["value"]["removed"]["picks"]["value"];
        assert_eq!(
            picks[0]["native"]["value"]["value"].as_str(),
            expected,
            "{curve} {operation}: {wall}"
        );
        validate(result);
    }
}

// A revolve turns the sketch curves out of the sketch plane, so its faces stand upright on it too.
#[test]
fn a_revolve_sweeps_a_curve_to_an_upright_face() {
    for (normal, expected) in [([0.0, -1.0, 0.0], true), ([0.0, -0.8, 0.6], false)] {
        let faces = [flat("front", [7.0, 0.0, 0.0], normal)];
        let result = shelled_from("line0", "Plate.opRevolve", "revolve", &faces);
        let losses = &result.report().losses;
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::SweptFaceAssumed.matches(loss));
        assert_eq!(charged, expected, "{normal:?}: {losses:?}");
    }
}

#[test]
fn a_round_face_through_the_ends_of_a_line_is_not_its_swept_face() {
    // A cylinder about (10, 5) mm through the two ends of the lower side of the plate.
    let round = json!({"id":"round","orientation":true,"loops":[],"surface":{"type":"CYLINDER",
        "origin":{"x":0.01,"y":0.005,"z":0.0},"axis":{"x":0.0,"y":0.0,"z":1.0},
        "radius":10.0_f64.hypot(5.0) / 1000.0}});
    let result = shelled("line0", "Plate.opExtrude", &[round]);
    let losses = &result.report().losses;
    assert!(
        !losses
            .iter()
            .any(|loss| OnshapeLossCode::SweptFaceAssumed.matches(loss)),
        "{losses:?}"
    );
    validate(result);
}

/// A compressed query of a cap, and of the pieces or the union of body faces, is a face profile.
#[test]
fn a_compressed_query_of_a_body_face_gives_an_extrude_its_face_profile() {
    let cap = json!({"entityType":"FACE","historyType":"CREATION","queryType":"CAP_FACE",
        "operationId":["Plate.opExtrude"]});
    let derived = |kind: &str, source: Value| {
        json!({"entityType":"FACE","historyType":"CREATION","queryType":kind,
            "operationId":["Plate.boolean.opBoolean"],"derivedFrom":source})
    };
    let region = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":["Plate.imprint"]});
    for (query, is_face) in [
        (cap.clone(), true),
        (derived("SPLIT", cap.clone()), true),
        (derived("MERGE", json!([cap.clone(), cap])), true),
        (derived("COPY", region), false),
    ] {
        let bytes = super::source_operands::body_face_extrude("PLANE", "profile-face", true);
        let bytes = crate::test_support::review::edit(&bytes, |path, document| {
            if path.ends_with("/features.json") {
                let picked = crate::test_support::review::parameter(
                    &mut document["features"][2],
                    "entities",
                );
                super::projection::replace_query(&mut picked["queries"][0], &query);
            }
        });
        let result = decode(&bytes);
        let operation = design_operation(result.ir(), "Face cut");
        let losses = &result.report().losses;
        assert_eq!(
            operation["kind"] == "extrude",
            is_face,
            "{query}: {losses:?}"
        );
        if is_face {
            let profile = operation["value"]["profile"].to_string();
            assert!(profile.contains("profile-face"), "{query}: {profile}");
            validate(result);
        }
    }
}

/// An extrude that picks a body face beside a sketch takes both, where they face one way.
#[test]
fn a_body_face_beside_a_sketch_gives_an_extrude_both_profiles() {
    let cap = json!({"entityType":"FACE","historyType":"CREATION","queryType":"CAP_FACE",
        "operationId":["Plate.opExtrude"]});
    for (up, reason) in [(1.0, None), (-1.0, Some("do not face the same way"))] {
        let bytes = super::source_operands::body_face_extrude("PLANE", "profile-face", false);
        let bytes = crate::test_support::review::edit(&bytes, |path, document| {
            if path.ends_with("/features.json") {
                let picked = crate::test_support::review::parameter(
                    &mut document["features"][2],
                    "entities",
                );
                super::projection::replace_query(&mut picked["queries"][0], &cap);
                picked["queries"].as_array_mut().unwrap().push(json!({
                    "btType":"BTMIndividualSketchRegionQuery-140","featureId":"Base sketch"}));
            }
            if path.ends_with("bodydetails/2.json") {
                document["bodies"][0]["faces"][0]["surface"]["normal"]["z"] = json!(up);
            }
        });
        let result = decode(&bytes);
        let operation = design_operation(result.ir(), "Face cut");
        let losses = &result.report().losses;
        if let Some(reason) = reason {
            assert_ne!(operation["kind"], "extrude", "{losses:?}");
            assert!(
                losses.iter().any(|loss| loss.message.contains(reason)),
                "{losses:?}"
            );
            continue;
        }
        assert_eq!(operation["kind"], "extrude", "{losses:?}");
        let picks = operation["value"]["profile"]["picks"]["value"]
            .as_array()
            .unwrap();
        let kinds: Vec<&Value> = picks.iter().map(|pick| &pick["target"]["kind"]).collect();
        assert_eq!(kinds, ["sketch", "native"], "{operation}");
        assert_eq!(picks[1]["native"]["value"]["value"], "profile-face");
        assert!(!picks[1]["witness"].is_null(), "{operation}");
        validate(result);
    }
}

/// The plate as a loft, with a shell that removes the loft end at the section `sketch`.
fn lofted(sketch: &str, operation: &str, faces: &[Value]) -> cadmpeg_ir::codec::DecodeResult {
    let query = json!({"entityType":"FACE","historyType":"CREATION","queryType":"CAP_FACE",
        "operationId":[operation],"disambiguationData":[{
            "disambiguationType":"ORIGINAL_DEPENDENCY","originals":[{"entityType":"FACE",
                "historyType":"CREATION","queryType":"IMPRINT",
                "operationId":[format!("{sketch}.imprint")]}]}]});
    decode(&changed(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("bodydetails/2.json") {
            value["bodies"][0]["faces"] = json!(faces);
        }
        if path.ends_with("features.json") {
            let section = json!({"parameters":[{"parameterId":"sheetProfileEntities","queries":[
                {"btType":"BTMIndividualSketchRegionQuery-140","featureId":"Base sketch"}]}]});
            value["features"][1]["featureType"] = json!("loft");
            value["features"][1]["parameters"] = json!([
                {"parameterId":"bodyType","value":"SOLID"},
                {"parameterId":"operationType","value":"NEW"},
                {"parameterId":"sheetProfilesArray","items":[section.clone(), section]}]);
            value["features"][2] = json!({"btType":"BTMFeature-134","featureId":"Wall",
                "featureType":"shell","name":"Wall","parameters":[
                    {"parameterId":"entities","queries":[{"btType":"BTMIndividualQuery-138",
                        "deterministicIds":[],"queryString":query_string(&query)}]},
                    {"parameterId":"thickness","expression":"2 mm"}]});
        }
    }))
}

#[test]
fn a_loft_section_selects_the_end_face_in_its_plane() {
    let top = flat("top", [0.0, 0.0, 2.0], [0.0, 0.0, 1.0]);
    let bottom = flat("bottom", [5.0, 3.0, 0.0], [0.0, 0.0, -1.0]);
    let twin = flat("twin", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0]);
    let side = flat("side", [0.0, 0.0, 0.0], [1.0, 0.0, 0.0]);
    let whole = [top.clone(), bottom.clone(), side.clone()];
    let cases: [(&str, &str, &[Value], Option<&str>); 5] = [
        ("Base sketch", "Plate.opLoft", &whole, Some("bottom")),
        // Two faces or none lie in the plane, or the query names no loft or no sketch.
        ("Base sketch", "Plate.opLoft", &[bottom, twin], None),
        ("Base sketch", "Plate.opLoft", &[top, side], None),
        ("Base sketch", "Plate.opExtrude", &whole, None),
        ("Absent", "Plate.opLoft", &whole, None),
    ];
    for (sketch, operation, faces, expected) in cases {
        let result = lofted(sketch, operation, faces);
        let losses = &result.report().losses;
        let charged = losses
            .iter()
            .any(|loss| OnshapeLossCode::SweptFaceAssumed.matches(loss));
        assert_eq!(
            charged,
            expected.is_some(),
            "{sketch} {operation}: {losses:?}"
        );
        let wall = design_operation(result.ir(), "Wall");
        let picks = &wall["value"]["removed"]["picks"]["value"];
        assert_eq!(
            picks[0]["native"]["value"]["value"].as_str(),
            expected,
            "{sketch} {operation}: {wall}"
        );
        validate(result);
    }
}
