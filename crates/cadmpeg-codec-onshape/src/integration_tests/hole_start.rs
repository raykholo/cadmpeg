// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use serde_json::Value;

use super::source_operands::{parameter_loss, part_studio, rows, unstated};
use crate::test_support::review::{decode, design_operation, members, validate};

fn metres(x: f64, y: f64) -> Value {
    json!({"x":x / 1000.0,"y":y / 1000.0,"z":0.0})
}

/// The bodydetails of one solid with one face in the plane `z = 0`: the
/// rectangle from `(0, 0)` to `(30, 10)` millimetres, with a circular hole of
/// radius 2 about `bore` when stated. `forward` states the face normal `+z`.
fn hole_floor(bore: Option<[f64; 2]>, forward: bool) -> Value {
    let corners = [[0.0, 0.0], [30.0, 0.0], [30.0, 10.0], [0.0, 10.0]];
    let mut edges = Vec::new();
    let mut outer = Vec::new();
    for (index, [x, y]) in corners.into_iter().enumerate() {
        let [next_x, next_y] = corners[(index + 1) % corners.len()];
        let id = format!("side{index}");
        outer.push(json!({"edgeId":id}));
        edges.push(json!({"id":id,
            "curve":{"type":"LINE","origin":metres(x, y),
                "direction":{"x":(next_x - x).signum() * f64::from(next_x != x),
                    "y":(next_y - y).signum() * f64::from(next_y != y),"z":0.0}},
            "geometry":{"startPoint":metres(x, y),"endPoint":metres(next_x, next_y),
                "midPoint":metres(x.midpoint(next_x), y.midpoint(next_y))}}));
    }
    let mut loops = vec![json!({"coedges":outer})];
    if let Some([x, y]) = bore {
        loops.push(json!({"coedges":[{"edgeId":"rim"}]}));
        edges.push(json!({"id":"rim",
            "curve":{"type":"CIRCLE","origin":metres(x, y),
                "normal":{"x":0.0,"y":0.0,"z":1.0},"radius":0.002},
            "geometry":{"startPoint":metres(x + 2.0, y),"endPoint":metres(x + 2.0, y),
                "midPoint":metres(x - 2.0, y)}}));
    }
    json!({"bodies":[{"id":"plate","type":"SOLID","edges":edges,"faces":[
        {"id":"floor","orientation":forward,"loops":loops,
            "surface":{"type":"PLANE","origin":metres(0.0, 0.0),
                "normal":{"x":0.0,"y":0.0,"z":1.0}}}]}]})
}

/// The `hole-forms` fixture with `added` rows on the feature at `ordinal` and,
/// when stated, `floor` as the input of that feature.
fn hole_start_studio(ordinal: usize, added: &[Value], floor: Option<&Value>) -> Vec<u8> {
    let bytes = part_studio("hole-forms", |document| {
        rows(&mut document["features"][ordinal]).extend(added.iter().cloned());
    });
    let Some(floor) = floor else {
        return bytes;
    };
    members(&bytes, |members| {
        members.insert(
            "partstudios/studio/bodydetails/index.json".into(),
            cadmpeg_core::serde_erase::json::to_vec(&json!([ordinal])).unwrap(),
        );
        members.insert(
            format!("partstudios/studio/bodydetails/{ordinal}.json"),
            cadmpeg_core::serde_erase::json::to_vec(floor).unwrap(),
        );
    })
}

#[test]
fn a_sketch_hole_start_on_a_face_in_the_sketch_plane_is_read() {
    let older = json!({"parameterId":"startFromSketch","value":true});
    let newer = json!({"parameterId":"startStyle","value":"SKETCH"});
    // The blind tapped hole at (25, 5) and the through hole at (5, 5).
    for (ordinal, name) in [(5, "Tapped"), (3, "Counterbore")] {
        for added in [
            vec![older.clone()],
            vec![newer.clone()],
            vec![older.clone(), newer.clone()],
        ] {
            let floor = hole_floor(Some([15.0, 5.0]), true);
            let result = decode(&hole_start_studio(ordinal, &added, Some(&floor)));
            let operation = design_operation(result.ir(), name);
            assert_eq!(operation["kind"], "hole");
            assert!(operation["value"].get("start").is_none());
            assert!(!parameter_loss(&result, "startStyle", name));
            assert!(!parameter_loss(&result, "startFromSketch", name));
            assert!(!unstated(&result, name));
            validate(result);
        }
    }
}

#[test]
fn an_unproven_sketch_hole_start_names_the_missing_proof() {
    let outside = "a hole position is not inside a face in the sketch plane";
    for (floor, why) in [
        (None, "no rollback response states the input of the hole"),
        (Some(hole_floor(Some([25.0, 5.0]), true)), outside),
        (
            Some(hole_floor(None, false)),
            "the face at a hole position does not face against the drilling direction",
        ),
    ] {
        for (key, value) in [
            ("startStyle", json!("SKETCH")),
            ("startFromSketch", json!(true)),
        ] {
            let added = [json!({"parameterId":key,"value":value})];
            let result = decode(&hole_start_studio(5, &added, floor.as_ref()));
            assert_eq!(design_operation(result.ir(), "Tapped")["kind"], "hole");
            let message = format!(
                "parameter {key} uses the sketch plane as the hole depth reference, and {why}; subject: Tapped"
            );
            assert!(
                result
                    .report()
                    .losses
                    .iter()
                    .any(|loss| loss.message == message),
                "{message}: {:#?}",
                result.report().losses
            );
            assert!(unstated(&result, "Tapped"));
            validate(result);
        }
    }
}

/// Moves the stored points of `state` to the height `z` in millimetres.
fn raise(state: &mut Value, z: f64) {
    match state {
        Value::Array(rows) => rows.iter_mut().for_each(|row| raise(row, z)),
        Value::Object(fields) => {
            for (key, value) in fields {
                if ["origin", "startPoint", "midPoint", "endPoint"].contains(&key.as_str()) {
                    value["z"] = json!(z / 1000.0);
                } else {
                    raise(value, z);
                }
            }
        }
        _ => {}
    }
}

#[test]
fn a_sketch_hole_start_is_not_proven_on_an_assumed_in_plane_frame() {
    let bytes = part_studio("hole-forms", |document| {
        let features = document["features"].as_array_mut().unwrap();
        features[5]["parameters"]
            .as_array_mut()
            .unwrap()
            .push(json!({"parameterId":"startStyle","value":"SKETCH"}));
        // A sketch on a construction plane without a stored attachment matrix.
        features[2]["parameters"][0]["queries"] = json!([{
            "btType":"BTMIndividualCreatedByQuery-137","featureId":"Raised"}]);
        features.insert(
            2,
            json!({"btType":"BTMFeature-134","featureId":"Raised","name":"Raised",
                "featureType":"cPlane","parameters":[
                    {"parameterId":"cplaneType","value":"OFFSET"},
                    {"parameterId":"entities","queries":[{
                        "btType":"BTMIndividualCreatedByQuery-137","featureId":"Top"}]},
                    {"parameterId":"offset","expression":"7 mm"},
                    {"parameterId":"oppositeDirection","value":false}]}),
        );
        if let Some(index) = document.get_mut("rollbackIndex") {
            *index = json!(index.as_u64().unwrap() + 1);
        }
    });
    let mut floor = hole_floor(None, true);
    raise(&mut floor, 7.0);
    let bytes = members(&bytes, |members| {
        members.insert(
            "partstudios/studio/bodydetails/index.json".into(),
            cadmpeg_core::serde_erase::json::to_vec(&json!([6])).unwrap(),
        );
        members.insert(
            "partstudios/studio/bodydetails/6.json".into(),
            cadmpeg_core::serde_erase::json::to_vec(&floor).unwrap(),
        );
    });
    let result = decode(&bytes);
    let message = "parameter startStyle uses the sketch plane as the hole depth reference, and the sketch has an assumed in-plane frame, which does not place the hole positions; subject: Tapped";
    assert!(
        result
            .report()
            .losses
            .iter()
            .any(|loss| loss.message == message),
        "{:#?}",
        result.report().losses
    );
    assert!(unstated(&result, "Tapped"));
    validate(result);
}

#[test]
fn start_style_decides_a_hole_start_that_the_older_row_contradicts() {
    for (style, older) in [("PART", true), ("SKETCH", false)] {
        let added = [
            json!({"parameterId":"startStyle","value":style}),
            json!({"parameterId":"startFromSketch","value":older}),
        ];
        let floor = hole_floor(None, true);
        let result = decode(&hole_start_studio(5, &added, Some(&floor)));
        assert!(!parameter_loss(&result, "startStyle", "Tapped"));
        assert!(parameter_loss(&result, "startFromSketch", "Tapped"));
        assert!(unstated(&result, "Tapped"));
        validate(result);
    }
    let added = [json!({"parameterId":"startFromSketch","value":false})];
    let result = decode(&hole_start_studio(5, &added, None));
    assert!(!parameter_loss(&result, "startFromSketch", "Tapped"));
    assert!(!unstated(&result, "Tapped"));
    validate(result);
}

#[test]
fn the_tapped_depth_dialog_row_is_read_on_a_tapped_hole_only() {
    for value in [false, true] {
        let added = [json!({"parameterId":"showTappedDepth","value":value})];
        for (ordinal, name, charged) in [(5, "Tapped", false), (3, "Counterbore", value)] {
            let result = decode(&hole_start_studio(ordinal, &added, None));
            assert_eq!(
                parameter_loss(&result, "showTappedDepth", name),
                charged,
                "{name} {value}"
            );
            assert_eq!(unstated(&result, name), charged);
            validate(result);
        }
    }
}
