// SPDX-License-Identifier: Apache-2.0
//! A revolve about a datum axis binds its sketch, axis, and operation.
//!
//! The recipe P02 files are CC0 SolidWorks parts: a rectangle sketched on the
//! XZ plane (x = 20..30, z = 0..40) and revolved about a datum axis along Z.
//! The revolve record carries no sketch reference of its own, and the datum
//! axis sits between the sketch and the revolve in the object stream.

use std::io::Cursor;
use std::path::Path;

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use serde_json::Value;

use crate::SldprtCodec;

const TURN: f64 = std::f64::consts::TAU;

fn decode_definitions(name: &str) -> (Value, Value) {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../corpus/sldprt/recipes")
        .join(name);
    let bytes =
        std::fs::read(&path).unwrap_or_else(|error| panic!("read {}: {error}", path.display()));
    let decoded = SldprtCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .expect("recipe decodes");
    let features = &decoded.ir().model.features;
    let named = |name: &str| {
        features
            .iter()
            .find(|feature| feature.name.as_deref() == Some(name))
            .unwrap_or_else(|| panic!("feature {name}"))
    };
    let revolve = serde_json::to_value(named("Revolve1").evaluation.definition())
        .expect("revolve definition serializes");
    let sketch = serde_json::to_value(named("Sketch1").evaluation.definition())
        .expect("sketch definition serializes");
    (revolve, sketch)
}

fn check(name: &str, angle: f64) {
    let (revolve, sketch) = decode_definitions(name);
    let operation = &revolve["value"]["value"];
    assert_eq!(operation["op"], "new_body", "{name}: operation");
    let construction = &operation["construction"];
    assert_eq!(construction["kind"], "resolved", "{name}: {construction}");
    let sketch_id = &sketch["value"]["value"]["sketch"]["sketch"];
    assert_eq!(
        construction["value"]["profile"]["value"], *sketch_id,
        "{name}: profile is Sketch1"
    );
    let axis = &construction["value"]["axis"];
    for (key, expected) in [("x", 0.0), ("y", 0.0), ("z", 0.0)] {
        assert_eq!(
            axis["origin"][key].as_f64(),
            Some(expected),
            "{name}: origin"
        );
    }
    let direction: Vec<f64> = ["x", "y", "z"]
        .iter()
        .map(|key| axis["direction"][*key].as_f64().expect("direction"))
        .collect();
    assert_eq!(direction, [0.0, 0.0, -1.0], "{name}: axis direction");
    let turn = construction["value"]["extent"]["termination"]["angle"]
        .as_f64()
        .expect("angle");
    assert!((turn - angle).abs() < 1e-9, "{name}: angle {turn}");
}

#[test]
fn p02_full_turn_binds_sketch_datum_axis_and_new_body() {
    check("solidworks-2023_P02a.sldprt", TURN);
    check("solidworks-2024_P02a.sldprt", TURN);
}

#[test]
fn p02_three_quarter_turn_keeps_its_decoded_angle() {
    check("solidworks-2023_P02b.sldprt", 0.75 * TURN);
    check("solidworks-2024_P02b.sldprt", 0.75 * TURN);
}
