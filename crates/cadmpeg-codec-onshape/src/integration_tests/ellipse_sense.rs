// SPDX-License-Identifier: Apache-2.0
//! The sense of an elliptical arc that the feature record states.
use cadmpeg_core::json;
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::scalar::PositiveLength;

use crate::test_support::projection::base_fixture;
use crate::test_support::review::{decode, edit, validate};

/// Both senses that a record states give one arc, from its start parameter to
/// its end parameter counterclockwise, with either radius along the axis and
/// over more than half a turn.
#[test]
fn an_elliptical_arc_runs_counterclockwise_whatever_its_record_states() {
    let (first, last) = (0.4_f64, 4.4_f64);
    for [along, across] in [[6.0, 2.0], [2.0, 6.0]] {
        for clockwise in [false, true] {
            let bytes = edit(&base_fixture(), |path, value| {
                if !path.ends_with("features.json") {
                    return;
                }
                let sketch = &mut value["features"][0];
                sketch["entities"].as_array_mut().unwrap().push(json!({
                    "btType":"BTMSketchCurveSegment-155","entityId":"oval",
                    "startParam":first,"endParam":last,
                    "geometry":{"btType":"BTCurveGeometryEllipse-1189",
                        "xCenter":0.05,"yCenter":0.04,"xDir":0.0,"yDir":1.0,
                        "radius":along / 1000.0,"minorRadius":across / 1000.0,
                        "clockwise":clockwise}}));
            });
            let result = decode(&bytes);
            let (radii, range) = result
                .ir()
                .design
                .sketch_entities
                .iter()
                .find_map(|entity| match &entity.definition {
                    EntityDefinition::Free(PlanarCurve::Ellipse {
                        radii,
                        range: Some(range),
                        ..
                    }) => Some((
                        radii.map(PositiveLength::get),
                        [range[0].get(), range[1].get()],
                    )),
                    _ => None,
                })
                .unwrap();
            assert_eq!(radii, [6.0, 2.0]);
            let shift = if along < across {
                std::f64::consts::FRAC_PI_2
            } else {
                0.0
            };
            assert_eq!(range, [first - shift, last - shift]);
            let charged = result
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code.to_string() == "onshape/sketch.ellipse-sense-assumed")
                .count();
            assert_eq!(charged, usize::from(clockwise));
            validate(result);
        }
    }
}
