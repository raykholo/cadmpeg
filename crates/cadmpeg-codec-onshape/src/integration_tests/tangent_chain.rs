// SPDX-License-Identifier: Apache-2.0
//! Tangent propagation of a dress-up step over the edges of its input state.
use super::bundle::{changed, read};
use crate::test_support::fixture;
use cadmpeg_core::json;

#[test]
fn a_ring_without_vertices_does_not_refuse_a_tangent_fillet() {
    for closed in [true, false] {
        let bytes = changed(&fixture("plate-fillet"), |path, value| {
            if path.ends_with("features.json") {
                value["features"][2]["parameters"]
                    .as_array_mut()
                    .unwrap()
                    .push(json!({"parameterId":"tangentPropagation","value":true}));
            }
            if path.ends_with("bodydetails/2.json") {
                let body = &mut value["bodies"][0];
                body["vertices"] = json!([{"id":"bottom-vertex"},{"id":"top-vertex"}]);
                let edge = &mut body["edges"][0];
                edge["vertices"] = json!(["bottom-vertex", "top-vertex"]);
                edge["geometry"]["startVector"] = json!({"z":1.0});
                edge["geometry"]["endVector"] = json!({"z":1.0});
                let end = if closed { 0.02 } else { 0.03 };
                body["edges"].as_array_mut().unwrap().push(json!({
                    "id":"ring","vertices":[],"curve":{"type":"OTHER"},
                    "geometry":{"startPoint":{"x":0.02},"endPoint":{"x":end}}
                }));
            }
        });
        let (_, report) = read(&bytes).unwrap();
        let refused = report
            .losses()
            .iter()
            .any(|loss| loss.detail.contains("tangent propagation needs"));
        assert_eq!(refused, !closed, "{:?}", report.losses());
    }
}
