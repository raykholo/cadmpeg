// SPDX-License-Identifier: Apache-2.0
use crate::reader::id;
use crate::test_support::{projection::changed, review};
use cadmpeg_core::json;

fn check(
    first: &str,
    second: Option<&str>,
    expected: Option<(&str, Option<&str>)>,
    construction: bool,
) {
    for kind in ["HORIZONTAL", "VERTICAL"] {
        let bytes = changed(|response| {
            let sketch = &mut response["features"][0];
            sketch["entities"][0]["isConstruction"] = json!(construction);
            sketch["entities"].as_array_mut().unwrap().extend([
                json!({"btType":"BTMSketchPoint-158","entityId":"p","x":0.03,"y":0.03}),
                json!({"btType":"BTMSketchPoint-158","entityId":"q","x":0.04,"y":0.03}),
                json!({"btType":"BTMSketchCurve-4","entityId":"circle","centerId":"circle.center",
                    "geometry":{"btType":"BTCurveGeometryCircle-115","radius":0.002,"xCenter":0.05,"yCenter":0.05}}),
                json!({"btType":"BTMSketchCurveSegment-155","entityId":"arc","centerId":"arc.center",
                    "startParam":0.0,"endParam":1.0,
                    "geometry":{"btType":"BTCurveGeometryCircle-115","radius":0.002,"xCenter":0.06,"yCenter":0.05}})
            ]);
            let mut parameters = vec![json!({"parameterId":"localFirst","value":first})];
            if let Some(second) = second {
                parameters.push(json!({"parameterId":"localSecond","value":second}));
            }
            sketch["constraints"] =
                json!([{"constraintType":kind,"entityId":"aligned","parameters":parameters}]);
        });
        let result = review::decode(&bytes);
        let wire = review::wire(&result);
        let row = wire["design"]["sketch_constraints"]
            .as_array()
            .unwrap()
            .iter()
            .find(|row| row["id"] == id("constraint", "drawn-profile/aligned"))
            .unwrap();
        if let Some((first, second)) = expected {
            let operand = |name: &str| json!({"kind":"entity","value":id("entity", &format!("drawn-profile/{name}"))});
            assert_eq!(row["relation"]["kind"], kind.to_lowercase());
            assert_eq!(row["relation"]["value"]["a"], operand(first));
            if let Some(second) = second {
                assert_eq!(row["relation"]["value"]["b"], operand(second));
            } else {
                assert!(row["relation"]["value"]
                    .get("b")
                    .is_none_or(|v| v.is_null()));
            }
        } else {
            assert_eq!(row["relation"]["kind"], "native");
            assert!(result
                .report()
                .losses
                .iter()
                .any(|note| note.code.to_string() == "onshape/sketch.constraint-not-supported"));
        }
        review::validate(result);
    }
}

#[test]
fn one_line() {
    check("outline.side0", None, Some(("outline.side0", None)), false);
}
#[test]
fn two_points() {
    check("p", Some("q"), Some(("p", Some("q"))), false);
}
#[test]
fn line_and_point() {
    check("outline.side0", Some("p"), None, false);
}
#[test]
fn two_lines() {
    check("outline.side0", Some("outline.side1"), None, false);
}
#[test]
fn point_and_endpoint() {
    check(
        "p",
        Some("line0.start"),
        Some(("p", Some("outline.side0.start"))),
        false,
    );
    check(
        "p",
        Some("line0.end"),
        Some(("p", Some("outline.side0.end"))),
        false,
    );
}
#[test]
fn curve_center() {
    check(
        "p",
        Some("circle.center"),
        Some(("p", Some("circle.center"))),
        false,
    );
    check(
        "p",
        Some("arc.center"),
        Some(("p", Some("arc.center"))),
        false,
    );
}
#[test]
fn construction_line() {
    check("outline.side0", None, Some(("outline.side0", None)), true);
}
#[test]
fn one_point() {
    check("p", None, None, false);
}
