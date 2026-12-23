// SPDX-License-Identifier: Apache-2.0
//! Sketch constraints whose operand lies outside the sketch. The fixture sketch
//! lies on the Top plane and holds a rectangle from (0, 0) to (20, 10) mm.
use cadmpeg_core::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use crate::reader::id;
use crate::test_support::projection::{base_fixture, with_variables};
use crate::test_support::review::{decode, edit, validate, wire};

/// Decodes the fixture with `entities` added to its sketch, `constraints` as its
/// constraints, and one stored line, circle and vertex 5 mm above the sketch.
fn sketch(entities: &[Value], constraints: &Value) -> DecodeResult {
    let at = |x: f64, y: f64| json!({"x":x,"y":y,"z":0.005});
    decode(&edit(&base_fixture(), |path, value| {
        if path.ends_with("features.json") {
            let sketch = &mut value["features"][0];
            sketch["entities"]
                .as_array_mut()
                .unwrap()
                .extend(entities.iter().cloned());
            sketch["constraints"] = constraints.clone();
        } else if path.ends_with("bodydetails/0.json") {
            value["bodies"] = json!([
                {"id":"wires","type":"WIRE","faces":[],"vertices":[],"edges":[
                    {"id":"straight","vertices":[],
                        "curve":{"type":"LINE","origin":at(0.0, 0.01),"direction":{"x":1.0,"y":0.0,"z":0.0}},
                        "geometry":{"startPoint":at(0.0, 0.01),"midPoint":at(0.01, 0.01),"endPoint":at(0.02, 0.01)}},
                    {"id":"ring","vertices":[],
                        "curve":{"type":"CIRCLE","origin":at(0.03, 0.03),"normal":{"x":0.0,"y":0.0,"z":1.0},"radius":0.004},
                        "geometry":{"startPoint":at(0.034, 0.03),"midPoint":at(0.026, 0.03),"endPoint":at(0.034, 0.03)}},
                    {"id":"tilted","vertices":[],
                        "curve":{"type":"CIRCLE","origin":at(0.03, 0.03),"normal":{"x":1.0,"y":0.0,"z":0.0},"radius":0.004},
                        "geometry":{"startPoint":at(0.03, 0.034),"midPoint":at(0.03, 0.026),"endPoint":at(0.03, 0.034)}}
                ]},
                {"id":"spot","type":"POINT","faces":[],"edges":[],"vertices":[
                    {"id":"corner","point":at(0.02, 0.01)}]}
            ]);
        }
    }))
}

fn outside(parameter: &str, native: &str) -> Value {
    json!({"parameterId":parameter,"queries":[{"btType":"BTMIndividualQuery-138",
        "queryStatement":null,"queryString":"","deterministicIds":[native]}]})
}

fn local(parameter: &str, value: &str) -> Value {
    json!({"parameterId":parameter,"value":value})
}

fn row(kind: &str, name: &str, parameters: &[Value]) -> Value {
    json!({"constraintType":kind,"entityId":name,"parameters":parameters})
}

fn relation(result: &DecodeResult, name: &str) -> Value {
    let wire = wire(result);
    let rows = wire["design"]["sketch_constraints"].as_array().unwrap();
    rows.iter()
        .find(|row| row["id"] == id("constraint", &format!("drawn-profile/{name}")))
        .unwrap_or_else(|| panic!("{name}: {rows:?}"))["relation"]
        .clone()
}

fn entity(name: &str) -> Value {
    json!({"kind":"entity","value":id("entity", &format!("drawn-profile/{name}"))})
}

fn principal(name: &str) -> Value {
    json!({"kind":"principal","value":{"entity":name}})
}

/// The target of the one pick of a model operand.
fn target(operand: &Value) -> &Value {
    assert_eq!(operand["kind"], "model", "{operand}");
    let picks = operand["value"]["picks"]["value"].as_array().unwrap();
    assert_eq!(picks.len(), 1);
    &picks[0]["target"]
}

/// Requires the model operand to be the pick of the stored id `native`.
fn names(operand: &Value, native: &str) {
    assert_eq!(target(operand)["kind"], "native");
    assert_eq!(
        operand["value"]["picks"]["value"][0]["native"]["value"],
        json!({"kind":"text","value":native})
    );
}

fn losses(result: &DecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.to_string() == "onshape/sketch.constraint-not-supported")
        .map(|loss| loss.message.clone())
        .collect()
}

/// Requires the constraint `name` to stay native, with one loss that contains `reason`.
fn refused(result: &DecodeResult, name: &str, reason: &str) {
    assert_eq!(relation(result, name)["kind"], "native", "{name}");
    let losses = losses(result);
    assert!(
        losses.iter().any(|loss| loss.contains(reason)),
        "{reason}: {losses:?}"
    );
}

fn segment(name: &str, x: f64, y: f64, dx: f64, dy: f64) -> Value {
    json!({"btType":"BTMSketchCurveSegment-155","entityId":name,"startParam":0.0,"endParam":0.01,
        "geometry":{"btType":"BTCurveGeometryLine-117","pntX":x,"pntY":y,"dirX":dx,"dirY":dy}})
}

fn circle(name: &str, x: f64, y: f64, radius: f64) -> Value {
    json!({"btType":"BTMSketchCurve-4","entityId":name,
        "geometry":{"btType":"BTCurveGeometryCircle-115","xCenter":x,"yCenter":y,"radius":radius}})
}

#[test]
fn a_coincidence_with_a_default_plane_holds_a_point_or_a_line_on_it() {
    let result = sketch(
        &[],
        &json!([
            row(
                "COINCIDENT",
                "point",
                &[
                    outside("externalFirst", "JEC"),
                    local("localSecond", "line0.start")
                ]
            ),
            row(
                "COINCIDENT",
                "line",
                &[
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side0")
                ]
            ),
        ]),
    );
    let point = relation(&result, "point");
    assert_eq!(point["kind"], "coincident");
    assert_eq!(point["value"]["a"], entity("outline.side0.start"));
    assert_eq!(*target(&point["value"]["b"]), principal("yz_plane"));
    let line = relation(&result, "line");
    assert_eq!(line["kind"], "collinear");
    assert_eq!(line["value"]["a"], entity("outline.side0"));
    assert_eq!(*target(&line["value"]["b"]), principal("xz_plane"));
    assert_eq!(losses(&result), Vec::<String>::new());
    validate(result);
}

#[test]
fn a_coincidence_the_solved_sketch_does_not_meet_stays_native() {
    let result = sketch(
        &[],
        &json!([
            row(
                "COINCIDENT",
                "off-plane",
                &[
                    outside("externalFirst", "JEC"),
                    local("localSecond", "line0.end")
                ]
            ),
            row(
                "COINCIDENT",
                "crossing",
                &[
                    outside("externalFirst", "JEC"),
                    local("localSecond", "outline.side0")
                ]
            ),
            row(
                "COINCIDENT",
                "off-vertex",
                &[
                    local("localFirst", "line0.end"),
                    outside("externalSecond", "corner")
                ]
            ),
            row(
                "COINCIDENT",
                "parallel",
                &[
                    local("localFirst", "line0.end"),
                    outside("externalSecond", "JDC")
                ]
            ),
            row(
                "COINCIDENT",
                "absent",
                &[
                    local("localFirst", "line0.end"),
                    outside("externalSecond", "gone")
                ]
            ),
        ]),
    );
    for (name, reason) in [
        ("off-plane", "not at the Right plane"),
        ("crossing", "not at the Right plane"),
        ("off-vertex", "not at external reference corner"),
        ("parallel", "the Top plane is parallel to the sketch"),
        ("absent", "external reference gone does not identify"),
    ] {
        refused(&result, name, reason);
    }
    validate(result);
}

#[test]
fn a_coincidence_with_a_stored_edge_or_vertex_picks_it_with_its_geometry() {
    let result = sketch(
        &[json!({"btType":"BTMSketchPoint-158","entityId":"rim","x":0.03,"y":0.034})],
        &json!([
            row(
                "COINCIDENT",
                "vertex",
                &[
                    local("localFirst", "line1.end"),
                    outside("externalSecond", "corner")
                ]
            ),
            row(
                "COINCIDENT",
                "edge",
                &[
                    local("localFirst", "outline.side2"),
                    outside("externalSecond", "straight")
                ]
            ),
            row(
                "COINCIDENT",
                "circle",
                &[
                    local("localFirst", "rim"),
                    outside("externalSecond", "ring")
                ]
            ),
        ]),
    );
    for (name, kind, native) in [
        ("vertex", "coincident", "corner"),
        ("edge", "collinear", "straight"),
        ("circle", "coincident", "ring"),
    ] {
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], kind);
        names(&relation["value"]["b"], native);
    }
    let vertex = relation(&result, "vertex");
    let point = &vertex["value"]["b"]["value"]["picks"]["value"][0]["witness"]["point"];
    for (axis, expected) in [("x", 20.0), ("y", 10.0), ("z", 5.0)] {
        assert!((point[axis].as_f64().unwrap() - expected).abs() < 1e-9);
    }
    assert_eq!(losses(&result), Vec::<String>::new());
    validate(result);
}

#[test]
fn a_mirror_about_a_default_plane_or_a_stored_edge_is_symmetric() {
    let result = sketch(
        &[
            segment("right", 0.005, 0.03, 1.0, 0.0),
            segment("left", -0.005, 0.03, -1.0, 0.0),
            circle("near", 0.03, 0.004, 0.002),
            circle("far", 0.03, 0.016, 0.002),
        ],
        &json!([
            row(
                "MIRROR",
                "lines",
                &[
                    local("localFirst", "right"),
                    local("localSecond", "left"),
                    outside("externalMirror", "JEC")
                ]
            ),
            row(
                "MIRROR",
                "ends",
                &[
                    local("localFirst", "right.end"),
                    local("localSecond", "left.end"),
                    outside("externalMirror", "JEC")
                ]
            ),
            row(
                "MIRROR",
                "circles",
                &[
                    local("localFirst", "near"),
                    local("localSecond", "far"),
                    outside("externalMirror", "straight")
                ]
            ),
            row(
                "MIRROR",
                "wrong-axis",
                &[
                    local("localFirst", "right"),
                    local("localSecond", "left"),
                    outside("externalMirror", "JCC")
                ]
            ),
            row(
                "MIRROR",
                "wrong-pair",
                &[
                    local("localFirst", "right.end"),
                    local("localSecond", "left.start"),
                    outside("externalMirror", "JEC")
                ]
            ),
        ]),
    );
    for (name, a, b) in [
        ("lines", "right", "left"),
        ("ends", "right.end", "left.end"),
    ] {
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], "symmetric");
        assert_eq!(relation["value"]["a"], entity(a));
        assert_eq!(relation["value"]["b"], entity(b));
        assert_eq!(*target(&relation["value"]["about"]), principal("yz_plane"));
    }
    names(&relation(&result, "circles")["value"]["about"], "straight");
    refused(&result, "wrong-axis", "not symmetric about the Front plane");
    refused(&result, "wrong-pair", "not symmetric about the Right plane");
    validate(result);
}

fn dimension(kind: &str, name: &str, operands: [Value; 2], key: &str, value: &str) -> Value {
    let [first, second] = operands;
    row(
        kind,
        name,
        &[
            first,
            second,
            json!({"parameterId":"direction","value":"MINIMUM"}),
            json!({"parameterId":key,"expression":value}),
        ],
    )
}

#[test]
fn a_dimension_to_geometry_outside_the_sketch_holds_where_the_sketch_measures_it() {
    let directed = |name: &str, direction: &str, value: &str| {
        row(
            "DISTANCE",
            name,
            &[
                local("localFirst", "line1.end"),
                outside("externalSecond", "IB"),
                local("direction", direction),
                json!({"parameterId":"length","expression":value}),
            ],
        )
    };
    let result = sketch(
        &[],
        &json!([
            directed("across", "HORIZONTAL", "20 mm"),
            directed("up", "VERTICAL", "10 mm"),
            dimension(
                "DISTANCE",
                "to-plane",
                [
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side2")
                ],
                "length",
                "10 mm"
            ),
            dimension(
                "DISTANCE",
                "to-edge",
                [
                    outside("externalFirst", "straight"),
                    local("localSecond", "line0.start")
                ],
                "length",
                "10 mm"
            ),
            dimension(
                "CENTERLINE_DIMENSION",
                "width",
                [
                    local("localFirst", "line1.end"),
                    outside("externalSecond", "JEC")
                ],
                "length",
                "40 mm"
            ),
            dimension(
                "ANGLE",
                "square",
                [
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side1")
                ],
                "angle",
                "90 deg"
            ),
        ]),
    );
    let origin = json!({"kind":"frame","value":"origin"});
    for (name, along) in [("across", "horizontal"), ("up", "vertical")] {
        // The value is not negative, so the origin is the first operand.
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], "distance");
        assert_eq!(relation["value"]["a"], origin);
        assert_eq!(relation["value"]["b"], entity("outline.side1.end"));
        assert_eq!(relation["value"]["along"]["kind"], along);
        assert_eq!(
            relation["value"]["value"],
            json!({"kind":"parameter","value":id("parameter", &format!("drawn-profile/{name}"))})
        );
    }
    let plane = relation(&result, "to-plane");
    assert_eq!(*target(&plane["value"]["a"]), principal("xz_plane"));
    assert_eq!(plane["value"]["b"], entity("outline.side2"));
    names(&relation(&result, "to-edge")["value"]["a"], "straight");
    let width = relation(&result, "width");
    assert_eq!(width["value"]["doubled"], true);
    assert_eq!(width["value"]["a"], entity("outline.side1.end"));
    assert_eq!(*target(&width["value"]["b"]), principal("yz_plane"));
    assert_eq!(relation(&result, "square")["kind"], "angle");
    assert_eq!(losses(&result), Vec::<String>::new());
    validate(result);
}

#[test]
fn a_dimension_that_measures_another_value_stays_native() {
    let result = sketch(
        &[],
        &json!([
            dimension(
                "DISTANCE",
                "far",
                [
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side2")
                ],
                "length",
                "11 mm"
            ),
            dimension(
                "DISTANCE",
                "slanted",
                [
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side1")
                ],
                "length",
                "10 mm"
            ),
            dimension(
                "CENTERLINE_DIMENSION",
                "radius",
                [
                    local("localFirst", "line1.end"),
                    outside("externalSecond", "JEC")
                ],
                "length",
                "20 mm"
            ),
            dimension(
                "ANGLE",
                "skew",
                [
                    outside("externalFirst", "JCC"),
                    local("localSecond", "outline.side1")
                ],
                "angle",
                "80 deg"
            ),
            dimension(
                "DISTANCE",
                "ring",
                [
                    outside("externalFirst", "ring"),
                    local("localSecond", "line0.start")
                ],
                "length",
                "10 mm"
            ),
        ]),
    );
    for (name, reason) in [
        ("far", "to the Front plane, not the stated 11"),
        ("slanted", "a distance needs parallel lines"),
        ("radius", "to the Right plane, not the stated 20"),
        ("skew", "to the Front plane, not the stated 1.39"),
        ("ring", "a distance between a circle"),
    ] {
        refused(&result, name, reason);
    }
    validate(result);
}

/// The constraint `name` of `kind` between the sketch operand `value` and the
/// stored circle `ring`, of radius 4 mm about (30, 30) mm.
fn on_ring(kind: &str, name: &str, value: &str) -> Value {
    row(
        kind,
        name,
        &[
            local("localFirst", value),
            outside("externalSecond", "ring"),
        ],
    )
}

#[test]
fn a_curve_is_held_concentric_equal_and_tangent_to_an_outside_circle() {
    let result = sketch(
        &[
            circle("hole", 0.03, 0.03, 0.004),
            circle("touching", 0.036, 0.03, 0.002),
        ],
        &json!([
            on_ring("CONCENTRIC", "about", "hole.center"),
            on_ring("CONCENTRIC", "whole", "hole"),
            on_ring("EQUAL", "same", "hole"),
            row(
                "TANGENT",
                "touch",
                &[
                    outside("externalFirst", "ring"),
                    local("localSecond", "touching")
                ]
            ),
        ]),
    );
    for name in ["about", "whole"] {
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], "concentric");
        assert_eq!(relation["value"]["a"], entity("hole"));
        names(&relation["value"]["b"], "ring");
    }
    let same = relation(&result, "same");
    assert_eq!(same["kind"], "equal");
    assert_eq!(same["value"]["members"][0], entity("hole"));
    names(&same["value"]["members"][1], "ring");
    let touch = relation(&result, "touch");
    assert_eq!(touch["kind"], "tangent");
    assert_eq!(touch["value"]["a"], entity("touching"));
    names(&touch["value"]["b"], "ring");
    assert_eq!(losses(&result), Vec::<String>::new());
    validate(result);
}

#[test]
fn a_curve_that_the_outside_circle_does_not_hold_stays_native() {
    let result = sketch(
        &[
            circle("small", 0.03, 0.03, 0.003),
            circle("aside", 0.031, 0.03, 0.004),
        ],
        &json!([
            on_ring("CONCENTRIC", "moved", "aside"),
            on_ring("CONCENTRIC", "point", "line0.end"),
            on_ring("EQUAL", "smaller", "small"),
            on_ring("TANGENT", "nested", "small"),
            on_ring("TANGENT", "far", "outline.side0"),
            on_ring("EQUAL", "straight", "outline.side0"),
        ]),
    );
    for (name, reason) in [
        ("moved", "does not keep the CONCENTRIC constraint"),
        ("point", "only a sketch circle or arc can be concentric"),
        ("smaller", "does not keep the EQUAL constraint"),
        ("nested", "does not keep the TANGENT constraint"),
        ("far", "does not keep the TANGENT constraint"),
        ("straight", "the EQUAL constraint between these curves"),
    ] {
        refused(&result, name, reason);
    }
    validate(result);
}

#[test]
fn a_projected_entity_is_held_on_its_edge_and_vertex() {
    let projected = |name: &str, kind: &str, on: &str, operands: &[Value]| {
        let mut parameters = vec![local("projectionType", kind), local("localFirst", on)];
        parameters.extend_from_slice(operands);
        row("PROJECTED", name, &parameters)
    };
    let end = |vertex: &str, edge: &str| {
        [
            outside("externalVertex", vertex),
            outside("externalVertexEdge", edge),
        ]
    };
    let result = sketch(
        &[
            circle("hole", 0.03, 0.03, 0.004),
            circle("other-hole", 0.03, 0.03, 0.005),
        ],
        &json!([
            projected("end", "USE_END", "line1.end", &end("corner", "straight")),
            projected(
                "line",
                "USE",
                "outline.side2",
                &[outside("externalSecond", "straight")]
            ),
            projected(
                "circle",
                "USE",
                "hole",
                &[outside("externalSecond", "ring")]
            ),
            projected(
                "moved",
                "USE",
                "other-hole",
                &[outside("externalSecond", "ring")]
            ),
            projected(
                "moved-end",
                "USE_END",
                "line0.end",
                &end("corner", "straight")
            ),
            projected(
                "loose-end",
                "USE_END",
                "line1.end",
                &end("corner", "elsewhere")
            ),
            projected(
                "ellipse",
                "USE",
                "hole",
                &[outside("externalSecond", "tilted")]
            ),
        ]),
    );
    for (name, kind, native) in [
        ("end", "coincident", "corner"),
        ("line", "collinear", "straight"),
        ("circle", "concentric", "ring"),
    ] {
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], kind);
        names(&relation["value"]["b"], native);
    }
    let size = relation(&result, "circle-size");
    assert_eq!(size["kind"], "equal");
    assert_eq!(size["value"]["members"][0], entity("hole"));
    names(&size["value"]["members"][1], "ring");
    for (name, reason) in [
        ("moved", "not at external reference ring"),
        ("moved-end", "not at external reference corner"),
        (
            "ellipse",
            "external reference tilted: the circular edge is not parallel",
        ),
    ] {
        refused(&result, name, reason);
    }
    refused(&result, "loose-end", "is not projected into the sketch");
    validate(result);
}

#[test]
fn a_model_origin_away_from_the_sketch_origin_is_a_pick_of_the_principal_origin() {
    let bytes = edit(&base_fixture(), |path, value| {
        if path.ends_with("features.json") {
            let sketch = &mut value["features"][0];
            // The sketch origin lies 10 mm along +X from the model origin.
            sketch["plane"] = json!({"origin":{"x":0.01,"y":0.0,"z":0.0},
                "normal":{"x":0.0,"y":0.0,"z":1.0},"x":{"x":1.0,"y":0.0,"z":0.0}});
            sketch["entities"]
                .as_array_mut()
                .unwrap()
                .push(json!({"btType":"BTMSketchPoint-158","entityId":"home","x":-0.01,"y":0.0}));
            sketch["constraints"] = json!([
                row(
                    "COINCIDENT",
                    "held",
                    &[local("localFirst", "home"), outside("externalSecond", "IB")]
                ),
                row(
                    "VERTICAL",
                    "above",
                    &[local("localFirst", "home"), outside("externalSecond", "IB")]
                ),
                row(
                    "COINCIDENT",
                    "away",
                    &[
                        local("localFirst", "line0.start"),
                        outside("externalSecond", "IB")
                    ]
                ),
            ]);
        }
    });
    let result = decode(&bytes);
    for (name, kind) in [("held", "coincident"), ("above", "vertical")] {
        let relation = relation(&result, name);
        assert_eq!(relation["kind"], kind);
        assert_eq!(*target(&relation["value"]["b"]), principal("origin"));
    }
    refused(&result, "away", "not at the origin");
    validate(result);
}

#[test]
fn a_planar_face_normal_to_the_sketch_is_the_line_it_shows() {
    let bytes = edit(&base_fixture(), |path, value| {
        if path.ends_with("features.json") {
            value["features"][0]["constraints"] = json!([
                row(
                    "COINCIDENT",
                    "on-wall",
                    &[
                        outside("externalFirst", "wall"),
                        local("localSecond", "outline.side2")
                    ]
                ),
                dimension(
                    "DISTANCE",
                    "from-wall",
                    [
                        outside("externalFirst", "wall"),
                        local("localSecond", "outline.side0")
                    ],
                    "length",
                    "10 mm"
                ),
                row(
                    "COINCIDENT",
                    "off-wall",
                    &[
                        outside("externalFirst", "wall"),
                        local("localSecond", "outline.side0")
                    ]
                ),
                row(
                    "COINCIDENT",
                    "on-lid",
                    &[
                        outside("externalFirst", "lid"),
                        local("localSecond", "outline.side2")
                    ]
                ),
                row(
                    "COINCIDENT",
                    "on-slope",
                    &[
                        outside("externalFirst", "slope"),
                        local("localSecond", "outline.side2")
                    ]
                ),
                row(
                    "COINCIDENT",
                    "on-barrel",
                    &[
                        outside("externalFirst", "barrel"),
                        local("localSecond", "outline.side2")
                    ]
                ),
            ]);
        } else if path.ends_with("bodydetails/0.json") {
            let plane = |name: &str, x: f64, y: f64, z: f64| {
                json!({"id":name,"loops":[],"surface":{"type":"PLANE",
                    "origin":{"x":0.0,"y":0.01,"z":0.005},"normal":{"x":x,"y":y,"z":z}}})
            };
            value["bodies"] = json!([{"id":"block","type":"SOLID","edges":[],"vertices":[],"faces":[
                plane("wall", 0.0, 1.0, 0.0),
                plane("lid", 0.0, 0.0, 1.0),
                plane("slope", 0.0, 0.6, 0.8),
                {"id":"barrel","loops":[],"surface":{"type":"CYLINDER","radius":0.002,
                    "origin":{"x":0.0,"y":0.01,"z":0.0},"axis":{"x":1.0,"y":0.0,"z":0.0}}}
            ]}]);
        }
    });
    let result = decode(&bytes);
    let on = relation(&result, "on-wall");
    assert_eq!(on["kind"], "collinear");
    names(&on["value"]["b"], "wall");
    let witness = &on["value"]["b"]["value"]["picks"]["value"][0]["witness"];
    for (axis, at, normal) in [("x", 0.0, 0.0), ("y", 10.0, 1.0), ("z", 5.0, 0.0)] {
        assert!((witness["point"][axis].as_f64().unwrap() - at).abs() < 1e-9);
        assert!((witness["direction"][axis].as_f64().unwrap() - normal).abs() < 1e-9);
    }
    let from = relation(&result, "from-wall");
    assert_eq!(from["kind"], "distance");
    names(&from["value"]["a"], "wall");
    for (name, reason) in [
        ("off-wall", "not at external reference wall"),
        ("on-lid", "lid: the plane is not normal to the sketch"),
        ("on-slope", "slope: the plane is not normal to the sketch"),
        ("on-barrel", "barrel: the face is not planar"),
    ] {
        refused(&result, name, reason);
    }
    validate(result);
}

/// A query that stores `native` and the text of the creation it selects.
fn creation(native: &str, compressed: &str) -> Value {
    json!({"btType":"BTMIndividualQuery-138","deterministicIds":[native],
        "queryString":format!("query=qCompressed(1.0,\"{compressed}\",id);")})
}

fn plane_creation(native: &str, plane: &str) -> Value {
    let length = plane.len();
    creation(
        native,
        &format!("%B5$QueryM4Sa$entityTypeBa$EntityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdB2$IdA1S{length:x}.7${plane}planeOpS9$queryTypeS5$DUMMY"),
    )
}

/// `entity` is the length list and the characters of the sketch entity id.
fn wire_creation(native: &str, kind: &str, sketch: &str, entity: &str) -> Value {
    let length = sketch.len();
    creation(
        native,
        &format!("%B5$QueryM5Sa$entityTypeBa$EntityTypeS{:x}${kind}Sb$historyTypeS8$CREATIONSb$operationIdB2$IdA1S{length:x}.6${sketch}wireOpS9$queryTypeSd$SKETCH_ENTITYSe$sketchEntityIdS{entity}", kind.len()),
    )
}

#[test]
fn an_id_that_a_stored_query_names_is_a_construction_plane_or_a_sketch_entity() {
    let held = |name: &str, native: &str, on: &str| {
        row(
            "COINCIDENT",
            name,
            &[outside("externalFirst", native), local("localSecond", on)],
        )
    };
    // A plane at x = 20, a plane above the sketch, and a sketch on the Top
    // plane with a line from (30, 10) to (50, 10).
    let offset = |name: &str, from: &str, distance: &str| {
        json!({"featureId":name,"name":name,"featureType":"cPlane","parameters":[
            {"parameterId":"cplaneType","value":"OFFSET"},
            {"parameterId":"entities","queries":[{
                "btType":"BTMIndividualCreatedByQuery-137","featureId":from}]},
            {"parameterId":"offset","expression":distance}]})
    };
    let mut guides = Value::Null;
    let base = edit(&base_fixture(), |path, value| {
        if path.ends_with("features.json") {
            guides = value["features"][0].clone();
            let sketch = &mut value["features"][0];
            sketch["entities"]
                .as_array_mut()
                .unwrap()
                .push(json!({"btType":"BTMSketchPoint-158","entityId":"mark","x":0.03,"y":0.01}));
            sketch["constraints"] = json!([
                held("on-side", "side-id", "outline.side1"),
                dimension(
                    "DISTANCE",
                    "from-side",
                    [
                        outside("externalFirst", "side-id"),
                        local("localSecond", "outline.side3")
                    ],
                    "length",
                    "20 mm"
                ),
                held("on-rail", "rail-id", "outline.side2"),
                held("at-end", "end-id", "mark"),
                held("on-roof", "roof-id", "outline.side2"),
                held("torn", "torn-id", "outline.side2"),
                held("early", "early-id", "outline.side2"),
                held("unnamed", "unnamed-id", "outline.side2"),
            ]);
            value["features"][1]["parameters"]
                .as_array_mut()
                .unwrap()
                .push(json!({"parameterId":"named","queries":[
                    plane_creation("side-id", "side"),
                    plane_creation("roof-id", "roof"),
                    plane_creation("torn-id", "side"),
                    plane_creation("torn-id", "roof"),
                    wire_creation("rail-id", "EDGE", "guides", "4$rail"),
                    wire_creation("end-id", "VERTEX", "guides", "4.5$railstart"),
                    wire_creation("early-id", "EDGE", "absent", "4$rail")
                ]}));
        }
    });
    guides["featureId"] = json!("guides");
    guides["name"] = json!("guides");
    guides["entities"] = json!([segment("rail", 0.03, 0.01, 1.0, 0.0)]);
    guides["entities"][0]["endParam"] = json!(0.02);
    guides["entities"][0]["startPointId"] = json!("rail.start");
    guides["entities"][0]["endPointId"] = json!("rail.end");
    // Each feature before the sketch moves its rollback state down by one.
    let bytes = with_variables(
        &base,
        &[
            offset("side", "Right", "20 mm"),
            offset("roof", "Top", "20 mm"),
            guides,
        ],
        |_| {},
    );
    let result = decode(&bytes);
    for (name, side) in [("on-side", "b"), ("from-side", "a")] {
        let relation = relation(&result, name);
        assert_eq!(
            target(&relation["value"][side])["kind"],
            "feature",
            "{name}"
        );
        assert_eq!(
            target(&relation["value"][side])["value"],
            id("feature", "side")
        );
    }
    let rail = relation(&result, "on-rail");
    assert_eq!(rail["kind"], "collinear");
    assert_eq!(target(&rail["value"]["b"])["kind"], "sketch_entity");
    assert_eq!(
        target(&rail["value"]["b"])["value"],
        id("entity", "guides/rail")
    );
    let end = relation(&result, "at-end");
    assert_eq!(end["kind"], "coincident");
    names(&end["value"]["b"], "end-id");
    let point = &end["value"]["b"]["value"]["picks"]["value"][0]["witness"]["point"];
    for (axis, expected) in [("x", 30.0), ("y", 10.0), ("z", 0.0)] {
        assert!((point[axis].as_f64().unwrap() - expected).abs() < 1e-9);
    }
    for (name, reason) in [
        ("on-roof", "the plane is not normal to the sketch"),
        ("torn", "name external reference torn-id in two ways"),
        ("early", "has no solved geometry before this sketch"),
        ("unnamed", "no stored query names it"),
    ] {
        refused(&result, name, reason);
    }
    validate(result);
}
