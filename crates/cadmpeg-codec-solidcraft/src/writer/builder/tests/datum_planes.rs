// SPDX-License-Identifier: Apache-2.0
//! Datum planes that several inputs fix, and the planes that stay fixed.
//!
//! Each frame here is calculated from the geometry of the form. Evaluation
//! runs when `solidcraft-cli` is present.

use super::*;
use crate::loss::SolidcraftLossCode;
use cadmpeg_ir::design::construction::{AnyConstruction, AxisValue};
use cadmpeg_ir::design::names::Generator;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, FiniteReal};
use std::collections::BTreeSet;
use std::f64::consts::{FRAC_PI_2, FRAC_PI_6};

fn unit(x: f64, y: f64, z: f64) -> UnitVector3 {
    UnitVector3::normalized(Vector3::new(x, y, z)).unwrap()
}

fn principal(entity: PrincipalEntity) -> PickTarget {
    PickTarget::Principal {
        entity,
        container: None,
    }
}

fn entity(key: &str) -> PickTarget {
    PickTarget::SketchEntity(design::entity_id(key))
}

fn length(value: f64) -> ScalarDimension {
    ScalarDimension::Length(Dimension::Literal(Length::new(value).unwrap()))
}

fn turn(value: f64) -> ScalarDimension {
    ScalarDimension::Angle(Dimension::Literal(Angle::new(value).unwrap()))
}

fn whole(relation: Relation, target: PickTarget) -> ConstructionInput {
    plane_input(relation, target, None, None)
}

fn on(subject: Subject, mut input: ConstructionInput) -> ConstructionInput {
    input.role.as_mut().unwrap().subject = subject;
    input
}

fn witnessed(mut input: ConstructionInput, witness: Witness) -> ConstructionInput {
    let Some(InputReference::Picks(selection)) = &mut input.reference else {
        panic!("pick");
    };
    let Picks::Named(picks) = &selection.picks else {
        panic!("picks");
    };
    let mut picks = picks.clone().into_vec();
    picks[0].witness = Some(witness);
    selection.picks = Picks::Named(Members::new(picks).unwrap());
    input
}

/// An input on the line that `inputs` fix.
fn built_axis(
    subject: Subject,
    relation: Relation,
    inputs: Vec<ConstructionInput>,
    resolved: Option<AxisValue>,
) -> ConstructionInput {
    ConstructionInput {
        role: Some(InputRole { subject, relation }),
        reference: Some(InputReference::Built(Box::new(AnyConstruction::Axis(
            Construction {
                inputs,
                after: Vec::new(),
                solution: None,
                mode: None,
                resolved,
                resolved_in: BTreeMap::new(),
            },
        )))),
        value: None,
        reversed: None,
    }
}

fn axis_value(origin: [f64; 3], direction: UnitVector3) -> AxisValue {
    AxisValue {
        origin: point3(origin[0], origin[1], origin[2]),
        direction,
    }
}

fn push_named_plane(
    ir: &mut CadIr,
    key: &str,
    inputs: Vec<ConstructionInput>,
    resolved: PlaneValue,
) {
    design::push_feature(
        ir,
        key,
        FeatureOperation::Datum(Box::new(Datum {
            element: DatumElement::Plane(constructed_plane(inputs, Some(resolved))),
            link: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
        })),
    );
}

fn written(ir: &CadIr) -> (Value, Vec<LossNote>) {
    let (output, _, imported, _, losses) = document(ir, Encoding::Json, None).unwrap();
    assert!(!imported);
    (output, losses)
}

/// The written `Plane` of a model where it follows its parents.
fn followed(ir: &CadIr) -> Value {
    let (output, losses) = written(ir);
    assert!(losses.is_empty(), "{losses:?}");
    feature(&output, "Plane")["plane"].clone()
}

/// The reason why `Plane` is written fixed at `resolved`.
fn frozen(ir: &CadIr, resolved: &PlaneValue) -> String {
    let (output, losses) = written(ir);
    let plane = &feature(&output, "Plane")["plane"];
    let origin = resolved.origin.get();
    assert_eq!(plane["type"], "custom");
    assert_eq!(
        plane["plane"]["origin"],
        json!([origin.x, origin.y, origin.z])
    );
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}");
    };
    assert_eq!(loss.code, SolidcraftLossCode::WriterDatumPlaneFrozen.kind());
    loss.message.clone()
}

fn vector(direction: UnitVector3) -> [f64; 3] {
    let direction = Vector3::from(direction);
    [direction.x, direction.y, direction.z]
}

/// Evaluate `ir` with a 2 by 3 by 1 block on `Plane`, and compare the box of
/// the block with the box that the resolved plane gives.
fn stands(name: &str, mut ir: CadIr, resolved: &PlaneValue) {
    let z_axis = resolved.normal;
    let y_axis =
        UnitVector3::normalized(Vector3::from(z_axis).cross(Vector3::from(resolved.x_axis)))
            .unwrap();
    design::push_sketch(
        &mut ir,
        "Probe",
        FrameValue {
            origin: resolved.origin,
            x_axis: resolved.x_axis,
            y_axis,
            z_axis,
        },
        design::polygon(&[[0.0, 0.0], [2.0, 0.0], [2.0, 3.0], [0.0, 3.0]]),
    );
    let sketch = ir
        .design
        .sketches
        .iter_mut()
        .find(|sketch| sketch.id == design::sketch_id("Probe"))
        .unwrap();
    let SketchPlane::Placed(plane) = &mut sketch.plane else {
        panic!("plane");
    };
    plane.inputs = vec![whole(
        Relation::Coincident,
        PickTarget::Datum {
            feature: design::feature_id("Plane"),
            part: None,
        },
    )];
    design::push_extrusion(&mut ir, "ProbeBlock", "Probe", Boolean::NewBody, 1.0);
    let (output, _) = written(&ir);
    assert_eq!(feature(&output, "Probe")["plane"]["type"], "construction");
    let Some(report) = eval_cli(name, &output) else {
        return;
    };
    let origin = resolved.origin.get();
    let origin = [origin.x, origin.y, origin.z];
    let axes = [vector(resolved.x_axis), vector(y_axis), vector(z_axis)];
    let body = report["bodies"].as_array().unwrap().last().unwrap();
    for part in 0..3 {
        let runs = [2.0, 3.0, 1.0]
            .iter()
            .zip(axes)
            .map(|(size, axis)| size * axis[part]);
        let low = origin[part] + runs.clone().map(|run| run.min(0.0)).sum::<f64>();
        let high = origin[part] + runs.map(|run| run.max(0.0)).sum::<f64>();
        for (end, expected) in [("min", low), ("max", high)] {
            let actual = body["bbox"][end][part].as_f64().unwrap();
            assert!(
                (actual - expected).abs() < 1.0e-3,
                "{name} {end} {part}: {actual} for {expected}"
            );
        }
    }
}

#[test]
fn a_parallel_plane_takes_the_directed_x_axis() {
    let model = |x_axis: UnitVector3, origin: [f64; 3], directed_by: PrincipalEntity| {
        let mut ir = design::cube();
        let gap = design::push_length::<Length>(&mut ir, "Plane", "gap", 5.0);
        let resolved = plane_value(origin, UnitVector3::Z_AXIS, x_axis);
        push_named_plane(
            &mut ir,
            "Plane",
            vec![
                plane_input(
                    Relation::Offset,
                    principal(PrincipalEntity::XyPlane),
                    Some(ScalarDimension::Length(gap)),
                    None,
                ),
                on(
                    Subject::XAxis,
                    whole(Relation::Parallel, principal(directed_by)),
                ),
            ],
            resolved.clone(),
        );
        (ir, resolved)
    };
    let offset =
        json!({"type": "offset", "base": {"type": "origin", "name": "XY"}, "distance": "gap"});

    let (ir, resolved) = model(UnitVector3::X_AXIS, [0.0, 0.0, 5.0], PrincipalEntity::XAxis);
    assert_eq!(followed(&ir), offset);
    stands("datum-x-same", ir, &resolved);

    let (ir, resolved) = model(
        unit(-1.0, 0.0, 0.0),
        [0.0, 0.0, 5.0],
        PrincipalEntity::XAxis,
    );
    assert_eq!(
        followed(&ir),
        json!({
            "type": "flipped",
            "base": {"type": "flipped", "base": offset},
            "about_y": true
        })
    );
    stands("datum-x-half-turn", ir, &resolved);

    let (ir, resolved) = model(UnitVector3::Y_AXIS, [1.0, 2.0, 5.0], PrincipalEntity::YAxis);
    assert_eq!(
        followed(&ir),
        json!({
            "type": "placed",
            "origin": ["1 mm", "2 mm", "gap"],
            "x_dir": [0.0, 1.0, 0.0],
            "y_dir": [-1.0, 0.0, 0.0]
        })
    );
    stands("datum-x-placed", ir, &resolved);
}

#[test]
fn an_x_axis_that_follows_no_parent_is_reported() {
    let mut ir = design::cube();
    design::push_sketch(
        &mut ir,
        "Lines",
        design::frame(UnitVector3::Z_AXIS),
        vec![design::line([0.0, 0.0], [-4.0, 0.0])],
    );
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            plane_input(
                Relation::Offset,
                principal(PrincipalEntity::XyPlane),
                Some(length(5.0)),
                None,
            ),
            on(Subject::XAxis, whole(Relation::Parallel, entity("Lines-0"))),
        ],
        plane_value([0.0, 0.0, 5.0], UnitVector3::Z_AXIS, unit(-1.0, 0.0, 0.0)),
    );
    let (output, losses) = written(&ir);
    assert_eq!(feature(&output, "Plane")["plane"]["type"], "flipped");
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}");
    };
    assert_eq!(
        loss.code,
        SolidcraftLossCode::WriterDatumPlaneXAxisUnfollowed.kind()
    );
    assert!(loss.message.contains("sketch entity"), "{}", loss.message);
}

/// The XY plane turned by `angle` about the line through (0, `y`, `z`) along
/// +X, with the origin that the turn gives the point (0, 0, `z`).
fn turned_about_x(y: f64, z: f64, angle: f64) -> PlaneValue {
    let (sin, cos) = angle.sin_cos();
    plane_value(
        [0.0, y - y * cos, z - y * sin],
        unit(0.0, -sin, cos),
        UnitVector3::X_AXIS,
    )
}

#[test]
fn an_angled_plane_turns_about_a_fixed_line() {
    let mut ir = design::cube();
    let resolved = turned_about_x(0.0, 0.0, FRAC_PI_6);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            whole(Relation::Coincident, principal(PrincipalEntity::XAxis)),
            plane_input(
                Relation::Angle,
                principal(PrincipalEntity::XyPlane),
                Some(turn(FRAC_PI_6)),
                None,
            ),
        ],
        resolved.clone(),
    );
    assert_eq!(
        followed(&ir),
        json!({
            "type": "at_angle",
            "base": {"type": "origin", "name": "XY"},
            "axis_origin": [0.0, 0.0, 0.0],
            "axis_dir": [1.0, 0.0, 0.0],
            "angle": format!("{FRAC_PI_6} rad")
        })
    );
    stands("datum-angle-fixed", ir, &resolved);
}

#[test]
fn an_angled_plane_turns_about_the_line_of_two_planes() {
    let datum = || PickTarget::Datum {
        feature: design::feature_id("Side"),
        part: None,
    };
    // The two orders of the parents give the same line.
    for swapped in [false, true] {
        let mut ir = design::cube();
        let at = design::push_length::<Length>(&mut ir, "Side", "at", 4.0);
        push_named_plane(
            &mut ir,
            "Side",
            vec![plane_input(
                Relation::Offset,
                principal(PrincipalEntity::XzPlane),
                Some(ScalarDimension::Length(at)),
                None,
            )],
            plane_value([0.0, 4.0, 0.0], UnitVector3::Y_AXIS, UnitVector3::X_AXIS),
        );
        let mut parents = vec![
            whole(Relation::Coincident, datum()),
            whole(Relation::Coincident, principal(PrincipalEntity::XyPlane)),
        ];
        if swapped {
            parents.reverse();
        }
        let resolved = turned_about_x(4.0, 0.0, FRAC_PI_6);
        push_named_plane(
            &mut ir,
            "Plane",
            vec![
                built_axis(
                    Subject::Whole,
                    Relation::Coincident,
                    parents,
                    Some(axis_value([7.0, 4.0, 0.0], UnitVector3::X_AXIS)),
                ),
                plane_input(
                    Relation::Angle,
                    principal(PrincipalEntity::XyPlane),
                    Some(turn(FRAC_PI_6)),
                    None,
                ),
            ],
            resolved.clone(),
        );
        let (output, losses) = written(&ir);
        assert!(losses.is_empty(), "{losses:?}");
        assert_eq!(names_of(&output), ["Side", "Plane axis", "Plane"]);
        let side = &feature(&output, "Side")["id"];
        let axis = feature(&output, "Plane axis");
        assert_eq!(axis["type"], "construction_axis");
        assert_eq!(
            axis["def"],
            json!({
                "type": "two_planes",
                "a": {"type": "plane", "plane": {"type": "construction", "feature": side}},
                "b": {"type": "plane", "plane": {"type": "origin", "name": "XY"}}
            })
        );
        let plane = &feature(&output, "Plane")["plane"];
        assert_eq!(
            plane["line"],
            json!({"type": "axis", "feature": axis["id"]})
        );
        assert_eq!(plane["angle"], format!("{FRAC_PI_6} rad"));
        let ids: BTreeSet<_> = output["features"]
            .as_array()
            .unwrap()
            .iter()
            .map(|feature| feature["id"].as_u64().unwrap())
            .collect();
        assert_eq!(ids.len(), 3);
        stands("datum-angle-planes", ir, &resolved);
    }
}

#[test]
fn a_construction_axis_moves_the_rollback_marker() {
    use cadmpeg_ir::design::container::{Container, Rollback};
    let mut ir = design::cube();
    push_named_plane(
        &mut ir,
        "Side",
        vec![plane_input(
            Relation::Offset,
            principal(PrincipalEntity::XzPlane),
            Some(length(4.0)),
            None,
        )],
        plane_value([0.0, 4.0, 0.0], UnitVector3::Y_AXIS, UnitVector3::X_AXIS),
    );
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            built_axis(
                Subject::Whole,
                Relation::Coincident,
                vec![
                    whole(
                        Relation::Coincident,
                        PickTarget::Datum {
                            feature: design::feature_id("Side"),
                            part: None,
                        },
                    ),
                    whole(Relation::Coincident, principal(PrincipalEntity::XyPlane)),
                ],
                None,
            ),
            plane_input(
                Relation::Angle,
                principal(PrincipalEntity::XyPlane),
                Some(turn(FRAC_PI_6)),
                None,
            ),
        ],
        turned_about_x(4.0, 0.0, FRAC_PI_6),
    );
    push_named_plane(
        &mut ir,
        "Last",
        vec![whole(
            Relation::Coincident,
            principal(PrincipalEntity::XyPlane),
        )],
        plane_value([0.0, 0.0, 0.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS),
    );
    let root = ir.design.scopes[0].roots[0].clone();
    let Some(Container::Ordered { rollback, .. }) = ir
        .design
        .containers
        .iter_mut()
        .find(|container| container.id() == &root)
    else {
        panic!("ordered root");
    };
    *rollback = Some(Rollback::Before(Member::Feature(design::feature_id(
        "Last",
    ))));
    let (output, _) = written(&ir);
    assert_eq!(names_of(&output), ["Side", "Plane axis", "Plane", "Last"]);
    assert_eq!(output["marker"], 3);
}

#[test]
fn an_angled_plane_follows_a_sketch_line_in_the_solidcraft_direction() {
    // The line runs towards -X. SolidCraft turns about +X, so the angle
    // changes sign.
    let mut ir = design::cube();
    design::push_sketch(
        &mut ir,
        "Lines",
        design::frame(UnitVector3::Z_AXIS),
        vec![design::line([5.0, 0.0], [0.0, 0.0])],
    );
    let resolved = turned_about_x(0.0, 0.0, -FRAC_PI_6);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            whole(Relation::Coincident, entity("Lines-0")),
            plane_input(
                Relation::Angle,
                principal(PrincipalEntity::XyPlane),
                Some(turn(FRAC_PI_6)),
                None,
            ),
        ],
        resolved.clone(),
    );
    let (output, losses) = written(&ir);
    assert!(losses.is_empty(), "{losses:?}");
    let sketch = feature(&output, "Lines");
    let plane = &feature(&output, "Plane")["plane"];
    assert_eq!(
        plane["line"],
        json!({
            "type": "sketch_curve",
            "sketch": sketch["id"],
            "curve": sketch["sketch"]["curves"][0]["id"]
        })
    );
    assert_eq!(plane["angle"], format!("-({FRAC_PI_6} rad)"));
    assert_eq!(plane["axis_dir"], json!([1.0, 0.0, 0.0]));
    stands("datum-angle-sketch", ir, &resolved);
}

/// A 10 mm block on the XY plane from the origin.
fn block() -> CadIr {
    let mut ir = design::cube();
    design::push_sketch(
        &mut ir,
        "Sketch1",
        design::frame(UnitVector3::Z_AXIS),
        design::polygon(&[[0.0, 0.0], [10.0, 0.0], [10.0, 10.0], [0.0, 10.0]]),
    );
    design::push_extrusion(&mut ir, "Extrude1", "Sketch1", Boolean::NewBody, 10.0);
    ir
}

fn block_face(role: GenerationRole, generator: Option<&str>) -> TopoName {
    TopoName::Generated {
        kind: NameKind::Face,
        feature: design::feature_id("Extrude1"),
        role: Some(role),
        generator: generator.map(|key| Generator::SketchEntity(design::entity_id(key))),
        index: None,
    }
}

fn top() -> TopoName {
    block_face(GenerationRole::End, None)
}

fn side(key: &str) -> TopoName {
    block_face(GenerationRole::Side, Some(key))
}

#[test]
fn an_angled_plane_follows_a_named_edge_and_face() {
    let mut ir = block();
    let edge = PickTarget::Entity(TopoName::Bounded {
        faces: BTreeSet::from([top(), side("Sketch1-0")]),
        ends: BTreeSet::new(),
        index: None,
    });
    let resolved = turned_about_x(0.0, 10.0, FRAC_PI_6);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            witnessed(
                whole(Relation::Coincident, edge),
                Witness {
                    endpoints: Some([point3(0.0, 0.0, 10.0), point3(10.0, 0.0, 10.0)]),
                    ..Witness::default()
                },
            ),
            witnessed(
                plane_input(
                    Relation::Angle,
                    PickTarget::Entity(top()),
                    Some(turn(FRAC_PI_6)),
                    None,
                ),
                witness_at([5.0, 5.0, 10.0]),
            ),
        ],
        resolved.clone(),
    );
    let (output, losses) = written(&ir);
    assert!(losses.is_empty(), "{losses:?}");
    let body = &feature(&output, "Extrude1")["id"];
    let curve = feature(&output, "Sketch1")["sketch"]["curves"][0]["id"]
        .as_str()
        .unwrap();
    let plane = &feature(&output, "Plane")["plane"];
    assert_eq!(plane["type"], "at_angle");
    assert_eq!(plane["base"]["type"], "face");
    assert_eq!(plane["base"]["name"], format!("F{body}:top"));
    assert_eq!(
        plane["line"],
        json!({
            "type": "edge",
            "at": [5.0, 0.0, 10.0],
            "name": format!("F{body}:side:{curve}|F{body}:top")
        })
    );
    stands("datum-angle-edge", ir, &resolved);
}

#[test]
fn a_parallel_plane_passes_through_a_sketch_point() {
    let mut ir = design::cube();
    // The v axis of the XZ plane is -Z.
    design::push_sketch(
        &mut ir,
        "Points",
        design::frame(UnitVector3::Y_AXIS),
        vec![cadmpeg_ir::design::ops::sketch::PlanarCurve::Point(
            design::point(3.0, -7.0),
        )],
    );
    let resolved = plane_value([0.0, 0.0, 7.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            whole(Relation::Parallel, principal(PrincipalEntity::XyPlane)),
            whole(Relation::Coincident, entity("Points-0")),
        ],
        resolved.clone(),
    );
    let (output, losses) = written(&ir);
    assert!(losses.is_empty(), "{losses:?}");
    let sketch = feature(&output, "Points");
    let point = sketch["sketch"]["points"]
        .as_array()
        .unwrap()
        .iter()
        .find(|point| point["pos"] == json!([3.0, -7.0]))
        .unwrap();
    assert_eq!(
        feature(&output, "Plane")["plane"],
        json!({
            "type": "through_point",
            "base": {"type": "origin", "name": "XY"},
            "point": {"type": "sketch_point", "sketch": sketch["id"], "point": point["id"]}
        })
    );
    stands("datum-through-sketch-point", ir, &resolved);
}

#[test]
fn a_parallel_plane_passes_through_a_named_vertex() {
    let mut ir = block();
    let corner = PickTarget::Entity(TopoName::Meeting {
        faces: BTreeSet::from([top(), side("Sketch1-0"), side("Sketch1-3")]),
        index: None,
    });
    let resolved = plane_value([0.0, 0.0, 10.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            whole(Relation::Parallel, principal(PrincipalEntity::XyPlane)),
            witnessed(
                whole(Relation::Coincident, corner),
                witness_at([0.0, 0.0, 10.0]),
            ),
        ],
        resolved.clone(),
    );
    let plane = followed(&ir);
    assert_eq!(plane["type"], "through_point");
    assert_eq!(plane["point"]["type"], "vertex");
    assert_eq!(plane["point"]["at"], json!([0.0, 0.0, 10.0]));
    let edges: Vec<_> = plane["point"]["edges"]
        .as_array()
        .unwrap()
        .iter()
        .map(|edge| edge.as_str().unwrap())
        .collect();
    assert_eq!(edges.len(), 3);
    assert!(edges.windows(2).all(|pair| pair[0] < pair[1]), "{edges:?}");
    assert_eq!(edges.iter().filter(|edge| edge.contains(":top")).count(), 2);
    stands("datum-through-vertex", ir, &resolved);
}

#[test]
fn a_plane_through_three_points_keeps_their_order() {
    for normal in [unit(0.0, -1.0, 0.0), UnitVector3::Y_AXIS] {
        let mut ir = design::cube();
        design::push_sketch(
            &mut ir,
            "Points",
            design::frame(UnitVector3::Y_AXIS),
            vec![
                cadmpeg_ir::design::ops::sketch::PlanarCurve::Point(design::point(4.0, 0.0)),
                cadmpeg_ir::design::ops::sketch::PlanarCurve::Point(design::point(0.0, -6.0)),
            ],
        );
        let origin = || whole(Relation::Coincident, principal(PrincipalEntity::Origin));
        let along = || whole(Relation::Coincident, entity("Points-0"));
        let resolved = plane_value([0.0, 0.0, 0.0], normal, UnitVector3::X_AXIS);
        push_named_plane(
            &mut ir,
            "Plane",
            vec![
                origin(),
                along(),
                whole(Relation::Coincident, entity("Points-1")),
                on(Subject::Origin, origin()),
                built_axis(
                    Subject::XAxis,
                    Relation::Parallel,
                    vec![origin(), along()],
                    None,
                ),
            ],
            resolved.clone(),
        );
        let mut plane = followed(&ir);
        // (4, 0, 0) by (0, 0, 6) is along -Y.
        if normal == UnitVector3::Y_AXIS {
            assert_eq!(plane["type"], "flipped");
            plane = plane["base"].clone();
        }
        assert_eq!(plane["type"], "three_points");
        assert_eq!(plane["a"], json!({"type": "point", "p": [0.0, 0.0, 0.0]}));
        assert_eq!(plane["b"]["type"], "sketch_point");
        assert_eq!(plane["c"]["type"], "sketch_point");
        assert_ne!(plane["b"]["point"], plane["c"]["point"]);
        stands("datum-three-points", ir, &resolved);
    }
}

#[test]
fn a_plane_is_square_to_each_end_of_a_sketch_arc() {
    // A quarter arc about the origin, from (5, 0) to (0, 5). At its start a
    // plane faces against the arc.
    for (ratio, at_start, origin, normal, x_axis) in [
        (
            1.0,
            false,
            [0.0, 5.0, 0.0],
            unit(-1.0, 0.0, 0.0),
            unit(0.0, -1.0, 0.0),
        ),
        (
            0.0,
            true,
            [5.0, 0.0, 0.0],
            unit(0.0, -1.0, 0.0),
            unit(-1.0, 0.0, 0.0),
        ),
    ] {
        let mut ir = design::cube();
        design::push_sketch(
            &mut ir,
            "Path",
            design::frame(UnitVector3::Z_AXIS),
            vec![design::arc([0.0, 0.0], 5.0, 0.0, FRAC_PI_2)],
        );
        let at = || {
            plane_input(
                Relation::AtParameter,
                entity("Path-0"),
                Some(ScalarDimension::Ratio(Dimension::Literal(
                    FiniteReal::new(ratio).unwrap(),
                ))),
                None,
            )
        };
        let resolved = plane_value(origin, normal, x_axis);
        push_named_plane(
            &mut ir,
            "Plane",
            vec![
                at(),
                plane_input(
                    Relation::Perpendicular,
                    entity("Path-0"),
                    None,
                    at_start.then_some(true),
                ),
                on(Subject::Origin, at()),
            ],
            resolved.clone(),
        );
        let (output, losses) = written(&ir);
        assert!(losses.is_empty(), "{losses:?}");
        let sketch = feature(&output, "Path");
        let mut plane = feature(&output, "Plane")["plane"].clone();
        if at_start {
            assert_eq!(plane["type"], "flipped");
            plane = plane["base"].clone();
        }
        assert_eq!(
            plane,
            json!({
                "type": "along_path",
                "path": {
                    "type": "sketch_curve",
                    "sketch": sketch["id"],
                    "curve": sketch["sketch"]["curves"][0]["id"]
                },
                "t": format!("{ratio}")
            })
        );
        stands("datum-along-arc", ir, &resolved);
    }
}

#[test]
fn a_coincident_plane_follows_a_named_face_with_a_position() {
    let resolved = plane_value([0.0, 0.0, 10.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS);
    let on_top = || whole(Relation::Coincident, PickTarget::Entity(top()));

    let mut ir = block();
    push_named_plane(
        &mut ir,
        "Plane",
        vec![witnessed(on_top(), witness_at([5.0, 5.0, 10.0]))],
        resolved.clone(),
    );
    let plane = followed(&ir);
    assert_eq!(plane["type"], "face");
    assert_eq!(plane["anchor"]["target"]["certificate"]["kind"], "lineage");
    stands("datum-on-face", ir, &resolved);

    let mut ir = block();
    push_named_plane(&mut ir, "Plane", vec![on_top()], resolved.clone());
    let reason = frozen(&ir, &resolved);
    assert!(reason.contains("states no position"), "{reason}");
}

#[test]
fn a_plane_that_its_inputs_put_elsewhere_is_written_fixed() {
    let xy = || principal(PrincipalEntity::XyPlane);
    let angled = |angle: f64| {
        vec![
            whole(Relation::Coincident, principal(PrincipalEntity::XAxis)),
            plane_input(Relation::Angle, xy(), Some(turn(angle)), None),
        ]
    };
    for (inputs, resolved, reason) in [
        (
            vec![plane_input(
                Relation::Offset,
                xy(),
                Some(length(10.0)),
                None,
            )],
            plane_value([0.0, 0.0, 12.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS),
            "resolved origin",
        ),
        (
            angled(FRAC_PI_6),
            turned_about_x(0.0, 0.0, -FRAC_PI_6),
            "resolved normal",
        ),
        (
            angled(FRAC_PI_6),
            {
                let mut moved = turned_about_x(0.0, 0.0, FRAC_PI_6);
                moved.origin = point3(0.0, 0.0, 3.0);
                moved
            },
            "resolved origin",
        ),
    ] {
        let mut ir = design::cube();
        push_named_plane(&mut ir, "Plane", inputs, resolved.clone());
        let message = frozen(&ir, &resolved);
        assert!(message.contains(reason), "{message}");
    }
}

#[test]
fn a_fixed_plane_names_the_kind_of_the_missing_pick() {
    let native = || PickTarget::Native { within: None };
    let resolved = turned_about_x(0.0, 0.0, FRAC_PI_6);
    let edge = Witness {
        endpoints: Some([point3(0.0, 0.0, 0.0), point3(1.0, 0.0, 0.0)]),
        ..Witness::default()
    };
    for (inputs, kind) in [
        (
            vec![
                witnessed(whole(Relation::Coincident, native()), edge),
                plane_input(
                    Relation::Angle,
                    principal(PrincipalEntity::XyPlane),
                    Some(turn(FRAC_PI_6)),
                    None,
                ),
            ],
            "source edge",
        ),
        (
            vec![
                whole(Relation::Parallel, principal(PrincipalEntity::XyPlane)),
                witnessed(
                    whole(Relation::Coincident, native()),
                    witness_at([0.0, 0.0, 0.0]),
                ),
            ],
            "source point",
        ),
    ] {
        let mut ir = design::cube();
        push_named_plane(&mut ir, "Plane", inputs, resolved.clone());
        let message = frozen(&ir, &resolved);
        assert!(message.contains(kind), "{message}");
    }
}

#[test]
fn a_parameterized_plane_is_not_written_fixed() {
    let mut ir = design::cube();
    let gap = design::push_length::<Length>(&mut ir, "Plane", "gap", 5.0);
    push_named_plane(
        &mut ir,
        "Plane",
        vec![
            plane_input(
                Relation::Offset,
                PickTarget::Native { within: None },
                Some(ScalarDimension::Length(gap)),
                None,
            ),
            on(
                Subject::XAxis,
                whole(Relation::Parallel, principal(PrincipalEntity::XAxis)),
            ),
        ],
        plane_value([0.0, 0.0, 5.0], UnitVector3::Z_AXIS, UnitVector3::X_AXIS),
    );
    assert!(refusal(document(&ir, Encoding::Json, None)).contains("no stated pick"));
}
