// SPDX-License-Identifier: Apache-2.0
//! The names of picked bodies by the features that made them.

use std::collections::HashMap;

use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::design::evaluation::{
    Evaluation, EvaluationStatus, StateBase, StateContent, StateDelta,
};
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{EvaluationId, FeatureId};
use cadmpeg_ir::design::names::TopoName;
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::topology::Face;

use super::{name_by_makers, BodyMakers};
use crate::design_v11::names::native;

fn id(name: &str) -> FeatureId {
    FeatureId::mint(format!("sldprt:model:feature#{name}")).unwrap()
}

fn feature(name: &str, operation: json::Value) -> Feature {
    json::from_value(json!({
        "id": format!("sldprt:model:feature#{name}"),
        "definition": {"operation": operation},
    }))
    .unwrap()
}

/// A feature that makes a body.
fn boss(name: &str) -> Feature {
    let value = json!({
        "profile": {"at": {"kind": "input"}, "picks": {"kind": "unread"}},
        "output": {"body": {"kind": "solid"}},
        "native_options": {},
        "source_settings": {},
    });
    feature(name, json!({"kind": "revolve", "value": value}))
}

/// A fillet, which keeps every body.
fn fillet(name: &str) -> Feature {
    let value = json!({
        "sets": [],
        "controls": {"corners": [], "limits": [], "transitions": []},
        "native_options": {},
        "source_settings": {},
    });
    feature(name, json!({"kind": "fillet", "value": value}))
}

/// The body step `Step` of the kind `kind`, which picks `identities`.
fn step(kind: &str, identities: &[u32]) -> Feature {
    let picks = identities
        .iter()
        .map(|identity| {
            json!({
                "target": {"kind": "native", "value": {}},
                "native": {"codec": "sldprt", "value": {"kind": "integers", "value": [identity]}}
            })
        })
        .collect::<Vec<_>>();
    let mut value = json!({
        "bodies": {"at": {"kind": "input"}, "picks": {"kind": "named", "value": picks}},
        "native_options": {},
        "source_settings": {},
    });
    if kind == "transform_bodies" {
        value["transformation"] = json!({"steps": []});
    }
    feature("Step", json!({"kind": kind, "value": value}))
}

/// The state after `of`.
fn after(of: &str) -> Evaluation {
    Evaluation {
        id: EvaluationId::mint(format!("sldprt:model:evaluation#{of}")).unwrap(),
        scope: ProductDefinitionId::mint("sldprt:model:product-definition#root").unwrap(),
        configuration: None,
        of: Evaluated::State(Position::After(Member::Feature(id(of)))),
        status: EvaluationStatus::Current,
        content: Some(StateContent {
            base: StateBase::Empty,
            delta: StateDelta::default(),
        }),
        native_ref: None,
    }
}

/// The feature that names each picked body of `Step`, in identity order,
/// where `makers` made them and `made` made every face of the current solid.
fn named(
    mut features: Vec<Feature>,
    makers: &[(u32, &str)],
    evaluations: &[Evaluation],
    made: Option<&str>,
) -> Vec<Option<FeatureId>> {
    let faces: Vec<Face> = cadmpeg_ir::examples::unit_cube().unwrap().geometry.faces;
    let made = made.map(id);
    let made_by = made
        .iter()
        .flat_map(|made| faces.iter().map(move |face| (&face.id, made)))
        .collect::<HashMap<_, _>>();
    let makers = BodyMakers {
        feature: id("Step"),
        makers: makers
            .iter()
            .map(|(identity, maker)| (native(&[*identity]), id(maker)))
            .collect(),
    };
    name_by_makers(
        &mut features,
        &[makers],
        (evaluations, None),
        (&faces, &made_by),
    );
    let step = features.iter().find(|feature| feature.id == id("Step"));
    let bodies = match &step.unwrap().definition.operation {
        FeatureOperation::DeleteBodies(delete) => &delete.bodies,
        FeatureOperation::TransformBodies(moved) => &moved.bodies,
        _ => panic!("body step"),
    };
    let Picks::Named(picks) = &bodies.picks else {
        panic!("named bodies");
    };
    picks
        .as_slice()
        .iter()
        .map(|pick| {
            assert!(pick.native.is_some());
            match &pick.target {
                PickTarget::Entity(TopoName::Generated { feature, .. }) => Some(feature.clone()),
                PickTarget::Native { .. } => None,
                target => panic!("unexpected target: {target:?}"),
            }
        })
        .collect()
}

#[test]
fn a_body_without_a_stored_state_is_named_by_the_feature_that_made_it() {
    let features = || vec![boss("A"), fillet("Round"), step("delete_bodies", &[126])];
    let makers = [(126, "A")];
    assert_eq!(named(features(), &makers, &[], None), [Some(id("A"))]);
    // The state after an earlier body feature is not the input of the step.
    assert_eq!(
        named(features(), &makers, &[after("A")], None),
        [Some(id("A"))]
    );
    // The stored input state names the body.
    assert_eq!(named(features(), &makers, &[after("Round")], None), [None]);
}

#[test]
fn a_feature_that_can_have_made_a_second_body_names_none() {
    // Two picked bodies of one feature.
    let two = vec![boss("A"), step("delete_bodies", &[126, 127])];
    let makers = [(126, "A"), (127, "A")];
    assert_eq!(named(two, &makers, &[], None), [None, None]);
    // The deleted body is gone, so a current body of the feature is another.
    let deleted = vec![boss("A"), step("delete_bodies", &[126])];
    assert_eq!(named(deleted, &[(126, "A")], &[], Some("A")), [None]);
    // A later feature can have joined or removed a body.
    let joined = vec![boss("A"), boss("B"), step("delete_bodies", &[126])];
    assert_eq!(named(joined, &[(126, "A")], &[], None), [None]);
}

/// The moved body stays, so one current shell can be its own.
#[test]
fn a_moved_body_is_named_beside_its_own_faces() {
    let moved = vec![boss("A"), step("transform_bodies", &[172])];
    assert_eq!(named(moved, &[(172, "A")], &[], Some("A")), [Some(id("A"))]);
}

#[test]
fn a_step_with_a_body_of_no_known_maker_keeps_its_identities() {
    let features = vec![boss("A"), step("delete_bodies", &[126, 127])];
    assert_eq!(named(features, &[(126, "A")], &[], None), [None, None]);
}
