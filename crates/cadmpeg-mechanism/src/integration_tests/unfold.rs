// SPDX-License-Identifier: Apache-2.0
//! Unfolding repeated subassemblies before mechanism completion.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{
    DecodeArena, DecodeContext, DecodePolicy, ResourceDimension, ResourceFailure,
};
use cadmpeg_core::dialect::{DialectLayers, DialectMatch};
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::{Appearance, AppearanceBinding, AppearanceTarget};
use cadmpeg_ir::design::configuration::AppearancePrecedence;
use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::ops::shared::{
    Coupling, DriveAxis, Joint, JointConnector, JointKind, JointMotion, JointOffset,
};
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition};
use cadmpeg_ir::design::selection::{Anchor, OrderedSelection, PickTarget, Picked, Selection};
use cadmpeg_ir::ids::{
    AppearanceBindingId, AppearanceId, ArticulationId, ColliderId, MassPropertiesId, OccurrenceId,
    ProductDefinitionId, RigidBodyId,
};
use cadmpeg_ir::physics::{
    Articulation, Collider, ColliderShape, MassProperties, PhysicsTarget, RigidBody,
};
use cadmpeg_ir::products::{Occurrence, ProductDefinition, Storage};
use cadmpeg_ir::queries::followers::followers;
use cadmpeg_ir::queries::joint_trees::joint_trees;
use cadmpeg_ir::scalar::{FiniteReal, PositiveReal};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;
use cadmpeg_measure::Density;
use cadmpeg_test_support::assembly::translation;
use cadmpeg_test_support::design::feature_id;

use super::*;
use crate::robot::{Held, Motion, Robot};
use crate::MechanismError;

fn slider(ir: &mut CadIr, scope: &str, key: &str, sides: [&[&str]; 2]) {
    let connector = |side: &[&str]| {
        let path = (!side.is_empty()).then(|| side.iter().map(|step| occurrence(step)).collect());
        JointConnector::on_component(path, Anchor::Current, Transform::identity())
    };
    let joint = Joint::new(
        sides.map(connector),
        JointKind::Motion {
            motion: JointMotion::Slider { axis: FrameAxis::X },
            axes: None,
            offset: JointOffset::new(),
            limits: Vec::new(),
            drives: Vec::new(),
        },
    );
    relate(ir, scope, key, FeatureOperation::Joint(Box::new(joint)));
}

fn linear_coupling(ir: &mut CadIr, scope: &str, key: &str, first: &str, second: &str) {
    let joints: OrderedSelection = Selection::named(
        Anchor::Current,
        [first, second]
            .into_iter()
            .map(|id| Picked::new(PickTarget::Feature(feature_id(id))))
            .collect(),
    )
    .unwrap();
    let kind = JointKind::Coupling {
        joints: Some(joints),
        coupling: Coupling::Linear {
            axes: [
                DriveAxis::Rotation { axis: FrameAxis::Z },
                DriveAxis::Translation { axis: FrameAxis::X },
            ],
            ratio: FiniteReal::new(10.0).unwrap(),
            offset: FiniteReal::new(0.0).unwrap(),
        },
    };
    let joint = Joint::new(
        [
            JointConnector::on_component(None, Anchor::Current, Transform::identity()),
            JointConnector::on_component(None, Anchor::Current, Transform::identity()),
        ],
        kind,
    );
    relate(ir, scope, key, FeatureOperation::Joint(Box::new(joint)));
}

/// Subassembly with grounded base, revolute rotor, prismatic carriage, and a
/// linear motion link coupling them, placed twice in the root definition.
fn repeated_coupled_subassembly() -> CadIr {
    let mut ir = assembly(&[
        ("", "left", "sub", translation(0.0, 0.0, 0.0)),
        ("", "right", "sub", translation(200.0, 0.0, 0.0)),
        ("sub", "base", "cube", translation(0.0, 0.0, 0.0)),
        ("sub", "rotor", "spare", translation(30.0, 0.0, 0.0)),
        ("sub", "carriage", "spare", translation(60.0, 0.0, 0.0)),
    ]);
    ground(&mut ir, "sub", "base");
    hinge(&mut ir, "sub", "rev", [&["base"], &["rotor"]]);
    slider(&mut ir, "sub", "slide", [&["base"], &["carriage"]]);
    linear_coupling(&mut ir, "sub", "link", "rev", "slide");
    ir
}

fn count_motion_joints(ir: &CadIr) -> (usize, usize, usize) {
    let mut revolute = 0;
    let mut slider = 0;
    let mut rigid = 0;
    for tree in joint_trees(ir) {
        for held in &tree.joints {
            match &held.joint.kind {
                JointKind::Motion {
                    motion: JointMotion::Revolute { .. },
                    ..
                } => revolute += 1,
                JointKind::Motion {
                    motion: JointMotion::Slider { .. },
                    ..
                } => slider += 1,
                JointKind::Motion {
                    motion: JointMotion::Rigid,
                    ..
                } => rigid += 1,
                _ => {}
            }
        }
    }
    (revolute, slider, rigid)
}

#[test]
fn repeated_subassembly_with_hinge_slider_and_coupling_unfolds_all_placements() {
    let mut ir = repeated_coupled_subassembly();
    let initial_bodies = ir.geometry.bodies.len();

    // Robot::of invokes complete() internally on a clone.
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let (robot, robot_losses) = Robot::of(&ctx, &ir).expect("robot");
    let mut robot_codes = codes(&robot_losses);
    robot_codes.retain(|code| code != "mechanism/density.assumed");
    assert!(robot_codes.is_empty(), "unexpected losses: {robot_codes:?}");

    let robot_hinges = robot
        .links
        .iter()
        .filter_map(|link| match &link.held {
            Held::By(hold) => Some(hold),
            Held::Free(_) => None,
        })
        .flat_map(|hold| &hold.joint.freedoms)
        .filter(|freedom| freedom.motion == Motion::Turn)
        .count();
    let robot_sliders = robot
        .links
        .iter()
        .filter_map(|link| match &link.held {
            Held::By(hold) => Some(hold),
            Held::Free(_) => None,
        })
        .flat_map(|hold| &hold.joint.freedoms)
        .filter(|freedom| freedom.motion == Motion::Slide)
        .count();
    assert_eq!(robot_hinges, 2);
    assert_eq!(robot_sliders, 2);
    assert_eq!(robot.followers.len(), 2);

    // Direct complete() produces valid CADIR with shared geometry and zero losses.
    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    assert_eq!(ir.geometry.bodies.len(), initial_bodies);

    let (revolutes, sliders, rigids) = count_motion_joints(&ir);
    assert_eq!(revolutes, 2);
    assert_eq!(sliders, 2);
    assert_eq!(rigids, 2);

    let applied = followers(&ir, |_| true);
    assert_eq!(applied.len(), 2);
    // Each coupling must reference a distinct revolute/slider feature pair.
    let drivers: BTreeSet<_> = applied.iter().map(|c| &c.leader.feature.id).collect();
    let follow_ids: BTreeSet<_> = applied.iter().map(|c| &c.follower.feature.id).collect();
    assert_eq!(drivers.len(), 2);
    assert_eq!(follow_ids.len(), 2);
}

#[test]
fn outer_joint_on_explicit_single_placement_path_holds_only_that_placement() {
    // Subcase 1: outer joint targets first placement `[left, a]`.
    let mut left_ir = assembly(&[
        ("", "left", "sub", translation(0.0, 0.0, 0.0)),
        ("", "right", "sub", translation(100.0, 0.0, 0.0)),
        ("sub", "a", "cube", translation(0.0, 0.0, 0.0)),
        ("sub", "b", "spare", translation(30.0, 0.0, 0.0)),
    ]);
    hinge(&mut left_ir, "", "hold_left", [&[], &["left", "a"]]);

    let losses = complete(&mut left_ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    let trees = joint_trees(&left_ir);
    let rev_children: Vec<_> = trees
        .iter()
        .flat_map(|tree| &tree.joints)
        .filter(|held| {
            matches!(
                &held.joint.kind,
                JointKind::Motion {
                    motion: JointMotion::Revolute { .. },
                    ..
                }
            )
        })
        .map(|held| held.child.clone())
        .collect();
    assert_eq!(rev_children, vec![occurrence("a")]);
    // `right` stays a single unarticulated rigid body holding both its children.
    assert!(left_ir
        .model
        .rigid_bodies
        .iter()
        .any(|rb| rb.target.entity == on("right")));
    assert!(close(
        mass(&left_ir, &on("right")).mass.unwrap().get(),
        2.0 * CUBE_MASS
    ));

    // Subcase 2: outer joint targets second placement `[right, a]`, which must
    // rebind to `right`'s cloned child while leaving `left` independent.
    let mut right_ir = assembly(&[
        ("", "left", "sub", translation(0.0, 0.0, 0.0)),
        ("", "right", "sub", translation(100.0, 0.0, 0.0)),
        ("sub", "a", "cube", translation(0.0, 0.0, 0.0)),
        ("sub", "b", "spare", translation(30.0, 0.0, 0.0)),
    ]);
    hinge(&mut right_ir, "", "hold_right", [&[], &["right", "a"]]);

    let losses = complete(&mut right_ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    let trees = joint_trees(&right_ir);
    let rev_children: Vec<_> = trees
        .iter()
        .flat_map(|tree| &tree.joints)
        .filter(|held| {
            matches!(
                &held.joint.kind,
                JointKind::Motion {
                    motion: JointMotion::Revolute { .. },
                    ..
                }
            )
        })
        .map(|held| held.child.clone())
        .collect();
    assert_eq!(rev_children.len(), 1);
    assert_ne!(rev_children[0], occurrence("a"));
    // `left` stays a single independent rigid body with mass of both cubes.
    assert!(right_ir
        .model
        .rigid_bodies
        .iter()
        .any(|rb| rb.target.entity == on("left")));
    assert!(close(
        mass(&right_ir, &on("left")).mass.unwrap().get(),
        2.0 * CUBE_MASS
    ));
}

#[test]
fn complete_is_idempotent_after_unfolding() {
    let mut ir = repeated_coupled_subassembly();
    let first_losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&first_losses).is_empty());
    let snapshot = ir.clone();

    let second_losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&second_losses).is_empty());
    assert_eq!(ir, snapshot);
}

#[test]
fn stated_records_are_preserved_for_each_unfolded_placement() {
    let mut ir = assembly(&[
        ("", "one", "sub", translation(0.0, 0.0, 0.0)),
        ("", "two", "sub", translation(120.0, 0.0, 0.0)),
        ("sub", "a", "cube", translation(0.0, 0.0, 0.0)),
        ("sub", "b", "spare", translation(30.0, 0.0, 0.0)),
    ]);
    let initial_bodies = ir.geometry.bodies.len();
    ground(&mut ir, "sub", "a");
    hinge(&mut ir, "sub", "hinge", [&["a"], &["b"]]);

    // Stated MassProperties on child occurrence `a`.
    let mut stated_mass = MassProperties::new(
        MassPropertiesId::mint("test:model:mass_properties#a").unwrap(),
        on("a").into(),
    );
    stated_mass.mass = Some(PositiveReal::new(2.5).unwrap());
    ir.model.mass_properties.push(stated_mass);

    // Stated Collider on child occurrence `a`.
    let stated_collider = Collider::new(
        ColliderId::mint("test:model:collider#a").unwrap(),
        on("a").into(),
        ColliderShape::BoundingBox,
        true,
    );
    ir.model.colliders.push(stated_collider);

    // Stated RigidBody on child occurrence `a`.
    let stated_rb = RigidBody::new(
        RigidBodyId::mint("test:model:rigid_body#a").unwrap(),
        on("a").into(),
        true,
        false,
        false,
    );
    ir.model.rigid_bodies.push(stated_rb);

    // Stated Articulation rooted on `a`.
    ir.model.articulations.push(Articulation {
        id: ArticulationId::mint("test:model:articulation#a").unwrap(),
        root: on("a").into(),
        joint: None,
    });

    // Stated Appearance and AppearanceBinding on `a`.
    let appearance_id = AppearanceId::mint("test:model:appearance#red").unwrap();
    ir.model
        .appearances
        .push(Appearance::new(appearance_id.clone()));
    let mut binding = AppearanceBinding::new(
        AppearanceBindingId::mint("test:model:appearance_binding#a").unwrap(),
        AppearanceTarget::Occurrence(occurrence("a")),
        appearance_id.clone(),
    );
    binding.precedence = Some(AppearancePrecedence::Outer);
    ir.model.appearance_bindings.push(binding);
    ir.finalize();

    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    assert_eq!(ir.geometry.bodies.len(), initial_bodies);

    // Find both `a` and its unfolded clone via appearance bindings.
    let bound_occurrences: Vec<OccurrenceId> = ir
        .model
        .appearance_bindings
        .iter()
        .filter(|b| b.appearance == appearance_id)
        .filter_map(|b| match &b.target.entity {
            AppearanceTarget::Occurrence(occ) => Some(occ.clone()),
            _ => None,
        })
        .collect();
    assert_eq!(bound_occurrences.len(), 2);
    assert!(bound_occurrences.contains(&occurrence("a")));

    for occ in &bound_occurrences {
        let target = PhysicsTarget::Occurrence {
            occurrence: occ.clone(),
        };
        assert!(close(mass(&ir, &target).mass.unwrap().get(), 2.5));
        assert!(ir
            .model
            .colliders
            .iter()
            .any(|c| c.target.entity == target && c.shape == ColliderShape::BoundingBox));
        assert!(ir
            .model
            .rigid_bodies
            .iter()
            .any(|rb| rb.target.entity == target));
        assert!(ir
            .model
            .articulations
            .iter()
            .any(|a| a.root.entity == target));
    }

    // Both `a` and its clone must be grounded (2 world-anchored rigid joints)
    // and drive 2 revolute joints.
    let (revolutes, _, rigids) = count_motion_joints(&ir);
    assert_eq!(revolutes, 2);
    assert_eq!(rigids, 2);
}

#[test]
fn repeated_subassembly_with_direct_bodies_unfolds_with_shared_geometry() {
    let mut ir = assembly(&[
        ("", "one", "sub", translation(0.0, 0.0, 0.0)),
        ("", "two", "sub", translation(100.0, 0.0, 0.0)),
        ("sub", "arm", "spare", translation(30.0, 0.0, 0.0)),
    ]);
    // Move `cube`'s body directly onto `sub` so `sub` has BOTH direct bodies
    // and child occurrences.
    let cube_body = ir
        .model
        .product_definitions
        .iter_mut()
        .find(|def| def.id == definition("cube"))
        .unwrap()
        .bodies
        .remove(0);
    ir.model
        .product_definitions
        .iter_mut()
        .find(|def| def.id == definition("sub"))
        .unwrap()
        .bodies
        .push(cube_body);
    ir.finalize();

    let initial_bodies = ir.geometry.bodies.len();
    hinge(&mut ir, "sub", "hinge", [&[], &["arm"]]);

    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    assert_eq!(ir.geometry.bodies.len(), initial_bodies);

    let (revolutes, _, rigids) = count_motion_joints(&ir);
    assert_eq!(revolutes, 2);
    assert_eq!(rigids, 2);
}

#[test]
fn nested_two_level_repeated_subassembly_unfolds_all_four_wheels() {
    let mut ir = assembly(&[
        ("", "left_leg", "leg", translation(0.0, 0.0, 0.0)),
        ("", "right_leg", "leg", translation(200.0, 0.0, 0.0)),
        ("leg", "front", "wheel", translation(0.0, 0.0, 0.0)),
        ("leg", "back", "wheel", translation(0.0, 80.0, 0.0)),
        ("wheel", "hub", "cube", translation(0.0, 0.0, 0.0)),
        ("wheel", "tire", "spare", translation(20.0, 0.0, 0.0)),
    ]);
    ground(&mut ir, "wheel", "hub");
    hinge(&mut ir, "wheel", "spin", [&["hub"], &["tire"]]);

    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");

    let (revolutes, _, rigids) = count_motion_joints(&ir);
    assert_eq!(revolutes, 4);
    assert_eq!(rigids, 4);

    // Idempotent on second pass.
    let snapshot = ir.clone();
    let second = complete(&mut ir, Some(1000.0));
    assert!(codes(&second).is_empty());
    assert_eq!(ir, snapshot);
}

#[test]
fn diamond_mixed_depth_repeated_subassembly_unfolds_all_three_placements() {
    let mut ir = assembly(&[
        ("", "arm1", "arm", translation(0.0, 0.0, 0.0)),
        ("", "arm2", "arm", translation(100.0, 0.0, 0.0)),
        ("", "direct_hand", "hand", translation(200.0, 0.0, 0.0)),
        ("arm", "arm_hand", "hand", translation(0.0, 50.0, 0.0)),
        ("hand", "palm", "cube", translation(0.0, 0.0, 0.0)),
        ("hand", "finger", "spare", translation(20.0, 0.0, 0.0)),
    ]);
    ground(&mut ir, "hand", "palm");
    hinge(&mut ir, "hand", "grip", [&["palm"], &["finger"]]);

    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");

    let (revolutes, _, rigids) = count_motion_joints(&ir);
    assert_eq!(revolutes, 3);
    assert_eq!(rigids, 3);
}

#[test]
fn exponential_dag_refuses_with_resource_limit_without_mutating_ir() {
    // 20 levels where each level places the next twice -> 2^20 = 1,048,576
    // instances > MAX_UNFOLDED_NODES.
    let mut rows: Vec<(String, String, String, Transform)> = Vec::new();
    for level in 0..20usize {
        let owner = if level == 0 {
            String::new()
        } else {
            format!("lvl_{level}")
        };
        let child = format!("lvl_{}", level + 1);
        rows.push((
            owner.clone(),
            format!("a_{level}"),
            child.clone(),
            translation(0.0, 0.0, 0.0),
        ));
        rows.push((
            owner,
            format!("b_{level}"),
            child,
            translation(10.0, 0.0, 0.0),
        ));
    }
    rows.push((
        "lvl_20".to_owned(),
        "p1".to_owned(),
        "cube".to_owned(),
        translation(0.0, 0.0, 0.0),
    ));
    rows.push((
        "lvl_20".to_owned(),
        "p2".to_owned(),
        "spare".to_owned(),
        translation(20.0, 0.0, 0.0),
    ));

    let borrowed: Vec<(&str, &str, &str, Transform)> = rows
        .iter()
        .map(|(o, k, p, t)| (o.as_str(), k.as_str(), p.as_str(), *t))
        .collect();
    let mut ir = assembly(&borrowed);
    hinge(&mut ir, "lvl_20", "leaf_hinge", [&["p1"], &["p2"]]);
    let before = ir.clone();

    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let outcome = crate::complete(&ctx, &mut ir, Some(Density::new(1000.0).unwrap()));
    let Err(MechanismError::Codec(CodecError::ResourceLimit(limit))) = outcome else {
        panic!("expected ResourceLimit error on exponential DAG, got {outcome:?}");
    };
    assert_eq!(limit.dimension, ResourceDimension::Entities);
    assert_eq!(limit.reason, ResourceFailure::BudgetExceeded);
    assert_eq!(ir, before);
}

#[test]
fn deep_repeated_chain_refuses_with_resource_limit_without_mutating_ir() {
    // Root places `lvl_0` twice; `lvl_0` -> `lvl_1` -> ... -> `lvl_69` (70
    // nested repeated subassemblies > MAX_UNFOLD_DEPTH = 64).
    let mut rows: Vec<(String, String, String, Transform)> = Vec::new();
    rows.push((
        String::new(),
        "branch_a".to_owned(),
        "lvl_0".to_owned(),
        translation(0.0, 0.0, 0.0),
    ));
    rows.push((
        String::new(),
        "branch_b".to_owned(),
        "lvl_0".to_owned(),
        translation(100.0, 0.0, 0.0),
    ));
    for level in 0..69usize {
        rows.push((
            format!("lvl_{level}"),
            format!("step_{level}"),
            format!("lvl_{}", level + 1),
            translation(0.0, 0.0, 0.0),
        ));
    }
    rows.push((
        "lvl_69".to_owned(),
        "p1".to_owned(),
        "cube".to_owned(),
        translation(0.0, 0.0, 0.0),
    ));
    rows.push((
        "lvl_69".to_owned(),
        "p2".to_owned(),
        "spare".to_owned(),
        translation(20.0, 0.0, 0.0),
    ));

    let borrowed: Vec<(&str, &str, &str, Transform)> = rows
        .iter()
        .map(|(o, k, p, t)| (o.as_str(), k.as_str(), p.as_str(), *t))
        .collect();
    let mut ir = assembly(&borrowed);
    hinge(&mut ir, "lvl_69", "deep_hinge", [&["p1"], &["p2"]]);
    let before = ir.clone();

    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let outcome = crate::complete(&ctx, &mut ir, Some(Density::new(1000.0).unwrap()));
    let Err(MechanismError::Codec(CodecError::ResourceLimit(limit))) = outcome else {
        panic!("expected ResourceLimit error on deep repeated chain, got {outcome:?}");
    };
    assert_eq!(limit.dimension, ResourceDimension::RecursionDepth);
    assert_eq!(limit.reason, ResourceFailure::BudgetExceeded);
    assert_eq!(ir, before);
}

#[test]
fn tight_entity_budget_refuses_unfolding_without_mutating_ir() {
    let mut ir = repeated_coupled_subassembly();
    let before = ir.clone();

    let arena = DecodeArena::new();
    let mut policy = DecodePolicy::service();
    policy.limits.max_entities = 2;
    let (ctx, _) = DecodeContext::from_root_bytes(b"", &arena, &policy).expect("context");
    let outcome = crate::complete(&ctx, &mut ir, Some(Density::new(1000.0).unwrap()));
    let Err(MechanismError::Codec(CodecError::ResourceLimit(limit))) = outcome else {
        panic!("expected ResourceLimit error under tight entity budget, got {outcome:?}");
    };
    assert_eq!(limit.dimension, ResourceDimension::Entities);
    assert_eq!(limit.reason, ResourceFailure::BudgetExceeded);
    assert_eq!(ir, before);
}

#[test]
fn component_file_repeated_subassembly_unfolds_with_disjoint_scopes() {
    let mut ir = cadmpeg_test_support::assembly::two_cubes();
    let bodies: Vec<_> = ir.geometry.bodies.iter().map(|b| b.id.clone()).collect();
    let root_id = ir
        .model
        .product_definitions
        .iter_mut()
        .find(|def| def.is_root())
        .unwrap()
        .id
        .clone();
    ir.model
        .product_definitions
        .iter_mut()
        .find(|def| def.id == root_id)
        .unwrap()
        .bodies
        .clear();

    // Two scoped parts (`part_a`, `part_b`) and one component-file subassembly
    // (`sub`, key `sub`) placing them, placed twice under the root. Because
    // `part_a` and `part_b` have their own scopes, `sub`'s scope spans only
    // `sub` itself (Case II).
    let part_a_id = definition("part_a");
    let part_b_id = definition("part_b");
    let sub_id = ProductDefinitionId::mint("test:model:product_definition#sub").unwrap();

    let mut part_a = ProductDefinition::new(part_a_id.clone(), Storage::Embedded);
    part_a.bodies.push(bodies[0].clone());
    let mut part_b = ProductDefinition::new(part_b_id.clone(), Storage::Embedded);
    part_b.bodies.push(bodies[1].clone());
    ir.model.product_definitions.push(part_a);
    ir.model.product_definitions.push(part_b);
    ir.scope_entry(&part_a_id)
        .unproduced
        .insert(bodies[0].clone());
    ir.scope_entry(&part_b_id)
        .unproduced
        .insert(bodies[1].clone());
    let mut a_param = DesignParameter::new(
        ParameterId::mint("test:design:parameter#a_param").unwrap(),
        part_a_id.clone(),
        ParameterDefinition::Unset,
    );
    a_param.name = cadmpeg_core::text::NonBlankString::new("p".to_owned());
    let mut b_param = DesignParameter::new(
        ParameterId::mint("test:design:parameter#b_param").unwrap(),
        part_b_id.clone(),
        ParameterDefinition::Unset,
    );
    b_param.name = cadmpeg_core::text::NonBlankString::new("p".to_owned());
    ir.design.parameters.push(a_param);
    ir.design.parameters.push(b_param);

    let occ_a = OccurrenceId::mint("test:sub@model:occurrence#a").unwrap();
    let occ_b = OccurrenceId::mint("test:sub@model:occurrence#b").unwrap();
    let file_storage = match &ir
        .model
        .product_definitions
        .iter()
        .find(|def| def.id == root_id)
        .unwrap()
        .storage
    {
        Storage::File { document, .. } => Storage::File {
            document: document.clone(),
            source: Some(cadmpeg_ir::SourceMeta::classified(
                DialectLayers::of(DialectMatch::admitted(cadmpeg_core::dialect_id!(
                    "rhino:archive-80"
                ))),
                BTreeMap::new(),
            )),
        },
        Storage::Embedded | Storage::External(_) => panic!("expected File storage on root"),
    };
    let mut sub = ProductDefinition::new(sub_id.clone(), file_storage);
    sub.occurrences = vec![occ_a.clone(), occ_b.clone()];
    ir.model.product_definitions.push(sub);
    ir.model.occurrences.push(Occurrence::new(
        occ_a.clone(),
        part_a_id,
        Some(translation(0.0, 0.0, 0.0)),
    ));
    ir.model.occurrences.push(Occurrence::new(
        occ_b.clone(),
        part_b_id,
        Some(translation(30.0, 0.0, 0.0)),
    ));

    let left_occ = OccurrenceId::mint("test:model:occurrence#left").unwrap();
    let right_occ = OccurrenceId::mint("test:model:occurrence#right").unwrap();
    ir.model
        .product_definitions
        .iter_mut()
        .find(|def| def.id == root_id)
        .unwrap()
        .occurrences = vec![left_occ.clone(), right_occ.clone()];
    ir.model.occurrences.push(Occurrence::new(
        left_occ,
        sub_id.clone(),
        Some(translation(0.0, 0.0, 0.0)),
    ));
    ir.model.occurrences.push(Occurrence::new(
        right_occ,
        sub_id.clone(),
        Some(translation(100.0, 0.0, 0.0)),
    ));

    // Add a hinge inside `sub`'s own scope (Case II: spans only `sub`).
    let joint = Joint::new(
        [
            JointConnector::on_component(
                Some([occ_a].into_iter().collect()),
                Anchor::Current,
                Transform::identity(),
            ),
            JointConnector::on_component(
                Some([occ_b].into_iter().collect()),
                Anchor::Current,
                Transform::identity(),
            ),
        ],
        JointKind::Motion {
            motion: JointMotion::Revolute { axis: FrameAxis::Z },
            axes: None,
            offset: JointOffset::new(),
            limits: Vec::new(),
            drives: Vec::new(),
        },
    );
    let container = ContainerId::mint("test:sub@design:container#hinge").unwrap();
    let feat_id =
        cadmpeg_ir::design::ids::FeatureId::mint("test:sub@design:feature#hinge").unwrap();
    ir.add_scope_group(
        &sub_id,
        container,
        vec![bare_feature(
            feat_id,
            FeatureOperation::Joint(Box::new(joint)),
        )],
    );
    ir.finalize();

    let losses = complete(&mut ir, Some(1000.0));
    assert!(codes(&losses).is_empty(), "unexpected losses: {losses:?}");
    let (revolutes, _, _) = count_motion_joints(&ir);
    assert_eq!(revolutes, 2);
}
