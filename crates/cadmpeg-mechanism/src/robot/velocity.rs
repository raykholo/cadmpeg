// SPDX-License-Identifier: Apache-2.0
//! Starting linear and angular velocities of a [`Robot`].
//!
//! Each enabled [`RigidBody`] that states a nonzero speed is mapped into the
//! world coordinates of the robot. Free links carry their world linear and
//! angular velocity directly; jointed links solve the speeds of their freedoms
//! from the relative velocity of the two links that each joint connects,
//! verifying kinematic realizability across tree joints, closing loops, and
//! coupled coordinates.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::ids::{BodyId, OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::math::array;
use cadmpeg_ir::physics::{PhysicsTarget, RigidBody};
use cadmpeg_ir::queries::joint_sides::ROTATION_TOLERANCE;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::{At, Freedom, Held, Motion, On, Pose, Robot, Speed, METRE};
use crate::parts::Assembly;

/// Relative residual tolerance for kinematic velocity checks, matching
/// [`ROTATION_TOLERANCE`] and 32-bit USD velocity rounding.
const VELOCITY_REL_TOL: f64 = ROTATION_TOLERANCE;

/// Absolute residual tolerance (m/s or rad/s) for near-zero velocities.
const VELOCITY_ABS_TOL: f64 = 1e-9;

/// Minimum column norm squared accepted as independent during 3-row pivoted
/// Householder QR.
const RANK_TOL_SQ: f64 = 1e-24;

/// Starting linear and angular velocity of a link's origin in world
/// coordinates, in metres and radians per second.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct Velocity {
    /// Linear velocity of the link's origin in world coordinates, in metres
    /// per second.
    pub linear: [f64; 3],
    /// Angular velocity of the link in world coordinates, in radians per
    /// second.
    pub angular: [f64; 3],
}

impl Velocity {
    /// Whether both linear and angular velocity are zero.
    #[must_use]
    pub fn is_zero(self) -> bool {
        self.linear == [0.0; 3] && self.angular == [0.0; 3]
    }
}

/// Whether `body` is enabled and states a nonzero starting speed.
fn is_moving(body: &RigidBody) -> bool {
    body.enabled
        && [body.linear_velocity, body.angular_velocity]
            .into_iter()
            .flatten()
            .any(|speed| speed.get().norm() > 0.0)
}

/// Identifiers of every enabled rigid body in `ir` that states a nonzero
/// starting speed.
pub(super) fn all_moving(ir: &CadIr) -> Vec<&str> {
    ir.model
        .rigid_bodies
        .iter()
        .filter(|body| is_moving(body))
        .map(|body| body.id.as_str())
        .collect()
}

/// Solves realizable starting velocities into `robot` and returns the
/// identifiers of enabled moving rigid bodies whose speeds could not be
/// realized by the link model.
pub(super) fn solve<'ir>(
    ir: &'ir CadIr,
    assembly: &Assembly,
    part_to_link: &BTreeMap<usize, usize>,
    world: Transform,
    robot: &mut Robot,
) -> Vec<&'ir str> {
    let moving_indices: Vec<usize> = ir
        .model
        .rigid_bodies
        .iter()
        .enumerate()
        .filter(|(_, body)| is_moving(body))
        .map(|(index, _)| index)
        .collect();
    if moving_indices.is_empty() {
        return Vec::new();
    }
    let Ok(doc_to_world) = world.try_inverse_affine() else {
        return moving_indices
            .into_iter()
            .map(|index| ir.model.rigid_bodies[index].id.as_str())
            .collect();
    };

    let mapped = map_stated(ir, assembly, part_to_link, doc_to_world, robot.links.len());
    let world_poses = compute_world_poses(robot);
    let link_count = robot.links.len();

    let mut blocked = mapped.invalid;
    let mut final_realized: Vec<Velocity> =
        robot.links.iter().map(|_| Velocity::default()).collect();
    let mut final_tree_speeds: Vec<Vec<Speed>> = zero_tree_speeds(robot);
    let mut final_loop_speeds: Vec<Vec<Speed>> = zero_loop_speeds(robot);
    let mut final_tree_failed: Vec<bool> = robot.links.iter().map(|_| false).collect();

    // Each iteration that continues marks at least one previously unblocked
    // link as blocked, so this converges in at most `link_count + 1` passes.
    for _ in 0..=link_count {
        let mut realized: Vec<Velocity> = robot.links.iter().map(|_| Velocity::default()).collect();
        let mut tree_speeds = zero_tree_speeds(robot);
        let mut loop_speeds = zero_loop_speeds(robot);
        let mut tree_failed: Vec<bool> = robot.links.iter().map(|_| false).collect();

        // Pass 1: tree forward solve (parents always precede children).
        solve_tree_pass(
            robot,
            &world_poses,
            &mapped.stated,
            &blocked,
            &mut realized,
            &mut tree_speeds,
            &mut tree_failed,
        );

        // Pass 2: propagate couplings onto passive (unstated) tree freedoms.
        let coupled_from = propagate_couplings(
            robot,
            &world_poses,
            &mapped.stated,
            &blocked,
            &mut realized,
            &mut tree_speeds,
            &mut tree_failed,
        );

        // Pass 3: solve and verify every closing loop joint.
        let mut loop_conflict = None;
        for (loop_idx, (link_idx, hold)) in robot.loops.iter().enumerate() {
            let (parent_pose, parent_vel) = hold
                .parent
                .map_or((Pose::default(), Velocity::default()), |parent| {
                    (world_poses[parent], realized[parent])
                });
            if let Some(speeds) = solve_joint(
                &hold.joint.freedoms,
                world_poses[*link_idx],
                parent_pose,
                parent_vel,
                realized[*link_idx],
            ) {
                loop_speeds[loop_idx] = speeds;
            } else {
                loop_conflict = Some((*link_idx, hold.parent));
                break;
            }
        }
        if let Some((link_idx, parent)) = loop_conflict {
            let seeds = tree_path(robot, link_idx, parent);
            if block_conflict(&seeds, &coupled_from, &mapped.stated, &mut blocked, robot) {
                continue;
            }
        }

        // Pass 4: verify every coordinate coupling (tree and loop).
        let mut coupling_conflict = None;
        for follower in &robot.followers {
            let dq_leader = scalar_speed(follower.leader, &tree_speeds, &loop_speeds);
            let dq_follower = scalar_speed(follower.follower, &tree_speeds, &loop_speeds);
            let expected = follower.rate * dq_leader;
            let scale = dq_follower.abs().max(expected.abs());
            let tol = VELOCITY_REL_TOL * scale + VELOCITY_ABS_TOL;
            if (dq_follower - expected).abs() > tol {
                coupling_conflict = Some((follower.leader, follower.follower));
                break;
            }
        }
        if let Some((leader, follower)) = coupling_conflict {
            let mut seeds = Vec::new();
            for (on, _) in [leader, follower] {
                match on {
                    On::Link(idx) => seeds.push(idx),
                    On::Loop(idx) => {
                        let (link_idx, hold) = &robot.loops[idx];
                        seeds.extend(tree_path(robot, *link_idx, hold.parent));
                    }
                }
            }
            if block_conflict(&seeds, &coupled_from, &mapped.stated, &mut blocked, robot) {
                continue;
            }
        }

        final_realized = realized;
        final_tree_speeds = tree_speeds;
        final_loop_speeds = loop_speeds;
        final_tree_failed = tree_failed;
        break;
    }

    // Apply converged velocities to the robot model.
    for (link, (vel, speeds)) in robot
        .links
        .iter_mut()
        .zip(final_realized.into_iter().zip(final_tree_speeds))
    {
        link.velocity = clean_velocity(vel);
        if let Held::By(hold) = &mut link.held {
            for (freedom, speed) in hold.joint.freedoms.iter_mut().zip(speeds) {
                freedom.speed = clean_speed(speed);
            }
        }
    }
    for ((_, hold), speeds) in robot.loops.iter_mut().zip(final_loop_speeds) {
        for (freedom, speed) in hold.joint.freedoms.iter_mut().zip(speeds) {
            freedom.speed = clean_speed(speed);
        }
    }

    // Collect every enabled moving body that was not realized on all its links.
    let mut omitted = Vec::new();
    for rb_idx in moving_indices {
        let targets = mapped.rb_links.get(&rb_idx);
        let realized_all = targets.is_some_and(|links| {
            !links.is_empty()
                && links
                    .iter()
                    .all(|&link_idx| !blocked[link_idx] && !final_tree_failed[link_idx])
        });
        if !realized_all {
            omitted.push(ir.model.rigid_bodies[rb_idx].id.as_str());
        }
    }
    omitted
}

struct MappedVelocities {
    stated: Vec<Option<Velocity>>,
    invalid: Vec<bool>,
    rb_links: BTreeMap<usize, Vec<usize>>,
}

/// Maps enabled moving [`RigidBody`] records onto robot links in world
/// coordinates.
fn map_stated(
    ir: &CadIr,
    assembly: &Assembly,
    part_to_link: &BTreeMap<usize, usize>,
    doc_to_world: Transform,
    link_count: usize,
) -> MappedVelocities {
    let mut by_occurrence: BTreeMap<&OccurrenceId, (usize, Transform)> = BTreeMap::new();
    let mut by_root_def: BTreeMap<&ProductDefinitionId, (usize, Transform)> = BTreeMap::new();
    let mut by_placed_def: BTreeMap<&ProductDefinitionId, Vec<(&OccurrenceId, usize, Transform)>> =
        BTreeMap::new();
    let mut by_body: BTreeMap<&BodyId, (usize, Transform)> = BTreeMap::new();

    for (&part_idx, &link_idx) in part_to_link {
        let part = &assembly.parts[part_idx];
        let Some(target) = &part.target else {
            continue;
        };
        let parent_place = || {
            part.chain
                .split_last()
                .and_then(|(_, parent)| assembly.components.get(parent))
                .map_or_else(Transform::identity, |component| component.placement)
        };
        match target {
            PhysicsTarget::Occurrence { occurrence } => {
                let above = parent_place();
                by_occurrence.insert(occurrence, (link_idx, above));
                if let Some(component) = assembly.components.get(&part.chain) {
                    by_placed_def
                        .entry(&component.definition)
                        .or_default()
                        .push((occurrence, link_idx, above));
                }
            }
            PhysicsTarget::Definition { definition } => {
                by_root_def.insert(definition, (link_idx, Transform::identity()));
            }
            PhysicsTarget::Body { body } => {
                let owner_place = assembly
                    .components
                    .get(&part.chain)
                    .map_or_else(Transform::identity, |component| component.placement);
                by_body.insert(body, (link_idx, owner_place));
            }
        }
    }

    // Occurrences with an explicit velocity-bearing RigidBody override a
    // definition-level RigidBody on the same occurrence.
    let explicit_occurrences: BTreeSet<&OccurrenceId> = ir
        .model
        .rigid_bodies
        .iter()
        .filter(|body| {
            body.enabled && (body.linear_velocity.is_some() || body.angular_velocity.is_some())
        })
        .filter_map(|body| match &body.target.entity {
            PhysicsTarget::Occurrence { occurrence } => Some(occurrence),
            _ => None,
        })
        .collect();

    let mut stated: Vec<Option<Velocity>> = (0..link_count).map(|_| None).collect();
    let mut invalid: Vec<bool> = (0..link_count).map(|_| false).collect();
    let mut rb_links: BTreeMap<usize, Vec<usize>> = BTreeMap::new();

    for (rb_idx, body) in ir.model.rigid_bodies.iter().enumerate() {
        if !is_moving(body) {
            continue;
        }
        let mut targets: Vec<(usize, Transform)> = Vec::new();
        match &body.target.entity {
            PhysicsTarget::Occurrence { occurrence } => {
                if let Some(&pair) = by_occurrence.get(occurrence) {
                    targets.push(pair);
                }
            }
            PhysicsTarget::Body { body: body_id } => {
                if let Some(&pair) = by_body.get(body_id) {
                    targets.push(pair);
                }
            }
            PhysicsTarget::Definition { definition } => {
                if let Some(&pair) = by_root_def.get(definition) {
                    targets.push(pair);
                } else if let Some(placed) = by_placed_def.get(definition) {
                    for &(occurrence, link_idx, above) in placed {
                        if !explicit_occurrences.contains(occurrence) {
                            targets.push((link_idx, above));
                        }
                    }
                }
            }
        }

        let entry = rb_links.entry(rb_idx).or_default();
        for (link_idx, parent_place) in targets {
            entry.push(link_idx);
            let Some(vel) = to_world_velocity(body, parent_place, doc_to_world) else {
                invalid[link_idx] = true;
                continue;
            };
            if let Some(existing) = stated[link_idx] {
                if !velocities_close(existing, vel) {
                    invalid[link_idx] = true;
                }
            } else {
                stated[link_idx] = Some(vel);
            }
        }
    }

    MappedVelocities {
        stated,
        invalid,
        rb_links,
    }
}

/// Converts a [`RigidBody`]'s stated velocities from `parent_place` input
/// coordinates (mm/s, rad/s) to robot world coordinates (m/s, rad/s).
fn to_world_velocity(
    body: &RigidBody,
    parent_place: Transform,
    doc_to_world: Transform,
) -> Option<Velocity> {
    let linear = match body.linear_velocity {
        None => [0.0; 3],
        Some(v) => {
            let v_doc = parent_place.apply_vector(v.get())?.get();
            let v_world = doc_to_world.apply_vector(v_doc)?.get();
            [v_world.x * METRE, v_world.y * METRE, v_world.z * METRE]
        }
    };
    let angular = match body.angular_velocity {
        None => [0.0; 3],
        Some(w) if w.get().norm() == 0.0 => [0.0; 3],
        Some(w) => {
            let sim = parent_place.similarity(ROTATION_TOLERANCE)?;
            let scale = sim.scale.get();
            let sign = if sim.mirrored { -1.0 } else { 1.0 };
            let w_doc = parent_place
                .apply_vector(w.get())?
                .get()
                .scale(sign / scale);
            let w_world = doc_to_world.apply_vector(w_doc)?.get();
            [w_world.x, w_world.y, w_world.z]
        }
    };
    if linear.iter().chain(&angular).all(|value| value.is_finite()) {
        Some(Velocity { linear, angular })
    } else {
        None
    }
}

fn velocities_close(first: Velocity, second: Velocity) -> bool {
    let lin_err = array::norm(array::sub(first.linear, second.linear));
    let lin_scale = array::norm(first.linear).max(array::norm(second.linear));
    let ang_err = array::norm(array::sub(first.angular, second.angular));
    let ang_scale = array::norm(first.angular).max(array::norm(second.angular));
    lin_err <= VELOCITY_REL_TOL * lin_scale + VELOCITY_ABS_TOL
        && ang_err <= VELOCITY_REL_TOL * ang_scale + VELOCITY_ABS_TOL
}

fn compute_world_poses(robot: &Robot) -> Vec<Pose> {
    let mut world: Vec<Pose> = Vec::new();
    for link in &robot.links {
        let pose = match &link.held {
            Held::Free(place) => *place,
            Held::By(hold) => match hold.parent {
                None => hold.place,
                Some(parent) => world[parent].then(&hold.place),
            },
        };
        world.push(pose);
    }
    world
}

fn zero_tree_speeds(robot: &Robot) -> Vec<Vec<Speed>> {
    robot
        .links
        .iter()
        .map(|link| match &link.held {
            Held::Free(_) => Vec::new(),
            Held::By(hold) => hold
                .joint
                .freedoms
                .iter()
                .map(|freedom| Speed::zero(freedom.motion))
                .collect(),
        })
        .collect()
}

fn zero_loop_speeds(robot: &Robot) -> Vec<Vec<Speed>> {
    robot
        .loops
        .iter()
        .map(|(_, hold)| {
            hold.joint
                .freedoms
                .iter()
                .map(|freedom| Speed::zero(freedom.motion))
                .collect()
        })
        .collect()
}

fn solve_tree_pass(
    robot: &Robot,
    world_poses: &[Pose],
    stated: &[Option<Velocity>],
    blocked: &[bool],
    realized: &mut [Velocity],
    tree_speeds: &mut [Vec<Speed>],
    tree_failed: &mut [bool],
) {
    for (index, link) in robot.links.iter().enumerate() {
        let target = (!blocked[index]).then_some(stated[index]).flatten();
        match (&link.held, target) {
            (Held::Free(_), None) => {
                realized[index] = Velocity::default();
            }
            (Held::Free(_), Some(vel)) => {
                realized[index] = vel;
            }
            (Held::By(hold), target) => {
                let (parent_pose, parent_vel) = hold
                    .parent
                    .map_or((Pose::default(), Velocity::default()), |parent| {
                        (world_poses[parent], realized[parent])
                    });
                if let Some(target_vel) = target {
                    if let Some(speeds) = solve_joint(
                        &hold.joint.freedoms,
                        world_poses[index],
                        parent_pose,
                        parent_vel,
                        target_vel,
                    ) {
                        realized[index] = forward_joint(
                            parent_vel,
                            parent_pose,
                            world_poses[index],
                            &hold.joint.freedoms,
                            &speeds,
                        );
                        tree_speeds[index] = speeds;
                    } else {
                        tree_failed[index] = true;
                        realized[index] = carry(
                            parent_vel,
                            parent_pose.position,
                            world_poses[index].position,
                        );
                    }
                } else {
                    realized[index] = forward_joint(
                        parent_vel,
                        parent_pose,
                        world_poses[index],
                        &hold.joint.freedoms,
                        &tree_speeds[index],
                    );
                }
            }
        }
    }
}

/// Propagates nonzero speeds across [`Robot::followers`] onto tree links that
/// did not state a velocity of their own, returning for each link the coupling
/// source links that drove it.
fn propagate_couplings(
    robot: &Robot,
    world_poses: &[Pose],
    stated: &[Option<Velocity>],
    blocked: &[bool],
    realized: &mut [Velocity],
    tree_speeds: &mut [Vec<Speed>],
    tree_failed: &mut [bool],
) -> Vec<Vec<usize>> {
    let mut coupled_from: Vec<Vec<usize>> = robot.links.iter().map(|_| Vec::new()).collect();
    if robot.followers.is_empty() {
        return coupled_from;
    }

    let max_passes = robot.followers.len() + 1;
    for _ in 0..max_passes {
        let mut changed = false;
        for follower in &robot.followers {
            let (On::Link(l_link), l_idx) = follower.leader else {
                continue;
            };
            let (On::Link(f_link), f_idx) = follower.follower else {
                continue;
            };
            let dq_l = tree_scalar(&tree_speeds[l_link], l_idx);
            let dq_f = tree_scalar(&tree_speeds[f_link], f_idx);
            if dq_l != 0.0
                && dq_f == 0.0
                && stated[f_link].is_none()
                && !blocked[f_link]
                && follower.rate != 0.0
            {
                tree_speeds[f_link][f_idx] = Speed::Scalar(follower.rate * dq_l);
                coupled_from[f_link].push(l_link);
                changed = true;
            } else if dq_f != 0.0
                && dq_l == 0.0
                && stated[l_link].is_none()
                && !blocked[l_link]
                && follower.rate.abs() > VELOCITY_ABS_TOL
            {
                tree_speeds[l_link][l_idx] = Speed::Scalar(dq_f / follower.rate);
                coupled_from[l_link].push(f_link);
                changed = true;
            }
        }
        if !changed {
            break;
        }
        // Recompute forward kinematics and re-solve stated descendants whose
        // parent velocities changed.
        tree_failed.fill(false);
        solve_tree_pass(
            robot,
            world_poses,
            stated,
            blocked,
            realized,
            tree_speeds,
            tree_failed,
        );
    }
    coupled_from
}

fn tree_scalar(speeds: &[Speed], index: usize) -> f64 {
    match speeds.get(index) {
        Some(Speed::Scalar(value)) => *value,
        _ => 0.0,
    }
}

fn scalar_speed((on, index): At, tree_speeds: &[Vec<Speed>], loop_speeds: &[Vec<Speed>]) -> f64 {
    let speeds = match on {
        On::Link(link) => tree_speeds.get(link),
        On::Loop(loop_idx) => loop_speeds.get(loop_idx),
    };
    speeds.map_or(0.0, |speeds| tree_scalar(speeds, index))
}

/// Tree links on the path between `link` and `other` (`None` is world),
/// excluding their lowest common ancestor (whose motion carries both rigidly).
fn tree_path(robot: &Robot, link: usize, other: Option<usize>) -> Vec<usize> {
    let ancestors = |start: usize| {
        let mut chain = Vec::new();
        let mut cursor = Some(start);
        while let Some(node) = cursor {
            chain.push(node);
            cursor = match &robot.links[node].held {
                Held::Free(_) => None,
                Held::By(hold) => hold.parent,
            };
        }
        chain
    };
    let first = ancestors(link);
    let second = other.map_or_else(Vec::new, ancestors);
    let second_set: BTreeSet<usize> = second.iter().copied().collect();
    let lca = first.iter().copied().find(|node| second_set.contains(node));
    let mut path = Vec::new();
    for node in first {
        if Some(node) == lca {
            break;
        }
        path.push(node);
    }
    for node in second {
        if Some(node) == lca {
            break;
        }
        path.push(node);
    }
    path
}

/// Marks active stated links responsible for a loop or coupling conflict as
/// blocked. Returns `true` if at least one previously unblocked link was
/// blocked.
fn block_conflict(
    seeds: &[usize],
    coupled_from: &[Vec<usize>],
    stated: &[Option<Velocity>],
    blocked: &mut [bool],
    robot: &Robot,
) -> bool {
    let mut stack: Vec<usize> = seeds.to_vec();
    let mut visited = BTreeSet::new();
    let mut newly_blocked = false;
    while let Some(node) = stack.pop() {
        if !visited.insert(node) {
            continue;
        }
        if stated[node].is_some() && !blocked[node] {
            blocked[node] = true;
            newly_blocked = true;
        }
        stack.extend(&coupled_from[node]);
    }
    if newly_blocked {
        return true;
    }
    // Expand to ancestors of the seed links (e.g. a moving ancestor carrying an
    // unstated descendant into a conflicting coupling or loop).
    for &seed in seeds {
        let mut cursor = Some(seed);
        while let Some(node) = cursor {
            if stated[node].is_some() && !blocked[node] {
                blocked[node] = true;
                newly_blocked = true;
            }
            for &driver in &coupled_from[node] {
                if stated[driver].is_some() && !blocked[driver] {
                    blocked[driver] = true;
                    newly_blocked = true;
                }
            }
            cursor = match &robot.links[node].held {
                Held::Free(_) => None,
                Held::By(hold) => hold.parent,
            };
        }
    }
    if newly_blocked {
        return true;
    }
    // Fallback guarantee: block any remaining active stated link so the loop
    // always terminates cleanly.
    for (index, state) in stated.iter().enumerate() {
        if state.is_some() && !blocked[index] {
            blocked[index] = true;
            newly_blocked = true;
        }
    }
    newly_blocked
}

/// Rigidly carried velocity of `child_pos` attached to a parent at `parent_pos`
/// moving at `parent_vel` (all in world coordinates).
fn carry(parent_vel: Velocity, parent_pos: [f64; 3], child_pos: [f64; 3]) -> Velocity {
    let arm = array::sub(child_pos, parent_pos);
    Velocity {
        linear: array::add(parent_vel.linear, array::cross(parent_vel.angular, arm)),
        angular: parent_vel.angular,
    }
}

/// Forward velocity kinematics of a single joint in world coordinates.
fn forward_joint(
    parent_vel: Velocity,
    parent_pose: Pose,
    child_pose: Pose,
    freedoms: &[Freedom],
    speeds: &[Speed],
) -> Velocity {
    let carried = carry(parent_vel, parent_pose.position, child_pose.position);
    let mut dv_local = [0.0; 3];
    let mut dw_local = [0.0; 3];
    for (freedom, speed) in freedoms.iter().zip(speeds) {
        match (freedom.motion, *speed) {
            (Motion::Slide, Speed::Scalar(dq)) => {
                dv_local = array::add(dv_local, array::scale(freedom.along, dq));
            }
            (Motion::Turn, Speed::Scalar(dq)) => {
                let omega = array::scale(freedom.along, dq);
                dw_local = array::add(dw_local, omega);
                dv_local = array::add(dv_local, array::cross(freedom.point, omega));
            }
            (Motion::Ball, Speed::Ball(omega)) => {
                dw_local = array::add(dw_local, omega);
                dv_local = array::add(dv_local, array::cross(freedom.point, omega));
            }
            _ => {}
        }
    }
    Velocity {
        linear: array::add(carried.linear, child_pose.turned(dv_local)),
        angular: array::add(carried.angular, child_pose.turned(dw_local)),
    }
}

/// Solves joint coordinate speeds for `freedoms` so that a child link at
/// `child_pose` attains `target_vel` relative to its parent at `parent_pose`
/// moving at `parent_vel`. Returns `None` when the relative velocity lies
/// outside the joint's motion subspace.
fn solve_joint(
    freedoms: &[Freedom],
    child_pose: Pose,
    parent_pose: Pose,
    parent_vel: Velocity,
    target_vel: Velocity,
) -> Option<Vec<Speed>> {
    let arm = array::sub(child_pose.position, parent_pose.position);
    let carried = carry(parent_vel, parent_pose.position, child_pose.position);
    let dv_world = array::sub(target_vel.linear, carried.linear);
    let dw_world = array::sub(target_vel.angular, carried.angular);
    let dv_local = child_pose.unturned(dv_world);
    let dw_local = child_pose.unturned(dw_world);

    let mut speeds: Vec<Speed> = freedoms
        .iter()
        .map(|freedom| Speed::zero(freedom.motion))
        .collect();

    // Step 1: solve rotational freedoms from angular velocity (slides never
    // contribute to angular velocity).
    let ball_index = freedoms
        .iter()
        .position(|freedom| freedom.motion == Motion::Ball);
    let mut dw_achieved = [0.0; 3];
    let mut dv_rot = [0.0; 3];

    if let Some(ball_idx) = ball_index {
        let omega = dw_local;
        speeds[ball_idx] = Speed::Ball(omega);
        dw_achieved = omega;
        dv_rot = array::cross(freedoms[ball_idx].point, omega);
    } else {
        let mut turn_indices = Vec::new();
        let mut turn_axes = Vec::new();
        for (index, freedom) in freedoms.iter().enumerate() {
            if freedom.motion == Motion::Turn {
                turn_indices.push(index);
                turn_axes.push(freedom.along);
            }
        }
        let solved = solve_3xk(&turn_axes, dw_local);
        for (&index, dq) in turn_indices.iter().zip(solved) {
            speeds[index] = Speed::Scalar(dq);
            let omega = array::scale(freedoms[index].along, dq);
            dw_achieved = array::add(dw_achieved, omega);
            dv_rot = array::add(dv_rot, array::cross(freedoms[index].point, omega));
        }
    }

    let ang_residual = array::norm(array::sub(dw_local, dw_achieved));
    let ang_scale = array::norm(target_vel.angular)
        .max(array::norm(parent_vel.angular))
        .max(array::norm(dw_local));
    let ang_tol = VELOCITY_REL_TOL * ang_scale + VELOCITY_ABS_TOL;
    if !ang_residual.is_finite() || ang_residual > ang_tol {
        return None;
    }

    // Step 2: solve translational (slide) freedoms from the remaining linear
    // velocity after subtracting rotational lever-arm contributions.
    let dv_rem = array::sub(dv_local, dv_rot);
    let mut slide_indices = Vec::new();
    let mut slide_axes = Vec::new();
    for (index, freedom) in freedoms.iter().enumerate() {
        if freedom.motion == Motion::Slide {
            slide_indices.push(index);
            slide_axes.push(freedom.along);
        }
    }
    let mut dv_slide = [0.0; 3];
    let solved_slides = solve_3xk(&slide_axes, dv_rem);
    for (&index, dq) in slide_indices.iter().zip(solved_slides) {
        speeds[index] = Speed::Scalar(dq);
        dv_slide = array::add(dv_slide, array::scale(freedoms[index].along, dq));
    }

    let lin_residual = array::norm(array::sub(dv_rem, dv_slide));
    let lin_scale = array::norm(target_vel.linear)
        + array::norm(parent_vel.linear)
        + array::norm(dv_rot)
        + array::norm(parent_vel.angular) * array::norm(arm);
    let lin_tol = VELOCITY_REL_TOL * lin_scale + VELOCITY_ABS_TOL;
    if !lin_residual.is_finite() || lin_residual > lin_tol {
        return None;
    }

    let all_finite = speeds.iter().all(|speed| match *speed {
        Speed::Scalar(v) => v.is_finite(),
        Speed::Ball(w) => w.iter().all(|v| v.is_finite()),
    });
    all_finite.then_some(speeds)
}

/// Least-squares solution to the `3 × k` linear system `cols * x = rhs` via
/// column-pivoted Householder QR. Dependent columns receive `0.0`.
fn solve_3xk(cols: &[[f64; 3]], rhs: [f64; 3]) -> Vec<f64> {
    let k = cols.len();
    if k == 0 {
        return Vec::new();
    }
    if k == 1 {
        let col = cols[0];
        let denom = array::dot(col, col);
        let value = if denom > RANK_TOL_SQ {
            array::dot(col, rhs) / denom
        } else {
            0.0
        };
        return vec![value];
    }

    let mut a: Vec<[f64; 3]> = cols.to_vec();
    let mut perm: Vec<usize> = (0..k).collect();
    let mut b = rhs;
    let max_rank = k.min(3);
    let mut rank = 0;

    for r in 0..max_rank {
        let mut best_col = r;
        let mut best_norm2 = 0.0;
        for (c, col) in a.iter().enumerate().skip(r) {
            let norm2: f64 = col[r..].iter().map(|v| v * v).sum();
            if norm2 > best_norm2 {
                best_norm2 = norm2;
                best_col = c;
            }
        }
        if best_norm2 <= RANK_TOL_SQ {
            break;
        }
        a.swap(r, best_col);
        perm.swap(r, best_col);

        let norm = best_norm2.sqrt();
        let pivot = a[r][r];
        let alpha = if pivot >= 0.0 { -norm } else { norm };
        let mut v = [0.0; 3];
        v[r] = pivot - alpha;
        v[(r + 1)..3].copy_from_slice(&a[r][(r + 1)..3]);
        let v_norm2: f64 = v[r..].iter().map(|val| val * val).sum();
        if v_norm2 > 0.0 {
            for col in a.iter_mut().skip(r) {
                let dot: f64 = v[r..].iter().zip(&col[r..]).map(|(x, y)| x * y).sum();
                let factor = 2.0 * dot / v_norm2;
                for (cell, &v_row) in col[r..].iter_mut().zip(&v[r..]) {
                    *cell -= factor * v_row;
                }
            }
            let dot_b: f64 = v[r..].iter().zip(&b[r..]).map(|(x, y)| x * y).sum();
            let factor_b = 2.0 * dot_b / v_norm2;
            for (b_row, &v_row) in b[r..].iter_mut().zip(&v[r..]) {
                *b_row -= factor_b * v_row;
            }
        }
        rank += 1;
    }

    let mut y = [0.0; 3];
    for r in (0..rank).rev() {
        let mut sum = b[r];
        for (col, &y_c) in a.iter().zip(&y).take(rank).skip(r + 1) {
            sum -= col[r] * y_c;
        }
        y[r] = sum / a[r][r];
    }

    let mut out: Vec<f64> = (0..k).map(|_| 0.0).collect();
    for (&col_idx, &val) in perm.iter().zip(&y).take(rank) {
        out[col_idx] = val;
    }
    out
}

fn clean_scalar(value: f64) -> f64 {
    if value == 0.0 {
        0.0
    } else {
        value
    }
}

fn clean_velocity(velocity: Velocity) -> Velocity {
    Velocity {
        linear: velocity.linear.map(clean_scalar),
        angular: velocity.angular.map(clean_scalar),
    }
}

fn clean_speed(speed: Speed) -> Speed {
    match speed {
        Speed::Scalar(value) => Speed::Scalar(clean_scalar(value)),
        Speed::Ball(values) => Speed::Ball(values.map(clean_scalar)),
    }
}

#[cfg(test)]
mod tests {
    use super::solve_3xk;
    use cadmpeg_ir::math::array;

    fn residual(cols: &[[f64; 3]], x: &[f64], rhs: [f64; 3]) -> f64 {
        let mut sum = [0.0; 3];
        for (col, &val) in cols.iter().zip(x) {
            sum = array::add(sum, array::scale(*col, val));
        }
        array::norm(array::sub(rhs, sum))
    }

    #[test]
    fn solve_3xk_handles_full_rank_oblique_and_gimbal_lock() {
        let cols_1 = [[0.0, 0.0, 1.0]];
        let x1 = solve_3xk(&cols_1, [0.0, 0.0, 3.5]);
        assert!((x1[0] - 3.5).abs() < 1e-12);
        assert!(residual(&cols_1, &x1, [0.0, 0.0, 3.5]) < 1e-12);

        // Oblique 2D axes in XY plane.
        let cols_2 = [[1.0, 0.0, 0.0], [0.6, 0.8, 0.0]];
        let rhs_2 = [2.2, 1.6, 0.0]; // 1.0 * c0 + 2.0 * c1
        let x2 = solve_3xk(&cols_2, rhs_2);
        assert!((x2[0] - 1.0).abs() < 1e-12);
        assert!((x2[1] - 2.0).abs() < 1e-12);
        assert!(residual(&cols_2, &x2, rhs_2) < 1e-12);

        // Gimbal lock: col 0 and col 2 collinear.
        let cols_3 = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [1.0, 0.0, 0.0]];
        let rhs_feasible = [4.0, -3.0, 0.0];
        let x3 = solve_3xk(&cols_3, rhs_feasible);
        assert!(residual(&cols_3, &x3, rhs_feasible) < 1e-12);

        // Infeasible off-plane component leaves full Z residual.
        let rhs_infeasible = [4.0, -3.0, 0.5];
        let x3_bad = solve_3xk(&cols_3, rhs_infeasible);
        assert!((residual(&cols_3, &x3_bad, rhs_infeasible) - 0.5).abs() < 1e-12);
    }
}
