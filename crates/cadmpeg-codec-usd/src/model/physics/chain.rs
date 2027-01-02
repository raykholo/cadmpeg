// SPDX-License-Identifier: Apache-2.0
//! Reads a chain of joints and links as the one joint that it states
//! (spec §16.4).
//!
//! A chain is read as one joint only where that joint states all that the
//! chain does. Every other link is a body, and its joints are joints.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::ops::joint::turn_within;
use cadmpeg_ir::design::ops::shared::DriveAxis;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::queries::joint_sides::ROTATION_TOLERANCE;
use cadmpeg_ir::transform::Transform;

use super::{joint_frame, PendingJoint};
use crate::joint::{instance, slid, source_axis};
use crate::schema::physics::{
    joint, mass, JointData, JointType, Limit, FILTERED_PAIRS, FILTERED_PAIRS_API, LINK_API,
    LINK_INERTIA, LINK_MASS, STILL,
};
use crate::schema::physx::{applied, axis_freedom, split, Freedom};
use crate::schema::xform::local_transform;
use crate::schema::{real, Issues};
use crate::stage::{Prim, Stage};

/// The largest part by which a number of single precision is off its value.
const SINGLE_PRECISION: f64 = 1e-6;

/// One step prim of a collapsed multi-freedom chain.
#[derive(Debug, Clone)]
pub(in crate::model) struct ChainStep {
    /// Path of the first joint prim of the collapsed chain.
    pub(in crate::model) joint_path: String,
    /// Freedom of this step in the collapsed joint's frame.
    pub(in crate::model) freedom: DriveAxis,
    /// Whether the collapsed chain has two translation freedoms (a planar joint).
    pub(in crate::model) planar: bool,
}

/// The chains of a stage that are one joint each.
#[derive(Debug, Default)]
pub(in crate::model) struct Chains {
    /// Each collapsed link prim path mapped to its chain's outer bodies.
    links: BTreeMap<String, [Option<String>; 2]>,
    /// Each step prim path of every collapsed chain.
    steps: BTreeMap<String, ChainStep>,
    /// The paths of the joints of each chain, and the joint that they are.
    rows: Vec<(Vec<String>, JointData)>,
}

impl Chains {
    /// The chains of `stage`, whose unit is `scale` millimetres.
    pub(in crate::model) fn of(stage: &Stage<'_>, scale: f64) -> Self {
        let links: BTreeSet<&str> = stage
            .prims
            .iter()
            .filter(|prim| is_bare_link(prim, scale))
            .map(|prim| prim.path.as_str())
            .collect();
        if links.is_empty() {
            return Self::default();
        }
        let mut joints: Vec<(&Prim<'_>, JointData)> = Vec::new();
        let mut couplings: Vec<(&Prim<'_>, JointData)> = Vec::new();
        for prim in &stage.prims {
            let Some(kind) = prim.type_name().and_then(JointType::of) else {
                continue;
            };
            // The joints are read again with their issues.
            let data = joint(prim, kind, &mut Issues::default());
            if matches!(kind, JointType::Gear | JointType::RackPinion) {
                couplings.push((prim, data));
            } else {
                joints.push((prim, data));
            }
        }
        let end = |data: &JointData, side: usize| -> Option<String> {
            let body = data.bodies.as_ref()?.get(side)?.clone()?;
            links.contains(body.as_str()).then_some(body)
        };
        // The non-coupling joints that name each link, per side.
        let mut named: [BTreeMap<String, Vec<usize>>; 2] = Default::default();
        for (index, (_, data)) in joints.iter().enumerate() {
            for (side, named) in named.iter_mut().enumerate() {
                if let Some(link) = end(data, side) {
                    named.entry(link).or_default().push(index);
                }
            }
        }
        let mut chains = Self::default();
        for (prim, data) in &joints {
            if end(data, 0).is_some() {
                continue;
            }
            let mut row = vec![(*prim, data)];
            let mut held = BTreeSet::new();
            let mut next = end(data, 1);
            while let Some(link) = next {
                let after = match [0, 1].map(|side| named[side].get(&link).map(Vec::as_slice)) {
                    [Some([after]), Some([_])] => joints.get(*after),
                    _ => None,
                };
                held.insert(link);
                let Some((prim, data)) = after else {
                    row.clear();
                    break;
                };
                row.push((prim, data));
                next = end(data, 1);
            }
            if row.len() <= 1 {
                continue;
            }
            let row_paths: BTreeSet<&str> =
                row.iter().map(|(prim, _)| prim.path.as_str()).collect();
            // Reject collapsing a link if a coupling uses it without coupling a
            // joint of this chain.
            let coupling_fits = couplings.iter().all(|(_, coupling_data)| {
                let uses_link = coupling_data
                    .bodies
                    .iter()
                    .flatten()
                    .flatten()
                    .any(|body| held.contains(body));
                !uses_link
                    || coupling_data
                        .coupled
                        .iter()
                        .flatten()
                        .any(|target| row_paths.contains(target.as_str()))
            });
            if !coupling_fits {
                continue;
            }
            let joint = whole(stage, &row).filter(|_| stands(stage, &row, scale) == Some(true));
            if let Some((joint, freedoms, planar)) = joint {
                let outer_bodies = joint.bodies.clone().unwrap_or([None, None]);
                let first_path = row[0].0.path.clone();
                for link in held {
                    chains.links.insert(link, outer_bodies.clone());
                }
                let mut paths = Vec::with_capacity(row.len());
                for ((step_prim, _), step_freedom) in row.iter().zip(freedoms) {
                    paths.push(step_prim.path.clone());
                    chains.steps.insert(
                        step_prim.path.clone(),
                        ChainStep {
                            joint_path: first_path.clone(),
                            freedom: step_freedom,
                            planar,
                        },
                    );
                }
                chains.rows.push((paths, joint));
            }
        }
        chains
    }

    /// Whether `prim` is the body between two joints of a chain.
    pub(in crate::model) fn link(&self, prim: &Prim<'_>) -> bool {
        self.links.contains_key(&prim.path)
    }

    /// The collapsed chain step that `path` states, if any.
    pub(in crate::model) fn step(&self, path: &str) -> Option<&ChainStep> {
        self.steps.get(path)
    }

    /// All step prim paths of collapsed chains, with their step metadata.
    pub(in crate::model) fn step_paths(&self) -> impl Iterator<Item = (&str, &ChainStep)> {
        self.steps.iter().map(|(path, step)| (path.as_str(), step))
    }

    /// `joints` with each chain as one joint at the path of its first one,
    /// couplings referencing collapsed links rewritten to the chain's outer
    /// bodies, and the first and last body of each chain.
    pub(super) fn joined(
        &self,
        joints: Vec<PendingJoint>,
    ) -> (Vec<PendingJoint>, BTreeSet<[String; 2]>) {
        let paths: BTreeSet<String> = joints.iter().map(|joint| joint.path.clone()).collect();
        let mut firsts = BTreeMap::new();
        let mut rest = BTreeSet::new();
        let mut pairs = BTreeSet::new();
        for (row, data) in &self.rows {
            let [first, others @ ..] = row.as_slice() else {
                continue;
            };
            if !row.iter().all(|path| paths.contains(path)) {
                continue;
            }
            firsts.insert(first, data);
            rest.extend(others);
            if let Some([Some(first), Some(last)]) = &data.bodies {
                pairs.insert([first.clone(), last.clone()]);
            }
        }
        let joints = joints
            .into_iter()
            .filter(|joint| !rest.contains(&joint.path))
            .map(|mut joint| {
                if let Some(data) = firsts.get(&joint.path) {
                    return PendingJoint {
                        chained: true,
                        data: (*data).clone(),
                        ..joint
                    };
                }
                if matches!(joint.data.kind, JointType::Gear | JointType::RackPinion) {
                    self.rewrite_coupling_bodies(&mut joint.data);
                }
                joint
            })
            .collect();
        (joints, pairs)
    }

    fn rewrite_coupling_bodies(&self, data: &mut JointData) {
        let Some(bodies) = data.bodies.as_mut() else {
            return;
        };
        for side in 0..2 {
            let other_side = usize::from(side == 0);
            let Some(link_path) = bodies[side].as_deref() else {
                continue;
            };
            let Some([first_body, last_body]) = self.links.get(link_path) else {
                continue;
            };
            let replacement = if last_body.is_some() && *last_body != bodies[other_side] {
                last_body.clone()
            } else if first_body.is_some() && *first_body != bodies[other_side] {
                first_body.clone()
            } else {
                last_body.clone().or_else(|| first_body.clone())
            };
            bodies[side] = replacement;
            data.positions[side] = [0.0; 3];
            data.rotations[side] = [1.0, 0.0, 0.0, 0.0];
        }
    }
}

/// Whether `prim` states a link and nothing else.
fn is_bare_link(prim: &Prim<'_>, scale: f64) -> bool {
    if !prim.api_schemas().contains(LINK_API) {
        return false;
    }
    let near = |value: f64, expected: f64| (value / expected - 1.0).abs() < SINGLE_PRECISION;
    let data = mass(prim, &mut Issues::default());
    let moment = LINK_INERTIA / scale.powi(2);
    prim.type_name() == Some("Xform")
        && prim.children.is_empty()
        && prim.api_schemas() == BTreeSet::from([LINK_API, "PhysicsMassAPI", "PhysicsRigidBodyAPI"])
        && prim.property_names().iter().all(|name| {
            name.starts_with("xformOp")
                || matches!(*name, "physics:mass" | "physics:diagonalInertia")
        })
        && data.mass.is_some_and(|mass| near(mass, LINK_MASS))
        && data
            .diagonal_inertia
            .is_some_and(|moments| moments.iter().all(|value| near(*value, moment)))
}

/// The one freedom of a joint of a chain. `None` where the joint states what
/// one freedom of a joint does not.
fn freedom(prim: &Prim<'_>, data: &JointData) -> Option<DriveAxis> {
    let axis = source_axis(data.axis);
    let (freedom, sole) = match data.kind {
        JointType::Revolute => (DriveAxis::Rotation { axis }, "angular"),
        JointType::Prismatic => (DriveAxis::Translation { axis }, "linear"),
        _ => return None,
    };
    let known = applied(prim).into_iter().all(|schema| {
        let (base, instance) = split(schema);
        match base {
            "PhysicsDriveAPI" | "PhysicsJointStateAPI" => instance == Some(sole),
            "NewtonMimicAPI" => instance.is_none(),
            "PhysxMimicJointAPI" => instance.is_some_and(|inst| {
                let matches_axis = crate::joint::drive_axis(inst) == Some(freedom)
                    || axis_freedom(inst)
                        .is_some_and(|kind| (kind == Freedom::Angular) == freedom.is_rotation());
                let has_solver_params = prim
                    .has_attribute(&format!("physxMimicJoint:{inst}:dampingRatio"))
                    || prim.has_attribute(&format!("physxMimicJoint:{inst}:naturalFrequency"));
                matches_axis && !has_solver_params
            }),
            _ => false,
        }
    });
    let velocity = format!("state:{sole}:physics:velocity");
    let plain = data.enabled
        && data.real_options.is_empty()
        && data.collision.is_none()
        && data.dropped.is_empty()
        && !data.limit.locks()
        && !prim.has_attribute(&velocity);
    (known && plain).then_some(freedom)
}

/// Whether `pos` is zero or a perpendicular sideways shift of a prismatic
/// joint frame (used when a rack lies on its pinion's axis).
fn is_perp_shift(data: &JointData, pos: [f64; 3]) -> bool {
    if pos == [0.0; 3] {
        return true;
    }
    if data.kind != JointType::Prismatic {
        return false;
    }
    let along = match data.axis {
        'X' => pos[0],
        'Y' => pos[1],
        _ => pos[2],
    };
    let norm = pos.iter().fold(0.0_f64, |acc, v| acc.max(v.abs()));
    along.abs() <= SINGLE_PRECISION * norm.max(1.0)
}

/// Removes a sideways shift `link_shift` (in `link_path`'s frame) from an outer
/// joint position `outer_pos` in `outer_body`'s frame.
fn unshift_outer(
    stage: &Stage<'_>,
    outer_body: Option<&str>,
    outer_pos: [f64; 3],
    link_path: &str,
    link_shift: [f64; 3],
) -> Option<[f64; 3]> {
    if link_shift == [0.0; 3] {
        return Some(outer_pos);
    }
    let aside_world = world(stage, link_path)?
        .apply_vector(Vector3::new(link_shift[0], link_shift[1], link_shift[2]))?
        .get();
    let body_world = match outer_body {
        Some(path) => world(stage, path)?,
        None => Transform::identity(),
    };
    let local = body_world
        .try_inverse_affine()
        .ok()?
        .apply_vector(aside_world)?
        .get();
    Some([
        outer_pos[0] - local.x,
        outer_pos[1] - local.y,
        outer_pos[2] - local.z,
    ])
}

/// The joint that the joints of `chain` are together: one or two slides, then
/// at most one turn. `None` where they are not in a row, or leave a motion that
/// no chain states.
fn whole(
    stage: &Stage<'_>,
    chain: &[(&Prim<'_>, &JointData)],
) -> Option<(JointData, Vec<DriveAxis>, bool)> {
    use DriveAxis::{Rotation, Translation};
    let ([(_, first), .., (_, last)], true) = (chain, chain.len() > 1) else {
        return None;
    };
    for pair in chain.windows(2) {
        let [(_, before), (_, next)] = pair else {
            return None;
        };
        let still = is_perp_shift(before, before.positions[1])
            && is_perp_shift(next, next.positions[0])
            && before.rotations[1] == [1.0, 0.0, 0.0, 0.0]
            && next.rotations[0] == [1.0, 0.0, 0.0, 0.0];
        if !still || before.outside_articulation != next.outside_articulation {
            return None;
        }
    }
    let freedoms = chain
        .iter()
        .map(|(prim, data)| freedom(prim, data))
        .collect::<Option<Vec<_>>>()?;
    let mut limits: BTreeMap<String, Limit> = DriveAxis::ALL
        .into_iter()
        .map(|freedom| (instance(freedom).to_owned(), Limit::LOCKED))
        .collect();
    let planar = match freedoms.as_slice() {
        [Translation { .. }, Rotation { .. }] => false,
        [Translation { axis: a }, Translation { axis: b }, Rotation { axis: c }]
            if a != b && b != c && a != c =>
        {
            true
        }
        // The planar joint of two slides cannot turn.
        [Translation { axis: a }, Translation { axis: b }] if a != b => {
            let axis = [FrameAxis::X, FrameAxis::Y, FrameAxis::Z]
                .into_iter()
                .find(|axis| axis != a && axis != b)?;
            let still = Limit {
                low: Some(0.0),
                high: Some(0.0),
            };
            limits.insert(instance(Rotation { axis }).to_owned(), still);
            true
        }
        _ => return None,
    };
    let mut drives = Vec::new();
    for ((_, data), &freedom) in chain.iter().zip(&freedoms) {
        let name = instance(freedom);
        limits.insert(name.to_owned(), data.limit.clone());
        for drive in &data.drives {
            let mut drive = drive.clone();
            name.clone_into(&mut drive.instance);
            drives.push(drive);
        }
    }
    let [first_body, first_link] = first.bodies.clone()?;
    let [last_link, last_body] = last.bodies.clone()?;
    let first_pos = match first_link.as_deref() {
        Some(link) => unshift_outer(
            stage,
            first_body.as_deref(),
            first.positions[0],
            link,
            first.positions[1],
        )?,
        None => first.positions[0],
    };
    let last_pos = match last_link.as_deref() {
        Some(link) => unshift_outer(
            stage,
            last_body.as_deref(),
            last.positions[1],
            link,
            last.positions[0],
        )?,
        None => last.positions[1],
    };
    Some((
        JointData {
            kind: JointType::Generic,
            bodies: Some([first_body, last_body]),
            positions: [first_pos, last_pos],
            rotations: [first.rotations[0], last.rotations[1]],
            limit: Limit::FREE,
            limits,
            drives,
            ..(*first).clone()
        },
        freedoms,
        planar,
    ))
}

/// The world-space `(origin, direction)` of a one-freedom USD joint prim at
/// `path`, with the origin in millimetres (scene units multiplied by `scale`).
pub(super) fn world_axis(stage: &Stage<'_>, path: &str, scale: f64) -> Option<(Point3, Vector3)> {
    let prim = stage.find(path)?;
    let kind = prim.type_name().and_then(JointType::of)?;
    if !matches!(kind, JointType::Revolute | JointType::Prismatic) {
        return None;
    }
    let data = joint(prim, kind, &mut Issues::default());
    let body0 = match data.bodies.as_ref()?[0].as_deref() {
        Some(body) => world(stage, body)?,
        None => Transform::identity(),
    };
    let frame = Transform::from(joint_frame(&data, 0)?);
    let placed = body0.compose(frame).ok()?;
    let (origin, along) = crate::joint::frame_axis(&placed, source_axis(data.axis))?;
    let origin = Point3::new(origin.x * scale, origin.y * scale, origin.z * scale);
    Some((origin, along))
}

/// Whether each joint of `chain` is at its stated position where the bodies
/// and the links stand. One joint states no other start than the place of its
/// two bodies. `None` where a body has no rigid place.
fn stands(stage: &Stage<'_>, chain: &[(&Prim<'_>, &JointData)], scale: f64) -> Option<bool> {
    let place = |data: &JointData, side: usize| {
        let body = match &data.bodies.as_ref()?[side] {
            Some(body) => world(stage, body)?,
            None => Transform::identity(),
        };
        let frame = Transform::from(joint_frame(data, side)?);
        let (place, _) = body.compose(frame).ok()?.scaled_rigid(ROTATION_TOLERANCE)?;
        Some(Transform::from(place))
    };
    let mut links = chain.len();
    for (prim, data) in chain {
        links = links.checked_sub(1)?;
        let freedom = freedom(prim, data)?;
        let [first, second] = [place(data, 0)?, place(data, 1)?];
        let apart = first.try_inverse_affine().ok()?.compose(second).ok()?;
        let at = freedom.coordinate(&apart);
        let sole = if freedom.is_rotation() {
            "angular"
        } else {
            "linear"
        };
        let state = format!("state:{sole}:physics:position");
        let stated = real(prim, &state, &mut Issues::default()).unwrap_or(0.0);
        let far = first.translation().get().norm() + second.translation().get().norm();
        // The writer leaves out a position below `STILL`.
        let still = if freedom.is_rotation() {
            let limits = data.limit.range();
            let is_at = |turn: f64| {
                let off = (turn_within(turn, limits, 360.0) - stated).abs();
                off <= 2.0 * STILL + stated.abs() * SINGLE_PRECISION
            };
            // A half turn is the same one in either sense.
            let at = at.to_degrees();
            is_at(at) || at.abs() > 180.0 - STILL && is_at(at - 360.0_f64.copysign(at))
        } else {
            (at - stated).abs() <= 2.0 * STILL / scale + (far + stated.abs()) * SINGLE_PRECISION
        };
        if !still {
            return Some(false);
        }
        // A link is on the axis of its joint. The second body of the chain is
        // where the source places it.
        if links > 0 {
            let DriveAxis::Translation { axis } = freedom else {
                return Some(false);
            };
            let near = STILL / scale + far * SINGLE_PRECISION;
            if !apart.agrees_with(slid(axis, at)?, near, ROTATION_TOLERANCE) {
                return Some(false);
            }
        }
    }
    Some(true)
}

/// The place of the prim at `path` in the coordinates of the stage.
fn world(stage: &Stage<'_>, path: &str) -> Option<Transform> {
    let mut world = Transform::identity();
    let mut path = path;
    while !path.is_empty() {
        let local = local_transform(stage.find(path)?, &mut Issues::default()).ok()?;
        world = local.matrix.compose(world).ok()?;
        if local.resets_stack {
            break;
        }
        path = path.rsplit_once('/')?.0;
    }
    Some(world)
}

/// The paths of the prims that name a body in [`FILTERED_PAIRS`] to which no
/// chain in `pairs` connects them.
pub(super) fn unread_filters(stage: &Stage<'_>, pairs: &BTreeSet<[String; 2]>) -> Vec<String> {
    let chained = |prim: &Prim<'_>| {
        let targets = prim.authored_relationship_targets(FILTERED_PAIRS);
        let mut targets = targets.into_iter().peekable();
        targets.peek().is_some() && targets.all(|other| pairs.contains(&[other, prim.path.clone()]))
    };
    let prims = stage.prims.iter();
    prims
        .filter(|prim| prim.api_schemas().contains(FILTERED_PAIRS_API) && !chained(prim))
        .map(|prim| prim.path.clone())
        .collect()
}
