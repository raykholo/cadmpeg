// SPDX-License-Identifier: Apache-2.0
//! Writes a joint that slides and has one more freedom as a chain of joints
//! with one freedom each (spec §16.4).
//!
//! `PhysX` locks each translation of a `PhysicsJoint` in an articulation. A
//! light body, the link, is thus between two joints of the chain.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::joint::turn_within;
use cadmpeg_ir::design::ops::shared::{
    AxisLimits, DriveAxis, Joint, JointDrive, JointKind, JointMotion,
};
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::physics::PhysicsTarget;
use cadmpeg_ir::queries::joint_sides::ROTATION_TOLERANCE;
use cadmpeg_ir::queries::joint_trees::JointTree;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::super::physx::{
    joint_placeholder, joint_step_placeholder, link_placeholder, placeholder,
};
use super::super::text::{api_schemas, float, Names};
use super::super::{display_name, turn_transform, Placement, Writer};
use super::{aside_in, joint_type, GenericAxisBounds, PrimPhysics};
use crate::joint::{instance, slid};
use crate::schema::physics::{FILTERED_PAIRS, LINK_API, LINK_INERTIA, LINK_MASS, STILL};

/// The body on one side of a written one-freedom joint.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum StepBody {
    World,
    Occurrence(OccurrenceId),
    Link { joint: FeatureId, after: usize },
}

/// Maps a written chain freedom back to the source joint's freedom.
pub(super) fn source_freedom(motion: &JointMotion, written: DriveAxis) -> DriveAxis {
    match (motion, written) {
        (JointMotion::Cylindrical { axis }, DriveAxis::Translation { .. }) => {
            DriveAxis::Translation { axis: *axis }
        }
        (JointMotion::Cylindrical { axis }, DriveAxis::Rotation { .. }) => {
            DriveAxis::Rotation { axis: *axis }
        }
        (_, freedom) => freedom,
    }
}

/// Whether the limits of a planar joint hold its rotation at zero, with no
/// drive and no offset from zero in `apart`.
fn planar_holds_turn(joint: &Joint, freedom: DriveAxis, apart: Option<&Transform>) -> bool {
    let JointKind::Motion { limits, drives, .. } = &joint.kind else {
        return false;
    };
    let locked_at_zero = limits.iter().any(|entry| match entry {
        AxisLimits::Rotation {
            axis,
            limits: Some(bounds),
            ..
        } if DriveAxis::Rotation { axis: *axis } == freedom => {
            matches!(
                (&bounds.min, &bounds.max),
                (Some(Dimension::Literal(min)), Some(Dimension::Literal(max)))
                    if min.get() == 0.0 && max.get() == 0.0
            )
        }
        _ => false,
    });
    if !locked_at_zero || drives.iter().any(|drive| drive.axis == freedom) {
        return false;
    }
    apart.is_none_or(|apart| {
        let angle = freedom.coordinate(apart).to_degrees();
        turn_within(angle, [Some(0.0); 2], 360.0).abs() <= STILL
    })
}

/// The ordered `(written_freedom, source_freedom)` steps that a chained joint
/// writes: translations first, then at most one rotation.
pub(super) fn steps_of(joint: &Joint, apart: Option<&Transform>) -> Vec<(DriveAxis, DriveAxis)> {
    let JointKind::Motion { motion, .. } = &joint.kind else {
        return Vec::new();
    };
    // A cylindrical joint is written about the z axis of its frames.
    let along_z = JointMotion::Cylindrical { axis: FrameAxis::Z };
    let written = match motion {
        JointMotion::Cylindrical { .. } => &along_z,
        other => other,
    };
    let left = |rotation: bool| {
        DriveAxis::ALL.into_iter().filter(move |freedom| {
            freedom.is_rotation() == rotation && written.leaves(*freedom) == Some(true)
        })
    };
    let planar = matches!(written, JointMotion::Planar { .. });
    let turns = left(true).filter(|turn| !(planar && planar_holds_turn(joint, *turn, apart)));
    left(false)
        .chain(turns)
        .map(|freedom| (freedom, source_freedom(motion, freedom)))
        .collect()
}

/// Whether `joint` slides and has one more freedom, and states no property that
/// only one prim can hold.
fn needs_chain(joint: &Joint) -> bool {
    let JointKind::Motion { motion, .. } = &joint.kind else {
        return false;
    };
    let native = |name: &str| name.starts_with("usd:");
    matches!(
        motion,
        JointMotion::Cylindrical { .. } | JointMotion::Planar { .. } | JointMotion::PinSlot { .. }
    ) && joint_type(joint) == Some("PhysicsJoint")
        && !joint.native_options.keys().any(|key| native(key.as_str()))
}

/// The joints of `trees` that are written as chains: those of an articulation
/// for which `whole` holds. A joint that holds the root of its articulation is
/// one prim, which has the root schema.
pub(super) fn chained(
    ir: &CadIr,
    trees: &[JointTree<'_>],
    whole: impl Fn(&FeatureId) -> bool,
) -> BTreeSet<FeatureId> {
    let model = &ir.model;
    let definitions: BTreeMap<_, _> = model
        .product_definitions
        .iter()
        .map(|definition| (&definition.id, definition))
        .collect();
    let prototypes: BTreeMap<_, _> = model
        .occurrences
        .iter()
        .map(|occurrence| (&occurrence.id, &occurrence.prototype))
        .collect();
    // An articulation root on an enclosing assembly or world prim governs
    // every tree nested inside it.
    let mut rooted_occurrences: BTreeSet<&OccurrenceId> = BTreeSet::new();
    let mut pending_defs = Vec::new();
    let mut visited_defs = BTreeSet::new();
    for articulation in &model.articulations {
        if articulation.joint.is_some() {
            continue;
        }
        match &articulation.root.entity {
            PhysicsTarget::Occurrence { occurrence } => {
                rooted_occurrences.insert(occurrence);
                if let Some(&prototype) = prototypes.get(occurrence) {
                    pending_defs.push(prototype);
                }
            }
            PhysicsTarget::Definition { definition } => {
                for occurrence in &model.occurrences {
                    if &occurrence.prototype == definition {
                        rooted_occurrences.insert(&occurrence.id);
                    }
                }
                pending_defs.push(definition);
            }
            PhysicsTarget::Body { .. } => {}
        }
    }
    while let Some(def_id) = pending_defs.pop() {
        if !visited_defs.insert(def_id) {
            continue;
        }
        let Some(definition) = definitions.get(def_id) else {
            continue;
        };
        for child in &definition.occurrences {
            rooted_occurrences.insert(child);
            if let Some(&prototype) = prototypes.get(child) {
                pending_defs.push(prototype);
            }
        }
    }
    let root_joints: BTreeSet<&FeatureId> = model
        .articulations
        .iter()
        .filter_map(|articulation| articulation.joint.as_ref())
        .collect();
    let rooted = |tree: &&JointTree<'_>| {
        let mut components = tree.joints.iter().map(|held| held.child);
        let in_root = rooted_occurrences.contains(tree.base)
            || components.any(|id| rooted_occurrences.contains(id));
        in_root
            || tree
                .joints
                .iter()
                .any(|held| root_joints.contains(&held.feature.id))
    };
    trees
        .iter()
        .filter(rooted)
        .flat_map(|tree| &tree.joints)
        .filter(|held| needs_chain(held.joint) && whole(&held.feature.id))
        .filter(|held| !root_joints.contains(&held.feature.id))
        .map(|held| held.feature.id.clone())
        .collect()
}

/// The property that keeps a component from colliding with those that chains
/// connect it to, as one joint between them does.
pub(super) fn filter_line(others: &BTreeSet<OccurrenceId>) -> String {
    let targets: Vec<String> = others
        .iter()
        .filter_map(|occurrence| {
            placeholder(&cadmpeg_ir::physics::solver::SolverTarget::Occurrence {
                occurrence: occurrence.clone(),
            })
        })
        .map(|key| format!("<{key}>"))
        .collect();
    format!("rel {FILTERED_PAIRS} = [{}]", targets.join(", "))
}

/// A joint as a chain holds it.
pub(super) struct Chain<'a> {
    pub(super) id: &'a FeatureId,
    pub(super) source_name: Option<&'a str>,
    /// The name of the first prim.
    pub(super) name: String,
    pub(super) joint: &'a Joint,
    /// Ordered `(written_freedom, source_freedom)` steps.
    pub(super) steps: Vec<(DriveAxis, DriveAxis)>,
    /// The path of the body and the frame of each side.
    pub(super) sides: [(Option<String>, Transform); 2],
    /// The place of the first body in the document.
    pub(super) place: Transform,
    /// The place of the second body in the document, if placed.
    pub(super) second_place: Option<Transform>,
    pub(super) limits: Vec<GenericAxisBounds>,
    pub(super) positions: Vec<(&'static str, f64)>,
    pub(super) drives: Vec<(String, JointDrive)>,
    /// Per-written-axis zero shifts in radians or millimetres.
    pub(super) zeros: BTreeMap<DriveAxis, f64>,
    /// Per-written-axis sideways shifts in millimetres of the document.
    pub(super) asides: BTreeMap<DriveAxis, Vector3>,
    /// Per-written-axis synthesized mimic schemas and attributes.
    pub(super) mimics: BTreeMap<DriveAxis, PrimPhysics>,
}

impl Chain<'_> {
    fn position(&self, freedom: DriveAxis) -> Option<f64> {
        let mut positions = self.positions.iter();
        let held = positions.find(|(axis, _)| *axis == instance(freedom));
        held.map(|(_, position)| *position)
    }
}

/// The written `(body0, body1)` of the one-freedom joint for `coord`.
pub(super) fn step_bodies(
    attached: &BTreeMap<FeatureId, super::Attached>,
    child_first: &BTreeSet<FeatureId>,
    chain_steps: &BTreeMap<FeatureId, Vec<(DriveAxis, DriveAxis)>>,
    coord: &super::Coord,
) -> Option<[(StepBody, Transform); 2]> {
    let [first, second] = &attached.get(&coord.0)?.sides;
    let to_body = |(occ, frame): &(Option<OccurrenceId>, Transform)| {
        let body = match occ {
            Some(id) => StepBody::Occurrence(id.clone()),
            None => StepBody::World,
        };
        (body, *frame)
    };
    let [parent, child] = if child_first.contains(&coord.0) {
        [to_body(second), to_body(first)]
    } else {
        [to_body(first), to_body(second)]
    };
    let Some(steps) = chain_steps.get(&coord.0) else {
        return Some([parent, child]);
    };
    let step_index = steps.iter().position(|(_, source)| *source == coord.1)?;
    let body0 = if step_index == 0 {
        parent
    } else {
        (
            StepBody::Link {
                joint: coord.0.clone(),
                after: step_index - 1,
            },
            Transform::identity(),
        )
    };
    let body1 = if step_index + 1 == steps.len() {
        child
    } else {
        (
            StepBody::Link {
                joint: coord.0.clone(),
                after: step_index,
            },
            Transform::identity(),
        )
    };
    Some([body0, body1])
}

/// The body that `coord`'s joint moves, with its frame: for a chain step, its
/// child body; otherwise the body that `other` does not move against.
pub(super) fn moving(
    attached: &BTreeMap<FeatureId, super::Attached>,
    child_first: &BTreeSet<FeatureId>,
    chain_steps: &BTreeMap<FeatureId, Vec<(DriveAxis, DriveAxis)>>,
    coord: &super::Coord,
    other: &super::Coord,
) -> Option<(StepBody, Transform)> {
    let [body0, body1] = step_bodies(attached, child_first, chain_steps, coord)?;
    if chain_steps.contains_key(&coord.0) {
        return Some(body1);
    }
    let other_bodies = step_bodies(attached, child_first, chain_steps, other);
    let base = |side: &(StepBody, Transform)| {
        other_bodies
            .as_ref()
            .is_some_and(|sides| sides.iter().any(|(on, _)| *on == side.0))
    };
    let mut held = [body1, body0]
        .into_iter()
        .filter(|(body, _)| !matches!(body, StepBody::World));
    let first = held.next()?;
    if !base(&first) {
        return Some(first);
    }
    held.find(|side| !base(side)).or(Some(first))
}

/// Builds the ordered `(written_freedom, source_freedom)` steps for each
/// chained joint feature.
pub(super) fn collect_steps(
    joints: &[cadmpeg_ir::design::feature::Feature],
    chained: &BTreeSet<FeatureId>,
    attached: &BTreeMap<FeatureId, super::Attached>,
    resolved: &cadmpeg_ir::queries::joint_sides::JointSides<'_>,
) -> BTreeMap<FeatureId, Vec<(DriveAxis, DriveAxis)>> {
    let mut out = BTreeMap::new();
    for feature in joints {
        if !chained.contains(&feature.id) {
            continue;
        }
        let cadmpeg_ir::design::feature::FeatureOperation::Joint(joint) =
            &feature.definition.operation
        else {
            continue;
        };
        let place = |id: &OccurrenceId| resolved.placement(Some(id));
        let apart = attached[&feature.id].apart.and_then(|apart| {
            let meeting = joint.meeting(place)?;
            let first = meeting.first.try_inverse_affine().ok()?;
            first.compose(apart).ok()?.compose(meeting.second).ok()
        });
        out.insert(feature.id.clone(), steps_of(joint, apart.as_ref()));
    }
    out
}

/// Computes the world-space axis lines of all coupling members and runs
/// `Couplings::put_beside`.
pub(super) fn resolve_beside(
    couplings: &mut super::Couplings,
    joints: &[cadmpeg_ir::design::feature::Feature],
    attached: &BTreeMap<FeatureId, super::Attached>,
    child_first: &BTreeSet<FeatureId>,
    chain_steps: &BTreeMap<FeatureId, Vec<(DriveAxis, DriveAxis)>>,
    resolved: &cadmpeg_ir::queries::joint_sides::JointSides<'_>,
) {
    let features_by_id: BTreeMap<_, _> = joints
        .iter()
        .map(|feature| (&feature.id, feature))
        .collect();
    let mut lines = BTreeMap::new();
    for feature in joints {
        let Some(prim) = couplings.prim(&feature.id) else {
            continue;
        };
        for member in &prim.members {
            if lines.contains_key(member) {
                continue;
            }
            let Some(&member_feature) = features_by_id.get(&member.0) else {
                continue;
            };
            let cadmpeg_ir::design::feature::FeatureOperation::Joint(joint) =
                &member_feature.definition.operation
            else {
                continue;
            };
            let axis_line = if let Some(steps) = chain_steps.get(&member.0) {
                attached.get(&member.0).and_then(|att| {
                    step_line(
                        joint,
                        att,
                        child_first.contains(&member.0),
                        steps,
                        member.1,
                        |f| couplings.zero(&member.0, f),
                    )
                })
            } else {
                resolved
                    .axis(member_feature, joint, member.1)
                    .map(|(at, along)| {
                        let sign = if child_first.contains(&member.0) {
                            -1.0
                        } else {
                            1.0
                        };
                        (at, along.scale(sign))
                    })
            };
            if let Some(axis_line) = axis_line {
                lines.insert(member.clone(), axis_line);
            }
        }
    }
    couplings.put_beside(|coord| lines.get(coord).copied());
}

/// Applies per-step zero shifts for a chained joint to `sides` (translations
/// on side 0, rotation on side 1).
pub(super) fn apply_zeros(
    sides: &mut [(Option<String>, Transform)],
    scale0: f64,
    zeros: &BTreeMap<DriveAxis, f64>,
) -> bool {
    for (&written, &zero) in zeros {
        if zero == 0.0 {
            continue;
        }
        match written {
            DriveAxis::Translation { axis } => {
                let Some(frame) =
                    slid(axis, zero).and_then(|step| super::stepped(sides[0].1, step, scale0))
                else {
                    return false;
                };
                sides[0].1 = frame;
            }
            DriveAxis::Rotation { axis } => {
                let Some(frame) = super::coupling::turned_about(axis, -zero)
                    .and_then(|step| sides[1].1.compose(step).ok())
                else {
                    return false;
                };
                sides[1].1 = frame;
            }
        }
    }
    true
}

/// The world-space `(origin, direction)` of step `source` of a chained joint in
/// millimetres of the document, matching the written USD prim frame.
pub(super) fn step_line(
    joint: &Joint,
    attached: &super::Attached,
    child_first: bool,
    steps: &[(DriveAxis, DriveAxis)],
    source: DriveAxis,
    zero: impl Fn(DriveAxis) -> f64,
) -> Option<(cadmpeg_ir::math::Point3, Vector3)> {
    let JointKind::Motion { motion, .. } = &joint.kind else {
        return None;
    };
    let step_index = steps.iter().position(|(_, s)| *s == source)?;
    let written = steps[step_index].0;
    let generic = !matches!(motion, JointMotion::Cylindrical { .. });
    let align_axis = match motion {
        JointMotion::Cylindrical { axis } => *axis,
        _ => FrameAxis::Z,
    };
    let meeting = joint.meeting(|id| {
        if attached.sides[0].0.as_ref() == Some(id) {
            attached.places[0]
        } else if attached.sides[1].0.as_ref() == Some(id) {
            attached.places[1]
        } else {
            None
        }
    })?;
    let align = crate::joint::alignment(align_axis);
    let step0 = meeting.first.compose(align).ok()?;
    let step1 = meeting.second.compose(align).ok()?;
    let mut f0 = super::stepped(attached.sides[0].1, step0, attached.scales[0])?;
    let mut f1 = super::stepped(attached.sides[1].1, step1, attached.scales[1])?;
    let mut p0 = attached.places[0]?;
    let mut s0 = attached.scales[0];
    let mut apart = step0
        .try_inverse_affine()
        .ok()?
        .compose(attached.apart?)
        .ok()?
        .compose(step1)
        .ok()?;
    if child_first {
        let half = crate::joint::half_turn(match motion {
            JointMotion::Planar { axis } if generic => *axis,
            _ => FrameAxis::Z,
        });
        f0 = f0.compose(half).ok()?;
        f1 = f1.compose(half).ok()?;
        std::mem::swap(&mut f0, &mut f1);
        p0 = attached.places[1]?;
        s0 = attached.scales[1];
        apart = half
            .compose(apart.try_inverse_affine().ok()?)
            .ok()?
            .compose(half)
            .ok()?;
    }
    for &(step_written, step_source) in steps {
        if let DriveAxis::Translation { axis } = step_written {
            let z = zero(step_source);
            if z != 0.0 {
                f0 = super::stepped(f0, slid(axis, z)?, s0)?;
            }
        }
    }
    let (rigid, _) = p0.compose(f0).ok()?.scaled_rigid(ROTATION_TOLERANCE)?;
    let mut place = Transform::from(rigid);
    for &(step_written, step_source) in &steps[..step_index] {
        if let DriveAxis::Translation { axis } = step_written {
            let q = step_written.coordinate(&apart) - zero(step_source);
            if q.abs() > STILL {
                place = place.compose(slid(axis, q)?).ok()?;
            }
        }
    }
    let axis = match written {
        DriveAxis::Rotation { axis } | DriveAxis::Translation { axis } => axis,
    };
    crate::joint::frame_axis(&place, axis)
}

impl Writer<'_> {
    /// Writes the joints and the links of `chain`. `false` where the first
    /// frame has no place.
    pub(super) fn chain(&mut self, chain: &Chain<'_>, names: &mut Names) -> bool {
        let [(first, first_frame), (second, second_frame)] = &chain.sides;
        let first_is_world = first.is_none();
        // The frame of a side on the world is in the coordinates of the stage.
        let (turn, place) = match first {
            None => (None, Some(*first_frame)),
            Some(_) => (self.turn, chain.place.compose(*first_frame).ok()),
        };
        let place = place.and_then(|place| place.scaled_rigid(ROTATION_TOLERANCE));
        let Some((place, _)) = place else {
            return false;
        };
        let mut place = Transform::from(place);
        let mut body = first.clone();
        let mut frame = *first_frame;
        let mut steps = chain.steps.iter().copied().enumerate().peekable();
        while let Some((index, (freedom, source))) = steps.next() {
            let position = chain.position(freedom);
            let name = if index == 0 {
                chain.name.clone()
            } else {
                names.unique(&chain.name)
            };
            let is_last = steps.peek().is_none();
            let prev_place = if index == 0 {
                if first_is_world {
                    Transform::identity()
                } else {
                    chain.place
                }
            } else {
                place
            };
            let (next, next_frame) = if is_last {
                (second.clone(), *second_frame)
            } else {
                if let (DriveAxis::Translation { axis }, Some(position)) = (freedom, position) {
                    let step = slid(axis, position * self.millimetres_per_unit);
                    let Some(moved) = step.and_then(|step| place.compose(step).ok()) else {
                        return false;
                    };
                    place = moved;
                }
                let link = names.unique(&format!("{name}_Link"));
                let link_path = self.link(&link, turn, &place);
                self.target_paths.insert(
                    link_placeholder(chain.id.as_str(), index),
                    link_path.clone(),
                );
                (Some(link_path), Transform::identity())
            };
            let (step_frame0, step_frame1) = if let Some(&aside) = chain.asides.get(&freedom) {
                let stage_aside = if let Some(angle) = self.turn {
                    let Some(turned) = turn_transform(angle).apply_vector(aside) else {
                        return false;
                    };
                    turned.get()
                } else {
                    aside
                };
                let aside0 = if first_is_world { stage_aside } else { aside };
                let Some(moved0) = aside_in(frame, aside0, prev_place) else {
                    return false;
                };
                let moved1 = if is_last {
                    if second.is_none() {
                        aside_in(next_frame, stage_aside, Transform::identity())
                    } else {
                        chain
                            .second_place
                            .and_then(|p| aside_in(next_frame, aside, p))
                    }
                } else {
                    let aside1 = if first_is_world { stage_aside } else { aside };
                    aside_in(next_frame, aside1, place)
                };
                let Some(moved1) = moved1 else {
                    return false;
                };
                (moved0, moved1)
            } else {
                (frame, next_frame)
            };
            self.step(
                chain,
                index,
                &name,
                (freedom, source),
                position,
                [(&body, &step_frame0), (&next, &step_frame1)],
            );
            body = next;
            frame = next_frame;
        }
        true
    }

    /// Writes a link at `place` and gives its path.
    fn link(&mut self, name: &str, turn: Option<f64>, place: &Transform) -> String {
        let schemas = ["PhysicsRigidBodyAPI", "PhysicsMassAPI", LINK_API];
        self.prim_head("def Xform", name, &[api_schemas(&schemas)]);
        self.out.open();
        let path = self.out.path();
        self.placement(&Placement {
            resets: true,
            turn,
            transform: Some(place),
            ..Placement::default()
        });
        self.out
            .line(&format!("float physics:mass = {}", float(LINK_MASS)));
        let moment = float(LINK_INERTIA / self.millimetres_per_unit.powi(2));
        self.out.line(&format!(
            "float3 physics:diagonalInertia = ({moment}, {moment}, {moment})"
        ));
        self.out.close();
        path
    }

    fn step(
        &mut self,
        chain: &Chain<'_>,
        index: usize,
        name: &str,
        freedoms: (DriveAxis, DriveAxis),
        position: Option<f64>,
        sides: [(&Option<String>, &Transform); 2],
    ) {
        let (freedom, source) = freedoms;
        let (kind, sole, axis) = match freedom {
            DriveAxis::Rotation { axis } => ("PhysicsRevoluteJoint", "angular", axis),
            DriveAxis::Translation { axis } => ("PhysicsPrismaticJoint", "linear", axis),
        };
        let dof = instance(freedom);
        let drives: Vec<&JointDrive> = chain
            .drives
            .iter()
            .filter(|(axis, _)| axis == dof)
            .map(|(_, drive)| drive)
            .collect();
        let mimic = chain.mimics.get(&freedom);
        let mut applied = Vec::new();
        if !drives.is_empty() {
            applied.push(format!("PhysicsDriveAPI:{sole}"));
        }
        if position.is_some() {
            applied.push(format!("PhysicsJointStateAPI:{sole}"));
        }
        let mut metadata = Vec::new();
        if !applied.is_empty() {
            metadata.push(api_schemas(&applied));
        }
        if let Some((schemas, _)) = mimic {
            metadata.extend(schemas.iter().cloned());
        }
        if index == 0 {
            metadata.extend(display_name(chain.source_name, name));
        }
        self.prim_head(&format!("def {kind}"), name, &metadata);
        self.out.open();
        let path = self.out.path();
        self.target_paths.insert(
            joint_step_placeholder(chain.id.as_str(), source),
            path.clone(),
        );
        if index == 0 {
            self.target_paths
                .insert(joint_placeholder(chain.id.as_str()), path.clone());
            self.scene.hold_prim(chain.id.as_str(), &path);
        }
        if let Some((_, lines)) = mimic {
            for line in lines {
                self.out.line(line);
            }
        }
        for (side, (body, frame)) in sides.into_iter().enumerate() {
            if let Some(body) = body {
                self.out.line(&format!("rel physics:body{side} = <{body}>"));
            }
            self.frame_lines(side, frame);
        }
        if let Some(outside) = chain.joint.outside_articulation {
            self.out.line(&format!(
                "bool physics:excludeFromArticulation = {}",
                u8::from(outside)
            ));
        }
        let axis = match axis {
            FrameAxis::X => "X",
            FrameAxis::Y => "Y",
            FrameAxis::Z => "Z",
        };
        self.out
            .line(&format!("uniform token physics:axis = \"{axis}\""));
        let zero = chain.zeros.get(&freedom).copied().unwrap_or(0.0);
        let shown_zero = if freedom.is_rotation() {
            zero.to_degrees()
        } else {
            zero / self.millimetres_per_unit
        };
        let bounds = chain.limits.iter().find(|(limited, _)| *limited == dof);
        for (bound, limit) in ["lower", "upper"]
            .into_iter()
            .zip(bounds.map(|(_, bounds)| *bounds).unwrap_or_default())
        {
            if let Some(limit) = limit {
                self.emit_joint_float(
                    &format!("float physics:{bound}Limit = "),
                    limit - shown_zero,
                );
            }
        }
        if let Some(position) = position {
            self.emit_joint_float(&format!("float state:{sole}:physics:position = "), position);
        }
        for drive in drives {
            self.drive_lines(sole, drive, zero);
        }
        self.out.close();
    }
}
