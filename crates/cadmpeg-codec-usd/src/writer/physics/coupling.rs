// SPDX-License-Identifier: Apache-2.0
//! Writes the couplings of joints for each simulator (spec §16.4).
//!
//! `PhysX` holds a coupling by a joint prim of its own. Newton reads the
//! `NewtonMimicAPI` of the joint that follows, or a `MjcTendon` where it
//! refuses a mimic, and for a slide and a turn, for which the two engines
//! apply the coefficient of a mimic in unlike units.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::{AxisLimits, Coupling, DriveAxis, JointKind};
use cadmpeg_ir::math::normalize_zero;
use cadmpeg_ir::math::portable::Portable;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::physics::solver::{SolverTarget, SolverValue};
use cadmpeg_ir::queries::followers::{self as queries, followers, Coordinate, Coupled, Follower};
use cadmpeg_ir::queries::joint_sides::{JointSides, ROTATION_TOLERANCE};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::super::physx::joint_step_placeholder;
use super::super::text::{api_schemas, real, Names};
use super::super::Writer;
use super::{finite_float, joint_type, PrimPhysics};
use crate::joint::Beside;
use crate::schema::physics::STILL;

pub(super) const GEAR: &str = "PhysxPhysicsGearJoint";
pub(super) const RACK: &str = "PhysxPhysicsRackAndPinionJoint";
const MIMIC: &str = "NewtonMimicAPI";

/// The half width of the range that holds a tendon at a length. `MuJoCo`
/// refuses a range with no width.
const SLACK: f64 = 1e-6;

/// The travel, in millimetres per radian, of a pinion at the place to which a
/// slide on its axis moves. `PhysX` compares it with zero, in binary32.
const LEAST_TRAVEL: f64 = 1.0;

/// One freedom of a motion joint feature.
pub(super) type Coord = (FeatureId, DriveAxis);

/// A `PhysX` joint that couples two joints, the turning one first.
#[derive(Debug, Clone)]
pub(super) struct CouplingPrim {
    pub(super) kind: &'static str,
    pub(super) members: [Coord; 2],
    ratio: f64,
}

/// Two joints that Newton couples without a mimic.
#[derive(Debug, Clone)]
struct Tendon {
    name: Option<String>,
    follower: Coord,
    leader: Coord,
    rate: f64,
    offset: f64,
}

#[derive(Debug, Default)]
pub(super) struct Couplings {
    prims: BTreeMap<FeatureId, CouplingPrim>,
    /// The mimic schemas that the source does not state, per follower coordinate.
    step_mimics: BTreeMap<Coord, PrimPhysics>,
    tendons: Vec<Tendon>,
    /// The couplings without a prim that `step_mimics` hold in both engines.
    held: BTreeSet<FeatureId>,
    /// Linear couplings already represented by a source mimic schema in
    /// `solver_settings`, mapped to their two coupled joint features.
    stated_mimics: BTreeMap<FeatureId, [FeatureId; 2]>,
    /// The coordinate, in radians or millimetres, that is the zero of the prim
    /// of a joint step that follows.
    zeros: BTreeMap<Coord, f64>,
    /// How far the frames of a slide move across it, in millimetres of the
    /// document, so that it is beside the axis of its pinion.
    asides: BTreeMap<Coord, Vector3>,
}

impl Couplings {
    /// The couplings of `ir` in a layer of `length` millimetres per unit.
    /// `has_step` states whether `(joint, freedom)` is written as a one-freedom
    /// prim inside a chain.
    pub(super) fn new(
        ir: &CadIr,
        length: f64,
        has_step: impl Fn(&FeatureId, DriveAxis) -> bool,
    ) -> Self {
        let coupled = queries::Couplings::new(ir);
        let stated = Stated::of(ir);
        let mut prims = BTreeMap::new();
        let mut stated_mimics = BTreeMap::new();
        for feature in &ir.design.features {
            let Some(found) = coupled.of(feature) else {
                continue;
            };
            let linear = matches!(
                &feature.definition.operation,
                FeatureOperation::Joint(joint) if matches!(
                    joint.kind,
                    JointKind::Coupling { coupling: Coupling::Linear { .. }, .. }
                )
            );
            let pair = ordered_pair(&found.ends[0].feature.id, &found.ends[1].feature.id);
            if linear && stated.mimic_pairs.contains(&pair) {
                stated_mimics.insert(
                    feature.id.clone(),
                    [
                        found.ends[0].feature.id.clone(),
                        found.ends[1].feature.id.clone(),
                    ],
                );
                continue;
            }
            if let Some(prim) = prim(feature, &found, length, &has_step) {
                prims.insert(feature.id.clone(), prim);
            }
        }
        Self {
            prims,
            stated_mimics,
            ..Self::default()
        }
    }

    pub(super) fn prim(&self, feature: &FeatureId) -> Option<&CouplingPrim> {
        self.prims.get(feature)
    }

    pub(super) fn holds(&self, feature: &FeatureId) -> bool {
        self.held.contains(feature)
    }

    pub(super) fn has_placeholders(&self) -> bool {
        !self.prims.is_empty() || !self.step_mimics.is_empty() || !self.tendons.is_empty()
    }

    /// The coordinate of a joint freedom that is the zero of its prim.
    pub(super) fn zero(&self, feature: &FeatureId, freedom: DriveAxis) -> f64 {
        self.zeros
            .get(&(feature.clone(), freedom))
            .copied()
            .unwrap_or(0.0)
    }

    /// How far the frames of a slide move across its axis, in the document.
    pub(super) fn aside(&self, feature: &FeatureId, freedom: DriveAxis) -> Option<Vector3> {
        self.asides.get(&(feature.clone(), freedom)).copied()
    }

    /// The synthesized `NewtonMimicAPI` on `(feature, freedom)`, if any.
    pub(super) fn mimic(&self, feature: &FeatureId, freedom: DriveAxis) -> Option<&PrimPhysics> {
        self.step_mimics.get(&(feature.clone(), freedom))
    }

    /// Moves the frames of each slide on the axis of its pinion beside it, and
    /// turns the ratio of each rack around that `PhysX` turns back. `line`
    /// gives the written origin and axis direction of a one-freedom joint in
    /// millimetres of the document.
    pub(super) fn put_beside(&mut self, line: impl Fn(&Coord) -> Option<(Point3, Vector3)>) {
        let still = Vector3::new(0.0, 0.0, 0.0);
        let mut racks = Vec::new();
        for prim in self.prims.values_mut().filter(|prim| prim.kind == RACK) {
            let [hinge, slide] = &prim.members;
            let (Some(hinge), Some((at, along))) = (line(hinge), line(slide)) else {
                continue;
            };
            let aside = self.asides.get(slide).copied().unwrap_or(still);
            let Beside { travel, across } = Beside::of(hinge, (at.translated(aside, 1.0), along));
            let growth = across.dot(across);
            if growth.sqrt() > ROTATION_TOLERANCE && travel.abs() < LEAST_TRAVEL / 2.0 {
                let step = across.scale((LEAST_TRAVEL - travel) / growth);
                self.asides.insert(slide.clone(), aside + step);
            }
            racks.push((prim, hinge, (at, along)));
        }
        for (prim, hinge, (at, along)) in racks {
            let aside = self.asides.get(&prim.members[1]).copied();
            let at = at.translated(aside.unwrap_or(still), 1.0);
            if Beside::of(hinge, (at, along)).turns_back() {
                prim.ratio = -prim.ratio;
            }
        }
    }

    /// Moves the zero of each joint that follows another to where its leader is
    /// at zero, because `PhysX` couples the coordinates without an offset, and
    /// states the joint for Newton. `attached` states whether the bodies of a
    /// joint are written, `has_step` whether a multi-DOF joint writes a
    /// one-freedom prim for that freedom, and `together` whether one
    /// articulation holds two joints.
    pub(super) fn follow(
        &mut self,
        ir: &CadIr,
        length: f64,
        sides: &JointSides<'_>,
        attached: impl Fn(&FeatureId) -> bool,
        has_step: impl Fn(&FeatureId, DriveAxis) -> bool,
        together: impl Fn(&FeatureId, &FeatureId) -> bool,
    ) {
        self.prims
            .retain(|_, prim| prim.members.iter().all(|(id, _)| attached(id)));
        for (id, members) in &self.stated_mimics {
            if members.iter().all(&attached) {
                self.held.insert(id.clone());
            }
        }
        let found = followers(ir, |end| {
            attached(&end.feature.id) && moves(end.feature, end.freedom, &has_step)
        });
        if found.is_empty() {
            return;
        }
        let stated = Stated::of(ir);
        // A source can state a position more turns away than a placement shows.
        let turned = |end: &Coordinate<'_>| {
            let position = stated.placed.get(&end.feature.id)?;
            Some(position - sides.coordinate(end.feature, end.joint, end.freedom)?)
        };
        for mut follower in found {
            let ends = [follower.follower, follower.leader];
            let [own, leader] = ends.map(|end| (end.feature.id.clone(), end.freedom));
            if stated.followers.contains(&own.0)
                || stated
                    .mimic_pairs
                    .contains(&ordered_pair(&own.0, &leader.0))
            {
                continue;
            }
            let [own_turned, leader_turned] = ends.map(|end| turned(&end).unwrap_or(0.0));
            follower.offset += own_turned - follower.rate * leader_turned;
            let turns = ends.map(|end| end.freedom.is_rotation());
            let shown = if turns[0] {
                follower.offset.to_degrees()
            } else {
                follower.offset
            };
            if shown.abs() <= STILL {
                follower.offset = 0.0;
            } else if !stated.leaders.contains(&own.0) && !stated.placed.contains_key(&own.0) {
                self.zeros.insert(own.clone(), follower.offset);
                follower.offset = 0.0;
            }
            // Newton refuses a mimic in a chain or across articulations. PhysX
            // reads a mimic, too, so one with an offset would oppose the gear.
            let slides = turns == [false, false];
            let mimics = turns[0] == turns[1]
                && (slides || follower.offset == 0.0)
                && !stated.followers.contains(&leader.0)
                && !stated.leaders.contains(&own.0)
                && together(&own.0, &leader.0);
            if let Some(physics) = mimics.then(|| mimic_physics(&follower, length)).flatten() {
                self.step_mimics.insert(own, physics);
                if slides && bounded(&ends[0]) {
                    self.held.insert(follower.coupling.id.clone());
                }
                continue;
            }
            let [own_unit, leader_unit] = turns.map(|turns| if turns { 1.0 } else { length });
            self.tendons.push(Tendon {
                name: follower.coupling.name.clone(),
                follower: own,
                leader,
                rate: follower.rate * leader_unit / own_unit,
                offset: follower.offset / own_unit,
            });
        }
    }
}

fn ordered_pair<'a>(a: &'a FeatureId, b: &'a FeatureId) -> [&'a FeatureId; 2] {
    if a <= b {
        [a, b]
    } else {
        [b, a]
    }
}

/// The joints that solver schemas of the source name.
#[derive(Default)]
struct Stated<'ir> {
    /// The joints with a mimic schema, and those that they follow.
    followers: BTreeSet<&'ir FeatureId>,
    leaders: BTreeSet<&'ir FeatureId>,
    /// Unordered joint pairs already coupled by a source mimic schema.
    mimic_pairs: BTreeSet<[&'ir FeatureId; 2]>,
    /// The start position of a joint, in radians or millimetres.
    placed: BTreeMap<&'ir FeatureId, f64>,
}

impl<'ir> Stated<'ir> {
    fn of(ir: &'ir CadIr) -> Self {
        let mut stated = Self::default();
        for settings in &ir.model.solver_settings {
            let base = crate::schema::physx::split(&settings.schema).0;
            let SolverTarget::Joint { joint } = &settings.target.entity else {
                continue;
            };
            match base {
                MIMIC | "PhysxMimicJointAPI" => {
                    stated.followers.insert(joint);
                }
                "PhysicsJointStateAPI" => {
                    let position = settings
                        .values
                        .iter()
                        .find_map(|(name, value)| match value {
                            SolverValue::Real { value, .. } if name.ends_with(":position") => {
                                Some(value.get())
                            }
                            _ => None,
                        });
                    stated
                        .placed
                        .extend(position.map(|position| (joint, position)));
                    continue;
                }
                _ => continue,
            }
            for value in settings.values.values() {
                if let SolverValue::Targets { targets } = value {
                    for target in targets {
                        if let SolverTarget::Joint { joint: leader } = &target.entity {
                            stated.leaders.insert(leader);
                            stated.mimic_pairs.insert(ordered_pair(joint, leader));
                        }
                    }
                }
            }
        }
        stated
    }
}

/// A rotation of `angle` radians about `axis`.
pub(super) fn turned_about(axis: FrameAxis, angle: f64) -> Option<Transform> {
    let (s, c) = angle.portable_sin_cos();
    let rows = match axis {
        FrameAxis::X => [[1.0, 0.0, 0.0, 0.0], [0.0, c, -s, 0.0], [0.0, s, c, 0.0]],
        FrameAxis::Y => [[c, 0.0, s, 0.0], [0.0, 1.0, 0.0, 0.0], [-s, 0.0, c, 0.0]],
        FrameAxis::Z => [[c, -s, 0.0, 0.0], [s, c, 0.0, 0.0], [0.0, 0.0, 1.0, 0.0]],
    };
    Transform::affine(rows)
}

/// The step to `zero`, in radians or millimetres, of a frame that turns about
/// z, or slides along it.
pub(super) fn moved(zero: f64, turns: bool) -> Option<Transform> {
    if turns {
        turned_about(FrameAxis::Z, zero)
    } else {
        crate::joint::slid(FrameAxis::Z, zero)
    }
}

/// Whether `feature` writes a one-freedom prim for `freedom`, either directly
/// or as a step of a chain.
fn moves(
    feature: &Feature,
    freedom: DriveAxis,
    has_step: &impl Fn(&FeatureId, DriveAxis) -> bool,
) -> bool {
    if has_step(&feature.id, freedom) {
        return true;
    }
    let FeatureOperation::Joint(joint) = &feature.definition.operation else {
        return false;
    };
    let JointKind::Motion { motion, .. } = &joint.kind else {
        return false;
    };
    let kind = if freedom.is_rotation() {
        "PhysicsRevoluteJoint"
    } else {
        "PhysicsPrismaticJoint"
    };
    joint_type(joint) == Some(kind) && motion.leaves(freedom) == Some(true)
}

fn prim(
    feature: &Feature,
    coupled: &Coupled<'_>,
    length: f64,
    has_step: &impl Fn(&FeatureId, DriveAxis) -> bool,
) -> Option<CouplingPrim> {
    let Coupled { ends, rate } = *coupled;
    if !ends
        .iter()
        .all(|end| moves(end.feature, end.freedom, has_step))
    {
        return None;
    }
    let [first, second] = ends.map(|end| (end.feature.id.clone(), end.freedom));
    let (kind, members, ratio) = match ends.map(|end| end.freedom.is_rotation()) {
        [true, true] => (GEAR, [first, second], -rate?),
        [true, false] => {
            // A stated ratio of zero has no travel per turn.
            let turned = match rate {
                Some(rate) => 1.0 / rate,
                None => rack_ratio(feature)?,
            };
            (RACK, [first, second], (turned * length).to_degrees())
        }
        [false, true] => (RACK, [second, first], (rate? * length).to_degrees()),
        [false, false] => return None,
    };
    finite_float(ratio)?;
    Some(CouplingPrim {
        kind,
        members,
        ratio,
    })
}

/// The ratio that a rack and pinion states.
fn rack_ratio(feature: &Feature) -> Option<f64> {
    let FeatureOperation::Joint(joint) = &feature.definition.operation else {
        return None;
    };
    match &joint.kind {
        JointKind::Coupling {
            coupling:
                Coupling::RackPinion {
                    ratio: Some(Dimension::Literal(ratio)),
                    ..
                },
            ..
        } => Some(ratio.get()),
        _ => None,
    }
}

/// Whether the limits of a joint are finite, without which `PhysX` reads no
/// mimic.
fn bounded(end: &Coordinate<'_>) -> bool {
    let JointKind::Motion { limits, .. } = &end.joint.kind else {
        return false;
    };
    limits.iter().any(|limits| match limits {
        AxisLimits::Translation {
            axis,
            limits: Some(bounds),
            ..
        } => {
            let literal = |bound| matches!(bound, &Some(Dimension::Literal(_)));
            end.freedom == (DriveAxis::Translation { axis: *axis })
                && literal(&bounds.min)
                && literal(&bounds.max)
        }
        _ => false,
    })
}

fn mimic_physics(follower: &Follower<'_>, length: f64) -> Option<PrimPhysics> {
    let own = follower.follower;
    let leader = follower.leader;
    let rate = finite_float(follower.rate)?;
    let mut lines = Vec::new();
    if follower.offset != 0.0 {
        let scene_offset = if own.freedom.is_rotation() {
            follower.offset.to_degrees()
        } else {
            follower.offset / length
        };
        lines.push(format!(
            "float newton:mimicCoef0 = {}",
            finite_float(scene_offset)?
        ));
    }
    lines.push(format!("float newton:mimicCoef1 = {rate}"));
    let key = joint_step_placeholder(leader.feature.id.as_str(), leader.freedom);
    lines.push(format!("rel newton:mimicJoint = [<{key}>]"));
    Some((vec![api_schemas(&[MIMIC])], lines))
}

impl Writer<'_> {
    pub(super) fn coupling_lines(&mut self, prim: &CouplingPrim) {
        let names = if prim.kind == GEAR {
            ["physics:gearRatio", "physics:hinge0", "physics:hinge1"]
        } else {
            ["physics:ratio", "physics:hinge", "physics:prismatic"]
        };
        self.emit_joint_float(&format!("float {} = ", names[0]), prim.ratio);
        for (name, (id, freedom)) in names[1..].iter().zip(&prim.members) {
            let key = joint_step_placeholder(id.as_str(), *freedom);
            self.out.line(&format!("rel {name} = <{key}>"));
        }
    }

    /// Writes each tendon as the length `follower - rate · leader`, which its
    /// range holds at the offset, in radians and layer lengths.
    pub(super) fn tendons(&mut self, names: &mut Names) {
        for tendon in std::mem::take(&mut self.physics.couplings.tendons) {
            let name = names.unique(tendon.name.as_deref().unwrap_or("Tendon"));
            let metadata: Vec<String> = super::super::display_name(tendon.name.as_deref(), &name)
                .into_iter()
                .collect();
            self.prim_head("def MjcTendon", &name, &metadata);
            self.out.open();
            self.out.line("uniform token mjc:type = \"fixed\"");
            let [follower, leader] = [&tendon.follower, &tendon.leader]
                .map(|(id, freedom)| joint_step_placeholder(id.as_str(), *freedom));
            self.out
                .line(&format!("rel mjc:path = [<{follower}>, <{leader}>]"));
            self.out.line(&format!(
                "uniform double[] mjc:path:coef = [1, {}]",
                real(normalize_zero(-tendon.rate))
            ));
            self.out.line("uniform token mjc:limited = \"true\"");
            for (bound, value) in [
                ("min", tendon.offset - SLACK),
                ("max", tendon.offset + SLACK),
            ] {
                self.out.line(&format!(
                    "uniform double mjc:range:{bound} = {}",
                    real(value)
                ));
            }
            self.out.close();
        }
    }
}
