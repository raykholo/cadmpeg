// SPDX-License-Identifier: Apache-2.0
//! Derives the physical records of a [`CadIr`] that a simulation needs.
//!
//! [`complete`] adds, for each part of the document that states none, a rigid
//! body, its mass properties, and a collider for each of its bodies. It adds the
//! motion joint that the mates between two parts leave, a rigid joint for each
//! grounded part and for each pair of parts that the
//! source holds together, an articulation for each group of parts that joints
//! connect, and one physics scene. It changes nothing that the document
//! states: a mass record of the document takes only the properties that it
//! leaves out.

#![cfg_attr(not(test), deny(clippy::disallowed_methods))]

mod convex;
mod freedom;
mod loss;
mod mass;
mod mates;
pub mod model_file;
mod parts;
pub mod robot;
mod unfold;

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{index_from_u32, DecodeContext};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::{ContainerId, FeatureId};
use cadmpeg_ir::design::ops::shared::{
    Alignment, Joint, JointConnector, JointKind, JointMotion, JointOffset,
};
use cadmpeg_ir::design::selection::Anchor;
use cadmpeg_ir::disjoint_set::labels;
use cadmpeg_ir::ids::{
    ArticulationId, BodyId, ColliderId, Identity, IdentityKey, OccurrenceId, PhysicsSceneId,
    ProductDefinitionId, RigidBodyId,
};
use cadmpeg_ir::index::ModelIndex;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::physics::{
    Articulation, Collider, ColliderShape, PhysicsScene, PhysicsTarget, RigidBody,
};
use cadmpeg_ir::queries::followers::{applied_coupling, Couplings};
use cadmpeg_ir::queries::joint_sides::{JointSides, ROTATION_TOLERANCE};
use cadmpeg_ir::queries::joint_trees::{applied_motion, joint_trees, JointTree};
use cadmpeg_ir::queries::placed::EnumerationFailure;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::tessellation::{Meshed, Tessellation};
use cadmpeg_ir::topology::BodyKind;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;
use cadmpeg_measure::{Density, MeasureError};
use cadmpeg_tessellate::Tessellator;

use loss::MechanismLossCode;
use parts::{Assembly, Part, PlacedBody};

/// The density of a body that states none: 1000 kg/m³, which `UsdPhysics`
/// also gives a body without a mass and a density.
const ASSUMED_DENSITY: f64 = 1000.0;

/// Why the records of a document cannot be derived.
#[derive(Debug)]
pub enum MechanismError {
    /// The assembly does not resolve to placed components.
    Placement(EnumerationFailure),
    /// The bodies cannot be measured.
    Measure(MeasureError),
    /// The decode session refused further work.
    Codec(CodecError),
}

impl std::fmt::Display for MechanismError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Placement(failure) => {
                f.write_str(failure.refusal.message())?;
                match &failure.entity {
                    Some(entity) => write!(f, ": {entity}"),
                    None => Ok(()),
                }
            }
            Self::Measure(error) => error.fmt(f),
            Self::Codec(error) => error.fmt(f),
        }
    }
}

impl std::error::Error for MechanismError {}

impl From<MechanismError> for CodecError {
    fn from(error: MechanismError) -> Self {
        match error {
            MechanismError::Measure(MeasureError::Codec(error)) | MechanismError::Codec(error) => {
                error
            }
            error => Self::malformed(error),
        }
    }
}

/// Adds the physical records that a simulation of `ir` needs, and reports what
/// they assume. `density` is that of a body that states none.
///
/// # Errors
///
/// Refuses an assembly whose placements do not resolve, and mate solving or a
/// measurement that exceeds the limits of `ctx`.
pub fn complete(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    density: Option<Density>,
) -> Result<Vec<LossNote>, MechanismError> {
    unfold::unfold(ctx, ir)?;
    let mut assembly = Assembly::of(ir).map_err(MechanismError::Placement)?;
    let mut losses = Vec::new();
    if !assembly.repeated.is_empty() {
        let repeated = assembly.repeated.iter().map(OccurrenceId::as_str);
        losses.push(MechanismLossCode::ComponentRepeated.note(format!(
            "the joints of a component with more than one placement hold none of them: {}",
            repeated.collect::<Vec<_>>().join(", ")
        )));
    }
    for (components, code, what) in [
        (
            &assembly.at_origin,
            MechanismLossCode::PlacementAssumed,
            "component(s) state no placement and stand at the origin of what holds them",
        ),
        (
            &assembly.absent,
            MechanismLossCode::ComponentAbsent,
            "component(s) are out of the current product and are not in the model",
        ),
    ] {
        if !components.is_empty() {
            let ids: Vec<&str> = components.iter().map(OccurrenceId::as_str).collect();
            losses.push(code.note(format!("{} {what}: {}", ids.len(), ids.join(", "))));
        }
    }
    if !assembly.open_by.is_empty() {
        let reasons: Vec<_> = assembly.open_by.iter().map(String::as_str).collect();
        losses.push(MechanismLossCode::StateUnresolved.note(format!(
            "the document leaves the values of components open, and the model takes what the \
             records hold: {}",
            reasons.join("; ")
        )));
    }
    let colliders = ir.model.colliders.iter();
    let mut colliding: BTreeSet<&str> = colliders
        .map(|collider| name(&collider.target.entity))
        .collect();
    let placed = assembly.components.values().filter(|component| {
        let occurrence = component.occurrence();
        occurrence.is_some_and(|occurrence| colliding.contains(occurrence.as_str()))
    });
    let placed: Vec<_> = placed.map(|placed| placed.definition.as_str()).collect();
    colliding.extend(placed);
    let bare: Vec<&str> = assembly
        .meshed
        .iter()
        .map(ProductDefinitionId::as_str)
        .filter(|definition| !colliding.contains(definition))
        .collect();
    if !bare.is_empty() {
        losses.push(MechanismLossCode::MeshWithoutBody.note(format!(
            "the meshes of {} definition(s) are no bodies and take no collider: {}",
            bare.len(),
            bare.join(", ")
        )));
    }
    let mates::Solved {
        joints,
        unread,
        open,
        unnamed,
        bent,
    } = mates::solve(ctx, ir, &mut assembly).map_err(MechanismError::Codec)?;
    for (features, code, what) in [
        (
            unread,
            MechanismLossCode::JointWithoutMotion,
            "joint(s) state no motion and no geometry that is read and holds where the document places the components, and hold none of them",
        ),
        (
            open,
            MechanismLossCode::MateOpen,
            "mate(s) state a range or no value, which does not limit the motion of the components",
        ),
        (
            unnamed,
            MechanismLossCode::MatesWithoutJoint,
            "mate(s) leave a motion between two components that no joint states, and hold none of them",
        ),
    ] {
        if !features.is_empty() {
            let ids: Vec<&str> = features.iter().map(FeatureId::as_str).collect();
            losses.push(code.note(format!("{} {what}: {}", ids.len(), ids.join(", "))));
        }
    }
    add_scope_group(ir, joints);
    let masses = mass::of(ctx, ir, &assembly, density, &mut losses)?;
    add_joints(ir, &assembly, bent, &mut losses);
    add_bodies(ir, &assembly);
    let records = &mut ir.model.mass_properties;
    let completed: BTreeSet<_> = masses.iter().map(|mass| &mass.id).collect();
    records.retain(|record| !completed.contains(&record.id));
    records.extend(masses);
    add_colliders(ir, &assembly, &mut losses);
    add_articulations(ir, &mut losses);
    if ir.model.physics_scenes.is_empty() {
        ir.model
            .physics_scenes
            .push(PhysicsScene::new(PhysicsSceneId::compose(
                &cadmpeg_ir::identity_namespace!("mechanism", "model", "physics-scene"),
                cadmpeg_ir::identity_key!("scene"),
            )));
    }
    ir.finalize();
    Ok(losses)
}

fn name(target: &PhysicsTarget) -> &str {
    match target {
        PhysicsTarget::Body { body } => body.as_str(),
        PhysicsTarget::Occurrence { occurrence } => occurrence.as_str(),
        PhysicsTarget::Definition { definition } => definition.as_str(),
    }
}

fn key(target: &PhysicsTarget) -> IdentityKey {
    IdentityKey::encode_segment(name(target))
}

fn add_bodies(ir: &mut CadIr, assembly: &Assembly) {
    let stated: BTreeSet<String> = ir
        .model
        .rigid_bodies
        .iter()
        .map(|body| name(&body.target.entity).to_owned())
        .collect();
    for target in assembly
        .parts
        .iter()
        .filter_map(|part| part.target.as_ref())
    {
        if stated.contains(name(target)) {
            continue;
        }
        let id = RigidBodyId::compose(
            &cadmpeg_ir::identity_namespace!("mechanism", "model", "rigid-body"),
            key(target),
        );
        ir.model.rigid_bodies.push(RigidBody::new(
            id,
            target.clone().into(),
            false,
            true,
            false,
        ));
    }
}

/// Gives each placed body without a collider the convex hull of its geometry,
/// or a convex decomposition when the body is concave so cavities stay open. A
/// body of the fixed world alone collides with its own faces.
fn add_colliders(ir: &mut CadIr, assembly: &Assembly, losses: &mut Vec<LossNote>) {
    let mut stated = BTreeSet::new();
    let mut covered = BTreeSet::new();
    let mut by_target: BTreeMap<&str, Vec<&Collider>> = BTreeMap::new();
    for collider in &ir.model.colliders {
        by_target
            .entry(name(&collider.target.entity))
            .or_default()
            .push(collider);
        match &collider.target.entity {
            PhysicsTarget::Body { body } => {
                stated.insert(body.clone());
            }
            PhysicsTarget::Occurrence { occurrence } => {
                covered.insert(occurrence.clone());
            }
            PhysicsTarget::Definition { definition } => covered.extend(
                assembly
                    .components
                    .values()
                    .filter(|component| component.definition == *definition)
                    .filter_map(|component| component.occurrence().cloned()),
            ),
        }
    }
    let solids: BTreeSet<&BodyId> = ir
        .geometry
        .bodies
        .iter()
        .filter(|body| !matches!(body.kind, BodyKind::Sheet | BodyKind::Wire))
        .map(|body| &body.id)
        .collect();
    let moving: BTreeSet<&BodyId> = assembly
        .parts
        .iter()
        .filter(|part| part.target.is_some())
        .flat_map(|part| part.bodies.iter().map(|placed| &placed.body))
        .collect();

    // Find bodies whose existing enabled mesh collider is explicitly ConvexHull
    // and moving bodies needing a new collider, so we only measure concavity on
    // bodies that require it.
    let mut stated_hull_bodies: BTreeSet<BodyId> = BTreeSet::new();
    let mut to_check: BTreeSet<BodyId> = BTreeSet::new();
    for part in &assembly.parts {
        let part_covered = part.chain.iter().any(|step| covered.contains(step));
        for placed in &part.bodies {
            if !solids.contains(&placed.body) {
                continue;
            }
            if part_covered || stated.contains(&placed.body) {
                if effective_mesh_collider(&placed.body, &placed.chain, assembly, &by_target)
                    .is_some_and(|collider| {
                        collider.enabled && collider.shape == ColliderShape::ConvexHull
                    })
                {
                    stated_hull_bodies.insert(placed.body.clone());
                    to_check.insert(placed.body.clone());
                }
            } else if moving.contains(&placed.body) {
                to_check.insert(placed.body.clone());
            }
        }
    }
    let concave = concave_bodies(ir, &to_check);

    let body_names: BTreeMap<BodyId, String> = ir
        .geometry
        .bodies
        .iter()
        .filter_map(|body| Some((body.id.clone(), body.name.clone()?)))
        .collect();
    let occ_names: BTreeMap<OccurrenceId, String> = ir
        .model
        .occurrences
        .iter()
        .filter_map(|occ| Some((occ.id.clone(), occ.name.clone()?)))
        .collect();
    let def_names: BTreeMap<ProductDefinitionId, String> = ir
        .model
        .product_definitions
        .iter()
        .filter_map(|def| Some((def.id.clone(), def.name()?.to_owned())))
        .collect();
    let label_for = |body: &BodyId, part: &Part| -> String {
        let human = body_names
            .get(body)
            .or_else(|| part.chain.last().and_then(|occ| occ_names.get(occ)))
            .or_else(|| {
                assembly
                    .components
                    .get(&part.chain)
                    .and_then(|comp| def_names.get(&comp.definition))
            });
        match human {
            Some(human) => format!("{} ({human})", body.as_str()),
            None => body.as_str().to_owned(),
        }
    };

    // An absent friction is zero where a simulator reads a material. A material
    // that states no contact property is thus no material of a collider.
    let contact: BTreeSet<_> = ir
        .model
        .physical_materials
        .iter()
        .filter(|material| {
            material.static_friction.is_some()
                || material.dynamic_friction.is_some()
                || material.restitution.is_some()
        })
        .map(|material| material.id.clone())
        .collect();
    let materials: BTreeMap<_, _> = ir
        .model
        .mass_properties
        .iter()
        .filter_map(|mass| {
            let PhysicsTarget::Body { body } = &mass.target.entity else {
                return None;
            };
            let material = mass.material.as_ref()?;
            contact
                .contains(material)
                .then(|| (body.clone(), material.clone()))
        })
        .collect();
    let moving_owned: BTreeSet<BodyId> = moving.into_iter().cloned().collect();

    let mut decomposed_labels: BTreeSet<String> = BTreeSet::new();
    let mut hull_concave_labels: BTreeSet<String> = BTreeSet::new();
    let mut added: Vec<Collider> = Vec::new();
    for part in &assembly.parts {
        if part.chain.iter().any(|step| covered.contains(step)) {
            for PlacedBody { body, .. } in &part.bodies {
                if stated_hull_bodies.contains(body) && concave.contains(body) {
                    hull_concave_labels.insert(label_for(body, part));
                }
            }
            continue;
        }
        for PlacedBody { body, .. } in &part.bodies {
            if !stated.insert(body.clone()) {
                if stated_hull_bodies.contains(body) && concave.contains(body) {
                    hull_concave_labels.insert(label_for(body, part));
                }
                continue;
            }
            let target = PhysicsTarget::Body { body: body.clone() };
            let id = ColliderId::compose(
                &cadmpeg_ir::identity_namespace!("mechanism", "model", "collider"),
                key(&target),
            );
            let shape = if moving_owned.contains(body) {
                if concave.contains(body) {
                    decomposed_labels.insert(label_for(body, part));
                    ColliderShape::ConvexDecomposition
                } else {
                    ColliderShape::ConvexHull
                }
            } else {
                ColliderShape::Exact
            };
            added.push(Collider {
                material: materials.get(body).cloned(),
                ..Collider::new(id, target.into(), shape, true)
            });
        }
    }
    ir.model.colliders.extend(added);

    if !decomposed_labels.is_empty() {
        let names: Vec<_> = decomposed_labels.into_iter().collect();
        losses.push(MechanismLossCode::ColliderConcave.info(format!(
            "{} body(ies) have a convex hull much larger than the body and take a convex decomposition: {}",
            names.len(),
            names.join(", ")
        )));
    }
    if !hull_concave_labels.is_empty() {
        let names: Vec<_> = hull_concave_labels.into_iter().collect();
        losses.push(MechanismLossCode::ColliderHull.note(format!(
            "{} body(ies) have a convex hull much larger than the body and collide as the hull: {}",
            names.len(),
            names.join(", ")
        )));
    }
}

/// Returns the innermost non-primitive collider governing `body` at `chain`.
fn effective_mesh_collider<'ir>(
    body: &BodyId,
    chain: &parts::Chain,
    assembly: &Assembly,
    by_target: &BTreeMap<&str, Vec<&'ir Collider>>,
) -> Option<&'ir Collider> {
    if let Some(own) = by_target.get(body.as_str()) {
        if let Some(found) = own.iter().find(|c| !c.shape.is_primitive()) {
            return Some(found);
        }
    }
    for depth in (0..=chain.len()).rev() {
        let above = &chain[..depth];
        if let Some(placed) = above.last() {
            if let Some(list) = by_target.get(placed.as_str()) {
                if let Some(found) = list.iter().find(|c| !c.shape.is_primitive()) {
                    return Some(found);
                }
            }
        }
        if let Some(component) = assembly.components.get(above) {
            if let Some(list) = by_target.get(component.definition.as_str()) {
                if let Some(found) = list.iter().find(|c| !c.shape.is_primitive()) {
                    return Some(found);
                }
            }
        }
    }
    None
}

/// Determines which candidate bodies have a closed mesh whose 3D convex hull
/// volume exceeds the body volume beyond [`convex::CONCAVITY_VOLUME_RATIO`].
fn concave_bodies(ir: &CadIr, candidates: &BTreeSet<BodyId>) -> BTreeSet<BodyId> {
    if candidates.is_empty() {
        return BTreeSet::new();
    }
    let mut shown: BTreeMap<&BodyId, Vec<&Tessellation>> = BTreeMap::new();
    for mesh in ir
        .model
        .tessellations
        .iter()
        .filter(|mesh| mesh.state.is_none())
    {
        if let Meshed::Body { body, .. } = &mesh.of {
            shown.entry(body).or_default().push(mesh);
        }
    }
    let index = ModelIndex::new_model_only(ir);
    let mut tessellator = Tessellator::new(ir, cadmpeg_tessellate::Options::default());
    let mut concave = BTreeSet::new();
    for body in candidates {
        let faces: Vec<_> = index
            .child_lists()
            .stated_body_faces(body)
            .map(|face| &face.id)
            .collect();
        tessellator.set_options(cadmpeg_tessellate::display_options(&index, body));
        let mut whole: Vec<[Point3; 3]> = Vec::new();
        let mut any_failed = false;
        for mesh in tessellator.faces(&faces) {
            match mesh {
                Ok(mesh) => {
                    whole.extend(
                        mesh.triangles
                            .iter()
                            .map(|corners| corners.map(|at| mesh.positions[at])),
                    );
                }
                Err(_) => {
                    any_failed = true;
                }
            }
        }
        if any_failed {
            continue;
        }
        if whole.is_empty() && faces.is_empty() {
            for mesh in shown.get(body).into_iter().flatten() {
                let vertices = mesh.vertices();
                whole.extend(
                    mesh.triangles().into_iter().map(|corners| {
                        corners.map(|corner| vertices[index_from_u32(corner)].get())
                    }),
                );
            }
        }
        if convex::measure_triangles(&whole).is_some_and(convex::Concavity::is_concave) {
            concave.insert(body.clone());
        }
    }
    concave
}

/// Adds a rigid joint for each grounded part and each pair of tied parts that
/// no rigid joint of the source holds. One part of each group that joints
/// connect is held to the world, and each other grounded part of the group to
/// that one, so that the group has one base.
fn add_joints(
    ir: &mut CadIr,
    assembly: &Assembly,
    mut bent: BTreeSet<OccurrenceId>,
    losses: &mut Vec<LossNote>,
) {
    let parts = &assembly.parts;
    let sides = JointSides::new(ir);
    let of = parts_of(parts);
    let mut connected = assembly.tied.clone();
    let mut held = BTreeSet::new();
    let mut fixed = BTreeSet::new();
    for feature in &ir.design.features {
        let Some((joint, motion)) = applied_motion(feature) else {
            continue;
        };
        let Some(pair) = sides.of(feature, joint) else {
            continue;
        };
        let rigid = *motion == JointMotion::Rigid;
        match pair.map(|side| side.component.and_then(|on| of.get(on).copied())) {
            [Some(first), Some(second)] => {
                connected.push([first, second]);
                if rigid {
                    held.extend([[first, second], [second, first]]);
                }
            }
            [Some(part), None] | [None, Some(part)] if rigid => {
                fixed.insert(part);
            }
            _ => {}
        }
    }
    // A solver couples two joints of one articulation only.
    let couplings = Couplings::new(ir);
    for feature in &ir.design.features {
        let applied = applied_coupling(feature).and_then(|_| couplings.of(feature));
        let Some(coupled) = applied else {
            continue;
        };
        let [first, second] = coupled.ends.map(|end| end.feature);
        let part = |feature| {
            let (joint, _) = applied_motion(feature)?;
            let pair = sides.of(feature, joint)?;
            pair.into_iter()
                .find_map(|side| of.get(side.component?).copied())
        };
        if let (Some(first), Some(second)) = (part(first), part(second)) {
            connected.push([first, second]);
        }
    }
    let ends = connected.iter().enumerate();
    let group = labels(
        parts.len(),
        ends.flat_map(|(joint, pair)| pair.map(|part| (part, joint))),
    );
    let mut bases: BTreeMap<usize, usize> = BTreeMap::new();
    for &part in &fixed {
        bases.entry(group[part]).or_insert(part);
    }
    let mut pairs = Vec::new();
    for &part in &assembly.grounded {
        if !fixed.insert(part) {
            continue;
        }
        let base = bases.get(&group[part]).copied();
        if base.is_none() && between(None, &parts[part]).is_some() {
            bases.insert(group[part], part);
        }
        pairs.push((base, part));
    }
    let loose = |pair: &&[usize; 2]| !pair.iter().all(|part| fixed.contains(part));
    pairs.extend(
        assembly
            .tied
            .iter()
            .filter(loose)
            .map(|[first, second]| (Some(*first), *second)),
    );
    let mut joints = Vec::new();
    for (first, second) in pairs {
        if first.is_some_and(|first| !held.insert([first, second])) {
            continue;
        }
        let first = first.map(|index| &parts[index]);
        let second = &parts[second];
        let pair = [first, Some(second)];
        let Some(frame) = between(first, second) else {
            let pair = pair.into_iter().flatten();
            bent.extend(pair.filter_map(|part| part.chain.last().cloned()));
            continue;
        };
        joints.push(rigid_joint(first, second, frame));
    }
    add_scope_group(ir, joints);
    if !bent.is_empty() {
        let bent: Vec<&str> = bent.iter().map(OccurrenceId::as_str).collect();
        losses.push(MechanismLossCode::PlacementNotRigid.note(format!(
            "no joint holds a component whose placement mirrors or shears it: {}",
            bent.join(", ")
        )));
    }
}

/// A rigid joint that holds `second` at `frame` in `first`, or in the document.
fn rigid_joint(first: Option<&Part>, second: &Part, frame: Transform) -> Feature {
    let connector = |part: Option<&Part>, frame| {
        let path = part.map(|part| part.chain.iter().cloned().collect());
        JointConnector::on_component(path, Anchor::Current, frame)
    };
    let joint = Joint {
        alignment: Some(Alignment::Aligned),
        ..Joint::new(
            [
                connector(first, frame),
                connector(Some(second), Transform::identity()),
            ],
            JointKind::Motion {
                motion: JointMotion::Rigid,
                axes: None,
                offset: JointOffset::new(),
                limits: Vec::new(),
                drives: Vec::new(),
            },
        )
    };
    Feature {
        suppressed: Some(Dimension::Literal(false)),
        ..Feature::new(
            joint_id([first, Some(second)]),
            FeatureDefinition::new(FeatureOperation::Joint(Box::new(joint))),
        )
    }
}

/// The parts of `assembly` that stay in place: the source holds them there, or
/// forces do not move them.
fn still(ir: &CadIr, assembly: &Assembly) -> BTreeSet<usize> {
    let bodies = ir.model.rigid_bodies.iter();
    let unmoved = bodies.filter(|body| body.kinematic || !body.enabled);
    let unmoved: BTreeSet<_> = unmoved.map(|body| name(&body.target.entity)).collect();
    let parts = assembly.parts.iter().enumerate();
    let unmoved = parts.filter(|(_, part)| {
        let target = part.target.as_ref();
        target.is_some_and(|target| unmoved.contains(name(target)))
    });
    let mut still = assembly.grounded.clone();
    still.extend(unmoved.map(|(index, _)| index));
    still
}

/// Holds each part that forces do not move to the world, so that the joints
/// on it start there.
fn hold_still(ir: &mut CadIr, assembly: &Assembly, still: &BTreeSet<usize>) {
    let stated: BTreeSet<_> = ir.design.features.iter().map(|held| &held.id).collect();
    let joints = still.iter().filter_map(|&index| {
        let part = &assembly.parts[index];
        let component = matches!(part.target, Some(PhysicsTarget::Occurrence { .. }));
        let frame = between(None, part).filter(|_| component)?;
        let joint = rigid_joint(None, part, frame);
        (!stated.contains(&joint.id)).then_some(joint)
    });
    let joints = joints.collect();
    add_scope_group(ir, joints);
}

/// The parts by the components that move with them.
fn parts_of(parts: &[Part]) -> BTreeMap<&OccurrenceId, usize> {
    let parts = parts.iter().enumerate();
    parts
        .filter_map(|(index, part)| match part.target.as_ref()? {
            PhysicsTarget::Occurrence { occurrence } => Some((occurrence, index)),
            _ => None,
        })
        .collect()
}

/// The name of the joint between two parts; `None` is the world.
fn joint_id(pair: [Option<&Part>; 2]) -> FeatureId {
    let [first, second] = pair.map(|part| {
        let component = part.and_then(|part| part.chain.last());
        IdentityKey::encode_segment(component.map_or("", |id| id.as_str()))
    });
    FeatureId::compose(
        &cadmpeg_ir::identity_namespace!("mechanism", "model", "joint"),
        first.colon(second),
    )
}

/// Adds `joints` to the design of the root definition.
fn add_scope_group(ir: &mut CadIr, joints: Vec<Feature>) {
    let mut definitions = ir.model.product_definitions.iter();
    let root = definitions.find(|definition| definition.is_root());
    let (Some(root), Some(first)) = (root.map(|root| root.id.clone()), joints.first()) else {
        return;
    };
    // A second run adds other joints beside those of the first.
    let group = ContainerId::from(Identity::compose(
        &cadmpeg_ir::identity_namespace!("mechanism", "model", "container"),
        IdentityKey::encode_segment(first.id.as_str()),
    ));
    ir.add_scope_group(&root, group, joints);
}

/// The place of `second` in the coordinates of `first`, or of the document.
fn between(first: Option<&Part>, second: &Part) -> Option<Transform> {
    let frame = match first {
        Some(first) => first
            .placement
            .try_inverse_affine()
            .ok()?
            .compose(second.placement)
            .ok()?,
        None => second.placement,
    };
    frame.scaled_rigid(ROTATION_TOLERANCE).map(|_| frame)
}

fn add_articulations(ir: &mut CadIr, losses: &mut Vec<LossNote>) {
    if !ir.model.articulations.is_empty() {
        return;
    }
    let trees = joint_trees(ir);
    let apart = apart(ir, &trees);
    if !apart.is_empty() {
        losses.push(MechanismLossCode::JointOutsideTree.note(format!(
            "{} joint(s) state a motion of their first component alone, which no articulation takes: {}",
            apart.len(),
            apart.join(", ")
        )));
    }
    let articulations: Vec<Articulation> = trees
        .iter()
        .filter(|tree| !tree.joints.is_empty())
        .map(|tree| {
            let target = PhysicsTarget::Occurrence {
                occurrence: tree.base.clone(),
            };
            Articulation {
                id: ArticulationId::compose(
                    &cadmpeg_ir::identity_namespace!("mechanism", "model", "articulation"),
                    key(&target),
                ),
                root: target.into(),
                joint: tree
                    .joints
                    .first()
                    // PhysX fixes the base where a joint is the root.
                    .filter(|held| {
                        let motion = applied_motion(held.feature).map(|(_, motion)| motion);
                        held.parent.is_none() && motion == Some(&JointMotion::Rigid)
                    })
                    .map(|joint| joint.feature.id.clone()),
            }
        })
        .collect();
    ir.model.articulations = articulations;
}

/// The joints that connect two trees, or a free tree to the world: a tree can
/// take none of them, so that a solver of trees leaves a component free.
fn apart<'ir>(ir: &'ir CadIr, trees: &[JointTree<'ir>]) -> Vec<&'ir str> {
    let sides = JointSides::new(ir);
    // The base of the tree of each component; `None` where the world holds it.
    let mut base: BTreeMap<&OccurrenceId, Option<&OccurrenceId>> = BTreeMap::new();
    for tree in trees {
        let still = tree
            .joints
            .first()
            .is_some_and(|held| held.parent.is_none());
        let held = (!still).then_some(tree.base);
        base.insert(tree.base, held);
        base.extend(tree.joints.iter().map(|joint| (joint.child, held)));
    }
    let closing = trees.iter().flat_map(|tree| &tree.closing);
    closing
        .filter(|feature| {
            let Some((joint, _)) = applied_motion(feature) else {
                return false;
            };
            let Some(pair) = sides.of(feature, joint) else {
                return false;
            };
            let [first, second] = pair.map(|side| {
                side.component
                    .and_then(|on| base.get(on).copied().flatten())
            });
            joint.outside_articulation != Some(true) && first != second
        })
        .map(|feature| feature.id.as_str())
        .collect()
}

#[cfg(test)]
mod integration_tests;
