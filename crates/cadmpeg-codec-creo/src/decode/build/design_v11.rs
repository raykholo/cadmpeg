// SPDX-License-Identifier: Apache-2.0
//! The v11 design layer of a Creo model: its scope, its regeneration timeline,
//! one feature per feature record, its parameters, and its sketches.
//!
//! The projection reads the feature, section and parameter records of the
//! decoder. A model whose feature list the decoder does not read states no
//! design records: whether its bodies belong to members minted for them is
//! under review (interim, errata A1).

use std::collections::{BTreeMap, BTreeSet, VecDeque};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, OrderedKind, UnorderedKind};
use cadmpeg_ir::design::evaluation::{CurrentState, EvaluationStatus};
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::ContainerId;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::refs::{Member, Position};
use cadmpeg_ir::design::scope::DesignScope;
use cadmpeg_ir::design::units::UnitSymbol;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{BodyId, IdentityNamespace, ProductDefinitionId};
use cadmpeg_ir::native::native_record_id;
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition, ProductDefinitionKind};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::PositiveAngle;
use cadmpeg_ir::topology::Unstated;
use cadmpeg_ir::{AnnotationBuilder, Exactness};

use crate::container::ContainerScan;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{HoleDepth, Operation, SweepPath};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::legacy::PrincipalUnitSystem;

mod blend_edges;
mod driven_values;
pub(in crate::decode) mod names;
mod operations;
mod options;
mod parameters;
mod relations;
mod sketches;
mod sweep_planes;
mod sweep_trajectory;

const TIMELINE: IdentityNamespace = cadmpeg_ir::identity_namespace!("creo", "model", "timeline");
const SECTIONS: IdentityNamespace = cadmpeg_ir::identity_namespace!("creo", "model", "sections");

/// States the design scope of the model's root definition, its timeline,
/// its features, its parameters, and its sketches, where the decoder reads a
/// feature list, and adds to `losses` what the projection drops.
pub(super) fn project(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    carriers: &SourceUnitCarriers,
    ir: &mut CadIr,
    definition: &ProductDefinitionId,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let timeline = regeneration_order(carriers.features());
    losses.extend(timeline_order_loss_note(&timeline, carriers.features()));
    if timeline.is_empty() && carriers.sections().is_empty() {
        return Ok(());
    }
    let length_unit = scan
        .framing
        .principal_unit
        .and_then(PrincipalUnitSystem::length_unit)
        .unwrap_or(UnitSymbol::Mm);
    let owners = sketches::Owners::new(scan, &timeline, carriers.sections())?;
    let mut names = names::Names::new(scan, timeline.iter().map(|record| &record.id));
    names.retain_witnesses(ir);
    parameters::project(
        ctx,
        ir,
        carriers.parameters(),
        &owners,
        length_unit,
        definition,
        losses,
    )?;
    relations::project(scan, carriers, ir, &owners, length_unit, definition, losses);
    sketches::project(
        ctx,
        carriers.sections(),
        &timeline,
        &owners,
        &names,
        ir,
        losses,
    )?;
    parameters::omit_measured_display(ir);
    project_scope(ctx, ir, definition, &timeline, &owners, &names)?;
    blend_edges::apply(scan, ir, &timeline, &owners, &names, losses);
    sweep_planes::apply(ctx, scan, carriers.length_scale_mm(), ir, &timeline)?;
    // After the passes that read the numbers.
    for id in driven_values::apply(scan, ir) {
        losses.push(
            crate::loss::CreoLossCode::FeatureDimensionBindingInferred.note(format!(
                "A feature value binds the parameter of the dimension of its type that the feature owns; no stored field names the value of a dimension: {id}"
            )),
        );
    }
    sweep_trajectory::apply(ctx, scan, carriers.length_scale_mm(), ir, &timeline, losses)?;
    losses.extend(round_sweep_loss_notes(scan, ir, carriers, &timeline)?);
    losses.extend(flange_loss_notes(
        timeline.iter().map(|record| &record.operation),
    ));
    losses.extend(path_sweep_loss_notes(
        timeline.iter().map(|record| &record.operation),
    ));
    losses.extend(wall_loss_notes(
        timeline.iter().map(|record| &record.operation),
    ));
    let unread_directions = ir
        .design
        .features
        .iter()
        .filter_map(|feature| match &feature.definition.operation {
            FeatureOperation::Extrude(extrude) if extrude.direction.is_none() => {
                Some(feature.id.to_string())
            }
            _ => None,
        })
        .collect::<Vec<_>>();
    for ids in unread_directions.chunks(crate::loss::NAMED_INSTANCES_PER_NOTE) {
        losses.push(
            crate::loss::CreoLossCode::ExtrudeDirectionUnresolved.note(format!(
                "Extrusion travel directions are unread; source feature records remain native: {}",
                ids.join(", ")
            )),
        );
    }
    let unread_starts = ir
        .design
        .features
        .iter()
        .filter_map(|feature| match &feature.definition.operation {
            FeatureOperation::Extrude(extrude) if extrude.origin.is_none() => {
                Some(feature.id.to_string())
            }
            _ => None,
        })
        .collect::<Vec<_>>();
    for ids in unread_starts.chunks(crate::loss::NAMED_INSTANCES_PER_NOTE) {
        losses.push(crate::loss::CreoLossCode::ExtrudeStartUnresolved.note(format!(
            "Extrusion start relative to the profile is unread; source feature records remain native: {}",
            ids.join(", ")
        )));
    }
    let assumed = timeline
        .iter()
        .filter(|record| {
            matches!(
                &record.operation,
                Operation::Chamfer(chamfer) if chamfer.distance_from_dimension
            )
        })
        .map(|record| record.id.to_string())
        .collect::<Vec<_>>();
    for ids in assumed.chunks(crate::loss::NAMED_INSTANCES_PER_NOTE) {
        losses.push(
            crate::loss::CreoLossCode::FeatureChamferDistanceAssumed.note(format!(
                "The only dimension row of each chamfer is read as its setback on both faces; an offset (O x O) scheme is not distinguished: {}",
                ids.join(", ")
            )),
        );
    }
    let assumed = timeline
        .iter()
        .filter(
            |record| matches!(&record.operation, Operation::Hole(hole) if hole.direction_from_axis),
        )
        .map(|record| record.id.to_string())
        .collect::<Vec<_>>();
    for ids in assumed.chunks(crate::loss::NAMED_INSTANCES_PER_NOTE) {
        losses.push(
            crate::loss::CreoLossCode::FeatureHoleDirectionAssumed.note(format!(
                "The stored axis sign of each hole is read as its drilling direction; no record that confirms the sense is read: {}",
                ids.join(", ")
            )),
        );
    }
    for owner in &scan.features.datum_chosen_section_owners {
        losses.push(
            crate::loss::CreoLossCode::FeatureSectionOwnerInferred.note(format!(
                "Several section copies join one feature; the one on the internal sketch datum is taken as its section: feature {owner}"
            )),
        );
    }
    for record in &timeline {
        let Operation::Sweep(sweep) = &record.operation else {
            continue;
        };
        let Some(path) = &sweep.path else {
            continue;
        };
        let named = match path {
            SweepPath::Sketch { curves: Some(_), .. } => {
                "the curves that the one curve reference of the feature names; their role is not stored"
            }
            SweepPath::Sketch { curves: None, .. } => {
                "the sketch that the one curve reference of the feature names, because a curve of the reference states no end points; its role is not stored"
            }
            SweepPath::DatumCurve(_) => {
                "the datum curve that the one curve reference of the feature names; its role is not stored"
            }
        };
        losses.push(
            crate::loss::CreoLossCode::FeatureSweepPathInferred
                .note(format!("The sweep path is {named}: {}", record.id)),
        );
    }
    for transform in scan
        .features
        .section_transforms
        .iter()
        .filter(|transform| transform.axes_inferred)
    {
        losses.push(
            crate::loss::CreoLossCode::FeatureBlendSectionAxesInferred.note(format!(
                "The later section of a blend is placed where its stored sketch plane meets the two shared reference planes, with the in-plane axes of the placed section; no read record states that frame: FeatDefs offset {}",
                transform.offset
            )),
        );
    }
    for stated in &scan.features.released_section_owners {
        losses.push(
            crate::loss::CreoLossCode::FeatureSectionOwnerInferred.note(format!(
                "The datum tables contradict the owner that a section record states; the section has the owner of its sketch plane datum: stated feature {stated}"
            )),
        );
    }
    for transform in scan
        .features
        .section_transforms
        .iter()
        .filter(|transform| transform.plane_inferred)
    {
        losses.push(
            crate::loss::CreoLossCode::FeatureSectionPlaneInferred.note(format!(
                "A section is on the start cap of its sweep and not on the stored sketch plane: FeatDefs offset {}",
                transform.offset
            )),
        );
    }
    for record in timeline
        .iter()
        .filter(|record| states_inferred_sense(&record.operation))
    {
        losses.push(
            crate::loss::CreoLossCode::FeatureRevolveSenseInferred.note(format!(
                "Partial revolution axis and rotation sense follow the revolved surfaces and the end caps: {}",
                record.id
            )),
        );
    }
    for record in timeline
        .iter()
        .filter(|record| matches!(record.operation, Operation::Shell { side: Some(_), .. }))
    {
        losses.push(
            crate::loss::CreoLossCode::FeatureShellDirectionInferred.note(format!(
                "Shell wall direction follows linked planar surface offsets: {}",
                record.id
            )),
        );
    }
    for record in timeline.iter().filter(|record| {
        matches!(
            record.operation,
            Operation::Shell {
                removed_from_reference: true,
                ..
            }
        )
    }) {
        losses.push(
            crate::loss::CreoLossCode::FeatureShellRemovedFaceAssumed.note(format!(
                "The removed face is the one the shell's entity table references without an offset; no affected-geometry roster states it: {}",
                record.id
            )),
        );
    }
    for record in timeline.iter().filter(|record| matches!(
        &record.operation,
        Operation::Shell { removed, thickness, side, .. }
            if matches!(removed, crate::decode::operation::Faces::Unread | crate::decode::operation::Faces::Native(_))
                || thickness.is_none() || side.is_none()
    )) {
        losses.push(crate::loss::CreoLossCode::FeatureShellDefinitionIncomplete.note(format!(
            "Shell wall dimension, direction, or removed-face selection is unread: {}", record.id
        )));
    }
    for record in timeline.iter().filter(|record| {
        matches!(
            &record.operation,
            Operation::Hole(hole) if matches!(hole.depth, HoleDepth::Computed(_))
        )
    }) {
        losses.push(
            crate::loss::CreoLossCode::FeatureHoleDepthComputed.note(format!(
                "The hole depth is measured on the hole geometry; the stored depth limit is unread: {}",
                record.id
            )),
        );
    }
    for record in timeline.iter().filter(|record| {
        matches!(
            &record.operation,
            Operation::Hole(hole) if matches!(hole.depth, HoleDepth::SectionLength(_))
        )
    }) {
        losses.push(
            crate::loss::CreoLossCode::FeatureHoleLengthInferred.note(format!(
                "The hole length is the last dimension row, selected by the section relations; no stored field names the length: {}",
                record.id
            )),
        );
    }
    ir.design.names = names.table(ctx, ir)?;
    Ok(())
}

/// Whether a revolve states a partial angle beside an axis. No record stores the
/// sense of that axis, so the generated faces are its only source.
fn states_inferred_sense(operation: &Operation) -> bool {
    matches!(
        operation,
        Operation::Revolve(revolve)
            if revolve.axis.is_some()
                && revolve.angle.is_some_and(|angle| angle != PositiveAngle::FULL_TURN)
    )
}

/// The note for a timeline that moved a step behind its operands: one for the
/// timeline, whatever the number of moved steps.
fn timeline_order_loss_note(
    timeline: &[&FeatureRecord],
    features: &[FeatureRecord],
) -> Option<LossNote> {
    timeline
        .iter()
        .zip(features)
        .any(|(placed, record)| placed.id != record.id)
        .then(|| {
            crate::loss::CreoLossCode::FeatureTimelineOrderInferred.note(
                "The timeline lists a feature behind the features its operands name, against the order of the records; that order is assumed.",
            )
        })
}

/// The features in timeline order: the order of the records, except that a
/// feature waits for every feature that its operands name. Features whose
/// operands form a cycle come last.
fn regeneration_order(features: &[FeatureRecord]) -> Vec<&FeatureRecord> {
    let listed = features
        .iter()
        .map(|record| &record.id)
        .collect::<BTreeSet<_>>();
    let mut placed = BTreeSet::new();
    let mut held = BTreeMap::<&FeatureId, Vec<&FeatureRecord>>::new();
    let mut order = Vec::with_capacity(features.len());
    for record in features {
        let mut next = VecDeque::from([record]);
        while let Some(record) = next.pop_front() {
            let missing = record.operation.producers().into_iter().find(|producer| {
                **producer != record.id && listed.contains(producer) && !placed.contains(producer)
            });
            if let Some(producer) = missing {
                held.entry(producer).or_default().push(record);
                continue;
            }
            order.push(record);
            placed.insert(&record.id);
            next.extend(held.remove(&record.id).into_iter().flatten());
        }
    }
    order.extend(held.into_values().flatten());
    order
}

/// Marks what the projection infers: the axis of a partial revolve, the Boolean
/// of a sweep whose effect the decoder infers, and the order of a timeline that
/// lists a feature without a stored operation beside another feature, or a
/// feature after one that its operands name against the order of the records.
pub(super) fn mark_inferred(
    scan: &ContainerScan,
    carriers: &SourceUnitCarriers,
    ir: &CadIr,
    annotations: &mut AnnotationBuilder,
) -> Result<(), CodecError> {
    const BOOLEAN: &str = "definition.operation.value.output.boolean";
    const ORDER: &str = "value.members";
    const AXIS: &str = "definition.operation.value.axis";

    let inferred = carriers
        .features()
        .iter()
        .filter(|record| match &record.operation {
            Operation::Extrude(extrude) => extrude.effect.is_inferred(),
            Operation::Revolve(revolve) => revolve.effect.is_inferred(),
            Operation::Sweep(sweep) => sweep.effect.is_inferred(),
            Operation::Blend(blend) => blend.effect.is_inferred(),
            _ => false,
        })
        .map(|record| &record.id)
        .collect::<BTreeSet<_>>();
    let inferred_axes = carriers
        .features()
        .iter()
        .filter(|record| states_inferred_sense(&record.operation))
        .map(|record| &record.id)
        .collect::<BTreeSet<_>>();
    for feature in &ir.design.features {
        if inferred.contains(&feature.id) {
            annotations.field_exactness(&feature.id, BOOLEAN, Exactness::Inferred)?;
        }
        if inferred_axes.contains(&feature.id) {
            annotations.field_exactness(&feature.id, AXIS, Exactness::Inferred)?;
        }
    }
    let operations = scan
        .features
        .operations
        .iter()
        .map(|operation| operation.feature_id)
        .collect::<BTreeSet<_>>();
    let stored = |member: &Member| match member {
        Member::Feature(feature) => {
            crate::identity::numbered_identity(feature.as_str(), names::FEATURE)
                .is_some_and(|key| operations.contains(&key))
        }
        Member::Container(_) => false,
    };
    let moved = regeneration_order(carriers.features())
        .iter()
        .zip(carriers.features())
        .any(|(placed, record)| placed.id != record.id);
    for container in &ir.design.containers {
        let Container::Ordered { id, members, .. } = container else {
            continue;
        };
        if members.len() > 1 && (moved || !members.iter().all(stored)) {
            annotations.field_exactness(id, ORDER, Exactness::Inferred)?;
        }
    }
    Ok(())
}

/// The kind of the model the archive's version line declares.
pub(super) fn model_kind(scan: &ContainerScan) -> ProductDefinitionKind {
    if crate::decode::assembly::declares_assembly(&scan.framing.version_line) {
        ProductDefinitionKind::Assembly
    } else {
        ProductDefinitionKind::Part
    }
}

/// The model's root definition. A model whose archive header names no model
/// has none in the product layer; it is stated here, owning every body.
pub(super) fn root_definition(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    kind: ProductDefinitionKind,
) -> Result<ProductDefinitionId, CodecError> {
    let id = crate::identity::compose_checked::<ProductDefinitionId>(
        &crate::identity::MODEL_PRODUCT_DEFINITION,
        "root",
    )?;
    if ir
        .model
        .product_definitions
        .iter()
        .any(|definition| definition.id == id)
    {
        return Ok(id);
    }
    ctx.charge_entities(1, "admit Creo model product_definitions")?;
    let mut definition = ProductDefinition::root(id.clone(), ExternalDocument::default());
    definition.kind = Some(kind);
    definition.bodies = ir
        .geometry
        .bodies
        .iter()
        .map(|body| body.id.clone())
        .collect();
    ir.model.product_definitions.push(definition);
    ir.model.product_definitions.sort_by(|a, b| a.id.cmp(&b.id));
    Ok(id)
}

fn definition_bodies(ir: &CadIr, definition: &ProductDefinitionId) -> Vec<BodyId> {
    let owned = ir
        .model
        .product_definitions
        .iter()
        .filter(|candidate| candidate.id == *definition)
        .flat_map(|candidate| &candidate.bodies)
        .collect::<BTreeSet<_>>();
    ir.geometry
        .bodies
        .iter()
        .filter(|body| owned.contains(&body.id))
        .map(|body| body.id.clone())
        .collect()
}

/// The scope of the model: one ordered timeline with the features its rows
/// list, in their order, and one group with the sections no feature lists.
/// The decoder reads no insert position (part 11, entry B.94), so the rollback
/// is unstated and the current geometry is the timeline's current state at
/// `After(Container(timeline))` (§5.3). A scope with no timeline has no current
/// state (§5.2).
fn project_scope(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    definition: &ProductDefinitionId,
    timeline: &[&FeatureRecord],
    owners: &sketches::Owners<'_>,
    names: &names::Names,
) -> Result<(), CodecError> {
    ctx.charge_entities(1, "project Creo v11 scope")?;
    let mut scope = DesignScope {
        definition: definition.clone(),
        roots: Vec::new(),
        active_configuration: None,
        active_arrangements: BTreeSet::new(),
        occurrences: BTreeMap::new(),
        current: Vec::new(),
        unproduced: BTreeSet::new(),
        unstated: None,
    };
    let bodies = definition_bodies(ir, definition);
    let stated = operations::Stated::new(&ir.design.sketches, owners, names);
    let active = active_features(ir, &bodies, timeline, names);
    let mut features = Vec::new();
    for record in timeline {
        ctx.charge_entities(1, "project Creo v11 feature")?;
        let mut projected = project_feature(record, &stated)?;
        projected.suppressed = active
            .contains(&record.id)
            .then_some(cadmpeg_ir::design::dimension::Dimension::Literal(false));
        features.push(projected);
    }
    if timeline.is_empty() {
        scope.unproduced.extend(bodies);
    } else {
        let id = crate::identity::compose_checked::<ContainerId>(&TIMELINE, "root")?;
        ctx.charge_entities(1, "project Creo v11 timeline")?;
        scope.current.push(CurrentState {
            at: Position::After(Member::Container(id.clone())),
            bodies,
            poses: BTreeMap::new(),
            status: EvaluationStatus::Current,
            native_ref: None,
        });
        scope.roots.push(id.clone());
        ir.design.containers.push(Container::Ordered {
            name: None,
            id,
            kind: OrderedKind::Timeline,
            members: timeline
                .iter()
                .map(|record| Member::Feature(record.id.clone()))
                .collect(),
            folders: Vec::new(),
            rollback: None,
            placement: None,
        });
    }
    let mut members = BTreeSet::new();
    for (section, owner) in owners.outside() {
        ctx.charge_entities(1, "project Creo v11 feature")?;
        members.insert(Member::Feature(owner.clone()));
        features.push(feature(
            owner.clone(),
            FeatureOperation::Sketch(section.id.clone()),
            section.native_ref.clone(),
        ));
    }
    if !members.is_empty() {
        let id = crate::identity::compose_checked::<ContainerId>(&SECTIONS, "root")?;
        ctx.charge_entities(1, "project Creo v11 section group")?;
        scope.roots.push(id.clone());
        ir.design.containers.push(Container::Unordered {
            name: None,
            id,
            kind: UnorderedKind::Group,
            members,
        });
    }
    ir.design.features.extend(features);
    ir.design.scopes.push(scope);
    Ok(())
}

fn active_features(
    ir: &CadIr,
    bodies: &[BodyId],
    timeline: &[&FeatureRecord],
    names: &names::Names,
) -> BTreeSet<FeatureId> {
    use crate::decode::uniqueness::exactly_one;
    use cadmpeg_ir::design::names::NameKind;

    ir.geometry
        .faces
        .iter()
        .filter_map(|face| {
            let shell = exactly_one(ir.geometry.shells.iter().filter(|s| s.id == face.shell))?;
            let region = exactly_one(ir.geometry.regions.iter().filter(|r| r.id == shell.region))?;
            if !bodies.contains(&region.body) {
                return None;
            }
            exactly_one(ir.geometry.bodies.iter().filter(|b| b.id == region.body))?;
            let surface =
                crate::identity::numbered_identity(face.surface.as_str(), names::SURFACE)?;
            let producer = names.producer(NameKind::Surface, surface)?;
            exactly_one(timeline.iter().filter(|record| record.id == producer))?;
            Some(producer)
        })
        .collect()
}

/// Constructs a feature whose suppression state is unstated.
fn feature(id: FeatureId, operation: FeatureOperation, native_ref: Option<String>) -> Feature {
    Feature {
        unstated: None,
        id,
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation,
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        native_ref: native_ref.and_then(native_record_id),
    }
}

/// The feature of one record. A typed operation is marked where the record
/// has no value for an operand of it, and where the rows hold choices whose
/// meaning is not read.
fn project_feature(
    record: &FeatureRecord,
    stated: &operations::Stated<'_>,
) -> Result<Feature, CodecError> {
    let mut projected = operations::operation(record, stated)?;
    let settings = options::source_settings(record)?;
    if !settings.is_empty() {
        let destination = match &mut projected.operation {
            FeatureOperation::Extrude(value) => Some(&mut value.source_settings),
            FeatureOperation::Revolve(value) => Some(&mut value.source_settings),
            FeatureOperation::Sweep(value) => Some(&mut value.source_settings),
            FeatureOperation::Loft(value) => Some(&mut value.source_settings),
            FeatureOperation::Datum(value) => Some(&mut value.source_settings),
            FeatureOperation::Hole(value) => Some(&mut value.source_settings),
            FeatureOperation::Fillet(value) => Some(&mut value.source_settings),
            FeatureOperation::Chamfer(value) => Some(&mut value.source_settings),
            FeatureOperation::Draft(value) => Some(&mut value.source_settings),
            FeatureOperation::Shell(value) => Some(&mut value.source_settings),
            FeatureOperation::Thicken(value) => Some(&mut value.source_settings),
            FeatureOperation::Patch(value) => Some(&mut value.source_settings),
            FeatureOperation::SheetMetal(value) => Some(&mut value.source_settings),
            FeatureOperation::Curve(value) => Some(&mut value.source_settings),
            FeatureOperation::Pattern(value) => Some(&mut value.source_settings),
            FeatureOperation::Native {
                source_settings, ..
            }
            | FeatureOperation::Unresolved {
                source_settings, ..
            } => Some(source_settings),
            // The sketch owns the setting; sketches::project writes it there.
            FeatureOperation::Sketch(_) => None,
            _ => {
                return Err(CodecError::malformed(
                    "Creo recipe has no source-settings home",
                ))
            }
        };
        if let Some(destination) = destination {
            destination.extend(settings);
        }
    }
    let typed = !matches!(
        projected.operation,
        FeatureOperation::Sketch(_)
            | FeatureOperation::Native { .. }
            | FeatureOperation::Unresolved { .. }
    );
    let unstated = projected.partial || (typed && record.choices);
    Ok(Feature {
        name: record.name.clone(),
        unstated: unstated.then_some(Unstated::Members),
        ..feature(
            record.id.clone(),
            projected.operation,
            record.native_ref.clone(),
        )
    })
}

#[cfg(test)]
mod tests;

/// The loss notes of the trajectory sweeps and blends among `operations`: every
/// sweep assumes a constant section, every blend assumes the order of its
/// sections, a blend with both caps is taken as a solid, and a sweep or blend
/// without a name record rests on its feature form alone.
fn path_sweep_loss_notes<'a>(
    operations: impl IntoIterator<Item = &'a crate::decode::operation::Operation>,
) -> Vec<cadmpeg_ir::report::loss::LossNote> {
    let (mut sweeps, mut unwitnessed, mut blends, mut capped) =
        (0_usize, 0_usize, 0_usize, 0_usize);
    for operation in operations {
        match operation {
            crate::decode::operation::Operation::Sweep(sweep) => {
                sweeps += 1;
                unwitnessed += usize::from(!sweep.witnessed);
                capped += usize::from(sweep.solid == Some(true));
            }
            crate::decode::operation::Operation::Blend(blend) => {
                blends += 1;
                unwitnessed += usize::from(!blend.witnessed);
                capped += usize::from(blend.solid == Some(true));
            }
            _ => {}
        }
    }
    let mut notes = Vec::new();
    if sweeps != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureSweepSectionConstantAssumed.note(format!(
            "{sweeps} trajectory sweep feature(s) are stated with a constant section; no read field separates a constant section from a variable one."
        )));
    }
    if unwitnessed != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureSweepBlendFormOnly.note(format!(
            "{unwitnessed} trajectory sweep or blend feature(s) are read from the feature form alone, without a feature name record."
        )));
    }
    if blends != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureSweepIncomplete.note(format!(
            "{blends} blend feature(s) are stated as lofts without a section correspondence or end conditions; no read record states either."
        )));
        notes.push(crate::loss::CreoLossCode::FeatureBlendSectionOrderAssumed.note(format!(
            "{blends} blend feature(s) state their two sections in the order of the stored definitions; no read record states which section is the first."
        )));
    }
    if capped != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureSweepSolidInferred.note(format!(
            "{capped} trajectory sweep or blend feature(s) are stated as solids because each has a cap face at both ends; no read record states the body form."
        )));
    }
    notes
}

/// One note for each round in `timeline` whose stated radius rests on the
/// quarter turn assumed for an edge chord.
fn round_sweep_loss_notes(
    scan: &ContainerScan,
    ir: &CadIr,
    carriers: &SourceUnitCarriers,
    timeline: &[&FeatureRecord],
) -> Result<Vec<LossNote>, CodecError> {
    let mut notes = Vec::new();
    for record in timeline {
        if !matches!(&record.operation, Operation::Round(round) if round.radius.is_some()) {
            continue;
        }
        let Some(key) = crate::identity::numbered_identity(record.id.as_str(), names::FEATURE)
        else {
            continue;
        };
        if crate::decode::feature_history::round::round_radius_rests_on_chord(
            scan, ir, carriers, key,
        )? {
            notes.push(crate::loss::CreoLossCode::FeatureRoundSweepAssumed.note(format!(
                "The round radius is read from an edge chord with equal components across the axis, which assumes a quarter turn: {}",
                record.id
            )));
        }
    }
    Ok(notes)
}

/// The loss notes of the flat walls among `operations`: a wall states its
/// material side from its own caps, or retains it unread.
fn wall_loss_notes<'a>(
    operations: impl IntoIterator<Item = &'a crate::decode::operation::Operation>,
) -> Vec<cadmpeg_ir::report::loss::LossNote> {
    let (mut unread, mut sided) = (0_usize, 0_usize);
    for operation in operations {
        if let crate::decode::operation::Operation::Wall { side, .. } = operation {
            if side.is_some() {
                sided += 1;
            } else {
                unread += 1;
            }
        }
    }
    let mut notes = Vec::new();
    if unread != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureWallOperandsUnresolved.note(format!(
            "{unread} flat-wall feature(s) retain an unread material side; unresolved profile and thickness operands remain unread."
        )));
    }
    if sided != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureWallSideInferred.note(format!(
            "{sided} flat-wall feature(s) take the material side from their own caps, one on the section plane and one a thickness from it; no stored field names the side."
        )));
    }
    notes
}

/// The loss notes of the flange features among `operations`: every flange
/// keeps its attachment unread. A flange whose bend angle was read from a
/// type-10 dimension carries the angle assumption, and one whose height or
/// radius was read carries the dimension-role assumption. A width or corner
/// sizes that the finished faces select carry their inference.
fn flange_loss_notes<'a>(
    operations: impl IntoIterator<Item = &'a crate::decode::operation::Operation>,
) -> Vec<cadmpeg_ir::report::loss::LossNote> {
    let (mut flanges, mut angled, mut dimensioned) = (0_usize, 0_usize, 0_usize);
    let (mut spanned, mut cornered) = (0_usize, 0_usize);
    for operation in operations {
        if let crate::decode::operation::Operation::Flange {
            angle,
            height,
            radius,
            width,
            corner,
        } = operation
        {
            flanges += 1;
            angled += usize::from(angle.is_some());
            dimensioned += usize::from(height.is_some() || radius.is_some());
            spanned += usize::from(width.is_some());
            cornered += usize::from(corner.is_some());
        }
    }
    let mut notes = Vec::new();
    if flanges != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeOperandsUnresolved.note(format!(
            "{flanges} flange feature(s) retain unread attachment, relief, position, and direction operands, any height or radius without one agreed dimension, and any width that the finished faces do not select."
        )));
    }
    if angled != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeAngleAssumed.note(format!(
            "{angled} flange feature(s) read a consensus owner-bound type-10 dimension as bend sweep in degrees."
        )));
    }
    if dimensioned != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeDimensionRolesAssumed.note(format!(
            "{dimensioned} flange feature(s) read the wall height and its sharp corner from a type-1 or type-2 dimension, or the inside bend radius from a type-3 dimension."
        )));
    }
    if spanned != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeWidthInferred.note(format!(
            "{spanned} flange feature(s) take the wall width from the ends of the wall and of its attached edge in the finished faces; no stored field names the end of a set-back."
        )));
    }
    if cornered != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeCornerInferred.note(format!(
            "{cornered} flange feature(s) take the corner gap, and the relief size where relief faces exist, from the finished faces; the sizes are native options, because the flange operation has no corner field."
        )));
    }
    notes
}
