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
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, OrderedKind, UnorderedKind};
use cadmpeg_ir::design::evaluation::{CurrentState, EvaluationStatus};
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::ContainerId;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::refs::{ConfigurationRef, Member, Position};
use cadmpeg_ir::design::scope::{DesignScope, OccurrenceDesign};
use cadmpeg_ir::design::units::UnitSymbol;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{BodyId, IdentityNamespace, OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::native::native_record_id;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::Unstated;
use cadmpeg_ir::{AnnotationBuilder, Exactness};

use crate::container::ContainerScan;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::Operation;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::legacy::PrincipalUnitSystem;
use crate::placement::FeatureSectionTransform;

pub(in crate::decode) mod names;
mod operations;
mod options;
mod parameters;
mod sketches;
mod sweep_planes;
mod sweep_trajectory;

const TIMELINE: IdentityNamespace = cadmpeg_ir::identity_namespace!("creo", "model", "timeline");
const SECTIONS: IdentityNamespace = cadmpeg_ir::identity_namespace!("creo", "model", "sections");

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
    let occurrences = assembly_occurrence_designs(scan, ir, definition)?;
    if timeline.is_empty() && carriers.sections().is_empty() && occurrences.is_empty() {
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
    project_scope(ctx, ir, definition, &timeline, &owners, &names, occurrences)?;
    sweep_planes::apply(ctx, scan, carriers.length_scale_mm(), ir, &timeline)?;
    sweep_trajectory::apply(ctx, scan, carriers.length_scale_mm(), ir, &timeline, losses)?;
    ir.separate_unproduced_bodies();
    losses.extend(flange_loss_notes(
        timeline.iter().map(|record| &record.operation),
    ));
    losses.extend(path_sweep_loss_notes(
        timeline.iter().map(|record| &record.operation),
    ));
    let walls = timeline
        .iter()
        .filter(|record| {
            matches!(
                record.operation,
                crate::decode::operation::Operation::Wall { .. }
            )
        })
        .count();
    if walls != 0 {
        losses.push(crate::loss::CreoLossCode::FeatureWallOperandsUnresolved.note(format!(
            "{walls} flat-wall feature(s) retain an unread material side; unresolved profile and thickness operands remain unread."
        )));
    }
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
    losses.extend(
        crate::loss::CreoLossCode::ExtrudeDirectionUnresolved.notes_naming(
            "Extrusion travel directions are unread; source feature records remain native",
            &unread_directions,
        ),
    );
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
    losses.extend(
        crate::loss::CreoLossCode::ExtrudeStartUnresolved.notes_naming(
            "Extrusion start relative to the profile is unread; source feature records remain native",
            &unread_starts,
        ),
    );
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
    losses.extend(
        crate::loss::CreoLossCode::FeatureChamferDistanceAssumed.notes_naming(
            "The only dimension row of each chamfer is read as its setback on both faces; an offset (O x O) scheme is not distinguished",
            &assumed,
        ),
    );
    let assumed = timeline
        .iter()
        .filter(
            |record| matches!(&record.operation, Operation::Hole(hole) if hole.direction_from_axis),
        )
        .map(|record| record.id.to_string())
        .collect::<Vec<_>>();
    losses.extend(
        crate::loss::CreoLossCode::FeatureHoleDirectionAssumed.notes_naming(
            "The stored axis sign of each hole is read as its drilling direction; no record that confirms the sense is read",
            &assumed,
        ),
    );
    let (mut run_paths, mut sketch_paths) = (Vec::new(), Vec::new());
    for record in &timeline {
        let Operation::Sweep(sweep) = &record.operation else {
            continue;
        };
        match &sweep.path {
            Some(path) if path.curves.is_some() => run_paths.push(record.id.to_string()),
            Some(_) => sketch_paths.push(record.id.to_string()),
            None => {}
        }
    }
    for (text, names) in [
        (
            "The path of each sweep is the curves that its one curve reference names; their role is not stored",
            &run_paths,
        ),
        (
            "The path of each sweep is the sketch that its one curve reference names, because a curve of the reference states no end points; its role is not stored",
            &sketch_paths,
        ),
    ] {
        losses.extend(
            crate::loss::CreoLossCode::FeatureSweepPathInferred.notes_naming(text, names),
        );
    }
    let placed_sections = |inferred: fn(&FeatureSectionTransform) -> bool| {
        scan.features
            .section_transforms
            .iter()
            .filter(|transform| inferred(transform))
            .map(|transform| format!("FeatDefs offset {}", transform.offset))
            .collect::<Vec<_>>()
    };
    losses.extend(
        crate::loss::CreoLossCode::FeatureBlendSectionAxesInferred.notes_naming(
            "The later section of each blend is placed where its stored sketch plane meets the two shared reference planes, with the in-plane axes of the placed section; no read record states that frame",
            &placed_sections(|transform| transform.axes_inferred),
        ),
    );
    losses.extend(
        crate::loss::CreoLossCode::FeatureSectionPlaneInferred.notes_naming(
            "The section of each sweep is on the start cap and not on the stored sketch plane",
            &placed_sections(|transform| transform.plane_inferred),
        ),
    );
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
    for record in timeline.iter().filter(|record| {
        matches!(
            &record.operation,
            Operation::Shell { removed, thickness, side, .. }
                if *removed == crate::decode::operation::Faces::Unread || removed.is_native()
                    || thickness.is_none() || side.is_none()
        )
    }) {
        losses.push(
            crate::loss::CreoLossCode::FeatureShellDefinitionIncomplete.note(format!(
                "Shell wall dimension, direction, or removed-face selection is unread: {}",
                record.id
            )),
        );
    }
    ir.design.names = names.table(ctx, ir)?;
    Ok(())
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

pub(super) fn mark_inferred(
    scan: &ContainerScan,
    carriers: &SourceUnitCarriers,
    ir: &CadIr,
    annotations: &mut AnnotationBuilder,
) -> Result<(), CodecError> {
    const BOOLEAN: &str = "definition.operation.value.output.boolean";
    const ORDER: &str = "value.members";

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
    for feature in &ir.design.features {
        if inferred.contains(&feature.id) {
            annotations.field_exactness(&feature.id, BOOLEAN, Exactness::Inferred)?;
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
fn assembly_occurrence_designs(
    scan: &ContainerScan,
    ir: &CadIr,
    definition: &ProductDefinitionId,
) -> Result<BTreeMap<OccurrenceId, OccurrenceDesign>, CodecError> {
    let Some(components) = scan.assembly.as_ref() else {
        return Ok(BTreeMap::new());
    };
    let owned: BTreeSet<OccurrenceId> = ir
        .model
        .product_definitions
        .iter()
        .find(|row| &row.id == definition)
        .map(|row| row.occurrences.iter().cloned().collect())
        .unwrap_or_default();
    let mut identifiers = BTreeSet::new();
    let mut designs = BTreeMap::new();
    for member in components.members() {
        let key = if identifiers.insert(member.id) {
            format!("member-{}", member.id)
        } else {
            format!("member-{}@{}", member.id, member.offset)
        };
        let id = crate::identity::compose_checked::<OccurrenceId>(
            &crate::identity::MODEL_OCCURRENCE,
            &key,
        )?;
        let Some(configuration) = member
            .config_name
            .as_ref()
            .and_then(|name| NonBlankString::new(name.clone()))
        else {
            continue;
        };
        if !owned.contains(&id) {
            continue;
        }
        designs.insert(
            id,
            OccurrenceDesign {
                configuration: Some(ConfigurationRef::Named(configuration)),
                arrangements: Vec::new(),
                grounded: None,
                flexible: None,
                parameters: BTreeMap::new(),
            },
        );
    }
    Ok(designs)
}

fn project_scope(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    definition: &ProductDefinitionId,
    timeline: &[&FeatureRecord],
    owners: &sketches::Owners<'_>,
    names: &names::Names,
    occurrences: BTreeMap<OccurrenceId, OccurrenceDesign>,
) -> Result<(), CodecError> {
    ctx.charge_entities(1, "project Creo v11 scope")?;
    let mut scope = DesignScope {
        occurrences,
        ..DesignScope::new(definition.clone())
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
    if !timeline.is_empty() {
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
    scope.unproduced = ir.unproduced_bodies(&scope);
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

    let held: BTreeSet<_> = (ir.geometry.bodies.iter())
        .map(|body| &body.id)
        .filter(|body| bodies.contains(body))
        .collect();
    ir.geometry
        .faces_of_bodies(|body| held.contains(body))
        .filter_map(|face| {
            let surface =
                crate::identity::numbered_identity(face.surface.as_str(), names::SURFACE)?;
            let producer = names.producer(NameKind::Surface, surface)?;
            exactly_one(timeline.iter().filter(|record| record.id == producer))?;
            Some(producer)
        })
        .collect()
}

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

fn project_feature(
    record: &FeatureRecord,
    stated: &operations::Stated<'_>,
) -> Result<Feature, CodecError> {
    let mut projected = operations::operation(record, stated)?;
    let settings = options::source_settings(record)?;
    if !settings.is_empty() {
        if let Some(destination) = projected.operation.source_settings_mut() {
            destination.extend(settings);
        } else if !matches!(projected.operation, FeatureOperation::Sketch(_)) {
            return Err(CodecError::malformed(
                "Creo recipe has no source-settings home",
            ));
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

fn path_sweep_loss_notes<'a>(operations: impl IntoIterator<Item = &'a Operation>) -> Vec<LossNote> {
    let (mut sweeps, mut blends) = (0_usize, 0_usize);
    let (mut unwitnessed, mut capped) = (0_usize, 0_usize);
    for operation in operations {
        let (witnessed, solid) = match operation {
            Operation::Sweep(sweep) => {
                sweeps += 1;
                (sweep.witnessed, sweep.solid)
            }
            Operation::Blend(blend) => {
                blends += 1;
                (blend.witnessed, blend.solid)
            }
            _ => continue,
        };
        unwitnessed += usize::from(!witnessed);
        capped += usize::from(solid == Some(true));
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

fn flange_loss_notes<'a>(
    operations: impl IntoIterator<Item = &'a crate::decode::operation::Operation>,
) -> Vec<cadmpeg_ir::report::loss::LossNote> {
    let (mut flanges, mut angled) = (0_usize, 0_usize);
    for operation in operations {
        if let crate::decode::operation::Operation::Flange { angle } = operation {
            flanges += 1;
            angled += usize::from(angle.is_some());
        }
    }
    let mut notes = Vec::new();
    if flanges != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeOperandsUnresolved.note(format!(
            "{flanges} flange feature(s) retain unread attachment, height, radius, relief, datum, and direction operands."
        )));
    }
    if angled != 0 {
        notes.push(crate::loss::CreoLossCode::FeatureFlangeAngleAssumed.note(format!(
            "{angled} flange feature(s) read a consensus owner-bound type-10 dimension as bend sweep in degrees."
        )));
    }
    notes
}
