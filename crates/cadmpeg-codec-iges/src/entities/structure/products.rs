// SPDX-License-Identifier: Apache-2.0
//! Neutral ownership of admitted subfigure content.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::products::{ExternalDocument, Occurrence, ProductDefinition, Storage};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::super::geometry::{entry_transform, SourceSequences};
use super::super::properties::{
    attached_properties, attached_property, PropertyRead, PropertyValue,
};
use super::super::push_attributed_loss;
use super::{placement_affine, ProjectInputs};
use crate::directory::DirectoryEntry;
use crate::ids::{self, Stem};
use crate::loss::IgesLossCode;
use crate::parameter::{ParameterRecord, TrailingPointerAnalysis};

struct Definition {
    members: Vec<u32>,
    transform: Transform,
}

struct Names<'map, 'source> {
    trailing: &'map BTreeMap<u32, TrailingPointerAnalysis>,
    entries: &'map BTreeMap<u32, &'source DirectoryEntry>,
    records: &'map BTreeMap<u32, &'source ParameterRecord>,
}

pub(super) fn project(
    ir: &mut CadIr,
    inputs: ProjectInputs<'_>,
    admitted: &BTreeSet<u32>,
    sequences: &SourceSequences,
    losses: &mut Vec<LossNote>,
    ctx: &DecodeContext<'_>,
) -> Result<(), CodecError> {
    if !inputs
        .directory
        .iter()
        .any(|entry| matches!(entry.entity_type, 408 | 420) && entry.form == 0)
    {
        return Ok(());
    }
    for entry in inputs.directory.iter().filter(|entry| {
        matches!(entry.entity_type, 412 | 414) && admitted.contains(&entry.sequence)
    }) {
        push_attributed_loss(losses, entry, IgesLossCode::ProductMemberNotRepresented,
            format_args!("Type {} array retains native base, pattern parameters and selection mask; its native arena has no expanded neutral body ownership or selected placements", entry.entity_type));
    }
    let entries = crate::directory::by_sequence(inputs.directory);
    let records = crate::parameter::by_directory(inputs.parameters);
    let mut definitions = BTreeMap::new();
    let mut contained = BTreeSet::new();
    let mut roots_known = true;
    for entry in inputs
        .directory
        .iter()
        .filter(|entry| matches!(entry.entity_type, 308 | 320) && entry.form == 0)
    {
        let members = records.get(&entry.sequence).and_then(|record| {
            let count = record.count(3)?;
            (0..count)
                .map(|index| {
                    super::super::pointer(record, 4 + index).filter(|s| entries.contains_key(s))
                })
                .collect::<Option<Vec<_>>>()
        });
        let Some(members) = members else {
            roots_known = false;
            continue;
        };
        contained.extend(members.iter().copied());
        let transform = match entry_transform(
            entry,
            &entries,
            &records,
            inputs.global.matrix_context(),
            ctx,
        ) {
            Ok(transform) => transform,
            Err(error) => {
                error.non_resource()?;
                roots_known = false;
                continue;
            }
        };
        if !admitted.contains(&entry.sequence) {
            continue;
        }
        definitions.insert(entry.sequence, Definition { members, transform });
    }
    if !roots_known {
        return Ok(());
    }
    let mut instances = BTreeMap::new();
    for entry in inputs.directory.iter().filter(|entry| {
        matches!(entry.entity_type, 408 | 420)
            && entry.form == 0
            && admitted.contains(&entry.sequence)
    }) {
        let Some(record) = records.get(&entry.sequence) else {
            continue;
        };
        let (definition, local) = match placement_affine(
            entry,
            record,
            &entries,
            &records,
            inputs.global.matrix_context(),
            ctx,
        ) {
            Ok(placement) => placement,
            Err(error) => {
                error.non_resource()?;
                continue;
            }
        };
        let Some(content) = definitions.get(&definition) else {
            continue;
        };
        match local.compose(content.transform) {
            Ok(transform) => { instances.insert(entry.sequence, (definition, transform)); }
            Err(_) => push_attributed_loss(losses, entry, IgesLossCode::OccurrencePlacementMalformed,
                format_args!("instance and definition transformation composition is non-finite; neutral occurrence is not represented")),
        }
    }
    let roots: Vec<u32> = inputs
        .directory
        .iter()
        .filter(|entry| {
            instances.contains_key(&entry.sequence) && !contained.contains(&entry.sequence)
        })
        .map(|entry| entry.sequence)
        .collect();
    let mut reached = BTreeSet::new();
    let mut pending = roots.clone();
    while let Some(instance) = pending.pop() {
        let Some((definition, _)) = instances.get(&instance) else {
            continue;
        };
        if reached.insert(*definition) {
            pending.extend(
                definitions[definition]
                    .members
                    .iter()
                    .filter(|s| instances.contains_key(*s))
                    .copied(),
            );
        }
    }
    if reached.is_empty() {
        return Ok(());
    }

    let mut bodies = BTreeMap::<u32, Vec<BodyId>>::new();
    for body in &ir.geometry.bodies {
        if let Some(sequence) = sequences.body_neutral_form(&body.id) {
            bodies.entry(sequence).or_default().push(body.id.clone());
        }
    }
    let mut owners = BTreeMap::<BodyId, BTreeSet<u32>>::new();
    for sequence in &reached {
        for body in definitions[sequence]
            .members
            .iter()
            .filter_map(|s| bodies.get(s))
            .flatten()
        {
            owners.entry(body.clone()).or_default().insert(*sequence);
        }
    }
    let names = Names {
        trailing: inputs.trailing_pointer_analysis,
        entries: &entries,
        records: &records,
    };
    for (&sequence, content) in definitions.iter().filter(|(s, _)| reached.contains(*s)) {
        let entry = entries[&sequence];
        ctx.charge_entities(1, "iges_product_definition")?;
        let mut definition = ProductDefinition::new(
            ids::product_definition(&Stem::directory(sequence)),
            Storage::Embedded,
        );
        definition.native_ref = Some(super::super::entity_record(sequence));
        definition.source_name = text(record_name(records[&sequence]), entry, losses);
        definition.label = definition.source_name.clone();
        let mut held = BTreeSet::new();
        for (slot, member) in content.members.iter().enumerate() {
            if let Some((child, transform)) = instances.get(member) {
                let occurrence = occurrence(
                    &names,
                    entries[member],
                    *child,
                    *transform,
                    Stem::directory(sequence).slot(slot).child(*member),
                    losses,
                    ctx,
                )?;
                definition.occurrences.push(occurrence.id.clone());
                ir.model.occurrences.push(occurrence);
            } else if let Some(member_bodies) = bodies.get(member) {
                for body in member_bodies {
                    if owners[body].len() > 1 {
                        push_attributed_loss(losses, entry, IgesLossCode::ProductBodyOwnershipAmbiguous,
                            format_args!("member D{member} body {body} belongs to definitions {:?}; body remains at the document root", owners[body]));
                    } else if held.insert(body.clone()) {
                        definition.bodies.push(body.clone());
                    }
                }
            } else {
                push_attributed_loss(losses, entry, IgesLossCode::ProductMemberNotRepresented,
                    format_args!("member D{member} has no neutral body or admitted child occurrence; curves, points, notes, arrays and other native records keep their existing projections"));
            }
        }
        if definition.bodies.is_empty() && definition.occurrences.is_empty() {
            push_attributed_loss(losses, entry, IgesLossCode::ProductMemberNotRepresented,
                format_args!("definition has no neutral body or child occurrence; only its name and instances transfer to the neutral product graph"));
        }
        if entry.entity_type == 320 {
            push_attributed_loss(losses, entry, IgesLossCode::ProductMemberNotRepresented,
                format_args!("network type flag, reference designator, display template and connect-point slots remain native; CADIR product definitions have no corresponding members"));
        }
        ir.model.product_definitions.push(definition);
    }
    ctx.charge_entities(1, "iges_product_root")?;
    let mut root = ProductDefinition::root(
        ids::product_definition(&Stem::word(ids::Word::Root)),
        ExternalDocument::default(),
    );
    for sequence in roots {
        let (definition, transform) = instances[&sequence];
        let occurrence = occurrence(
            &names,
            entries[&sequence],
            definition,
            transform,
            Stem::directory(sequence),
            losses,
            ctx,
        )?;
        root.occurrences.push(occurrence.id.clone());
        ir.model.occurrences.push(occurrence);
    }
    ir.model.product_definitions.push(root);
    Ok(())
}

fn record_name(record: &ParameterRecord) -> &[u8] {
    record.string(2).unwrap_or_default()
}

fn text(bytes: &[u8], entry: &DirectoryEntry, losses: &mut Vec<LossNote>) -> Option<String> {
    if bytes.is_ascii() {
        Some(bytes.iter().map(|byte| char::from(*byte)).collect())
    } else {
        push_attributed_loss(losses, entry, IgesLossCode::ProductNameNotRepresented,
            format_args!("product name contains non-ASCII bytes with no declared character set; bytes remain native"));
        None
    }
}

fn occurrence(
    names: &Names<'_, '_>,
    entry: &DirectoryEntry,
    definition: u32,
    transform: Transform,
    stem: Stem,
    losses: &mut Vec<LossNote>,
    ctx: &DecodeContext<'_>,
) -> Result<Occurrence, CodecError> {
    ctx.charge_entities(1, "iges_product_occurrence")?;
    let mut occurrence = Occurrence::new(
        ids::occurrence(&stem),
        ids::product_definition(&Stem::directory(definition)),
        Some(transform),
    );
    occurrence.native_ref = Some(super::super::entity_record(entry.sequence));
    occurrence.visible = Some(entry.status.is_visible());
    occurrence.name = match attached_property(
        attached_properties(names.trailing, entry.sequence),
        15,
        names.entries,
        names.records,
    ) {
        PropertyRead::Conflicting => {
            push_attributed_loss(
                losses,
                entry,
                IgesLossCode::ProductNameAmbiguous,
                format_args!(
                    "instance has conflicting Type 406 Form 15 names; neutral name is not selected"
                ),
            );
            None
        }
        PropertyRead::Value {
            value: PropertyValue::Name(name),
            ..
        } => text(name, entry, losses),
        _ => {
            let label = entry.label.trim_ascii();
            (!label.is_empty())
                .then(|| text(label, entry, losses))
                .flatten()
        }
    };
    if entry.entity_type == 420 {
        push_attributed_loss(losses, entry, IgesLossCode::ProductMemberNotRepresented,
            format_args!("network type flag, reference designator, display template and connect-point correspondence remain native; CADIR occurrences have no corresponding members"));
    }
    Ok(occurrence)
}
