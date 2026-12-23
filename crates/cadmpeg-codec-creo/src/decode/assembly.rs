// SPDX-License-Identifier: Apache-2.0
//! Component occurrences from the `NeuAsmSld` component table
//! ([spec §9](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/creo_prt.md#9-assembly-component-table)).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{u64_from_index, ArenaClass, DecodeContext};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::products::{
    ExternalDocument, Occurrence, ProductDefinition, ProductDefinitionKind, Storage,
};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::unknown::part::{Cause, DecodeParts, GivenUpPart, GivenUpRecord, Part};
use cadmpeg_ir::{AnnotationBuilder, Exactness};

use crate::assembly::{Member, MemberKind, MemberTable, MemberTableStop, RowFault, StoppedName};
use crate::container::ContainerScan;
use crate::loss::CreoLossCode;

use super::native::annotate;
use super::source_carriers::SourceUnitCarriers;

/// Whether the `#UGC:2` header line declares an assembly model.
pub(super) fn declares_assembly(version_line: &str) -> bool {
    version_line.split_ascii_whitespace().nth(1) == Some("ASSEMBLY")
}

/// Place every admitted component row in the root definition as an
/// occurrence of its child model file, a document the decode does not read.
pub(super) fn transfer_assembly_members(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    transfer_losses: &mut Vec<LossNote>,
    source_carriers: &SourceUnitCarriers,
) -> Result<(), CodecError> {
    let Some(table) = scan.assembly.as_ref() else {
        if declares_assembly(&scan.framing.version_line) && member_sections(scan).next().is_none() {
            transfer_losses.push(CreoLossCode::AssemblyMemberTableUnread.note(
                "the header declares an assembly, but no NeuAsmSld section holds a component \
                 table; no component occurrence transferred",
            ));
        }
        return Ok(());
    };
    record_table_stop(scan, table, transfer_losses);
    let root = crate::identity::compose_checked::<ProductDefinitionId>(
        &crate::identity::MODEL_PRODUCT_DEFINITION,
        "root",
    )?;
    if !ir
        .model
        .product_definitions
        .iter()
        .any(|row| row.id == root)
    {
        ctx.charge_entities(1, "admit Creo model product_definitions")?;
        ir.model.product_definitions.push(ProductDefinition::root(
            root.clone(),
            ExternalDocument::default(),
        ));
    }
    let mut external_documents = BTreeMap::<(String, Option<u32>), ProductDefinitionId>::new();
    let mut definitions = Vec::new();
    let mut owned = Vec::new();
    let mut external_occurrences = 0_usize;
    let mut unresolved_placements = Vec::new();
    let mut reference_losses = Vec::new();
    let mut transferred = 0_usize;
    let mut identifiers = BTreeSet::new();
    for member in &table.members {
        // The component identifier, with the row's offset where an earlier
        // row stores the same one.
        let key = if identifiers.insert(member.id) {
            format!("member-{}", member.id)
        } else {
            format!("member-{}@{}", member.id, member.offset)
        };
        let id = crate::identity::compose_checked::<OccurrenceId>(
            &crate::identity::MODEL_OCCURRENCE,
            &key,
        )?;
        let Some(transform) = member_transform(&member.frame) else {
            unresolved_placements.push((id, member));
            continue;
        };
        let save = member.save.as_ref().map(|save| save.number);
        let document = member_document(member).map(|model| (model, save));
        let prototype = match document
            .as_ref()
            .and_then(|key| external_documents.get(key))
        {
            Some(definition) => definition.clone(),
            None => {
                let definition = crate::identity::compose_checked::<ProductDefinitionId>(
                    &crate::identity::MODEL_PRODUCT_DEFINITION,
                    &key,
                )?;
                ctx.charge_entities(1, "admit Creo assembly member definitions")?;
                let mut reference = ExternalDocument::default().with_object(&member.name);
                reference.version = save.and_then(|number| NonBlankString::new(number.to_string()));
                let mut external =
                    ProductDefinition::new(definition.clone(), Storage::External(reference));
                external.source_name = Some(member.name.clone());
                external.kind = match member.kind {
                    MemberKind::Assembly => Some(ProductDefinitionKind::Assembly),
                    MemberKind::Part => Some(ProductDefinitionKind::Part),
                    MemberKind::Other(_) => None,
                };
                if document.is_none() {
                    external.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                }
                definitions.push(external);
                if let Some(key) = &document {
                    external_documents.insert(key.clone(), definition.clone());
                }
                definition
            }
        };
        if document.is_some() {
            external_occurrences += 1;
        } else {
            reference_losses.push(
                CreoLossCode::AssemblyMemberReferenceUnresolved.note(unresolved_reference(member)),
            );
        }
        annotate(
            annotations,
            &id,
            "NeuAsmSld",
            u64_from_index(member.offset),
            "assembly_member",
            Exactness::Derived,
        )?;
        ctx.charge_entities(1, "admit Creo assembly member occurrences")?;
        let mut occurrence = Occurrence::new(id.clone(), prototype, Some(transform));
        occurrence.name = Some(member.name.clone());
        source_carriers.admit_occurrence(ir, occurrence)?;
        owned.push(id);
        transferred += 1;
    }
    ir.model.product_definitions.extend(definitions);
    if let Some(root) = ir
        .model
        .product_definitions
        .iter_mut()
        .find(|row| row.id == root)
    {
        root.occurrences.extend(owned);
    }
    if external_occurrences > 0 {
        transfer_losses.push(CreoLossCode::AssemblyComponentsExternal.note(format!(
            "{external_occurrences} component occurrence(s) reference {} external model file(s); \
             the referenced files are not opened",
            external_documents.len()
        )));
    }
    transfer_losses.extend(unresolved_placements.iter().map(|(occurrence, member)| {
        GivenUpRecord::new(
            occurrence,
            Cause::Unreadable,
            format_args!(
                "{} stores a frame that is not a proper rigid placement; the occurrence does not \
                 transfer",
                component(member)
            ),
        )
        .loss()
    }));
    transfer_losses.extend(reference_losses);
    transfer_losses.extend(table.members.iter().filter_map(|member| {
        let save = member.save.as_ref()?;
        Some(CreoLossCode::AssemblyMemberSaveNumberInferred.note(format!(
            "{}: the file ending of the stored name {} is read as save number {}",
            component(member),
            quoted(&save.stored),
            save.number
        )))
    }));
    if transferred > 0 {
        transfer_losses.push(
            CreoLossCode::AssemblyConstraintsNotTransferred.note(format!(
            "component placement constraints are not decoded; {transferred} occurrence(s) carry \
             their stored placements"
        )),
        );
    }
    Ok(())
}

/// Charges a table stop that [`give_up_unread_tables`] does not give up: a
/// row count other than the declared one, or a row that the section ends
/// inside, breaks the table framing; a row of a form without a reading past
/// the end of the table's `NeuAsmSld` section leaves the rows unread.
fn record_table_stop(
    scan: &ContainerScan,
    table: &MemberTable,
    transfer_losses: &mut Vec<LossNote>,
) {
    let Some(stop) = &table.stop else {
        return;
    };
    let code = match stop.row {
        _ if rows_given_up(scan, table, stop) => return,
        None | Some(RowFault::Broken) => CreoLossCode::AssemblyMemberTableIncomplete,
        Some(RowFault::Unread) => CreoLossCode::AssemblyMemberTableUnread,
    };
    transfer_losses.push(code.note(table_stop(table, stop)));
}

/// The statement of a component table that ends at `stop`: the declared
/// rows, the rows read, the difference, and the component of the row that
/// does not read.
fn table_stop(table: &MemberTable, stop: &MemberTableStop) -> String {
    let read = u64_from_index(table.members.len());
    let declared = u64::from(table.declared);
    let apart = read.abs_diff(declared);
    let difference = if read > declared {
        format!("{apart} row(s) more than declared")
    } else {
        format!("{apart} declared row(s) not read")
    };
    let row = match (stop.row, stop.component.id) {
        (None, _) => String::new(),
        (Some(_), None) => "; the row at that offset has no component number that reads".to_owned(),
        (Some(_), Some(id)) => format!(
            "; the row at that offset is component {id} ({})",
            match &stop.component.name {
                Some(StoppedName::Stored(name)) => quoted(name),
                Some(StoppedName::Empty) => "no name stored".to_owned(),
                Some(StoppedName::Unread) => "the stored name does not read".to_owned(),
                None => "the row stops before its name".to_owned(),
            }
        ),
    };
    format!(
        "component table at offset {} declares {declared} row(s); {read} row(s) read before \
         offset {}: {}; {difference}{row}",
        table.offset, stop.offset, stop.reason
    )
}

/// The row counts of the `members` fields at `fields` in `region`, none of
/// whose rows transfer.
fn untransferred_rows(region: &[u8], fields: &[usize]) -> String {
    let declared = fields.iter().try_fold(0_u64, |sum, field| {
        sum.checked_add(u64::from(crate::assembly::declared_rows(region, *field)?))
    });
    match declared {
        Some(declared) => format!("{declared} row(s) declared, 0 row(s) read"),
        None => "the declared row count does not read, 0 row(s) read".to_owned(),
    }
}

/// Characters of a stored name that a loss note repeats.
const NOTE_NAME_CHARACTERS: usize = 128;

/// `name` in quotes for a loss note, with quotes and non-printable
/// characters escaped, and cut after [`NOTE_NAME_CHARACTERS`].
fn quoted(name: &str) -> String {
    match name.char_indices().nth(NOTE_NAME_CHARACTERS) {
        Some((end, _)) => format!(
            "{:?}, cut from {} characters",
            name.get(..end).unwrap_or_default(),
            name.chars().count()
        ),
        None => format!("{name:?}"),
    }
}

/// The component of a row by its number and stored names.
fn component(member: &Member) -> String {
    if member.name == member.family_name {
        format!("component {} ({})", member.id, quoted(&member.name))
    } else {
        format!(
            "component {} (instance {}, generic {})",
            member.id,
            quoted(&member.name),
            quoted(&member.family_name)
        )
    }
}

/// Why the row of `member` has no resolved prototype.
fn unresolved_reference(member: &Member) -> String {
    let mut reasons = Vec::new();
    if let MemberKind::Other(byte) = member.kind {
        reasons.push(format!("has the unrecognized type {byte}"));
    }
    if member.name != member.family_name {
        reasons.push("is an instance of a family table".to_owned());
    }
    format!(
        "{} {}; its occurrence has an unresolved prototype",
        component(member),
        reasons.join(" and ")
    )
}

/// The first `members` field of each `NeuAsmSld` section, as an offset in
/// the framed data, with the section's region and end.
fn member_sections<'a>(
    scan: &'a ContainerScan<'_>,
) -> impl Iterator<Item = (usize, Vec<usize>, &'a [u8], usize)> + 'a {
    scan.framing.sections.iter().filter_map(|section| {
        if section.name() != "NeuAsmSld" {
            return None;
        }
        let region = crate::container::section_region(&scan.framing.data, section)?;
        let fields = crate::assembly::member_fields(region).collect::<Vec<_>>();
        let first = section.offset() + *fields.first()?;
        Some((first, fields, region, section.end()))
    })
}

/// Whether [`give_up_unread_tables`] gives up the rows of the transferred
/// `table` from its stop at a row: the stop lies inside the section that
/// holds the table.
fn rows_given_up(scan: &ContainerScan, table: &MemberTable, stop: &MemberTableStop) -> bool {
    stop.row.is_some()
        && member_sections(scan)
            .any(|(field, _, _, end)| field == table.offset && stop.offset < end)
}

/// Gives up each component table of a `NeuAsmSld` section that the decode
/// reads and does not transfer, from its `members` field to the end of the
/// section, as a `component-table` part: the decode reads one table, so
/// another one is undecoded. For the transferred table, gives up the rows
/// from the first row the grammar does not admit to the end of the section,
/// as a `component-rows` part: unreadable where the row breaks the grammar,
/// undecoded where it holds a value form without a reading. The decode
/// retains no other copy of those bytes.
pub(super) fn give_up_unread_tables(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
) -> Result<Vec<GivenUpPart>, CodecError> {
    let mut given_up = Vec::new();
    for (field, fields, region, end) in member_sections(scan) {
        let (kind, offset, cause, why) =
            match scan.assembly.as_ref().filter(|table| table.offset == field) {
                Some(table) => match table
                    .stop
                    .as_ref()
                    .filter(|stop| rows_given_up(scan, table, stop))
                {
                    Some(stop) => (
                        "component-rows",
                        stop.offset,
                        match stop.row {
                            Some(RowFault::Unread) => Cause::Undecoded,
                            _ => Cause::Unreadable,
                        },
                        table_stop(table, stop),
                    ),
                    None => continue,
                },
                None => (
                    "component-table",
                    field,
                    Cause::Undecoded,
                    format!(
                        "{}: {}: {}",
                        CreoLossCode::AssemblyMemberTableUnread.kind(),
                        untransferred_rows(region, &fields),
                        if fields.len() > 1 {
                            "the section holds more than one members field"
                        } else if crate::assembly::member_table(region).is_some() {
                            "another NeuAsmSld section also holds a component table"
                        } else {
                            "the members field header is not the table array form the reader reads"
                        }
                    ),
                ),
            };
        let Some(bytes) = scan.framing.data.get(offset..end) else {
            continue;
        };
        let part = Part::at(
            "creo",
            kind,
            u64_from_index(offset),
            bytes,
            [ArenaClass::Model],
        );
        given_up.push(ctx.give_up_part(part, cause, super::give_up_error(cause, why))?);
    }
    Ok(given_up)
}

/// Key the generic model by its type and name; family instances remain unresolved.
fn member_document(member: &Member) -> Option<String> {
    let kind = member.kind.extension()?;
    (member.name == member.family_name).then(|| format!("{kind}:{}", member.name))
}

/// The placement whose columns are the child axes and origin.
fn member_transform(frame: &[f64; 12]) -> Option<Transform> {
    let [x0, x1, x2, y0, y1, y2, z0, z1, z2, o0, o1, o2] = *frame;
    let transform = Transform::affine([[x0, y0, z0, o0], [x1, y1, z1, o1], [x2, y2, z2, o2]])?;
    transform.is_proper_rigid().then_some(transform)
}

#[cfg(test)]
mod tests;
