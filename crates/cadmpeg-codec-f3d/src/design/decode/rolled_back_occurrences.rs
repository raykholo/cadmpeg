// SPDX-License-Identifier: Apache-2.0
//! Leave out the local component occurrences that a rolled-back step creates.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::container::ContainerRole;
use cadmpeg_core::decode::View;
use cadmpeg_core::CodecError;
use cadmpeg_ir::report::loss::LossNote;

use super::new_component::step_reference;
use crate::container::ContainerScan;
use crate::loss::F3dLossCode;
use crate::metastream::{next_indexed_record_offset, IndexedRecordOffsets};
use crate::records::entity_header::SegmentType;
use crate::records::feature::assembly_features::{
    DesignComponentOccurrence, DERIVED_INSTANCE_RELATION_TYPE_GUID,
};
use crate::records::feature::scope::DesignParameterScope;
use crate::records::xref::XrefReference;

/// One creation relation: the carrier it names, the step it names, and the
/// two state bytes of the 58-byte form.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Relation {
    pub(super) carrier: u32,
    pub(super) state: [bool; 2],
    /// Whether the relation has the 58-byte form.
    pub(super) stores_state: bool,
    pub(super) step: u32,
}

/// What a creation relation states about its carrier.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum Creation {
    /// The creating step stands before the rollback marker.
    Current,
    /// The step and the relation name each other, and the step stands after
    /// the rollback marker.
    RolledBack,
    /// The relation stores the rolled-back state and its step is not proven.
    Unproven,
    /// No relation creates the carrier, and the design has steps after the
    /// rollback marker.
    Unrelated,
}

/// The sources that decide which occurrences are left out.
pub(crate) struct Sources<'a> {
    pub(crate) types: &'a [SegmentType],
    pub(crate) scopes: &'a [DesignParameterScope],
    pub(crate) references: &'a [XrefReference],
}

/// Remove each occurrence whose creating step stands after the rollback
/// marker. One loss counts the occurrences that stay although a state after
/// the marker is stored for them, and one those that no relation creates in a
/// design with steps after the marker.
pub(crate) fn omit(
    scan: &ContainerScan<'_>,
    sources: &Sources<'_>,
    occurrences: &mut Vec<DesignComponentOccurrence>,
) -> Result<Vec<LossNote>, CodecError> {
    let mut omitted = BTreeSet::new();
    let mut unproven = 0_usize;
    let mut unrelated = 0_usize;
    for entry in scan
        .entries
        .iter()
        .filter(|entry| scan.is_design_stream(entry, ContainerRole::Bulkstream))
    {
        let stream = crate::ids::native_scope(&entry.name);
        let local = occurrences
            .iter()
            .filter(|carrier| crate::ids::native_stream(&carrier.id) == Some(stream.as_str()))
            .map(|carrier| carrier.record_index)
            .collect::<BTreeSet<_>>();
        let external = sources
            .references
            .iter()
            .filter_map(|reference| reference.placement_source.as_ref())
            .filter(|source| source.stream == stream)
            .filter_map(|source| u32::try_from(source.carrier_record_index).ok())
            .collect::<BTreeSet<_>>();
        if local.is_empty() && external.is_empty() {
            continue;
        }
        let relations = super::meta::stream_types_by_entity(sources.types, &entry.name)
            .iter()
            .filter(|(_, (guid, _))| guid.eq_ignore_ascii_case(DERIVED_INSTANCE_RELATION_TYPE_GUID))
            .filter_map(|(entity, _)| u32::try_from(*entity).ok())
            .collect::<BTreeSet<_>>();
        let bytes = scan.entry_bytes(&entry.name)?;
        let records = scan.design_record_offsets(&entry.name)?;
        let scopes = sources
            .scopes
            .iter()
            .filter(|scope| crate::ids::native_stream(&scope.id) == Some(stream.as_str()));
        let created = creations(bytes, &records, &relations, scopes.clone());
        let rolled_back = scopes
            .clone()
            .any(|scope| scope.tail_flags.is_some_and(|flags| flags.rolled_back));
        for carrier in local {
            match verdict(created.get(&carrier), rolled_back) {
                Creation::Current => {}
                Creation::RolledBack => {
                    omitted.insert((stream.clone(), carrier));
                }
                Creation::Unproven => unproven += 1,
                Creation::Unrelated => unrelated += 1,
            }
        }
        unproven += external
            .iter()
            .filter_map(|carrier| created.get(carrier))
            .filter(|states| verdict(Some(states), rolled_back) != Creation::Current)
            .count();
    }
    occurrences.retain(|carrier| {
        crate::ids::native_stream(&carrier.id)
            .is_none_or(|stream| !omitted.contains(&(stream.to_owned(), carrier.record_index)))
    });
    let mut losses = Vec::new();
    if unproven != 0 {
        losses.push(F3dLossCode::OccurrenceRollbackUnproven.note(format!(
            "{unproven} component occurrence(s) are placed although the relation or the step that creates them stores a state after the rollback marker: the relation and the step do not agree, or the occurrence places another document."
        )));
    }
    if unrelated != 0 {
        losses.push(F3dLossCode::OccurrenceCreationUnread.note(format!(
            "{unrelated} component occurrence(s) of a design with steps after the rollback marker have no creation relation that is read; their creating steps are assumed to stand before the marker."
        )));
    }
    Ok(losses)
}

/// The state of one carrier from every relation that creates it. A carrier
/// with no creation relation is current in a design that has no steps after
/// the marker.
fn verdict(states: Option<&BTreeSet<Creation>>, rolled_back: bool) -> Creation {
    let Some(states) = states else {
        return if rolled_back {
            Creation::Unrelated
        } else {
            Creation::Current
        };
    };
    if states.contains(&Creation::Current) {
        Creation::Current
    } else if states.contains(&Creation::Unproven) {
        Creation::Unproven
    } else {
        Creation::RolledBack
    }
}

/// The creation states of each carrier that a relation of one stream names.
fn creations<'a>(
    bytes: &[u8],
    records: &IndexedRecordOffsets,
    relations: &BTreeSet<u32>,
    scopes: impl Iterator<Item = &'a DesignParameterScope>,
) -> BTreeMap<u32, BTreeSet<Creation>> {
    let mut steps = HashMap::<u32, Vec<&DesignParameterScope>>::new();
    for scope in scopes {
        steps.entry(scope.record_index).or_default().push(scope);
    }
    let mut out = BTreeMap::<u32, BTreeSet<Creation>>::new();
    for &index in relations {
        let Some(relation) = relation(bytes, records, index) else {
            continue;
        };
        let state = match steps.get(&relation.step).map(Vec::as_slice) {
            // A cut and paste moves an occurrence that an earlier step creates.
            Some(scopes) if scopes.iter().any(|scope| scope.kind_name() == "CutPaste") => {
                continue;
            }
            Some(scopes) => scope_creation(scopes, index, relation.state),
            // The step of a new component has no shape result to lack, so the
            // no-result byte states nothing here.
            None if relation.state[1] && group_names_step(bytes, records, relation.step, index) => {
                Creation::RolledBack
            }
            None if relation.state[1] => Creation::Unproven,
            None => Creation::Current,
        };
        out.entry(relation.carrier).or_default().insert(state);
    }
    out
}

/// The state that the envelopes of one step give the relation `index`.
fn scope_creation(scopes: &[&DesignParameterScope], index: u32, state: [bool; 2]) -> Creation {
    let rolled_back =
        |scope: &&DesignParameterScope| scope.tail_flags.is_some_and(|flags| flags.rolled_back);
    let names_relation = |scope: &&DesignParameterScope| {
        scope
            .reference_members()
            .values()
            .any(|member| *member == index)
    };
    if scopes
        .iter()
        .all(|scope| rolled_back(scope) && names_relation(scope))
    {
        Creation::RolledBack
    } else if state[1] || scopes.iter().any(rolled_back) {
        Creation::Unproven
    } else {
        Creation::Current
    }
}

/// Whether the new-component group `group` names `step` as its creation step.
fn group_names_step(bytes: &[u8], records: &IndexedRecordOffsets, group: u32, step: u32) -> bool {
    records
        .offsets(group)
        .iter()
        .any(|&at| bytes.get(at..).and_then(step_reference) == Some(u64::from(step)))
}

/// Read the one relation frame of record `index`.
fn relation(bytes: &[u8], records: &IndexedRecordOffsets, index: u32) -> Option<Relation> {
    let mut found = records
        .offsets(index)
        .iter()
        .filter_map(|&at| relation_at(bytes, at));
    let relation = found.next()?;
    found.next().is_none().then_some(relation)
}

/// Read a relation of the 57-byte form, or of the 58-byte form, which stores
/// byte `1` and two state bytes after the carrier reference.
pub(super) fn relation_at(bytes: &[u8], at: usize) -> Option<Relation> {
    let header = crate::layout::indexed_design_record_header::LEN;
    let mut view = View::over_retained(bytes);
    view.seek(at.checked_add(header)?)?;
    zeros(&mut view, 10)?;
    let carrier = reference(&mut view)?;
    let stores_state = bytes.get(view.position()) == Some(&1);
    let state = if stores_state {
        view.take(1)?;
        match view.take(2)? {
            [no_result @ 0..=1, rolled_back @ 0..=1] => [*no_result == 1, *rolled_back == 1],
            _ => return None,
        }
    } else {
        zeros(&mut view, 2)?;
        [false; 2]
    };
    reference(&mut view)?;
    zeros(&mut view, 1)?;
    let step = reference(&mut view)?;
    (next_indexed_record_offset(bytes, at.checked_add(1)?) == Some(view.position())).then_some(
        Relation {
            carrier,
            state,
            stores_state,
            step,
        },
    )
}

fn zeros(view: &mut View<'_>, count: usize) -> Option<()> {
    view.take(count)?
        .iter()
        .all(|byte| *byte == 0)
        .then_some(())
}

fn reference(view: &mut View<'_>) -> Option<u32> {
    let typed = View::u32_le_at(view.unread(), 9) == Some(36);
    let width = if typed {
        crate::bytes::TYPED_LOCAL_REFERENCE_LEN
    } else {
        crate::layout::derived_instance_reference::LEN
    };
    let field = view.take(width)?;
    crate::bytes::local_reference_target(field, 0, typed).filter(|index| *index != 0)
}

#[cfg(test)]
mod tests;
