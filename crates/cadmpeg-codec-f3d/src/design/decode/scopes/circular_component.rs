// SPDX-License-Identifier: Apache-2.0
//! The occurrences of a circular pattern that repeats a component.

use cadmpeg_core::decode::{bounded_len, u64_from_index, View};

use super::shared_frames::{marked_record_reference, rigid_transform_at};
use crate::design::decode::text::{fixed_guid_ascii, fixed_utf16_ascii_eq};
use crate::ids::native_stream;
use crate::layout::circular_component_pattern_path_prefix as path;
use crate::layout::circular_component_pattern_prologue as prologue;
use crate::layout::circular_component_pattern_trailer as trailer;
use crate::layout::derived_instance_prefix as relation;
use crate::metastream::IndexedRecordOffsets;
use crate::records::feature::assembly_features::DesignComponentOccurrence;
use crate::records::feature::patterns::{
    DesignCircularPatternComponent, DesignCircularPatternComponentInstance,
    DesignCircularPatternConstruction,
};
use crate::records::feature::scope::DesignParameterScope;
use crate::records::identity::Located;
use crate::records::sketch_placement::SketchPlacementMatrix;

const REFERENCE_LEN: usize = 11;
const HEADER_LEN: usize = 11;
/// Length of a relation record without and with the scope-member byte.
const RELATION_LEN: usize = 57;
const MEMBER_RELATION_LEN: usize = 58;
const PLACEMENT_LEN: usize = 16 * 8;
const NULL_KEY: &str = "00000000-0000-0000-0000-000000000000";

/// One stored placement: the relation that names its occurrence, and its
/// matrix unless the placement is the identity.
struct Placement {
    relation: u32,
    transform: Option<Located<SketchPlacementMatrix>>,
}

/// The component that the circular pattern `scope` repeats. It reads only when
/// the scope prologue is a placement list and a path list of the pattern
/// count that end at the reference table, and each entry names one stored
/// occurrence of one component.
pub(super) fn repeated_component(
    bytes: &[u8],
    records: &IndexedRecordOffsets,
    scope: &DesignParameterScope,
    construction: &DesignCircularPatternConstruction,
    occurrences: &[DesignComponentOccurrence],
) -> Option<DesignCircularPatternComponent> {
    let (placements, paths) = scope_lists(bytes, scope, construction.count.get())?;
    let stream = native_stream(&scope.id)?;
    let [seed_key, _] = *paths.first()?;
    let mut component = None;
    let mut instances = Vec::<DesignCircularPatternComponentInstance>::new();
    for (placement, [own, seed]) in placements.into_iter().zip(paths) {
        let generated = !instances.is_empty();
        let (carrier_index, owner) = relation_carrier(bytes, records, placement.relation)?;
        let mut named = occurrences.iter().filter(|occurrence| {
            native_stream(&occurrence.id) == Some(stream)
                && occurrence.record_index == carrier_index
        });
        let (Some(carrier), None) = (named.next(), named.next()) else {
            return None;
        };
        let guid = &carrier.component_guid;
        let one_component = component
            .get_or_insert(guid)
            .as_str()
            .eq_ignore_ascii_case(guid.as_str());
        if !one_component
            || seed != seed_key
            || (!generated && own != seed_key)
            || !carrier
                .occurrence_guid
                .as_str()
                .as_bytes()
                .eq_ignore_ascii_case(&own)
        {
            return None;
        }
        let stored = carrier.transform().map(|frame| frame.value);
        if generated
            && (instances
                .iter()
                .any(|instance| instance.occurrence_guid == carrier.occurrence_guid)
                || owner != scope.record_index
                || stored.unwrap_or(SketchPlacementMatrix::IDENTITY)
                    != placement
                        .transform
                        .map_or(SketchPlacementMatrix::IDENTITY, |frame| frame.value))
        {
            return None;
        }
        instances.push(DesignCircularPatternComponentInstance {
            relation_record_index: placement.relation,
            occurrence_guid: carrier.occurrence_guid.clone(),
            transform: placement.transform,
        });
    }
    Some(DesignCircularPatternComponent {
        component_guid: component.cloned()?,
        instances,
    })
}

type PathKeys = [[u8; 36]; 2];

/// The placement list and the path list of the prologue of `scope`, seed
/// first. A path gives the key of its own occurrence and that of the seed.
fn scope_lists(
    bytes: &[u8],
    scope: &DesignParameterScope,
    count: u32,
) -> Option<(Vec<Placement>, Vec<PathKeys>)> {
    let start = usize::try_from(scope.byte_offset()).ok()?;
    let end = usize::try_from(scope.reference_count_offset()).ok()?;
    let bytes = bytes.get(..end)?;
    let zeros = |from: usize, to: usize| {
        bytes
            .get(start + from..start + to)
            .is_some_and(|run| run.iter().all(|byte| *byte == 0))
    };
    if count < 2
        || !zeros(prologue::ZERO_RUN, prologue::BLOCK_FLAG)
        || bytes.get(start + prologue::BLOCK_FLAG) != Some(&1)
        || !zeros(prologue::PROPERTY_COUNT, prologue::PLACEMENT_COUNT)
        || View::u32_le_at(bytes, start + prologue::PLACEMENT_COUNT) != Some(count)
    {
        return None;
    }
    let mut at = start + prologue::LEN;
    let entries = bounded_len(
        u64::from(count),
        u64_from_index(REFERENCE_LEN + 1),
        bytes.len().checked_sub(at)?,
    )?;
    let mut placements = Vec::new();
    for _ in 0..entries {
        let relation = marked_record_reference(bytes, at)?;
        at += REFERENCE_LEN + 1;
        let transform = match bytes.get(at - 1)? {
            1 => None,
            0 => {
                let value = rigid_transform_at(bytes, at)?;
                let offset = u64_from_index(at);
                at += PLACEMENT_LEN;
                Some(Located { value, offset })
            }
            _ => return None,
        };
        placements.push(Placement {
            relation,
            transform,
        });
    }
    if View::u32_le_at(bytes, at) != Some(count) {
        return None;
    }
    at += 4;
    let mut paths = Vec::new();
    for ordinal in 1..=u64::from(count) {
        if View::u64_le_at(bytes, at + path::ORDINAL) != Some(ordinal)
            || View::u32_le_at(bytes, at + path::FIXED_ONE) != Some(1)
        {
            return None;
        }
        let (own, seed_at) = fixed_guid_ascii(bytes, at + path::LEN)?;
        let (seed, after) = fixed_guid_ascii(bytes, seed_at)?;
        paths.push([own, seed].map(|key| key.map(|byte| byte.to_ascii_lowercase())));
        at = after;
    }
    marked_record_reference(bytes, at + trailer::MEMBER_REFERENCE)?;
    (fixed_utf16_ascii_eq(bytes, at + trailer::NULL_KEY, NULL_KEY)
        == Some(at + trailer::ZERO_RUN)
        && bytes.get(at + trailer::ZERO_RUN..at + trailer::LEN) == Some(&[0; 3])
        && at + trailer::LEN == end)
        .then_some((placements, paths))
}

/// The occurrence carrier that the relation record `record_index` names, and
/// the record that owns the relation. The two state bytes of the owner follow
/// the carrier reference, after the scope-member byte where the frame has one.
fn relation_carrier(
    bytes: &[u8],
    records: &IndexedRecordOffsets,
    record_index: u32,
) -> Option<(u32, u32)> {
    let mut read = records.frames(record_index).filter_map(|(start, end)| {
        let frame = bytes.get(start..end)?;
        let states = relation::REFERENCE_MARKER + REFERENCE_LEN;
        let states = match frame.len() {
            RELATION_LEN => states,
            MEMBER_RELATION_LEN if frame.get(states) == Some(&1) => states + 1,
            _ => return None,
        };
        let middle = states + 2;
        let owner = middle + REFERENCE_LEN + 1;
        let carrier = marked_record_reference(frame, relation::REFERENCE_MARKER)?;
        marked_record_reference(frame, middle)?;
        (frame.get(HEADER_LEN..relation::REFERENCE_MARKER) == Some(&[0; 10])
            && frame
                .get(states..middle)?
                .iter()
                .all(|state| *state <= 1)
            && frame.get(owner - 1) == Some(&0))
        .then_some((carrier, marked_record_reference(frame, owner)?))
    });
    match (read.next(), read.next()) {
        (Some(carrier), None) => Some(carrier),
        _ => None,
    }
}

#[cfg(test)]
mod tests;
