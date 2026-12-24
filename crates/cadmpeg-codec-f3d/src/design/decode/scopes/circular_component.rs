// SPDX-License-Identifier: Apache-2.0
//! The occurrences of a circular pattern that repeats a component.

use cadmpeg_core::decode::{bounded_len, u64_from_index, DecodeContext, View};
use cadmpeg_core::CodecError;

use super::derived_instance::group_relation;
use super::shared_frames::{marked_record_reference, rigid_transform_at};
use crate::design::decode::text::{fixed_guid_ascii, fixed_utf16_ascii_eq};
use crate::ids::native_stream;
use crate::layout::circular_component_pattern_path_prefix as path;
use crate::layout::circular_component_pattern_prologue as prologue;
use crate::layout::circular_component_pattern_trailer as trailer;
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
    ctx: &DecodeContext<'_>,
    bytes: &[u8],
    records: &IndexedRecordOffsets,
    scope: &DesignParameterScope,
    construction: &DesignCircularPatternConstruction,
    occurrences: &[DesignComponentOccurrence],
) -> Result<Option<DesignCircularPatternComponent>, CodecError> {
    let Some((placements, paths)) = scope_lists(bytes, scope, construction.count.get()) else {
        return Ok(None);
    };
    let Some(stream) = native_stream(&scope.id) else {
        return Ok(None);
    };
    let Some(seed_key) = paths.first().map(|[own, _]| *own) else {
        return Ok(None);
    };
    let mut component = None;
    let mut instances = Vec::<DesignCircularPatternComponentInstance>::new();
    for (placement, [own, seed]) in placements.into_iter().zip(paths) {
        let generated = !instances.is_empty();
        let Some((carrier_index, owner)) =
            relation_carrier(ctx, bytes, records, placement.relation)?
        else {
            return Ok(None);
        };
        let mut named = occurrences.iter().filter(|occurrence| {
            native_stream(&occurrence.id) == Some(stream)
                && u64::from(occurrence.record_index) == carrier_index
        });
        let (Some(carrier), None) = (named.next(), named.next()) else {
            return Ok(None);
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
            return Ok(None);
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
            return Ok(None);
        }
        instances.push(DesignCircularPatternComponentInstance {
            relation_record_index: placement.relation,
            occurrence_guid: carrier.occurrence_guid.clone(),
            transform: placement.transform,
        });
    }
    let Some(component_guid) = component.cloned() else {
        return Ok(None);
    };
    Ok(Some(DesignCircularPatternComponent {
        component_guid,
        instances,
    }))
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
/// the record that owns the relation.
fn relation_carrier(
    ctx: &DecodeContext<'_>,
    bytes: &[u8],
    records: &IndexedRecordOffsets,
    record_index: u32,
) -> Result<Option<(u64, u32)>, CodecError> {
    let mut found = None;
    for (start, end) in records.frames(record_index) {
        let Some(frame) = bytes.get(start..end) else {
            continue;
        };
        let Some(owner) = frame
            .len()
            .checked_sub(REFERENCE_LEN)
            .and_then(|at| marked_record_reference(frame, at))
        else {
            continue;
        };
        let Some((relation, _)) = group_relation(ctx, frame, owner, "")? else {
            continue;
        };
        if found
            .replace((relation.carrier_reference.target, owner))
            .is_some()
        {
            return Ok(None);
        }
    }
    Ok(found)
}

#[cfg(test)]
mod tests;
