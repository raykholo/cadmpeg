// SPDX-License-Identifier: Apache-2.0
//! The tables of a pattern (`docs/formats/solidedge.md` §8.1, §8.3): the
//! occurrence table of the pattern parameters, the seed list after a function
//! name, and the operands that a smart pattern group stores in its own object.

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::names::InstanceIndex;

use super::{
    word, FIRST_COUNT_AFTER_GUID, KIND_AFTER_GUID, KIND_CIRCULAR, SECOND_COUNT_AFTER_GUID, WORD,
};
use crate::assembly::collection::flagged_objects;
use crate::features::counted_names;
use crate::layout::{
    pattern_occurrence, pattern_seed_list, smart_pattern_group, smart_pattern_occurrence,
};
use crate::psm::Object;

/// The function name that a smart pattern group stores in its own object.
const SMART_PATTERN_FUNCTION: &[u8] = b"JMSmartPatternFunction";
/// Bytes from the end of the parameter GUID to the occurrence count and to the
/// first entry of the occurrence table (§8.1).
const TABLE_COUNT_AFTER_GUID: usize = 74;
const TABLE_AFTER_GUID: usize = 78;
/// Bytes from one seed identifier of a seed list to the next (§8.1).
const SEED_STRIDE: usize = 20;

/// The occurrences of a pattern along its two runs.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Occurrences {
    counts: [u32; 2],
    /// The indices of the suppressed occurrences along the two runs. The seed
    /// is the occurrence `[0, 0]`.
    suppressed: BTreeSet<[u32; 2]>,
}

impl Occurrences {
    pub(super) fn counts(&self) -> [u32; 2] {
        self.counts
    }

    /// The instance index of each suppressed occurrence, with one coordinate,
    /// or with two for a layout of two runs.
    pub(super) fn skipped(&self, two_runs: bool) -> Result<Vec<InstanceIndex>, String> {
        self.suppressed
            .iter()
            .map(|indices| {
                let used = if two_runs { 2 } else { 1 };
                indices
                    .iter()
                    .take(used)
                    .map(|&index| i32::try_from(index))
                    .collect::<Result<Vec<_>, _>>()
                    .map(InstanceIndex)
                    .map_err(|_| "an occurrence index does not fit".to_owned())
            })
            .collect()
    }
}

/// The occurrence counts along the two runs that the parameters at the offset
/// `base` of `object` state. A circular pattern has one run.
pub(super) fn parameter_counts(object: &Object<'_>, base: usize) -> Result<[u32; 2], String> {
    let at = |offset: usize, what: &str| {
        let at = base
            .checked_add(offset)
            .ok_or_else(|| "an offset overflows".to_owned())?;
        word(object, at, what)
    };
    let first = at(FIRST_COUNT_AFTER_GUID, "first count")?;
    let second = if at(KIND_AFTER_GUID, "pattern kind")? == KIND_CIRCULAR {
        1
    } else {
        at(SECOND_COUNT_AFTER_GUID, "second count")?
    };
    Ok([first, second])
}

/// The occurrence table of the pattern-2d object `object`, whose parameters
/// stand at the offset `base` and have the counts `counts` (§8.1).
pub(super) fn table(
    object: &Object<'_>,
    base: usize,
    counts: [u32; 2],
) -> Result<Occurrences, String> {
    let overflow = || "an offset overflows".to_owned();
    let after = |offset: usize| base.checked_add(offset).ok_or_else(overflow);
    let [first_count, second_count] = counts;
    let count = word(object, after(TABLE_COUNT_AFTER_GUID)?, "occurrence count")?;
    if first_count.checked_mul(second_count) != Some(count) {
        return Err(format!(
            "it counts {count} occurrences for {first_count} by {second_count} instances"
        ));
    }
    let size = usize::try_from(count)
        .ok()
        .and_then(|count| count.checked_mul(pattern_occurrence::LEN))
        .ok_or_else(overflow)?;
    let start = after(TABLE_AFTER_GUID)?;
    let entries = object
        .bytes
        .get(start..start.checked_add(size).ok_or_else(overflow)?)
        .ok_or_else(|| "it does not fit the pattern object".to_owned())?;
    let mut seen = BTreeSet::new();
    let mut suppressed = BTreeSet::new();
    for entry in entries.chunks_exact(pattern_occurrence::LEN) {
        let short = || "an occurrence entry is too short".to_owned();
        let first = View::u16_le_at(entry, pattern_occurrence::FIRST_INDEX).ok_or_else(short)?;
        let second = View::u16_le_at(entry, pattern_occurrence::SECOND_INDEX).ok_or_else(short)?;
        let index = [u32::from(first), u32::from(second)];
        if index[0] >= first_count || index[1] >= second_count || !seen.insert(index) {
            return Err(format!(
                "the occurrence ({first}, {second}) repeats or is outside the pattern"
            ));
        }
        let state = View::u32_le_at(entry, pattern_occurrence::SUPPRESSED).ok_or_else(short)?;
        let repeat =
            View::u32_le_at(entry, pattern_occurrence::SUPPRESSED_REPEAT).ok_or_else(short)?;
        match (state, repeat) {
            (0, 0) => {}
            (1, 1) if index != [0, 0] => {
                suppressed.insert(index);
            }
            _ => {
                return Err(format!(
                    "the occurrence ({first}, {second}) has the state words {state} and {repeat}"
                ))
            }
        }
    }
    Ok(Occurrences { counts, suppressed })
}

/// The seed identifiers that a fast-pattern part or a smart pattern group lists
/// after the end `end` of its function name (§8.1). `None` where the object
/// stores no list there.
pub(super) fn seed_list(object: &Object<'_>, end: usize) -> Result<Option<Vec<u32>>, String> {
    let stored = |offset: usize| {
        end.checked_add(offset)
            .and_then(|at| View::u32_le_at(object.bytes, at))
    };
    if stored(pattern_seed_list::MARKER_A) != Some(pattern_seed_list::MARKER_A_VALUE)
        || stored(pattern_seed_list::MARKER_B) != Some(pattern_seed_list::MARKER_B_VALUE)
    {
        return Ok(None);
    }
    let ids = stored(pattern_seed_list::COUNT)
        .and_then(|count| usize::try_from(count).ok())
        .and_then(|count| {
            (0..count)
                .map(|index| {
                    let offset = index.checked_mul(SEED_STRIDE)?;
                    stored(offset.checked_add(pattern_seed_list::FIRST_SEED)?)
                })
                .collect::<Option<Vec<_>>>()
        })
        .filter(|ids| !ids.is_empty())
        .ok_or_else(|| {
            format!(
                "the seed list of the pattern object {:#x} does not read",
                object.id
            )
        })?;
    Ok(Some(ids))
}

/// The operands that a smart pattern group stores before its function name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct SmartGroup {
    pub(super) occurrences: Occurrences,
    /// The seed identifiers in stored order.
    pub(crate) seeds: Vec<u32>,
    /// The result groups; `None` where the result list does not read.
    pub(crate) results: Option<Vec<u32>>,
}

/// The offset after the function name of the smart pattern group `group`.
/// `None` for a group of another form.
pub(super) fn smart_function_end(group: &Object<'_>) -> Option<usize> {
    counted_names(group.bytes)
        .find(|(name, _)| *name == SMART_PATTERN_FUNCTION)
        .map(|(_, end)| end)
}

/// The offset after the counted name whose `u32` byte count stands at `at`.
pub(crate) fn after_name(bytes: &[u8], at: usize) -> Option<usize> {
    let length = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let start = at.checked_add(WORD)?;
    let end = start.checked_add(length)?;
    (bytes.get(start..end)?.last() == Some(&0)).then_some(end)
}

/// The operands of the smart pattern group `group` (§8.3). `None` for a group
/// of another form and for operands that do not read.
pub(crate) fn smart_group(group: &Object<'_>) -> Option<SmartGroup> {
    smart_function_end(group)?;
    let bytes = group.bytes;
    let stored = |at: usize| View::u32_le_at(bytes, at);
    let counts = [
        stored(smart_pattern_group::FIRST_COUNT)?,
        stored(smart_pattern_group::SECOND_COUNT)?,
    ];
    let mut at = smart_pattern_group::LEN;
    let mut suppressed = BTreeSet::new();
    for position in 0..counts[0].checked_mul(counts[1])? {
        match (
            position,
            stored(at.checked_add(smart_pattern_occurrence::MADE)?)?,
        ) {
            (0, 0) | (1.., 1) => {}
            (1.., 0) => {
                suppressed.insert([
                    position.checked_div(counts[1])?,
                    position.checked_rem(counts[1])?,
                ]);
            }
            _ => return None,
        }
        at = after_name(
            bytes,
            at.checked_add(smart_pattern_occurrence::NAME_LENGTH)?,
        )?;
    }
    let count = usize::try_from(stored(at.checked_add(WORD)?)?).ok()?;
    at = at.checked_add(WORD)?.checked_add(WORD)?;
    let mut seeds = Vec::new();
    for _ in 0..count {
        seeds.push(stored(at)?);
        at = at.checked_add(WORD)?;
    }
    let results = flagged_objects(bytes, at.checked_add(WORD)?);
    (!seeds.is_empty()).then_some(SmartGroup {
        occurrences: Occurrences { counts, suppressed },
        seeds,
        results,
    })
}
