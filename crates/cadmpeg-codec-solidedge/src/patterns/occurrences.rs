// SPDX-License-Identifier: Apache-2.0
//! The occurrences of a pattern (`docs/formats/solidedge.md` §8.1, §8.3): the
//! occurrence table of the pattern parameters and the operands that a smart
//! pattern group stores in its own object.

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::names::InstanceIndex;
use cadmpeg_ir::design::ops::body::{InstanceChange, InstanceOverride};
use cadmpeg_ir::design::ops::shared::{LinearLayout, PatternLayout};

use super::{FIRST_COUNT_AFTER_GUID, SECOND_COUNT_AFTER_GUID, WORD};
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
/// Bytes between two seed identifiers of the seed list (§8.1).
const SEED_STRIDE: usize = 20;

/// The occurrences of a pattern along its two runs.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Occurrences {
    counts: [u32; 2],
    /// Whether each occurrence is suppressed. The second index runs first, and
    /// the first occurrence is the seed.
    suppressed: Vec<bool>,
}

impl Occurrences {
    /// The change of each suppressed occurrence, with its coordinates along
    /// the runs of `layout`. `None` where a run of the layout does not hold
    /// the occurrences.
    pub(super) fn skipped(&self, layout: &PatternLayout) -> Option<Vec<InstanceOverride>> {
        let two_runs = matches!(
            layout,
            PatternLayout::Linear(LinearLayout {
                second: Some(_),
                ..
            })
        );
        let [_, columns] = self.counts;
        if !two_runs && columns != 1 {
            return None;
        }
        let mut skipped = Vec::new();
        for (index, _) in (0_u32..)
            .zip(&self.suppressed)
            .filter(|(_, suppressed)| **suppressed)
        {
            let row = i32::try_from(index.checked_div(columns)?).ok()?;
            let column = i32::try_from(index.checked_rem(columns)?).ok()?;
            skipped.push(InstanceOverride {
                index: InstanceIndex(if two_runs {
                    vec![row, column]
                } else {
                    vec![row]
                }),
                change: InstanceChange::Skipped,
            });
        }
        Some(skipped)
    }
}

/// The occurrence counts along the first and the second run that the parameters
/// at the offset `base` of `object` state. One row can store the second count
/// zero.
fn counts(object: &Object<'_>, base: usize) -> Option<[u32; 2]> {
    let word = |after: usize| View::u32_le_at(object.bytes, base.checked_add(after)?);
    Some([
        word(FIRST_COUNT_AFTER_GUID)?,
        word(SECOND_COUNT_AFTER_GUID)?.max(1),
    ])
}

/// The occurrences `stated` by a group, where they have the counts of the
/// parameters at the offset `base` of `object`.
pub(super) fn of_same_counts<'a>(
    stated: Option<&'a Occurrences>,
    object: &Object<'_>,
    base: usize,
) -> Option<&'a Occurrences> {
    let counts = counts(object, base)?;
    stated.filter(|stated| stated.counts == counts)
}

/// The occurrence table of the pattern-2d object `object`, whose parameters
/// stand at the offset `base` (§8.1). `None` where the table does not hold one
/// entry for each occurrence in order, or marks the seed as suppressed.
pub(super) fn table(object: &Object<'_>, base: usize) -> Option<Occurrences> {
    let word = |after: usize| View::u32_le_at(object.bytes, base.checked_add(after)?);
    let counts = counts(object, base)?;
    let total = counts[0].checked_mul(counts[1])?;
    if word(TABLE_COUNT_AFTER_GUID)? != total {
        return None;
    }
    let mut at = base.checked_add(TABLE_AFTER_GUID)?;
    let mut suppressed = Vec::new();
    for index in 0..total {
        let entry = object
            .bytes
            .get(at..at.checked_add(pattern_occurrence::LEN)?)?;
        let first = View::u16_le_at(entry, pattern_occurrence::FIRST_INDEX)?;
        let second = View::u16_le_at(entry, pattern_occurrence::SECOND_INDEX)?;
        if u32::from(first) != index.checked_div(counts[1])?
            || u32::from(second) != index.checked_rem(counts[1])?
        {
            return None;
        }
        let state = View::u32_le_at(entry, pattern_occurrence::SUPPRESSED)?;
        if View::u32_le_at(entry, pattern_occurrence::SUPPRESSED_REPEAT)? != state {
            return None;
        }
        suppressed.push(match state {
            0 => false,
            1 if index > 0 => true,
            _ => return None,
        });
        at = at.checked_add(pattern_occurrence::LEN)?;
    }
    Some(Occurrences { counts, suppressed })
}

/// The seed identifiers of a pattern part whose function name ends at `end`,
/// in stored order (§8.1). `None` where the part stores no seed list.
pub(super) fn part_seeds(part: &Object<'_>, end: usize) -> Option<Vec<u32>> {
    let word = |after: usize| View::u32_le_at(part.bytes, end.checked_add(after)?);
    if word(pattern_seed_list::MARKER_A)? != pattern_seed_list::MARKER_A_VALUE
        || word(pattern_seed_list::MARKER_B)? != pattern_seed_list::MARKER_B_VALUE
    {
        return None;
    }
    let count = usize::try_from(word(pattern_seed_list::COUNT)?).ok()?;
    let mut seeds = Vec::new();
    for index in 0..count {
        seeds.push(word(
            pattern_seed_list::FIRST_SEED.checked_add(index.checked_mul(SEED_STRIDE)?)?,
        )?);
    }
    (!seeds.is_empty()).then_some(seeds)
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
    let word = |at: usize| View::u32_le_at(bytes, at);
    let counts = [
        word(smart_pattern_group::FIRST_COUNT)?,
        word(smart_pattern_group::SECOND_COUNT)?,
    ];
    let mut at = smart_pattern_group::LEN;
    let mut suppressed = Vec::new();
    for index in 0..counts[0].checked_mul(counts[1])? {
        let made = word(at.checked_add(smart_pattern_occurrence::MADE)?)?;
        suppressed.push(match (index, made) {
            (0, 0) | (1.., 1) => false,
            (1.., 0) => true,
            _ => return None,
        });
        at = after_name(
            bytes,
            at.checked_add(smart_pattern_occurrence::NAME_LENGTH)?,
        )?;
    }
    let count = usize::try_from(word(at.checked_add(WORD)?)?).ok()?;
    at = at.checked_add(2 * WORD)?;
    let mut seeds = Vec::new();
    for _ in 0..count {
        seeds.push(word(at)?);
        at = at.checked_add(WORD)?;
    }
    let results = flagged_objects(bytes, at.checked_add(WORD)?);
    (!seeds.is_empty()).then_some(SmartGroup {
        occurrences: Occurrences { counts, suppressed },
        seeds,
        results,
    })
}
