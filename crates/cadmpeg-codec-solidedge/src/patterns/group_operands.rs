// SPDX-License-Identifier: Apache-2.0
//! The seed and result lists that a pattern or mirror group stores in its own
//! object (`docs/formats/solidedge.md` §8.3).

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;

use crate::extents::PART_CLASS;
use crate::features::{Listed, GROUP_CLASS};
use crate::layout::{group_occurrences, group_result_list, group_seed_list};
use crate::psm::{Cluster, Object, TypeTable};

/// Bytes from one occurrence record, seed identifier and result-group
/// identifier to the next.
const OCCURRENCE_STRIDE: usize = 20;
const SEED_STRIDE: usize = 4;
const RESULT_STRIDE: usize = 13;

/// The operand lists of a group.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct GroupOperands {
    /// The seed identifiers, in stored order.
    pub(crate) seeds: Vec<u32>,
    /// The result group of each occurrence that the group adds to its seeds.
    pub(crate) results: Vec<u32>,
}

/// The offset `base` + `index` · `stride`.
fn stepped(base: usize, index: usize, stride: usize) -> Result<usize, String> {
    index
        .checked_mul(stride)
        .and_then(|bytes| bytes.checked_add(base))
        .ok_or_else(|| "a group offset overflows".to_owned())
}

fn count_at(bytes: &[u8], at: usize, what: &str) -> Result<usize, String> {
    View::u32_le_at(bytes, at)
        .and_then(|value| usize::try_from(value).ok())
        .ok_or_else(|| format!("the group object is too short for the {what}"))
}

fn identifiers(
    bytes: &[u8],
    first: usize,
    count: usize,
    stride: usize,
    what: &str,
) -> Result<Vec<u32>, String> {
    let mut found = Vec::new();
    for index in 0..count {
        found.push(
            View::u32_le_at(bytes, stepped(first, index, stride)?)
                .ok_or_else(|| format!("the group object is too short for the {what} list"))?,
        );
    }
    Ok(found)
}

/// Read the operand lists of `group`.
pub(crate) fn read(group: &Object<'_>) -> Result<GroupOperands, String> {
    let bytes = group.bytes;
    let columns = count_at(bytes, group_occurrences::FIRST_COUNT, "first count")?;
    let rows = count_at(bytes, group_occurrences::SECOND_COUNT, "second count")?;
    let occurrences = columns
        .checked_mul(rows)
        .ok_or_else(|| "a group offset overflows".to_owned())?;
    let added = occurrences
        .checked_sub(1)
        .filter(|&added| added > 0)
        .ok_or_else(|| format!("the group states {columns} by {rows} occurrences"))?;
    let list = stepped(
        group_occurrences::FIRST_OCCURRENCE,
        occurrences,
        OCCURRENCE_STRIDE,
    )?;
    let count = count_at(
        bytes,
        stepped(list, 1, group_seed_list::SEED_COUNT)?,
        "seed count",
    )?;
    let first_seed = stepped(list, 1, group_seed_list::FIRST_SEED)?;
    let seeds = identifiers(bytes, first_seed, count, SEED_STRIDE, "seed")?;
    let after_seeds = stepped(first_seed, count, SEED_STRIDE)?;
    let result_count = count_at(
        bytes,
        stepped(after_seeds, 1, group_result_list::RESULT_COUNT)?,
        "result-group count",
    )?;
    if result_count > added {
        return Err(format!(
            "the group states {result_count} result groups for {added} added occurrences"
        ));
    }
    let results = identifiers(
        bytes,
        stepped(after_seeds, 1, group_result_list::FIRST_RESULT)?,
        result_count,
        RESULT_STRIDE,
        "result group",
    )?;
    Ok(GroupOperands { seeds, results })
}

/// The feature copies of each occurrence that `group` adds: the unlisted parts
/// that its result group names, one for each seed. `None` where a result group
/// is of another class, is listed, or does not name one part for each seed.
pub(super) fn copies(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<Vec<BTreeSet<u32>>> {
    let operands = read(group).ok()?;
    if operands.results.is_empty() {
        return None;
    }
    let is_listed = |id: u32| listed.iter().any(|entry| entry.object == id);
    operands
        .results
        .iter()
        .map(|&id| {
            let result = cluster.object(id)?;
            if types.class_name(result.form, result.flags) != Some(GROUP_CLASS) || is_listed(id) {
                return None;
            }
            let parts = result
                .bytes
                .windows(SEED_STRIDE)
                .filter_map(|window| View::u32_le_at(window, 0))
                .filter(|&id| {
                    cluster.object(id).is_some_and(|part| {
                        types.class_name(part.form, part.flags) == Some(PART_CLASS)
                    }) && !is_listed(id)
                })
                .collect::<BTreeSet<_>>();
            (!parts.is_empty() && parts.len() == operands.seeds.len()).then_some(parts)
        })
        .collect()
}
