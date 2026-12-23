// SPDX-License-Identifier: Apache-2.0
//! The feature copies that a mirror or smart-pattern group made
//! (`docs/formats/solidedge.md` §8.3).

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;

use super::{Occurrences, MIRROR_COPIES_BASE, SMART_PATTERN_FUNCTION, USER_PATTERN_FUNCTION};
use crate::extents::PART_CLASS;
use crate::features::{Listed, GROUP_CLASS};
use crate::layout::{group_occurrence, group_occurrences, mirror_group};
use crate::proxy::counted_name_end;
use crate::psm::{Cluster, Object, TypeTable};

/// The occurrences of a mirror, the seed occurrence included.
const MIRROR_OCCURRENCES: usize = 2;
/// Bytes of one occurrence record of a mirror.
const OCCURRENCE_LEN: usize = 20;
/// Bytes of one seed identifier, and of one part identifier.
const ID_LEN: usize = 4;
/// Bytes from one copy-list identifier to the next.
const COPY_LIST_STRIDE: usize = 13;
/// Bytes from the copy-list count to the first copy-list identifier.
const COUNT_BEFORE_COPY_LISTS: usize = 5;
/// The class identifier `{92DD9660-37B4-11CE-AB4F-08003601C6EB}` that a copy
/// list stores, in stored byte order. Its bytes are no part identifier.
const COPY_LIST_CLASS: [u8; 16] = [
    0x60, 0x96, 0xdd, 0x92, 0xb4, 0x37, 0xce, 0x11, 0xab, 0x4f, 0x08, 0x00, 0x36, 0x01, 0xc6, 0xeb,
];

/// The occurrence records of a smart pattern (§8.3).
pub(super) struct Records {
    /// The first and the second count.
    pub(super) counts: [usize; 2],
    /// Whether the flag of each record is set, in record order.
    pub(super) made: Vec<bool>,
    /// Bytes of all the records.
    len: usize,
}

impl Records {
    /// Whether the records and the occurrences of the pattern object state the
    /// same grid and the same suppressed occurrences.
    pub(super) fn agree(&self, occurrences: &Occurrences) -> bool {
        self.counts == occurrences.counts
            && self.made.iter().copied().skip(1).eq(occurrences.made())
    }
}

/// The occurrence records of `group`. `None` where a record does not have the
/// label of its grid position or a flag of `0` or `1`.
pub(super) fn occurrences(group: &Object<'_>) -> Option<Records> {
    let word = |at: usize| View::u32_le_at(group.bytes, at);
    let count = |at: usize| word(at).and_then(|value| usize::try_from(value).ok());
    let counts = [
        count(group_occurrences::FIRST_COUNT)?,
        count(group_occurrences::SECOND_COUNT)?,
    ];
    let total = counts[0].checked_mul(counts[1])?;
    if total == 0 {
        return None;
    }
    let mut made = Vec::new();
    let mut at = group_occurrences::RECORDS;
    for index in 0..total {
        let flag = word(at.checked_add(group_occurrence::FLAG)?)?;
        let one = word(at.checked_add(group_occurrence::TAG)?)?;
        let label = format!("OccR{}C{}\0", index / counts[1], index % counts[1]);
        let stated = count(at.checked_add(group_occurrence::LABEL_LEN)?)?;
        let start = at.checked_add(group_occurrence::LABEL)?;
        let end = start.checked_add(stated)?;
        if flag > 1 || one != 1 || group.bytes.get(start..end)? != label.as_bytes() {
            return None;
        }
        made.push(flag == 1);
        at = end;
    }
    let len = at.checked_sub(group_occurrences::RECORDS)?;
    Some(Records { counts, made, len })
}

/// The seed count of `group` and its copy-list identifiers, one for each
/// occurrence that it adds to the seeds. A group other than a pattern is read as
/// a mirror. `None` for a user-defined pattern, or where the lists do not fit
/// in the object.
fn copy_lists(group: &Object<'_>) -> Option<(usize, Vec<u32>)> {
    let word = |at: usize| View::u32_le_at(group.bytes, at);
    let count_at = |at: usize| word(at).and_then(|value| usize::try_from(value).ok());
    if counted_name_end(group.bytes, USER_PATTERN_FUNCTION).is_some() {
        return None;
    }
    let smart = counted_name_end(group.bytes, SMART_PATTERN_FUNCTION).is_some();
    // The records after the second move the lists.
    let (occurrences, shift) = if smart {
        let records = self::occurrences(group)?;
        (
            records.made.len(),
            records
                .len
                .checked_sub(MIRROR_OCCURRENCES.checked_mul(OCCURRENCE_LEN)?)?,
        )
    } else {
        (MIRROR_OCCURRENCES, 0)
    };
    let seeds = count_at(mirror_group::SEED_COUNT.checked_add(shift)?)?;
    let first = seeds
        .checked_mul(ID_LEN)?
        .checked_add(shift)?
        .checked_add(MIRROR_COPIES_BASE)?;
    let lists = if smart {
        let lists = count_at(first.checked_sub(COUNT_BEFORE_COPY_LISTS)?)?;
        if lists >= occurrences {
            return None;
        }
        lists
    } else {
        1
    };
    let ids = (0..lists)
        .map(|index| word(index.checked_mul(COPY_LIST_STRIDE)?.checked_add(first)?))
        .collect::<Option<Vec<_>>>()?;
    Some((seeds, ids))
}

/// The feature copies of each occurrence that `group` adds: the unlisted parts
/// that its copy list names, one for each seed. `None` where the group has no
/// copy list, or where one is of another class, is listed, or does not name one
/// part for each seed.
pub(super) fn copies(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<Vec<BTreeSet<u32>>> {
    let (seeds, lists) = copy_lists(group)?;
    if seeds == 0 || lists.is_empty() {
        return None;
    }
    let is_listed = |id: u32| listed.iter().any(|entry| entry.object == id);
    lists
        .into_iter()
        .map(|id| {
            let list = cluster.object(id)?;
            if types.class_name(list.form, list.flags) != Some(GROUP_CLASS) || is_listed(id) {
                return None;
            }
            let classes: Vec<usize> = list
                .bytes
                .windows(COPY_LIST_CLASS.len())
                .enumerate()
                .filter(|(_, window)| window[..] == COPY_LIST_CLASS)
                .map(|(at, _)| at)
                .collect();
            let parts = list
                .bytes
                .windows(ID_LEN)
                .enumerate()
                .filter(|&(at, _)| {
                    !classes.iter().any(|&class| {
                        at.checked_sub(class)
                            .is_some_and(|inside| inside < COPY_LIST_CLASS.len())
                    })
                })
                .filter_map(|(_, window)| View::u32_le_at(window, 0))
                .filter(|&id| {
                    cluster.object(id).is_some_and(|part| {
                        types.class_name(part.form, part.flags) == Some(PART_CLASS)
                    }) && !is_listed(id)
                })
                .collect::<BTreeSet<_>>();
            (parts.len() == seeds).then_some(parts)
        })
        .collect()
}
