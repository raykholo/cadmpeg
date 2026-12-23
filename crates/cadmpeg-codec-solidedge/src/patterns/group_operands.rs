// SPDX-License-Identifier: Apache-2.0
//! The feature copies that a mirror or smart-pattern group made
//! (`docs/formats/solidedge.md` §8.3).

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;

use super::{MIRROR_COPIES_BASE, SMART_PATTERN_FUNCTION, USER_PATTERN_FUNCTION};
use crate::extents::PART_CLASS;
use crate::features::{Listed, GROUP_CLASS};
use crate::layout::{group_occurrences, mirror_group};
use crate::proxy::counted_name_end;
use crate::psm::{Cluster, Object, TypeTable};

/// The occurrences of a mirror, the seed occurrence included.
const MIRROR_OCCURRENCES: usize = 2;
/// Bytes of one occurrence record.
const OCCURRENCE_LEN: usize = 20;
/// Bytes of one seed identifier, and of one part identifier.
const ID_LEN: usize = 4;
/// Bytes from one copy-list identifier to the next.
const COPY_LIST_STRIDE: usize = 13;
/// Bytes from the copy-list count to the first copy-list identifier.
const COUNT_BEFORE_COPY_LISTS: usize = 5;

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
    let occurrences = if smart {
        count_at(group_occurrences::FIRST_COUNT)?
            .checked_mul(count_at(group_occurrences::SECOND_COUNT)?)?
    } else {
        MIRROR_OCCURRENCES
    };
    // Each occurrence record after the second moves the lists.
    let shift = occurrences
        .checked_sub(MIRROR_OCCURRENCES)?
        .checked_mul(OCCURRENCE_LEN)?;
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
            let parts = list
                .bytes
                .windows(ID_LEN)
                .filter_map(|window| View::u32_le_at(window, 0))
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
