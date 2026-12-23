// SPDX-License-Identifier: Apache-2.0
//! Feature objects and bodies that the feature list does not account for
//! (`docs/formats/solidedge.md` §4.1).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_ir::report::loss::LossNote;

use super::{
    carrier_candidates, counted_names, function_name, function_span, Kind, Listed, GROUP_CLASS,
    OWNER_CLASS, PART_CLASS,
};
use crate::assembly::collection::flagged_objects;
use crate::layout::{
    feature_predecessor, mirror_group, part_owner_body_entry, pattern_result_group,
    section_view_owner, smart_pattern_group,
};
use crate::loss::SolidEdgeLossCode;
use crate::patterns::MIRROR_COPIES_BASE;
use crate::psm::{Cluster, Object, TypeTable};

/// The offset in a mirror group with no seed. Each seed adds [`SEED_LEN`] (§8.3).
const FUNCTION_LENGTH_BASE: usize = 232;
const SEED_LEN: usize = 4;

/// The function name that a mirror group stores, with its zero byte.
const MIRROR_FUNCTION: &[u8] = b"JMMirrorCopyFunction\0";

/// The function name that a smart pattern group stores in its own object.
const SMART_PATTERN_FUNCTION: &[u8] = b"JMSmartPatternFunction";
/// The bytes from the end of a name to the next name in a smart pattern group
/// and in a result group (§8.3).
const NAME_TAIL: usize = 8;
/// The bytes from the end of the seed list of a smart pattern group to the form
/// byte of its result list (§8.3).
const RESULTS_AFTER_SEEDS: usize = 4;
/// The bytes from the end of the last name of a pattern result group to the form
/// byte of its part list (§8.3).
const PARTS_AFTER_NAME: usize = 4;

/// The entries that one byte of the block before the entry table covers (§4.1).
const ENTRIES_PER_BLOCK_BYTE: usize = 8;

/// The object that the predecessor slot of `part` names (§4.2).
fn predecessor(part: &Object<'_>) -> Option<u32> {
    let (_, end) = function_span(part)?;
    View::u32_le_at(part.bytes, end.checked_add(feature_predecessor::PREVIOUS)?)
}

/// The seed identifiers of the mirror group `group` and the identifier of its
/// copy list. `None` for a group of another form (§8.3).
fn mirror_operands(group: &Object<'_>) -> Option<(BTreeSet<u32>, u32)> {
    let count = usize::try_from(View::u32_le_at(group.bytes, mirror_group::SEED_COUNT)?).ok()?;
    let seeds_size = count.checked_mul(SEED_LEN)?;
    let length_at = FUNCTION_LENGTH_BASE.checked_add(seeds_size)?;
    let name_at = length_at.checked_add(4)?;
    let length = usize::try_from(View::u32_le_at(group.bytes, length_at)?).ok()?;
    if group.bytes.get(name_at..name_at.checked_add(length)?)? != MIRROR_FUNCTION {
        return None;
    }
    let seeds = group
        .bytes
        .get(mirror_group::FIRST_SEED..mirror_group::FIRST_SEED.checked_add(seeds_size)?)?
        .chunks_exact(SEED_LEN)
        .filter_map(|seed| View::u32_le_at(seed, 0))
        .collect();
    let result = View::u32_le_at(group.bytes, MIRROR_COPIES_BASE.checked_add(seeds_size)?)?;
    Some((seeds, result))
}

/// The object `id` where it is of the class `class`.
fn of_class<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    id: u32,
    class: &str,
) -> Option<Object<'a>> {
    cluster
        .object(id)
        .filter(|object| types.class_name(object.form, object.flags) == Some(class))
}

/// The parts of `named` that follow an object of `chain` or another such part
/// in the predecessor chain. `named` maps each part to its predecessor.
fn following(mut named: BTreeMap<u32, u32>, mut chain: BTreeSet<u32>) -> BTreeSet<u32> {
    let mut found = BTreeSet::new();
    while let Some(id) = named
        .iter()
        .find(|(_, previous)| chain.contains(previous))
        .map(|(id, _)| *id)
    {
        named.remove(&id);
        chain.insert(id);
        found.insert(id);
    }
    found
}

/// The objects that hold the results of the listed mirror group `group`
/// (§8.3): its copy list, and each part that the copy list names and
/// that follows a seed or another result in the predecessor chain.
fn mirror_results(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    group: &Object<'_>,
) -> Option<BTreeSet<u32>> {
    let (seeds, result) = mirror_operands(group)?;
    let result = of_class(cluster, types, result, GROUP_CLASS)?;
    let named = (0..result.bytes.len())
        .filter_map(|at| {
            let id = View::u32_le_at(result.bytes, at)?;
            let part = of_class(cluster, types, id, PART_CLASS)?;
            Some((part.id, predecessor(&part)?))
        })
        .collect();
    let mut found = following(named, seeds);
    found.insert(result.id);
    Some(found)
}

/// The offset after the counted name whose `u32` byte count stands at `at`.
fn after_name(bytes: &[u8], at: usize) -> Option<usize> {
    let length = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let end = at.checked_add(4)?.checked_add(length)?;
    (bytes.get(at.checked_add(4)?..end)?.last() == Some(&0)).then_some(end)
}

/// The seed count of the smart pattern group `group` and the identifiers of its
/// result groups. `None` for a group of another form (§8.3).
fn smart_pattern_operands(group: &Object<'_>) -> Option<(usize, Vec<u32>)> {
    if !counted_names(group.bytes).any(|(name, _)| name == SMART_PATTERN_FUNCTION) {
        return None;
    }
    let first = View::u32_le_at(group.bytes, smart_pattern_group::FIRST_COUNT)?;
    let second = View::u32_le_at(group.bytes, smart_pattern_group::SECOND_COUNT)?;
    let mut at = smart_pattern_group::LEN;
    for _ in 0..first.checked_mul(second)? {
        at = after_name(group.bytes, at)?.checked_add(NAME_TAIL)?;
    }
    let seeds = usize::try_from(View::u32_le_at(group.bytes, at.checked_sub(SEED_LEN)?)?).ok()?;
    if seeds == 0 {
        return None;
    }
    let end = at.checked_add(seeds.checked_mul(SEED_LEN)?)?;
    let results = flagged_objects(group.bytes, end.checked_add(RESULTS_AFTER_SEEDS)?)?;
    Some((seeds, results))
}

/// The parts that the result group `result` lists for `seeds` seeds (§8.3).
fn result_parts(result: &Object<'_>, seeds: usize) -> Option<Vec<u32>> {
    let mut at = pattern_result_group::NAME_LENGTH;
    for _ in 1..seeds {
        at = after_name(result.bytes, at)?.checked_add(NAME_TAIL)?;
    }
    let parts_at = after_name(result.bytes, at)?.checked_add(PARTS_AFTER_NAME)?;
    flagged_objects(result.bytes, parts_at).filter(|parts| parts.len() == seeds)
}

/// The parts that the listed smart pattern group `group` made (§8.3), and its
/// result groups. `None` where one of the parts does not follow a feature that
/// is listed before the group or another result in the predecessor chain.
fn smart_pattern_parts(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<(BTreeSet<u32>, Vec<u32>)> {
    let (seeds, results) = smart_pattern_operands(group)?;
    let mut named = BTreeMap::new();
    for &id in &results {
        let result = of_class(cluster, types, id, GROUP_CLASS)?;
        for part in result_parts(&result, seeds)? {
            let part = of_class(cluster, types, part, PART_CLASS)?;
            named.insert(part.id, predecessor(&part)?);
        }
    }
    let count = named.len();
    let before = listed
        .iter()
        .map(|entry| entry.object)
        .take_while(|&object| object != group.id)
        .collect();
    let found = following(named, before);
    (found.len() == count).then_some((found, results))
}

/// The feature copies that the listed smart pattern group `group` made of its
/// seeds (§8.3).
pub(crate) fn smart_pattern_copies(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<BTreeSet<u32>> {
    smart_pattern_parts(cluster, types, listed, group).map(|(parts, _)| parts)
}

/// The objects that hold the results of the listed smart pattern group `group`
/// (§8.3): its result groups and the parts that they list.
fn smart_pattern_results(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<BTreeSet<u32>> {
    let (mut found, results) = smart_pattern_parts(cluster, types, listed, group)?;
    found.extend(results);
    Some(found)
}

/// The objects that hold the results of the listed group `group` (§8.3).
fn results(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Option<BTreeSet<u32>> {
    mirror_results(cluster, types, group)
        .or_else(|| smart_pattern_results(cluster, types, listed, group))
}

/// The parts that a section view owner holds (§4.1). `None` where `owner` is
/// another owner object or its entries do not fit.
fn section_views(owner: &Object<'_>) -> Option<Vec<u32>> {
    let name_end = section_view_owner::NAME.checked_add(section_view_owner::NAME_VALUE.len())?;
    if View::u32_le_at(owner.bytes, section_view_owner::NAME_LENGTH)
        != Some(section_view_owner::NAME_LENGTH_VALUE)
        || owner.bytes.get(section_view_owner::NAME..name_end)
            != Some(&section_view_owner::NAME_VALUE[..])
    {
        return None;
    }
    let count = View::u32_le_at(owner.bytes, section_view_owner::ENTRY_COUNT)?;
    let count = usize::try_from(count).ok()?;
    let start = section_view_owner::LEN.checked_add(count.div_ceil(ENTRIES_PER_BLOCK_BYTE))?;
    let end = start.checked_add(count.checked_mul(part_owner_body_entry::LEN)?)?;
    owner
        .bytes
        .get(start..end)?
        .chunks_exact(part_owner_body_entry::LEN)
        .map(|entry| View::u32_le_at(entry, part_owner_body_entry::FEATURE_OBJECT))
        .collect()
}

/// The number of feature objects of each kind that neither `listed` nor
/// `apart` holds. A group states its carrier part and its results.
fn unlisted(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    apart: &[u32],
) -> BTreeMap<String, usize> {
    let mut known: BTreeSet<u32> = apart.iter().copied().collect();
    known.extend(
        cluster
            .objects()
            .filter(|object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
            .filter_map(|object| section_views(&object))
            .flatten(),
    );
    for entry in listed {
        known.insert(entry.object);
        if entry.kind != Kind::Group {
            continue;
        }
        if let Some(group) = cluster.object(entry.object) {
            known.extend(carrier_candidates(cluster, types, &group));
            known.extend(results(cluster, types, listed, &group).unwrap_or_default());
        }
    }
    let mut kinds = BTreeMap::new();
    for object in cluster
        .objects()
        .filter(|object| !known.contains(&object.id))
    {
        let kind = match types.class_name(object.form, object.flags) {
            Some(PART_CLASS) => function_name(&object).unwrap_or_else(|| PART_CLASS.to_owned()),
            Some(GROUP_CLASS) => GROUP_CLASS.to_owned(),
            _ => continue,
        };
        *kinds.entry(kind).or_insert(0) += 1;
    }
    kinds
}

/// Charge the feature objects that the feature list omits, and the stored
/// design bodies that no active listed feature creates.
pub(super) fn charge(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    apart: &[u32],
    design_bodies: usize,
    losses: &mut Vec<LossNote>,
) {
    let omitted = unlisted(cluster, types, listed, apart);
    if !omitted.is_empty() {
        let kinds = omitted
            .iter()
            .map(|(kind, count)| format!("{count} {kind}"))
            .collect::<Vec<_>>()
            .join(", ");
        losses.push(SolidEdgeLossCode::FeatureUnlisted.note(format!(
            "the feature list omits feature objects that the document stores ({kinds}); they are \
             not stated"
        )));
    }
    if design_bodies > 0 && !crate::body_targets::can_change_body(listed) {
        losses.push(SolidEdgeLossCode::FeatureBodySourceUnread.note(format!(
            "the document stores {design_bodies} design body(ies) and no active listed feature \
             that can create a body; the source of the geometry is not stated"
        )));
    }
}
