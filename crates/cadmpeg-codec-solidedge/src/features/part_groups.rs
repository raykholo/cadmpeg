// SPDX-License-Identifier: Apache-2.0
//! The groups of a predecessor chain that name no carrier
//! (`docs/formats/solidedge.md` §4.2): pattern groups that list the parts
//! they hold, and mirror and smart-pattern groups that list the parts they
//! created.

mod results;

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;

use super::{counted_names, function_name, group_carrier, GROUP_CLASS};
use crate::layout::{
    feature_predecessor, group_member_slots, group_mirror_slots, smart_pattern_slots,
};
use crate::patterns::{object_list, smart_pattern_instances, PLANE_CLASS};
use crate::psm::{Cluster, Object, TypeTable};

/// The function name that a pattern group stores in its own object.
const PATTERN_FUNCTION: &[u8] = b"JMUserDefinedPatternFunction";
/// The function name that a mirror group stores in its own object.
const MIRROR_FUNCTION: &[u8] = b"JMMirrorCopyFunction";
/// The function name that a smart-pattern group stores in its own object.
const SMART_FUNCTION: &[u8] = b"JMSmartPatternFunction";
/// The bytes from one identifier of a member or seed list to the next.
const REFERENCE_STRIDE: usize = 20;
/// The bytes from the last member identifier to the predecessor identifier.
const PREVIOUS_AFTER_LAST_MEMBER: usize = 28;
/// The groups that have a place in a chain.
#[derive(Debug, Default)]
pub(super) struct Placed {
    /// The members of each pattern group, a run of the chain.
    pub(super) folders: BTreeMap<u32, Vec<u32>>,
    /// The created parts of each mirror group and smart-pattern group, a run
    /// of the chain.
    pub(super) copiers: BTreeMap<u32, Vec<u32>>,
}

impl Placed {
    /// The chain `order` with each mirror or smart-pattern group in place of the
    /// parts that it created.
    pub(super) fn replace_copies(&self, order: &[u32]) -> Vec<u32> {
        let heads: BTreeMap<u32, u32> = self
            .copiers
            .iter()
            .filter_map(|(&group, copies)| Some((*copies.first()?, group)))
            .collect();
        let copies: BTreeSet<u32> = self.copiers.values().flatten().copied().collect();
        order
            .iter()
            .filter_map(|id| match heads.get(id) {
                Some(&group) => Some(group),
                None => (!copies.contains(id)).then_some(*id),
            })
            .collect()
    }

    /// The listed feature that a rollback position at `id` names: the last
    /// member of a pattern group, or the group that created a part.
    pub(super) fn last_feature(&self, id: u32) -> u32 {
        if let Some(&member) = self.folders.get(&id).and_then(|members| members.last()) {
            return member;
        }
        self.copiers
            .iter()
            .find(|(_, copies)| copies.contains(&id))
            .map_or(id, |(&group, _)| group)
    }
}

/// The parts that a pattern group lists and the item that precedes the group,
/// or 0 where the group does not state it.
#[derive(Debug, Clone, PartialEq, Eq)]
struct PartGroup {
    members: Vec<u32>,
    previous: u32,
}

/// What a mirror group states after its function name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct MirrorGroup {
    /// The part before the first created part.
    previous: u32,
    pub(crate) plane: u32,
    /// The mirrored parts and groups, in stored order.
    pub(crate) seeds: Vec<u32>,
}

/// The offset after the only counted function name of a group, when that name
/// is `function`.
fn function_end(bytes: &[u8], function: &[u8]) -> Option<usize> {
    let mut names = counted_names(bytes);
    let (name, end) = names.next()?;
    (name == function && names.next().is_none()).then_some(end)
}

/// The `count` identifiers from `first`, `stride` bytes apart. `None` for no
/// identifier, and where one does not read.
fn identifiers(bytes: &[u8], first: usize, stride: usize, count: u32) -> Option<Vec<u32>> {
    let mut found = Vec::new();
    let mut at = first;
    for _ in 0..count {
        found.push(View::u32_le_at(bytes, at)?);
        at = at.checked_add(stride)?;
    }
    (!found.is_empty()).then_some(found)
}

/// Read the member list and the predecessor of a pattern group.
fn part_group(bytes: &[u8]) -> Option<PartGroup> {
    use group_member_slots as slots;
    let end = function_end(bytes, PATTERN_FUNCTION)?;
    let word = |offset: usize| View::u32_le_at(bytes, end.checked_add(offset)?);
    if word(slots::TAG)? != slots::TAG_VALUE || word(slots::MARK)? != slots::MARK_VALUE {
        return None;
    }
    let first = end.checked_add(slots::FIRST_MEMBER)?;
    let count = word(slots::COUNT)?;
    let members = identifiers(bytes, first, REFERENCE_STRIDE, count)?;
    let last = members
        .len()
        .checked_sub(1)?
        .checked_mul(REFERENCE_STRIDE)?;
    let previous = View::u32_le_at(
        bytes,
        first
            .checked_add(last)?
            .checked_add(PREVIOUS_AFTER_LAST_MEMBER)?,
    )?;
    Some(PartGroup { members, previous })
}

/// Read the predecessor, plane and seeds of a mirror group.
pub(crate) fn mirror_group(bytes: &[u8]) -> Option<MirrorGroup> {
    use group_mirror_slots as slots;
    let end = function_end(bytes, MIRROR_FUNCTION)?;
    let word = |offset: usize| View::u32_le_at(bytes, end.checked_add(offset)?);
    if word(slots::TAG)? != slots::TAG_VALUE || word(slots::MARK)? != slots::MARK_VALUE {
        return None;
    }
    Some(MirrorGroup {
        previous: word(feature_predecessor::PREVIOUS)?,
        plane: word(slots::PLANE)?,
        seeds: identifiers(
            bytes,
            end.checked_add(slots::FIRST_SEED)?,
            REFERENCE_STRIDE,
            word(slots::COUNT)?,
        )?,
    })
}

/// What a smart-pattern group states after its function name.
#[derive(Debug, Clone, PartialEq, Eq)]
struct SmartGroup {
    /// The part before the first created part.
    previous: u32,
    seeds: Vec<u32>,
}

fn smart_group(object: &Object<'_>) -> Option<SmartGroup> {
    let end = function_end(object.bytes, SMART_FUNCTION)?;
    let seeds = end.checked_add(smart_pattern_slots::SEEDS)?;
    Some(SmartGroup {
        previous: View::u32_le_at(
            object.bytes,
            end.checked_add(feature_predecessor::PREVIOUS)?,
        )?,
        seeds: object_list(object, seeds, "seed").ok()?,
    })
}

/// Whether `bytes` are a group that stores the smart-pattern function name.
pub(super) fn is_smart_group(bytes: &[u8]) -> bool {
    function_end(bytes, SMART_FUNCTION).is_some()
}

/// The parts of each result that the group `object` lists: a result is one
/// part, or one group of `unnamed` that lists the parts. `None` where a result
/// or a part of it is another object, and where the group does not list one
/// result for each occurrence that it adds.
fn created_lists(
    cluster: &Cluster<'_>,
    unnamed: &BTreeSet<u32>,
    object: &Object<'_>,
    chain: &Chain<'_>,
) -> Option<Vec<Vec<u32>>> {
    let is_part = |id: u32| chain.positions.contains_key(&id);
    let stated = results::results(object.bytes)?;
    if stated.ids.len().checked_add(1) != Some(stated.occurrences) {
        return None;
    }
    stated
        .ids
        .into_iter()
        .map(|id| {
            if is_part(id) {
                return Some(vec![id]);
            }
            let group = cluster.object(id).filter(|_| unnamed.contains(&id))?;
            let parts = results::results(group.bytes)?.ids;
            parts.iter().all(|&part| is_part(part)).then_some(parts)
        })
        .collect()
}

/// The run of `chain` directly after the part `previous` that holds exactly
/// the parts of `lists`.
fn created_run(lists: &[Vec<u32>], previous: u32, chain: &Chain<'_>) -> Option<Vec<u32>> {
    let start = chain.positions.get(&previous)?.checked_add(1)?;
    let parts: Vec<u32> = lists.concat();
    let run = chain
        .order
        .get(start..start.checked_add(parts.len())?)?
        .to_vec();
    let same = run.iter().collect::<BTreeSet<_>>() == parts.iter().collect::<BTreeSet<_>>();
    same.then_some(run)
}

/// The function names of `parts`, in name order.
fn functions(cluster: &Cluster<'_>, parts: &[u32]) -> Option<Vec<String>> {
    let mut names = parts
        .iter()
        .map(|&id| function_name(&cluster.object(id)?))
        .collect::<Option<Vec<_>>>()?;
    names.sort_unstable();
    Some(names)
}

/// Whether each list of `lists` holds one copy of each seed part of `seeds`:
/// the parts of a list have the functions of the seeds. A pattern group of
/// `folders` as a seed stands for its members.
fn copies_each_seed(
    cluster: &Cluster<'_>,
    folders: &BTreeMap<u32, Vec<u32>>,
    seeds: &[u32],
    lists: &[Vec<u32>],
) -> bool {
    let parts: Vec<u32> = seeds
        .iter()
        .flat_map(|seed| {
            folders
                .get(seed)
                .map_or(std::slice::from_ref(seed), Vec::as_slice)
        })
        .copied()
        .collect();
    let Some(expected) = functions(cluster, &parts) else {
        return false;
    };
    lists
        .iter()
        .all(|list| functions(cluster, list).as_ref() == Some(&expected))
}

/// The objects that the group `group` lists as its results, with the parts of
/// each result that is a group.
pub(super) fn stated_results(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    group: &Object<'_>,
) -> BTreeSet<u32> {
    let mut found = BTreeSet::new();
    for id in results::results(group.bytes)
        .map(|results| results.ids)
        .unwrap_or_default()
    {
        found.insert(id);
        let nested = cluster
            .object(id)
            .filter(|object| types.class_name(object.form, object.flags) == Some(GROUP_CLASS))
            .and_then(|object| results::results(object.bytes));
        found.extend(nested.map(|results| results.ids).unwrap_or_default());
    }
    found
}

/// A part order and the position of each part in it.
struct Chain<'a> {
    order: &'a [u32],
    positions: BTreeMap<u32, usize>,
}

/// Remove each list of `lists` that shares a part with another one.
fn drop_shared(lists: &mut BTreeMap<u32, Vec<u32>>) {
    let mut uses: BTreeMap<u32, usize> = BTreeMap::new();
    for part in lists.values().flatten() {
        *uses.entry(*part).or_default() += 1;
    }
    lists.retain(|_, parts| parts.iter().all(|part| uses.get(part) == Some(&1)));
}

/// The groups without a carrier that have a place in `order`.
///
/// The members of a pattern group are consecutive in `order`, and the group
/// and its first member have one predecessor. The created parts of a mirror or
/// smart-pattern group are consecutive after the predecessor that the group
/// states, and its seeds and its plane or layout read. Groups that share a part
/// have no place.
pub(super) fn placed(cluster: &Cluster<'_>, types: &TypeTable, order: &[u32]) -> Placed {
    let chain = Chain {
        order,
        positions: order.iter().enumerate().map(|(at, &id)| (id, at)).collect(),
    };
    let free: Vec<Object<'_>> = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(GROUP_CLASS))
        .filter(|object| group_carrier(cluster, types, object).is_none())
        .collect();
    let patterns: BTreeMap<u32, PartGroup> = free
        .iter()
        .filter_map(|object| Some((object.id, part_group(object.bytes)?)))
        .collect();
    let mut folders: BTreeMap<u32, Vec<u32>> = patterns
        .iter()
        .map(|(&id, group)| (id, group.members.clone()))
        .collect();
    drop_shared(&mut folders);
    folders.retain(|id, members| {
        let Some(&first) = members
            .first()
            .and_then(|member| chain.positions.get(member))
        else {
            return false;
        };
        let run = first
            .checked_add(members.len())
            .and_then(|end| order.get(first..end));
        let before = first.checked_sub(1).and_then(|at| order.get(at)).copied();
        let stated = patterns.get(id).map_or(0, |group| {
            patterns
                .get(&group.previous)
                .and_then(|previous| previous.members.last().copied())
                .unwrap_or(group.previous)
        });
        run == Some(members.as_slice()) && (stated == 0 || Some(stated) == before)
    });
    if !types.has_legacy_feature_storage() {
        return Placed {
            folders,
            copiers: BTreeMap::new(),
        };
    }

    let unnamed: BTreeSet<u32> = free
        .iter()
        .filter(|object| counted_names(object.bytes).next().is_none())
        .map(|object| object.id)
        .collect();
    let mut copiers = BTreeMap::new();
    let mut seeds = BTreeMap::new();
    for object in &free {
        let (previous, stated) = if let Some(mirror) = mirror_group(object.bytes) {
            let plane_reads = cluster.object(mirror.plane).is_some_and(|plane| {
                types.class_name(plane.form, plane.flags) == Some(PLANE_CLASS)
                    && crate::reference_planes::plane(&plane).is_ok()
            });
            if !plane_reads {
                continue;
            }
            (mirror.previous, mirror.seeds)
        } else if let Some(smart) = smart_group(object) {
            (smart.previous, smart.seeds)
        } else {
            continue;
        };
        let Some(lists) = created_lists(cluster, &unnamed, object, &chain) else {
            continue;
        };
        if is_smart_group(object.bytes)
            && !(smart_pattern_instances(cluster, types, object) == lists.len().checked_add(1)
                && copies_each_seed(cluster, &folders, &stated, &lists))
        {
            continue;
        }
        if let Some(run) = created_run(&lists, previous, &chain) {
            copiers.insert(object.id, run);
            seeds.insert(object.id, stated);
        }
    }
    drop_shared(&mut copiers);
    loop {
        let created: BTreeSet<u32> = copiers.values().flatten().copied().collect();
        let position = |id: u32| {
            let part = folders
                .get(&id)
                .or_else(|| copiers.get(&id))
                .and_then(|parts| parts.last().copied())
                .unwrap_or(id);
            chain.positions.get(&part).copied()
        };
        let refused: Vec<u32> = copiers
            .iter()
            .filter(|&(group, copies)| {
                let start = copies.first().and_then(|copy| chain.positions.get(copy));
                !seeds.get(group).is_some_and(|seeds: &Vec<u32>| {
                    seeds.iter().all(|seed| {
                        !created.contains(seed)
                            && position(*seed).is_some_and(|at| Some(&at) < start)
                    })
                })
            })
            .map(|(&group, _)| group)
            .collect();
        if refused.is_empty() {
            break;
        }
        for group in refused {
            copiers.remove(&group);
        }
    }
    let created: BTreeSet<u32> = copiers.values().flatten().copied().collect();
    folders.retain(|_, members| members.iter().all(|member| !created.contains(member)));
    Placed { folders, copiers }
}

#[cfg(test)]
mod tests;
