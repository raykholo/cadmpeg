// SPDX-License-Identifier: Apache-2.0

use crate::layout::{early_pattern_first_member as first, early_pattern_members as layout};
use crate::psm::{Cluster, Object, TypeTable};
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::FrameValue;
use std::collections::BTreeMap;

pub(super) fn members(object: &Object<'_>) -> Option<Vec<u32>> {
    let count = usize::try_from(View::u32_le_at(object.bytes, layout::COUNT)?).ok()?;
    if count > object.bytes.len().checked_sub(first::MEMBERS)? / 4 {
        return None;
    }
    let mut members = Vec::new();
    for index in 0..count {
        members.push(View::u32_le_at(
            object.bytes,
            first::MEMBERS.checked_add(index.checked_mul(4)?)?,
        )?);
    }
    Some(members)
}

pub(super) fn generator(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<u32> {
    let object = cluster.object(id)?;
    let mut found = None;
    for triple in object.bytes.windows(12) {
        if View::u32_le_at(triple, 0) != Some(16) || View::u32_le_at(triple, 4) != Some(0x8000_0000)
        {
            continue;
        }
        let id = View::u32_le_at(triple, 8)?;
        if cluster.object(id).is_some_and(|target| {
            types.class_name(target.form, target.flags) == Some("GrouFeatureObject")
        }) {
            if found.is_some_and(|previous| previous != id) {
                return None;
            }
            found = Some(id);
        }
    }
    found
}

pub(super) fn pattern_frames(
    cluster: &Cluster<'_>,
    types: &TypeTable,
) -> BTreeMap<u32, FrameValue> {
    let mut owners = BTreeMap::new();
    let mut frames = BTreeMap::new();
    for object in cluster.objects() {
        if types.class_name(object.form, object.flags) != Some("Profile Object") {
            continue;
        }
        let Some(frame) = super::frame(object.bytes) else {
            continue;
        };
        let Some(members) = super::profile_members(cluster, types, object.id) else {
            continue;
        };
        frames.insert(object.id, frame);
        for member in members {
            if cluster.object(member).is_some() {
                owners.entry(member).or_insert(object.id);
            }
        }
    }
    let mut resolved = BTreeMap::new();
    for object in cluster.objects() {
        if types.class_name(object.form, object.flags) != Some("Pattern Profile Object") {
            continue;
        }
        let Some(members) = members(&object) else {
            continue;
        };
        let Some(owner) = members.first().and_then(|member| owners.get(member)) else {
            continue;
        };
        if members
            .iter()
            .all(|member| owners.get(member) == Some(owner))
        {
            if let Some(frame) = frames.get(owner) {
                resolved.insert(object.id, frame.clone());
            }
        }
    }
    resolved
}

#[cfg(test)]
mod tests;
