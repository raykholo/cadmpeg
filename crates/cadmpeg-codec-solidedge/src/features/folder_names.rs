// SPDX-License-Identifier: Apache-2.0
//! The names of pattern-group folders that the dynamic attributes state
//! (`docs/formats/solidedge.md` §4.3).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::report::loss::LossNote;

use super::GROUP_CLASS;
use crate::container::DocStreams;
use crate::layout::item_attribute as attribute;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, SpaceMap, TypeTable};

/// The cluster of the dynamic attributes and its space map.
const ATTRIBUTE_STREAM: &str = "Unclustered Dynamic Attributes";
const ATTRIBUTE_MAP_STREAM: &str = "PSMspacemap/0x00004000";
/// The class of an attribute object.
const ATTRIBUTE_CLASS: &str = "AttrSetValues";
/// The internal name of a user-defined pattern without its number.
const PATTERN_NAME: &str = "UserDefinedPattern";
/// The bytes of the number of an attribute.
const NUMBER_LEN: usize = 4;

/// What an attribute object states of the name of its owner.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Attribute {
    /// The internal name, with its number.
    Named(String),
    /// The number only.
    Numbered(u32),
}

impl Attribute {
    /// The internal name of a user-defined pattern with this attribute.
    fn pattern_name(&self) -> String {
        match self {
            Self::Named(name) => name.clone(),
            Self::Numbered(number) => format!("{PATTERN_NAME}_{number}"),
        }
    }
}

/// The owner of the attribute object `bytes` and what the object states.
fn attribute(bytes: &[u8]) -> Option<(u32, Attribute)> {
    let offset = |at: usize| View::u16_le_at(bytes, at).map(usize::from);
    let values = bytes.get(attribute::NAME_OFFSET..)?;
    let size = usize::try_from(View::u32_le_at(bytes, attribute::SIZE)?).ok()?;
    if size != values.len() {
        return None;
    }
    if View::u32_le_at(bytes, attribute::ZEROS)? != 0
        || View::u16_le_at(bytes, attribute::ZERO)? != 0
    {
        return None;
    }
    let first = attribute::LEN.checked_sub(attribute::NAME_OFFSET)?;
    let number_at = offset(attribute::NUMBER_OFFSET)?;
    if number_at.checked_add(NUMBER_LEN)? != offset(attribute::END_OFFSET)? {
        return None;
    }
    let number = View::u32_le_at(values, number_at)?;
    let stated = match offset(attribute::NAME_OFFSET)? {
        0 if number_at == first => Attribute::Numbered(number),
        at if at == first => {
            let (terminator, name) = values.get(at..number_at)?.split_last()?;
            let text = !name.is_empty() && name.iter().all(|byte| matches!(byte, b' '..=b'~'));
            if *terminator != 0 || !text {
                return None;
            }
            Attribute::Named(String::from_utf8(name.to_vec()).ok()?)
        }
        _ => return None,
    };
    Some((View::u32_le_at(bytes, attribute::OWNER)?, stated))
}

/// The name of each pattern group of `groups`, with whether the attribute
/// states only its number. A group with more than one attribute object, or
/// with a name that another object also has, has no name.
fn names<'a>(
    objects: impl Iterator<Item = Object<'a>>,
    groups: &BTreeSet<u32>,
) -> BTreeMap<u32, (String, bool)> {
    let mut stated: BTreeMap<u32, Vec<Option<Attribute>>> = BTreeMap::new();
    for object in objects {
        let Some(owner) = View::u32_le_at(object.bytes, attribute::OWNER) else {
            continue;
        };
        stated
            .entry(owner)
            .or_default()
            .push(attribute(object.bytes).map(|(_, stated)| stated));
    }
    let mut owners: BTreeMap<String, BTreeSet<u32>> = BTreeMap::new();
    for (&owner, attributes) in &stated {
        for attribute in attributes.iter().flatten() {
            if groups.contains(&owner) || matches!(attribute, Attribute::Named(_)) {
                owners
                    .entry(attribute.pattern_name())
                    .or_default()
                    .insert(owner);
            }
        }
    }
    groups
        .iter()
        .filter_map(|group| {
            let [Some(attribute)] = stated.get(group)?.as_slice() else {
                return None;
            };
            let name = attribute.pattern_name();
            (owners.get(&name)?.len() == 1)
                .then(|| (*group, (name, matches!(attribute, Attribute::Numbered(_)))))
        })
        .collect()
}

/// Add to `known` the name of each pattern group of `folders` that has none,
/// and charge `feature.folder-name-assumed` once for the document.
pub(super) fn add<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &DocStreams<'_, 'a>,
    (cluster, types): (&Cluster<'_>, &TypeTable),
    folders: &BTreeSet<u32>,
    known: &mut BTreeMap<u32, String>,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let groups: BTreeSet<u32> = folders
        .iter()
        .copied()
        .filter(|id| !known.contains_key(id))
        .filter(|&id| {
            cluster.object(id).is_some_and(|object| {
                types.class_name(object.form, object.flags) == Some(GROUP_CLASS)
            })
        })
        .collect();
    if groups.is_empty() {
        return Ok(());
    }
    let (Some(stream), Some(map)) = (
        snapshot.stream(ATTRIBUTE_STREAM),
        snapshot.stream(ATTRIBUTE_MAP_STREAM),
    ) else {
        return Ok(());
    };
    let (stream, map) = match (snapshot.open(ctx, stream), snapshot.open(ctx, map)) {
        (Ok(stream), Ok(map)) => (stream, map),
        (Err(error @ CodecError::ResourceLimit(_)), _)
        | (_, Err(error @ CodecError::ResourceLimit(_))) => return Err(error),
        _ => return Ok(()),
    };
    let Some(map) = SpaceMap::parse(map.window()) else {
        return Ok(());
    };
    let Some(attributes) = Cluster::parse(stream.window(), &map) else {
        return Ok(());
    };
    let found = names(
        attributes
            .objects()
            .filter(|object| types.class_name(object.form, object.flags) == Some(ATTRIBUTE_CLASS)),
        &groups,
    );
    if found.is_empty() {
        return Ok(());
    }
    let numbered = found.values().filter(|(_, numbered)| *numbered).count();
    let mut text = format!(
        "{} feature-tree folder(s) take the internal name of the pattern group; the name that \
         the feature tree shows is not read",
        found.len()
    );
    if numbered > 0 {
        let note = format!(
            "; {numbered} of these groups store only a number, and the name is \
             {PATTERN_NAME} with that number"
        );
        text.push_str(&note);
    }
    losses.push(SolidEdgeLossCode::FeatureFolderNameAssumed.note(text));
    known.extend(found.into_iter().map(|(group, (name, _))| (group, name)));
    Ok(())
}

#[cfg(test)]
mod tests;
