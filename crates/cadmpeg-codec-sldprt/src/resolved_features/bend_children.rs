// SPDX-License-Identifier: Apache-2.0
//! The bend children of the sheet-metal objects as the object stream states
//! them (`docs/formats/sldprt.md` §2, sheet metal): the object whose block
//! holds each bend.

use std::collections::{BTreeMap, HashMap};

use super::component_paths::is_profile_feature_object;
use super::sheet_classes::{BEND_CLASS, EDGE_FLANGE_CLASS, SKETCH_BEND_CLASS, SKETCH_FOLDER_CLASS};
use crate::records::{Feature, FeatureHistory, FeatureInputLane, ObjectId};

/// The classes whose block holds the children of class `child`.
fn owner_classes(child: &str) -> &'static [&'static str] {
    match child {
        BEND_CLASS => &[
            EDGE_FLANGE_CLASS,
            "moHem_c",
            "moSolidToSheetMetal_c",
            "moSM3dBend_c",
            "moMoveCopyBody_c",
        ],
        SKETCH_BEND_CLASS => &["moSMBaseFlange_c", "moSMMiteredFlange_c"],
        _ => &[],
    }
}

/// The owner's history record of each bend child of `histories`, by the
/// child's history record.
///
/// An owner writes its children after it, with their sketches and its sketch
/// folder, so the owner is the nearest object before the child that is none of
/// these, where its class holds children of the child's class. A child binds
/// where every lane that holds it names one owner. An object identifier that
/// two records share binds nothing.
pub(crate) fn owners(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> BTreeMap<String, String> {
    let orders = lanes.iter().map(object_order).collect::<Vec<_>>();
    let mut found = BTreeMap::new();
    for history in histories {
        let by_source = by_source(history);
        for child in &history.features {
            let Some(class) = child.input_class.as_deref() else {
                continue;
            };
            let accepted = owner_classes(class);
            let Some(source) = child.source_value().filter(|source| {
                !accepted.is_empty() && matches!(by_source.get(source), Some(Some(_)))
            }) else {
                continue;
            };
            let mut stated = orders.iter().filter_map(|order| {
                let at = order.iter().position(|id| *id == source)?;
                Some(owner_before(&order[..at], class, &by_source))
            });
            let Some(Some(owner)) = stated.next() else {
                continue;
            };
            let agreed =
                stated.all(|other| other.is_some_and(|other| other.id.as_str() == owner.id));
            let accepts = owner
                .input_class
                .as_deref()
                .is_some_and(|class| accepted.contains(&class));
            if agreed && accepts {
                found.insert(child.id.clone(), owner.id.clone());
            }
        }
    }
    found
}

/// The nearest object of `before` that is no child of class `class`, no
/// profile feature and no sketch folder; `None` where no one record has its
/// identifier.
fn owner_before<'a>(
    before: &[u32],
    class: &str,
    by_source: &HashMap<u32, Option<&'a Feature>>,
) -> Option<&'a Feature> {
    for id in before.iter().rev() {
        let feature = by_source.get(id).copied().flatten()?;
        let object = feature.input_class.as_deref();
        if object != Some(class)
            && object != Some(SKETCH_FOLDER_CLASS)
            && !is_profile_feature_object(feature)
        {
            return Some(feature);
        }
    }
    None
}

/// The object identifiers of `lane`, in the order of the first name marker
/// that holds each.
fn object_order(lane: &FeatureInputLane) -> Vec<u32> {
    let mut first = HashMap::<u32, u64>::new();
    for name in &lane.names {
        if let Some(id) = name.object_id.and_then(ObjectId::value) {
            first
                .entry(id)
                .and_modify(|offset| *offset = (*offset).min(name.offset))
                .or_insert(name.offset);
        }
    }
    let mut order = first
        .into_iter()
        .map(|(id, offset)| (offset, id))
        .collect::<Vec<_>>();
    order.sort_unstable();
    order.into_iter().map(|(_, id)| id).collect()
}

/// The feature of each object identifier of `history`, or `None` where
/// several features share it.
fn by_source(history: &FeatureHistory) -> HashMap<u32, Option<&Feature>> {
    let mut by_source = HashMap::<u32, Option<&Feature>>::new();
    for feature in &history.features {
        if let Some(source) = feature.source_value() {
            by_source
                .entry(source)
                .and_modify(|slot| *slot = None)
                .or_insert(Some(feature));
        }
    }
    by_source
}

#[cfg(test)]
mod tests;
