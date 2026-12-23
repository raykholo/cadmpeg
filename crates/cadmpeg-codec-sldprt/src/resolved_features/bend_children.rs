// SPDX-License-Identifier: Apache-2.0
//! The bend children of the sheet-metal objects as the object stream states
//! them (`docs/formats/sldprt.md` §2, sheet metal): the object whose block
//! holds each bend, and the bend that each child of a flat pattern flattens.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::decode::View;

use super::component_paths::is_profile_feature_object;
use super::sheet_classes::{
    BEND_CLASS, EDGE_FLANGE_CLASS, FLATTEN_CLASS, FLAT_PATTERN_CLASSES, SKETCH_BEND_CLASS,
    SKETCH_FOLDER_CLASS,
};
use crate::layout::ui_bend_trailer as ui_trailer;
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
        FLATTEN_CLASS => &FLAT_PATTERN_CLASSES,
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
                let at = order.iter().position(|(_, id)| *id == source)?;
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
    before: &[(u64, u32)],
    class: &str,
    by_source: &HashMap<u32, Option<&'a Feature>>,
) -> Option<&'a Feature> {
    for (_, id) in before.iter().rev() {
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

/// The object identifiers of `lane` with the offset of the first name marker
/// that holds each, in the order of these offsets.
fn object_order(lane: &FeatureInputLane) -> Vec<(u64, u32)> {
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
    order
}

/// The bend that each flattened bend of `histories` flattens, by history
/// record; `is_flattened` tells the flattened bends of a history.
///
/// The type token of a flattened bend holds the name of its bend between `<`
/// and `>`, and its trailer the bend's object identifier. The token binds
/// where it names one bend of the history. The trailer binds where each lane
/// that states one names the same record. A flattened bend whose two readings
/// name different records, or that has neither, binds nothing, and neither
/// does one in a history without a flat pattern.
pub(crate) fn flattened(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
    is_flattened: impl Fn(&Feature, &[Feature]) -> bool,
) -> BTreeMap<String, String> {
    let orders = lanes
        .iter()
        .map(|lane| (lane, object_order(lane)))
        .collect::<Vec<_>>();
    let mut found = BTreeMap::new();
    for history in histories {
        if !history.features.iter().any(is_flat_pattern) {
            continue;
        }
        let by_source = by_source(history);
        for flat in &history.features {
            if !is_flattened(flat, &history.features) {
                continue;
            }
            let own = flat
                .source_value()
                .filter(|source| matches!(by_source.get(source), Some(Some(_))));
            let references = own.map_or_else(BTreeSet::new, |source| {
                orders
                    .iter()
                    .filter_map(|(lane, order)| trailer_reference(lane, order, source))
                    .collect()
            });
            let named = token_bend(flat, history);
            let bend = match references.len() {
                0 => named,
                1 => references
                    .first()
                    .and_then(|id| by_source.get(id).copied().flatten())
                    .filter(|bend| is_bend(bend))
                    .filter(|bend| named.is_none_or(|named| named.id == bend.id)),
                _ => None,
            };
            if let Some(bend) = bend {
                found.insert(flat.id.clone(), bend.id.clone());
            }
        }
    }
    found
}

fn is_flat_pattern(feature: &Feature) -> bool {
    feature
        .input_class
        .as_deref()
        .is_some_and(|class| FLAT_PATTERN_CLASSES.contains(&class))
}

fn is_bend(feature: &Feature) -> bool {
    matches!(
        feature.input_class.as_deref(),
        Some(BEND_CLASS | SKETCH_BEND_CLASS)
    )
}

/// The one bend of `history` whose name the type token of `flat` holds.
fn token_bend<'a>(flat: &Feature, history: &'a FeatureHistory) -> Option<&'a Feature> {
    let (_, rest) = flat.kind.split_once('<')?;
    let (name, _) = rest.rsplit_once('>')?;
    let mut named = history
        .features
        .iter()
        .filter(|feature| is_bend(feature) && feature.name == name);
    let only = named.next()?;
    named.next().is_none().then_some(only)
}

/// The object identifier that the bend trailer of the object `source` of
/// `lane` holds, where the bytes up to the next object hold one trailer.
fn trailer_reference(lane: &FeatureInputLane, order: &[(u64, u32)], source: u32) -> Option<u32> {
    let at = order.iter().position(|(_, id)| *id == source)?;
    let start = usize::try_from(order[at].0).ok()?;
    let end = match order.get(at + 1) {
        Some((next, _)) => usize::try_from(*next).ok()?,
        None => lane.native_payload.len(),
    };
    let window = lane.native_payload.get(start..end)?;
    let mut references = window.windows(ui_trailer::LEN).filter_map(trailer_at);
    let only = references.next()?;
    references.next().is_none().then_some(only)
}

/// The object identifier of the bend trailer that fills `bytes`.
fn trailer_at(bytes: &[u8]) -> Option<u32> {
    let word = |at: usize| View::u32_le_at(bytes, at);
    let zeros = |from: usize, to: usize| {
        bytes
            .get(from..to)
            .is_some_and(|gap| gap.iter().all(|byte| *byte == 0))
    };
    let shaped = word(ui_trailer::FIRST_ONE)? == 1
        && word(ui_trailer::SECOND_ONE)? == 1
        && word(ui_trailer::END_ZERO)? == 0
        && zeros(0, ui_trailer::FIRST_ONE)
        && zeros(ui_trailer::FIRST_ONE + 4, ui_trailer::SECOND_ONE)
        && zeros(ui_trailer::SECOND_ONE + 4, ui_trailer::WORD)
        && zeros(ui_trailer::WORD + 4, ui_trailer::REFERENCE);
    if shaped {
        word(ui_trailer::REFERENCE)
    } else {
        None
    }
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
