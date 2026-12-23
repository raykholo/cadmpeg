// SPDX-License-Identifier: Apache-2.0
//! The settings that a fillet's own bytes state: tangent propagation held off,
//! and a fillet between two face sets.

use std::collections::{HashMap, HashSet};

use crate::classification::{classify, FeatureClass};
use crate::records::{FeatureHistory, FeatureInputLane};
use crate::resolved_features::scalars::FeatureObjectNames;

/// The bytes before the propagation word: a u16 `0`, the count of the surface
/// identity objects of a fillet that writes none there.
const WORD_LEAD: [u8; 2] = [0; 2];

/// The bytes behind the propagation word: a u32 `0`, the bytes `02 02 01 00`,
/// a u32 `0`, a u32 `1` and a byte `0`.
const WORD_TRAIL: [u8; 17] = [0, 0, 0, 0, 2, 2, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0];

/// The class of an item pair of a face fillet.
const FACE_ITEM_PAIR: &str = "moFaceBlendItemPair_c";

/// What the lanes state of the fillets, by history record id.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct FilletSettings {
    /// The fillets that hold tangent propagation off.
    pub(crate) propagation_off: HashSet<String>,
    /// The fillets whose objects declare the item pairs of a face fillet.
    pub(crate) face_fillets: HashSet<String>,
}

/// The settings of the fillets of `histories`. A fillet holds propagation off
/// where every lane that states its word states `0`.
pub(crate) fn fillet_settings_of(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> FilletSettings {
    let mut words = HashMap::<&str, bool>::new();
    let mut settings = FilletSettings::default();
    for lane in lanes {
        let names = FeatureObjectNames::new(&lane.names);
        let mut objects = histories
            .iter()
            .flat_map(|history| &history.features)
            .filter_map(|feature| {
                let start = usize::try_from(names.of(feature)?.offset).ok()?;
                Some((start, feature))
            })
            .collect::<Vec<_>>();
        objects.sort_unstable_by_key(|(start, _)| *start);
        let payload: &[u8] = &lane.native_payload;
        for (index, &(start, feature)) in objects.iter().enumerate() {
            if classify(feature) != Some(FeatureClass::Fillet) {
                continue;
            }
            let end = objects
                .get(index + 1)
                .map_or(payload.len(), |&(next, _)| next);
            if lane.classes.iter().any(|class| {
                class.name == FACE_ITEM_PAIR
                    && usize::try_from(class.offset).is_ok_and(|at| (start..end).contains(&at))
            }) {
                settings.face_fillets.insert(feature.id.clone());
            }
            let Some(on) = payload.get(start..end).and_then(propagation_word) else {
                continue;
            };
            *words.entry(feature.id.as_str()).or_insert(false) |= on;
        }
    }
    settings.propagation_off = words
        .into_iter()
        .filter(|&(_, on)| !on)
        .map(|(id, _)| id.to_owned())
        .collect();
    settings
}

/// Whether the one propagation word of the fillet object `bytes` holds
/// propagation on. `None` where the object holds no word at its place, or more
/// than one.
fn propagation_word(bytes: &[u8]) -> Option<bool> {
    const LEN: usize = WORD_LEAD.len() + 4 + WORD_TRAIL.len();
    let mut words = bytes.windows(LEN).filter_map(|window| {
        let word = window.strip_prefix(&WORD_LEAD)?.strip_suffix(&WORD_TRAIL)?;
        match word {
            [0, 0, 0, 0] => Some(false),
            [1, 0, 0, 0] => Some(true),
            _ => None,
        }
    });
    let first = words.next()?;
    words.next().is_none().then_some(first)
}

#[cfg(test)]
mod tests;
