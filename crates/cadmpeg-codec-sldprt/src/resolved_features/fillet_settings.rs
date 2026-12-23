// SPDX-License-Identifier: Apache-2.0
//! The settings that a fillet's own bytes state: tangent propagation held off,
//! and a fillet between two face sets.

use std::collections::{HashMap, HashSet};

use cadmpeg_core::decode::View;

use super::is_class_token;
use crate::classification::{classify, FeatureClass};
use crate::layout::identity_reference_header as header;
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

/// The class of an item of such a pair.
const FACE_ITEM: &str = "moFaceBlendItem_c";

/// The bytes that a class declaration writes before the name.
const DECLARATION_PREFIX: usize = 6;

/// The most item pairs that a face fillet counts.
// resource-cap: MAX_ITEM_PAIRS = 1
const MAX_ITEM_PAIRS: u16 = 64;

/// The most hops that the reference of an item's face counts.
// resource-cap: MAX_ITEM_HOPS = 1
const MAX_ITEM_HOPS: u32 = 64;

/// The fewest and the most bytes of one hop of such a reference.
const HOP_BYTES: [usize; 2] = [16, 64];

/// The zero bytes that end an item after its reference.
const ITEM_TAIL: usize = 3;

/// The zero bytes between the version number of an item's reference and the
/// next item.
const REFERENCE_TAIL: usize = 8 + ITEM_TAIL;

/// The map indices from the class of an item pair to the class of an item,
/// and to the face reference of the first item: the first pair, the class of
/// the item and the first item stand between them.
const ITEM_CLASS_STEP: u16 = 2;
const FIRST_FACE_STEP: u16 = 4;

/// What the lanes state of the fillets, by history record id.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct FilletSettings {
    /// The fillets that hold tangent propagation off.
    pub(crate) propagation_off: HashSet<String>,
    /// The fillets whose objects declare the item pairs of a face fillet.
    pub(crate) face_fillets: HashSet<String>,
    /// The two face sets of a face fillet in a lane, by the ids of its record
    /// and of the lane, each face by the offset of the marker of its
    /// reference.
    pub(crate) face_items: HashMap<(String, String), [Vec<u64>; 2]>,
}

/// The faces of the item pairs that `lane` declares, by the offsets of the
/// markers of their references: those of the first item of each pair, and
/// those of the second. `None` where the bytes do not hold the counted pairs
/// in the one form of `sldprt.md` §2.3.
pub(crate) fn face_items(lane: &FeatureInputLane) -> Option<[Vec<u64>; 2]> {
    let mut declared = lane
        .classes
        .iter()
        .filter(|class| class.name == FACE_ITEM_PAIR);
    let at = usize::try_from(declared.next()?.offset).ok()?;
    if declared.next().is_some() {
        return None;
    }
    let bytes: &[u8] = &lane.native_payload;
    let count = View::u16_le_at(bytes, at.checked_sub(2)?)
        .filter(|count| (1..=MAX_ITEM_PAIRS).contains(count))?;
    let item = at.checked_add(DECLARATION_PREFIX + FACE_ITEM_PAIR.len())?;
    let item_offset = u64::try_from(item).ok()?;
    lane.classes
        .iter()
        .find(|class| class.offset == item_offset && class.name == FACE_ITEM)?;
    let first = Reference::read(
        bytes,
        item.checked_add(DECLARATION_PREFIX + FACE_ITEM.len())?,
    )?;
    let (mut next, version) = first.end(bytes)?;
    let item_class = View::u16_le_at(bytes, next).filter(|&tag| is_class_token(tag))?;
    let pair_class = item_class.checked_sub(ITEM_CLASS_STEP)?;
    let first_face = (pair_class & 0x7fff).checked_add(FIRST_FACE_STEP)?;
    let mut sides = [vec![first.marker], Vec::new()];
    for item in 1..usize::from(count) * 2 {
        if item % 2 == 0 {
            (View::u16_le_at(bytes, next)? == pair_class).then_some(())?;
            next = next.checked_add(2)?;
        }
        (View::u16_le_at(bytes, next)? == item_class).then_some(())?;
        next = next.checked_add(2)?;
        let marker = if View::u16_le_at(bytes, next)? == first_face {
            let tail = next.checked_add(2)?;
            next = tail.checked_add(ITEM_TAIL)?;
            (bytes.get(tail..next)? == [0_u8; ITEM_TAIL]).then_some(first.marker)?
        } else {
            let face = Reference::read(bytes, next)?;
            if item + 1 < usize::from(count) * 2 {
                let (end, stated) = face.end(bytes)?;
                (stated == version).then_some(())?;
                next = end;
            }
            face.marker
        };
        let side = &mut sides[item % 2];
        if !side.contains(&marker) {
            side.push(marker);
        }
    }
    let [first, second] = sides;
    let offsets = |side: Vec<usize>| {
        side.into_iter()
            .map(|marker| u64::try_from(marker).ok())
            .collect::<Option<Vec<_>>>()
    };
    Some([offsets(first)?, offsets(second)?])
}

/// The reference of the face of an item: a class tag and an identity
/// reference.
struct Reference {
    marker: usize,
    hops: usize,
}

impl Reference {
    fn read(bytes: &[u8], at: usize) -> Option<Self> {
        View::u16_le_at(bytes, at).filter(|&tag| tag != 0xffff && is_class_token(tag))?;
        let start = at.checked_add(2)?;
        let marker = start.checked_add(header::MARKER)?;
        let end = marker.checked_add(header::MARKER_VALUE.len())?;
        (bytes.get(marker..end)? == header::MARKER_VALUE).then_some(())?;
        let hops = View::u32_le_at(bytes, start.checked_add(header::HOP_COUNT)?)
            .filter(|hops| (1..=MAX_ITEM_HOPS).contains(hops))?;
        Some(Self {
            marker,
            hops: usize::try_from(hops).ok()?,
        })
    }

    /// Where the item of the reference ends, and the version number that the
    /// reference writes there: the first place after the hops where a class
    /// tag follows a version number and the zero bytes of both. The low byte
    /// of the version number is not zero.
    fn end(&self, bytes: &[u8]) -> Option<(usize, u32)> {
        let hops = self.marker.checked_add(header::LEN - header::MARKER)?;
        let [least, most] = HOP_BYTES;
        let first = hops.checked_add(self.hops.checked_mul(least)?)?;
        let last = hops.checked_add(self.hops.checked_mul(most)?)?;
        (first..=last).find_map(|at| {
            let version_at = at.checked_add(ITEM_TAIL)?;
            let zeros = version_at.checked_add(4)?;
            let end = zeros.checked_add(REFERENCE_TAIL)?;
            let version =
                View::u32_le_at(bytes, version_at).filter(|version| version & 0xff != 0)?;
            (bytes.get(at..version_at)? == [0_u8; ITEM_TAIL]
                && bytes.get(zeros..end)? == [0_u8; REFERENCE_TAIL]
                && is_class_token(View::u16_le_at(bytes, end)?))
            .then_some((end, version))
        })
    }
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
                if let Some(sides) = face_items(lane) {
                    let key = (feature.id.clone(), lane.id.clone());
                    settings.face_items.insert(key, sides);
                }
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
