// SPDX-License-Identifier: Apache-2.0
//! The bodies that a Move/Copy Body and a Delete Body pick (sldprt.md §2).
//!
//! The data object of the step writes a u16 count and that many entries. An
//! entry is one body reference, the references of faces of the body, and the
//! identities that the body has carried, newest first. Each entry starts where
//! the entry before it ends.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::decode::View;

use super::scalars::FeatureObjectNames;
use super::selections::COMPACT_EDGE_VECTOR_MARKER;
use crate::classification::{classify, native_object_class, FeatureClass, NativeClassKind};
use crate::layout::scale_body_reference as body_ref;
use crate::records::{Feature, FeatureHistory, FeatureInputLane};

#[cfg(test)]
mod tests;

/// The most bodies of a step, and the most identities of a body.
const MOST: usize = 4096;

/// Zero bytes before the identity count of a body.
const COUNT_LEAD: usize = 8;

/// The i32 `-1` and the two u32 after the identities of a body.
const ENTRY_CLOSE: usize = 12;

/// A class token, u16 `0`, a four-byte prefix, the producer and its time
/// stamp.
const HOP: usize = 16;

/// One picked body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct PickedBody {
    /// The `ATOM_ID_2001` identity of the body in the input state.
    pub(crate) identity: u32,
    /// The one feature, by its source identifier, that made the body: the body
    /// has carried no other identity, and every face reference of the entry
    /// names this producer.
    pub(crate) maker: Option<u32>,
}

/// The bodies that each step picks, by history record. A step whose body
/// references do not form one counted list, or whose lanes disagree, holds
/// `None`. A step whose lanes hold no body reference is absent.
pub(crate) fn picked_bodies(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> HashMap<String, Option<Vec<PickedBody>>> {
    let features = || histories.iter().flat_map(|history| &history.features);
    if !features().any(picks_bodies) {
        return HashMap::new();
    }
    let mut votes = BTreeMap::<&str, Vec<Option<Vec<PickedBody>>>>::new();
    for lane in lanes
        .iter()
        .filter(|lane| !super::assembly::is_supplemental_config_lane(lane))
    {
        let names = FeatureObjectNames::new(&lane.names);
        let mut objects = features()
            .filter_map(|feature| {
                let name = names.of(feature)?;
                Some((usize::try_from(name.offset).ok()?, feature))
            })
            .collect::<Vec<_>>();
        objects.sort_unstable_by_key(|&(offset, _)| offset);
        for (index, &(start, feature)) in objects.iter().enumerate() {
            if !picks_bodies(feature) {
                continue;
            }
            let moves = classify(feature) == Some(FeatureClass::MoveBody);
            let end = objects[index + 1..]
                .iter()
                .find(|(_, later)| !(moves && is_child(later)))
                .map_or(lane.native_payload.len(), |&(offset, _)| offset);
            let vote = match listed(&lane.native_payload, start, end) {
                Listed::Nothing => continue,
                Listed::Unread => None,
                Listed::Bodies(bodies) => Some(bodies),
            };
            votes.entry(feature.id.as_str()).or_default().push(vote);
        }
    }
    votes
        .into_iter()
        .filter_map(|(id, votes)| {
            let (first, others) = votes.split_first()?;
            let agreed = others.iter().all(|other| other == first);
            Some((id.to_owned(), first.clone().filter(|_| agreed)))
        })
        .collect()
}

fn picks_bodies(feature: &Feature) -> bool {
    classify(feature) == Some(FeatureClass::MoveBody)
        || native_object_class(feature.input_class.as_deref().unwrap_or_default())
            == NativeClassKind::DeleteBody
}

/// Whether a Move/Copy Body can write the object of `feature` before its own
/// data object: a mate that places its bodies, or a bend of them.
fn is_child(feature: &Feature) -> bool {
    feature
        .input_class
        .as_deref()
        .is_some_and(|class| class.starts_with("moMate") || class == "moOneBend_c")
}

/// What the interval of one step holds.
#[derive(Debug, PartialEq, Eq)]
enum Listed {
    /// No body reference.
    Nothing,
    /// Body references that do not form one counted list of distinct bodies.
    Unread,
    Bodies(Vec<PickedBody>),
}

/// The bodies that the interval `start..end` lists. One position alone can
/// open a counted list.
fn listed(payload: &[u8], start: usize, end: usize) -> Listed {
    let end = end.min(payload.len());
    let Some(last) = end.checked_sub(body_ref::LEN) else {
        return Listed::Nothing;
    };
    let references = (start..=last)
        .filter_map(|at| Some((at, reference_at(payload, at)?)))
        .collect::<Vec<_>>();
    if references.is_empty() {
        return Listed::Nothing;
    }
    let mut lists = Vec::new();
    let mut first = 0;
    while first < references.len() {
        match counted(payload, &references[first..], start, end) {
            Some(bodies) => {
                first += bodies.len();
                lists.push(bodies);
            }
            None => first += 1,
        }
    }
    let Ok([bodies]) = <[_; 1]>::try_from(lists) else {
        return Listed::Unread;
    };
    let distinct = bodies
        .iter()
        .map(|body: &PickedBody| body.identity)
        .collect::<BTreeSet<_>>();
    if distinct.len() == bodies.len() {
        Listed::Bodies(bodies)
    } else {
        Listed::Unread
    }
}

/// The entries that start at the first of `references`, where the u16 before
/// it counts them.
fn counted(
    payload: &[u8],
    references: &[(usize, Reference)],
    start: usize,
    end: usize,
) -> Option<Vec<PickedBody>> {
    let &(first, opening) = references.first()?;
    let count_at = first.checked_sub(2).filter(|at| *at >= start)?;
    let count = usize::from(View::u16_le_at(payload, count_at)?);
    if !(1..=MOST).contains(&count) || count > references.len() {
        return None;
    }
    let mut at = first;
    let mut bodies = Vec::with_capacity(count);
    for (index, &(stands, reference)) in references[..count].iter().enumerate() {
        if stands != at || reference.tags != opening.tags {
            return None;
        }
        let limit = references.get(index + 1).map_or(end, |next| next.0);
        let rest = entry(payload, at + body_ref::LEN, limit, reference.first)?;
        bodies.push(PickedBody {
            identity: reference.identity,
            maker: rest.maker,
        });
        at = rest.end;
    }
    let continues = references
        .get(count)
        .is_some_and(|next| next.0 == at && next.1.tags == opening.tags);
    (!continues).then_some(bodies)
}

/// The head of a body reference.
#[derive(Debug, Clone, Copy)]
struct Reference {
    tags: (u16, u16),
    identity: u32,
    /// The first identity of the list of the body.
    first: u32,
}

/// The reference to a solid body at `at`. A reference without an identity
/// names no body.
fn reference_at(payload: &[u8], at: usize) -> Option<Reference> {
    let bytes = payload.get(at..at.checked_add(body_ref::LEN)?)?;
    let holds = |from: usize, value: &[u8]| {
        bytes
            .get(from..)
            .is_some_and(|bytes| bytes.starts_with(value))
    };
    if !holds(body_ref::FORM, &body_ref::FORM_VALUE.to_le_bytes())
        || !holds(body_ref::FLAGS, &body_ref::FLAGS_VALUE)
        || !holds(body_ref::ZEROS, &body_ref::ZEROS_VALUE)
        || !holds(body_ref::SENTINEL, &body_ref::SENTINEL_VALUE)
    {
        return None;
    }
    let tag = |at| View::u16_le_at(bytes, at).filter(|tag| super::is_class_token(*tag));
    let identity = |at| View::u32_le_at(bytes, at).filter(|id| !matches!(*id, 0 | u32::MAX));
    Some(Reference {
        tags: (tag(body_ref::BODY_TAG)?, tag(body_ref::CHILD_TAG)?),
        identity: identity(body_ref::IDENTITY)?,
        first: identity(body_ref::IDENTITY_COPY)?,
    })
}

/// The part of an entry after its body reference.
struct Entry {
    maker: Option<u32>,
    end: usize,
}

/// The rest of the entry in `from..limit`, whose body reference ends at `from`
/// and states `first` as the first identity. Two identity lists that fit give
/// none.
fn entry(payload: &[u8], from: usize, limit: usize, first: u32) -> Option<Entry> {
    let word = |at: usize| View::u32_le_at(payload, at);
    let mut lists = (from + COUNT_LEAD..limit).filter_map(|at| {
        let count = usize::try_from(word(at)?).ok()?;
        let close = at.checked_add(4 + 4 * count.min(MOST + 1))?;
        let fits = (1..=MOST).contains(&count)
            && close + ENTRY_CLOSE <= limit
            && payload.get(at - COUNT_LEAD..at)? == [0; COUNT_LEAD]
            && word(at + 4)? == first
            && word(close)? == u32::MAX
            && (0..count).all(|index| {
                word(at + 4 + 4 * index).is_some_and(|id| !matches!(id, 0 | u32::MAX))
            });
        fits.then_some((at, count, close + ENTRY_CLOSE))
    });
    let (at, count, end) = lists.next()?;
    if lists.next().is_some() {
        return None;
    }
    let maker = (count == 1)
        .then(|| payload.get(from..at).and_then(producer))
        .flatten();
    Some(Entry { maker, end })
}

/// The one producer that every hop of the face references in `bytes` names.
/// The first hop follows the vector marker and two zero bytes, and gives the
/// prefix that the hops of the lane share.
fn producer(bytes: &[u8]) -> Option<u32> {
    let marker = COMPACT_EDGE_VECTOR_MARKER.as_slice();
    let mut markers = (0..bytes.len()).filter(|at| {
        bytes
            .get(*at..)
            .is_some_and(|bytes| bytes.starts_with(marker))
    });
    let at = markers.next()?;
    if markers.next().is_some() || bytes.get(at + marker.len()..at + marker.len() + 2)? != [0; 2] {
        return None;
    }
    let hops = bytes.get(at + marker.len() + 2..)?;
    let prefix = hops.get(4..8)?;
    let hop = |at: usize| {
        let hop = hops.get(at..at.checked_add(HOP)?)?;
        let token = View::u16_le_at(hop, 0).filter(|token| super::is_class_token(*token));
        (token.is_some() && hop[2..4] == [0; 2] && &hop[4..8] == prefix)
            .then(|| View::u32_le_at(hop, 8))
            .flatten()
    };
    let first = hop(0).filter(|producer| *producer != 0)?;
    (0..hops.len())
        .filter_map(hop)
        .all(|producer| producer == first)
        .then_some(first)
}
