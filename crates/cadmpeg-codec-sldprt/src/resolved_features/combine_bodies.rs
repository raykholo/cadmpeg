// SPDX-License-Identifier: Apache-2.0
//! The operand bodies and the closing word of a `moCombineBodies_c` object
//! (sldprt.md §2.3).
//!
//! The reader works on the object's own interval, so it also reads an object
//! behind the point where the archive walk stops. Each part of the record
//! starts where the part before it ends.

use std::collections::{BTreeMap, HashMap, HashSet};

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::options::BooleanOp;
use cadmpeg_ir::report::loss::LossNote;

use super::terminations::history_object_offsets;
use crate::classification::{native_object_class, NativeClassKind};
use crate::layout::combine_tool_tail as tail;
use crate::layout::scale_body_reference as body_ref;
use crate::loss::SldprtLossCode;
use crate::records::{Feature, FeatureHistory, FeatureInputLane};

#[cfg(test)]
mod tests;

/// The declaration that opens the class of a tool pointer.
const TOOL_DECLARATION: &[u8] = b"\xff\xff\x01\x00\x0c\x00moSolidRef_w";

/// The target's closing word and eight zero bytes, before the tool count.
const TARGET_CLOSE: usize = 12;

/// One operand body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct CombineBody {
    /// The byte offset of the body object in its lane.
    pub(crate) offset: usize,
    /// The `ATOM_ID_2001` identifier of the body in the input state.
    pub(crate) label: u32,
}

/// The operands of one combine.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CombineBodies {
    /// The key of the lane that holds the object.
    pub(crate) lane: String,
    pub(crate) target: CombineBody,
    pub(crate) tools: Vec<CombineBody>,
    pub(crate) closing: u32,
}

impl CombineBodies {
    /// The operation that the closing word states.
    pub(crate) fn operation(&self) -> Option<BooleanOp> {
        match self.closing {
            0 => Some(BooleanOp::Join),
            1 => Some(BooleanOp::Cut),
            _ => None,
        }
    }

    fn states(&self, other: &Self) -> bool {
        let labels = |bodies: &Self| {
            std::iter::once(&bodies.target)
                .chain(&bodies.tools)
                .map(|body| body.label)
                .collect::<Vec<_>>()
        };
        self.closing == other.closing && labels(self) == labels(other)
    }
}

/// Why an object that holds body references states no operands.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Refusal {
    pub(crate) offset: usize,
    pub(crate) reason: &'static str,
}

/// The combines of a part by history record, and the ones with an unread
/// operand list.
#[derive(Debug, Default)]
pub(crate) struct CombineRoster {
    pub(crate) bodies: HashMap<String, CombineBodies>,
    /// Why each lane that refuses the operand list of a combine does so, by
    /// history record.
    pub(crate) refusals: BTreeMap<String, Vec<(String, Refusal)>>,
}

impl CombineRoster {
    /// The operands of each combine where every lane that holds its body
    /// references states the same ones.
    pub(crate) fn read(histories: &[FeatureHistory], lanes: &[FeatureInputLane]) -> Self {
        let features = histories
            .iter()
            .flat_map(|history| &history.features)
            .filter(|feature| is_combine(feature))
            .map(|feature| feature.id.as_str())
            .collect::<HashSet<_>>();
        let mut roster = Self::default();
        if features.is_empty() {
            return roster;
        }
        let mut votes = BTreeMap::<String, Vec<Option<CombineBodies>>>::new();
        for lane in lanes {
            let key = lane
                .id
                .rsplit_once('#')
                .map_or(lane.id.as_str(), |(_, key)| key);
            let objects = history_object_offsets(histories, lane);
            for (index, (start, id)) in objects.iter().enumerate() {
                if !features.contains(id.as_str()) {
                    continue;
                }
                let Ok(start) = usize::try_from(*start) else {
                    continue;
                };
                let end = objects
                    .get(index + 1)
                    .and_then(|object| usize::try_from(object.0).ok())
                    .unwrap_or(lane.native_payload.len());
                let vote = match combine_bodies(&lane.native_payload, key, start, end) {
                    None => continue,
                    Some(Ok(bodies)) => Some(bodies),
                    Some(Err(refusal)) => {
                        roster
                            .refusals
                            .entry(id.clone())
                            .or_default()
                            .push((key.to_owned(), refusal));
                        None
                    }
                };
                votes.entry(id.clone()).or_default().push(vote);
            }
        }
        for (id, votes) in votes {
            let Some(bodies) = votes.into_iter().collect::<Option<Vec<_>>>() else {
                continue;
            };
            let Some((first, others)) = bodies.split_first() else {
                continue;
            };
            if let Some(other) = others.iter().find(|other| !other.states(first)) {
                let refusal = Refusal {
                    offset: other.target.offset,
                    reason: "another lane states other operands",
                };
                roster
                    .refusals
                    .entry(id)
                    .or_default()
                    .push((other.lane.clone(), refusal));
            } else {
                roster.bodies.insert(id, first.clone());
            }
        }
        roster
    }

    /// The notes of the operations that the closing word alone states.
    pub(crate) fn losses(&self, histories: &[FeatureHistory]) -> Vec<LossNote> {
        let mut losses = Vec::new();
        for feature in histories.iter().flat_map(|history| &history.features) {
            let Some(bodies) = self.bodies.get(&feature.id) else {
                continue;
            };
            if feature.properties.contains_key("Operation") {
                continue;
            }
            let reading = match bodies.operation() {
                Some(BooleanOp::Join) => "is read as a join",
                Some(BooleanOp::Cut) => "is read as a subtraction",
                _ => "has no known reading, so the operation stays unread",
            };
            losses.push(
                SldprtLossCode::FeatureCombineOperationAssumed.note(format!(
                    "Combine {:?} states its operation by the closing word alone; closing word {} {reading}.",
                    feature.name, bodies.closing,
                )),
            );
        }
        losses
    }
}

fn is_combine(feature: &Feature) -> bool {
    native_object_class(feature.input_class.as_deref().unwrap_or_default())
        == NativeClassKind::Combine
}

/// The operands of the object whose interval is `start..end`. `None` where
/// the interval holds no body reference.
fn combine_bodies(
    payload: &[u8],
    lane: &str,
    start: usize,
    end: usize,
) -> Option<Result<CombineBodies, Refusal>> {
    let (target_at, target) = next_reference(payload, start, end, None)?;
    Some(operands(payload, lane, (target_at, target), end))
}

fn operands(
    payload: &[u8],
    lane: &str,
    (target_at, target): (usize, Reference),
    end: usize,
) -> Result<CombineBodies, Refusal> {
    let refuse = |offset, reason| Refusal { offset, reason };
    let after_target = target_at + body_ref::LEN;
    let (mut at, mut tool) = next_reference(payload, after_target, end, Some(target))
        .ok_or_else(|| refuse(target_at, "no tool body follows the target body"))?;
    let (pointer, mut wrapper) = tool_pointer(payload, at)
        .ok_or_else(|| refuse(at, "no moSolidRef_w pointer precedes the first tool body"))?;
    let count_at = pointer
        .checked_sub(2)
        .filter(|count| *count >= after_target + TARGET_CLOSE)
        .ok_or_else(|| refuse(pointer, "no tool count precedes the first tool body"))?;
    let count = View::u16_le_at(payload, count_at)
        .filter(|count| *count != 0)
        .ok_or_else(|| refuse(count_at, "the tool count is zero"))?;
    if !zeros(payload, count_at - 8, count_at)
        || !identifiers_end_at(payload, after_target, count_at - TARGET_CLOSE, target.first)
    {
        return Err(refuse(
            count_at,
            "the target's identifiers do not end before the tool count",
        ));
    }
    let mut tools = Vec::new();
    loop {
        tools.push(CombineBody {
            offset: at,
            label: tool.label,
        });
        let close = tool_end(payload, at + body_ref::LEN, end, tool.first).ok_or_else(|| {
            refuse(
                at,
                "a tool body has no identifier list before its handle block",
            )
        })?;
        let next = reference_at(payload, close + 2, end)
            .filter(|next| next.tags == target.tags)
            .zip(View::u16_le_at(payload, close).filter(|tag| super::is_class_token(*tag)));
        if tools.len() == usize::from(count) {
            if next.is_some() {
                return Err(refuse(
                    count_at,
                    "more tool bodies follow than the tool count states",
                ));
            }
            let closing = closing_word(payload, close, end)?;
            return Ok(CombineBodies {
                lane: lane.to_owned(),
                target: CombineBody {
                    offset: target_at,
                    label: target.label,
                },
                tools,
                closing,
            });
        }
        let Some((next, tag)) = next else {
            return Err(refuse(
                count_at,
                "fewer tool bodies follow than the tool count states",
            ));
        };
        if wrapper.is_some_and(|wrapper| wrapper != tag) {
            return Err(refuse(close, "the tool pointers have different classes"));
        }
        wrapper = Some(tag);
        at = close + 2;
        tool = next;
    }
}

/// The closing word after the last tool, whose tail ends at `close`. A tail
/// whose identifier slot holds i32 `-1` has one more zero word before it.
fn closing_word(payload: &[u8], close: usize, end: usize) -> Result<u32, Refusal> {
    let refuse = |reason| Refusal {
        offset: close,
        reason,
    };
    let identifier = View::u32_le_at(payload, close - tail::LEN + tail::IDENTIFIER);
    let at = if identifier == Some(u32::MAX) {
        if View::u32_le_at(payload, close) != Some(0) {
            return Err(refuse("no zero word follows a tail without an identifier"));
        }
        close + 4
    } else {
        close
    };
    View::u32_le_at(payload, at)
        .filter(|_| at + 4 <= end)
        .ok_or_else(|| refuse("no closing word follows the last tool"))
}

/// The head of a body object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Reference {
    tags: (u16, u16),
    label: u32,
    /// The first identifier of the body's list.
    first: u32,
}

/// The first body object from `from`, of the class tags of `like`.
fn next_reference(
    payload: &[u8],
    from: usize,
    end: usize,
    like: Option<Reference>,
) -> Option<(usize, Reference)> {
    (from..end.checked_sub(body_ref::LEN)?.checked_add(1)?).find_map(|at| {
        let found = reference_at(payload, at, end)?;
        like.is_none_or(|like| like.tags == found.tags)
            .then_some((at, found))
    })
}

fn reference_at(payload: &[u8], at: usize, end: usize) -> Option<Reference> {
    let bytes = payload.get(at..at.checked_add(body_ref::LEN)?.min(end))?;
    let field = |from: usize, value: &[u8]| {
        bytes
            .get(from..)
            .is_some_and(|bytes| bytes.starts_with(value))
    };
    if !field(body_ref::FORM, &body_ref::FORM_VALUE.to_le_bytes())
        || !field(body_ref::FLAGS, &body_ref::FLAGS_VALUE)
        || !field(body_ref::ZEROS, &body_ref::ZEROS_VALUE)
        || !field(body_ref::SENTINEL, &body_ref::SENTINEL_VALUE)
    {
        return None;
    }
    let tag = |at| View::u16_le_at(bytes, at).filter(|tag| super::is_class_token(*tag));
    let identity = |at| View::u32_le_at(bytes, at).filter(|id| !matches!(*id, 0 | u32::MAX));
    Some(Reference {
        tags: (tag(body_ref::BODY_TAG)?, tag(body_ref::CHILD_TAG)?),
        label: identity(body_ref::IDENTITY)?,
        first: identity(body_ref::IDENTITY_COPY)?,
    })
}

/// Where the pointer to the tool body at `body` starts, and its class tag
/// unless the pointer declares its class.
fn tool_pointer(payload: &[u8], body: usize) -> Option<(usize, Option<u16>)> {
    let before = payload.get(..body)?;
    if before.ends_with(TOOL_DECLARATION) {
        return Some((body - TOOL_DECLARATION.len(), None));
    }
    let at = body.checked_sub(2)?;
    let tag = View::u16_le_at(payload, at).filter(|tag| super::is_class_token(*tag))?;
    Some((at, Some(tag)))
}

/// The end of the block of the tool whose body object ends at `from`.
fn tool_end(payload: &[u8], from: usize, end: usize, first: u32) -> Option<usize> {
    let last = end.min(payload.len()).checked_sub(tail::LEN)?;
    let at = (from..=last).find(|at| {
        payload
            .get(at + tail::SENTINEL..)
            .is_some_and(|bytes| bytes.starts_with(&tail::SENTINEL_VALUE))
    })?;
    let word = |field: usize| View::u32_le_at(payload, at + field);
    let fits = zeros(payload, at + tail::ZEROS, at + tail::HANDLE)
        && word(tail::HANDLE_ZERO) == Some(tail::HANDLE_ZERO_VALUE)
        && word(tail::NONE) == Some(tail::NONE_VALUE)
        && word(tail::NONE_ZERO) == Some(tail::NONE_ZERO_VALUE)
        && word(tail::RUN_ZERO) == Some(tail::RUN_ZERO_VALUE)
        && zeros(payload, at + tail::VERSION_ZEROS, at + tail::IDENTIFIER)
        && word(tail::CLOSE) == Some(tail::CLOSE_VALUE)
        && identifiers_end_at(payload, from, at, first);
    fits.then_some(at + tail::LEN)
}

/// Whether one identifier list that starts with `first` lies in `from..end`
/// and ends at `end`.
fn identifiers_end_at(payload: &[u8], from: usize, end: usize, first: u32) -> bool {
    let words = end.checked_sub(from).map_or(0, |bytes| bytes / 4);
    let mut lists = (1..words).filter(|count| {
        let start = end - 4 * count;
        View::u32_le_at(payload, start - 4).and_then(|stated| usize::try_from(stated).ok())
            == Some(*count)
            && View::u32_le_at(payload, start) == Some(first)
            && (0..*count)
                .all(|index| View::u32_le_at(payload, start + 4 * index).is_some_and(|id| id != 0))
    });
    lists.next().is_some() && lists.next().is_none()
}

fn zeros(payload: &[u8], from: usize, to: usize) -> bool {
    payload
        .get(from..to)
        .is_some_and(|bytes| bytes.iter().all(|byte| *byte == 0))
}
