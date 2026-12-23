// SPDX-License-Identifier: Apache-2.0
//! The face lists and the motion that Delete Face and Move Face objects store
//! (`docs/formats/sldprt.md` §2).

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use cadmpeg_core::decode::View;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::units::UnitVector3;

use super::axes::{stored_unit_direction, without_rounding};
use super::scalars::FeatureObjectNames;
use super::{is_class_token, DeclaredEnd, CLASS_MARKER};
use crate::classification::{classify, FeatureClass};
use crate::layout::{
    component_face_shell_operation_prefix as face_body, delete_face_list_head as delete_head,
    delete_face_list_tail as delete_tail, identity_reference_header as header,
    move_face_direction_tail as direction_tail, move_face_list_head as move_head,
    move_face_motion_head as motion_head,
};
use crate::records::{FeatureHistory, FeatureInputLane};

/// The longest path that a face reference counts.
// resource-cap: MAX_PATH_SLOTS = 1
const MAX_PATH_SLOTS: u32 = 64;

/// The bytes of a class tag.
const TAG: usize = 2;

/// What an object states of the faces it edits.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum FaceList {
    /// No counted face list.
    Absent,
    /// A face list with a face that does not read, or more than one list.
    Unread,
    /// The offset of the path marker of each face, in list order.
    Read(Vec<usize>),
}

/// How a Move Face moves its faces.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FaceMotionMode {
    Offset,
    Translate,
    Rotate,
}

/// The motion of one Move Face.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct FaceMotion {
    pub(crate) mode: FaceMotionMode,
    /// The sense word: an offset moves against the outward normals, and a
    /// translation against the stored line direction.
    pub(crate) reversed: bool,
    /// The direction in which a translation moves the faces, its sense
    /// applied.
    pub(crate) direction: Option<UnitVector3>,
    distance_m: FiniteReal,
    angle_rad: FiniteReal,
}

/// How a list writes its faces.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Items {
    /// Each face in a `moSingleFaceRef_w` object.
    Wrapped,
    /// Each face at once, u16 `0` between two of them.
    Separated,
}

/// A `moCompFace_c` body where a list can hold one.
enum Face {
    Marker(usize),
    /// The body has no path marker, or its path no count.
    Damaged,
}

/// The offset after the class of an object at `at`: a declaration of `class`,
/// or a class tag.
fn opening(payload: &[u8], at: usize, class: &str) -> Option<usize> {
    let name = at.checked_add(CLASS_MARKER.len() + 2)?;
    if payload.get(at..at.checked_add(CLASS_MARKER.len())?) == Some(CLASS_MARKER) {
        let end = name.checked_add(class.len())?;
        let declared = usize::from(View::u16_le_at(payload, name - 2)?) == class.len()
            && payload.get(name..end)? == class.as_bytes();
        return declared.then_some(end);
    }
    View::u16_le_at(payload, at)
        .is_some_and(is_class_token)
        .then_some(at + TAG)
}

fn face_at(payload: &[u8], at: usize, items: Items) -> Option<Face> {
    let at = match items {
        Items::Wrapped => opening(payload, at, "moSingleFaceRef_w")?,
        Items::Separated => at,
    };
    let unit = opening(payload, at, "moCompFace_c")?;
    let body = opening(payload, unit, "moUnitComponent_c")?;
    if View::u32_le_at(payload, body)? != 2
        || !matches!(payload.get(body + 4..body + 7)?, [0 | 0x40, 0, 0])
    {
        return None;
    }
    let marker = body.checked_add(face_body::COMPONENT_MARKER - TAG)?;
    let start = marker.checked_sub(header::MARKER)?;
    let counted = View::u32_le_at(payload, start + header::HOP_COUNT)
        .is_some_and(|count| (1..=MAX_PATH_SLOTS).contains(&count));
    let marked = payload.get(marker..marker.checked_add(header::MARKER_VALUE.len())?)
        == Some(header::MARKER_VALUE.as_slice())
        && View::u16_le_at(payload, start + header::ZERO_TAIL) == Some(header::ZERO_TAIL_VALUE);
    Some(if counted && marked {
        Face::Marker(marker)
    } else {
        Face::Damaged
    })
}

/// The path markers of the `count` faces from `first` on, where these are all
/// the faces that `payload` lists from there.
fn listed(payload: &[u8], first: usize, count: u16, items: Items) -> Option<Vec<usize>> {
    let mut markers = Vec::new();
    let mut next = face_at(payload, first, items);
    for _ in 0..count {
        let Face::Marker(marker) = next? else {
            return None;
        };
        markers.push(marker);
        let path = marker.checked_add(header::LEN - header::MARKER)?;
        next = (path..payload.len())
            .filter(|&at| {
                items == Items::Wrapped
                    || at
                        .checked_sub(2)
                        .and_then(|zero| View::u16_le_at(payload, zero))
                        == Some(0)
            })
            .find_map(|at| face_at(payload, at, items));
    }
    next.is_none().then_some(markers)
}

fn delete_heads(payload: &[u8], start: usize) -> impl Iterator<Item = (usize, u16)> + '_ {
    (start..payload.len()).filter_map(move |at| {
        if View::u32_le_at(payload, at)? != delete_head::ONE_VALUE {
            return None;
        }
        let count = View::u16_le_at(payload, at + delete_head::COUNT).filter(|&count| count > 0)?;
        face_at(payload, at + delete_head::LEN, Items::Wrapped)?;
        Some((at + delete_head::LEN, count))
    })
}

fn move_heads(payload: &[u8], start: usize) -> impl Iterator<Item = (usize, u16, FaceMotion)> + '_ {
    (start..payload.len()).filter_map(move |at| {
        let reversed = match View::u32_le_at(payload, at + move_head::SENSE)? {
            0 => false,
            1 => true,
            _ => return None,
        };
        if View::u32_le_at(payload, at + move_head::ONE)? != move_head::ONE_VALUE {
            return None;
        }
        let count = View::u16_le_at(payload, at + move_head::COUNT).filter(|&count| count > 0)?;
        face_at(payload, at + move_head::LEN, Items::Separated)?;
        let motion = motion_before(payload, start, at, reversed)?;
        Some((at + move_head::LEN, count, motion))
    })
}

/// The one item of `items`.
fn only<T>(mut items: impl Iterator<Item = T>) -> Option<T> {
    let item = items.next()?;
    items.next().is_none().then_some(item)
}

/// The mode, the distance and the angle of the motion head at `at`.
fn motion_at(payload: &[u8], at: usize) -> Option<(FaceMotionMode, [FiniteReal; 2])> {
    let mode = match View::u32_le_at(payload, at.checked_add(motion_head::MODE)?)? {
        0 => FaceMotionMode::Offset,
        1 => FaceMotionMode::Translate,
        2 => FaceMotionMode::Rotate,
        _ => return None,
    };
    let value = |offset| FiniteReal::new(View::f64_le_at(payload, at + offset)?);
    let values = [value(motion_head::DISTANCE)?, value(motion_head::ANGLE)?];
    Some((mode, values))
}

/// The motion that ends at the list head `list` of the object from `start`.
/// The motion head precedes a null direction at once, and a direction spec
/// with its line reference otherwise.
fn motion_before(payload: &[u8], start: usize, list: usize, reversed: bool) -> Option<FaceMotion> {
    let line = list
        .checked_sub(direction_tail::LEN)
        .filter(|&at| at >= start)
        .and_then(|at| {
            let framed = View::u32_le_at(payload, at + direction_tail::THREE)?
                == direction_tail::THREE_VALUE
                && payload.get(at + direction_tail::ZEROS..at + direction_tail::THREE)?
                    == direction_tail::ZEROS_VALUE;
            let component =
                |index: usize| View::f64_le_at(payload, at + direction_tail::DIRECTION + index * 8);
            let direction = [component(0)?, component(1)?, component(2)?];
            framed.then(|| stored_unit_direction(direction)).flatten()
        });
    let (mode, [distance_m, angle_rad]) = match line {
        Some(_) => only((start..list - direction_tail::LEN).filter_map(|at| {
            const SPEC_HEAD: [u8; 6] = [1, 0, 0, 0, 1, 0];
            let spec = opening(payload, at + motion_head::LEN, "moDirectionSpec_c")?;
            let reference = spec.checked_add(SPEC_HEAD.len())?;
            (payload.get(spec..reference)? == SPEC_HEAD
                && View::u16_le_at(payload, reference).is_some_and(|tag| tag & 0x8000 != 0))
            .then(|| motion_at(payload, at))
            .flatten()
        }))?,
        None => {
            let null = list.checked_sub(TAG)?;
            let head = null
                .checked_sub(motion_head::LEN)
                .filter(|&at| at >= start)?;
            (View::u16_le_at(payload, null)? == 0)
                .then(|| motion_at(payload, head))
                .flatten()?
        }
    };
    let direction = line
        .filter(|_| mode == FaceMotionMode::Translate)
        .map(|line| without_rounding(if reversed { line.negated() } else { line }));
    Some(FaceMotion {
        mode,
        reversed,
        direction,
        distance_m,
        angle_rad,
    })
}

/// The faces that the object of an `operation` at `object` of `payload` lists.
pub(super) fn face_list(
    payload: &[u8],
    operation: FeatureClass,
    object: &Range<usize>,
) -> FaceList {
    let Some(end) = DeclaredEnd::of(object.end, payload.len()).map(DeclaredEnd::get) else {
        return FaceList::Absent;
    };
    let payload = &payload[..end];
    let (heads, items) = match operation {
        FeatureClass::DeleteFace => (
            delete_heads(payload, object.start).collect::<Vec<_>>(),
            Items::Wrapped,
        ),
        FeatureClass::MoveFace => (
            move_heads(payload, object.start)
                .map(|(first, count, _)| (first, count))
                .collect(),
            Items::Separated,
        ),
        _ => return FaceList::Absent,
    };
    match heads[..] {
        [] => FaceList::Absent,
        [(first, count)] => {
            listed(payload, first, count, items).map_or(FaceList::Unread, FaceList::Read)
        }
        _ => FaceList::Unread,
    }
}

/// Whether the face list of the Delete Face at `object` of `payload` ends in
/// the words that a deletion which extends the neighbouring faces writes.
fn extends_neighbours(payload: &[u8], object: &Range<usize>) -> bool {
    let FaceList::Read(markers) = face_list(payload, FeatureClass::DeleteFace, object) else {
        return false;
    };
    let tail = markers
        .last()
        .and_then(|&last| payload.get(last..object.end));
    tail.is_some_and(|tail| {
        only(memchr::memmem::find_iter(tail, &delete_tail::WORDS_VALUE)).is_some()
    })
}

/// The objects of the features of `class` in `lane`, each by its history
/// record.
fn objects<'a>(
    histories: &'a [FeatureHistory],
    lane: &FeatureInputLane,
    class: FeatureClass,
) -> Vec<(&'a str, Range<usize>)> {
    let names = FeatureObjectNames::new(&lane.names);
    let mut starts = histories
        .iter()
        .flat_map(|history| &history.features)
        .filter_map(|feature| {
            let start = usize::try_from(names.of(feature)?.offset).ok()?;
            Some((start, feature))
        })
        .collect::<Vec<_>>();
    starts.sort_by_key(|&(start, _)| start);
    let ends = starts
        .iter()
        .skip(1)
        .map(|&(start, _)| start)
        .chain([lane.native_payload.len()]);
    starts
        .iter()
        .zip(ends)
        .filter(|((_, feature), _)| classify(feature) == Some(class))
        .filter(|&(&(start, _), end)| start < end && end <= lane.native_payload.len())
        .map(|(&(start, feature), end)| (feature.id.as_str(), start..end))
        .collect()
}

/// The motion of each Move Face for which a lane stores a motion, by its
/// history record: `None` where the lanes that hold its object do not state
/// one motion.
pub(crate) fn face_motions(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> BTreeMap<String, Option<FaceMotion>> {
    let mut motions = BTreeMap::<String, (bool, Option<FaceMotion>)>::new();
    for lane in lanes {
        for (record, object) in objects(histories, lane, FeatureClass::MoveFace) {
            let payload = &lane.native_payload[..object.end];
            let mut heads = move_heads(payload, object.start);
            let first = heads.next();
            let stored = first.is_some();
            let motion = first
                .filter(|_| heads.next().is_none())
                .map(|(_, _, motion)| motion);
            motions
                .entry(record.to_owned())
                .and_modify(|(any, known)| {
                    *any |= stored;
                    *known = known.filter(|known| motion == Some(*known));
                })
                .or_insert((stored, motion));
        }
    }
    motions
        .into_iter()
        .filter_map(|(record, (stored, motion))| stored.then_some((record, motion)))
        .collect()
}

/// The history records of the Delete Faces whose list ends in the words of a
/// deletion that extends the neighbouring faces, in every lane that holds
/// their object.
pub(crate) fn extending_deletions(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> BTreeSet<String> {
    let mut deletions = BTreeMap::<String, bool>::new();
    for lane in lanes {
        for (record, object) in objects(histories, lane, FeatureClass::DeleteFace) {
            let extends = extends_neighbours(&lane.native_payload, &object);
            deletions
                .entry(record.to_owned())
                .and_modify(|known| *known &= extends)
                .or_insert(extends);
        }
    }
    deletions
        .into_iter()
        .filter_map(|(record, extends)| extends.then_some(record))
        .collect()
}

#[cfg(test)]
mod tests;
