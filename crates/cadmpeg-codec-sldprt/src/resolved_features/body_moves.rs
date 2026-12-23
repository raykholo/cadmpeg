// SPDX-License-Identifier: Apache-2.0
//! The motion and the copy mode of a Move/Copy Body (sldprt.md §2.3).

use super::scalars::FeatureObjectNames;
use crate::classification::{classify, FeatureClass};
use crate::layout::move_body_transform as layout;
use crate::records::{Feature, FeatureHistory, FeatureInputLane};
use cadmpeg_core::decode::View;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::transform::Transform;
use std::collections::BTreeMap;

/// The largest departure of the stored rotation from an orthonormal matrix.
const EPS_BODY_MOVE_ORTHONORMAL_E9: f64 = 1.0e-9;

/// The most identifiers of the last body of a move.
const BODY_IDS: usize = 4096;

/// Zero bytes before the identifier count of a body.
const COUNT_LEAD: usize = 8;

/// The three u32 between the identifiers of the last body and the rotation.
const IDS_TO_ROTATION: usize = 12;

/// The no-rotation matrix.
const IDENTITY: [f64; 9] = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0];

/// How the bodies of a Move/Copy Body move.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum BodyMotion {
    /// A shift along the model axes.
    Shift([Length; 3]),
    /// A rotation and a shift.
    Rigid(Transform),
}

/// What the data object of a Move/Copy Body states.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct BodyMove {
    /// The motion. `None` where mates place the bodies and the object stores
    /// no motion.
    pub(crate) motion: Option<BodyMotion>,
    /// Whether mates place the bodies.
    pub(crate) mated: bool,
    /// The stored copy count of a step that copies its bodies. `None` for a
    /// step that moves them.
    pub(crate) copies: Option<u32>,
}

/// The stored transform of one data object.
#[derive(Debug, Clone, Copy, PartialEq)]
struct TransformRecord {
    rotation: [f64; 9],
    shift_m: [f64; 3],
    copies: Option<u32>,
}

impl TransformRecord {
    /// The transform block at `at`.
    fn at(payload: &[u8], at: usize) -> Option<Self> {
        let u32_at = |offset: usize| View::u32_le_at(payload, at.checked_add(offset)?);
        let u64_at = |offset: usize| View::u64_le_at(payload, at.checked_add(offset)?);
        let f64_at = |offset: usize| {
            View::f64_le_at(payload, at.checked_add(offset)?).filter(|value| value.is_finite())
        };
        if f64_at(layout::SCALE)? != 1.0
            || u64_at(layout::ZERO)? != 0
            || u32_at(layout::ZERO_WORD)? != 0
        {
            return None;
        }
        let mut rotation = [0.0; 9];
        for (index, value) in rotation.iter_mut().enumerate() {
            *value = f64_at(layout::ROTATION + index * 8)?;
        }
        if !orthonormal(&rotation)
            || u64_at(layout::NO_ROTATION)? != u64::from(rotation == IDENTITY)
        {
            return None;
        }
        let mut shift_m = [0.0; 3];
        for (index, value) in shift_m.iter_mut().enumerate() {
            *value = f64_at(layout::SHIFT + index * 8)?;
        }
        let copies = match u32_at(layout::COPY)? {
            0 => None,
            1 => Some(u32_at(layout::COPY_COUNT)?),
            _ => return None,
        };
        Some(Self {
            rotation,
            shift_m,
            copies,
        })
    }

    /// Whether the block states no motion.
    fn is_still(&self) -> bool {
        self.rotation == IDENTITY && self.shift_m == [0.0; 3]
    }

    /// The motion `x' = x R + c` in millimetres, for the row vector `x`.
    fn motion(&self) -> Option<BodyMotion> {
        let [x, y, z] = self.shift_m.map(|metres| metres * 1000.0);
        if self.rotation == IDENTITY {
            return Some(BodyMotion::Shift([
                Length::new(x)?,
                Length::new(y)?,
                Length::new(z)?,
            ]));
        }
        let [r0, r1, r2, r3, r4, r5, r6, r7, r8] = self.rotation;
        Transform::affine([[r0, r3, r6, x], [r1, r4, r7, y], [r2, r5, r8, z]])
            .map(BodyMotion::Rigid)
    }
}

/// Whether the rows of `rotation` are a right-handed orthonormal frame.
fn orthonormal(rotation: &[f64; 9]) -> bool {
    let row = |index: usize| {
        Vector3::new(
            rotation[index * 3],
            rotation[index * 3 + 1],
            rotation[index * 3 + 2],
        )
    };
    let rows = [row(0), row(1), row(2)];
    let unit_and_square = (0..3).all(|left| {
        (left..3).all(|right| {
            let expected = if left == right { 1.0 } else { 0.0 };
            (rows[left].dot(rows[right]) - expected).abs() <= EPS_BODY_MOVE_ORTHONORMAL_E9
        })
    });
    unit_and_square && rows[0].cross(rows[1]).dot(rows[2]) > 0.0
}

/// The one transform block of the interval `start..end`. The block follows
/// the identifiers of the last body. Two blocks state none.
fn transform_record(payload: &[u8], start: usize, end: usize) -> Option<TransformRecord> {
    let payload = payload.get(..end)?;
    let last = end.checked_sub(layout::LEN + IDS_TO_ROTATION)?;
    let mut found = None;
    for at in start.checked_add(COUNT_LEAD)?..last {
        let Some(count) = View::u32_le_at(payload, at)
            .and_then(|count| usize::try_from(count).ok())
            .filter(|count| (1..=BODY_IDS).contains(count))
        else {
            continue;
        };
        if payload.get(at - COUNT_LEAD..at) != Some([0; COUNT_LEAD].as_slice()) {
            continue;
        }
        let ids = at + 4;
        let rotation = ids + count * 4 + IDS_TO_ROTATION;
        if rotation + layout::LEN > end {
            continue;
        }
        let Some(record) = TransformRecord::at(payload, rotation) else {
            continue;
        };
        if (0..count).any(|index| View::u32_le_at(payload, ids + index * 4) == Some(0)) {
            continue;
        }
        if found.replace(record).is_some() {
            return None;
        }
    }
    found
}

/// Whether `feature` is a mate that places the bodies of a Move/Copy Body.
fn is_mate(feature: &Feature) -> bool {
    feature
        .input_class
        .as_deref()
        .is_some_and(|class| class.starts_with("moMate"))
}

/// Whether the object of a Move/Copy Body can write the object of `feature`
/// before its data object: a mate, or a bend of its bodies.
fn is_child(feature: &Feature) -> bool {
    is_mate(feature) || feature.input_class.as_deref() == Some("moOneBend_c")
}

/// What each Move/Copy Body states, by its history record. A step whose lanes
/// disagree, or whose interval in one lane states no single transform block,
/// is absent.
pub(crate) fn body_moves(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> BTreeMap<String, BodyMove> {
    let mut found = BTreeMap::<&str, Vec<Option<BodyMove>>>::new();
    for lane in lanes
        .iter()
        .filter(|lane| !super::assembly::is_supplemental_config_lane(lane))
    {
        let names = FeatureObjectNames::new(&lane.names);
        let mut objects: Vec<_> = histories
            .iter()
            .flat_map(|history| &history.features)
            .filter_map(|feature| {
                let name = names.of(feature)?;
                Some((usize::try_from(name.offset).ok()?, feature))
            })
            .collect();
        objects.sort_unstable_by_key(|&(offset, _)| offset);
        for (index, &(start, feature)) in objects.iter().enumerate() {
            if classify(feature) != Some(FeatureClass::MoveBody) {
                continue;
            }
            let later = &objects[index + 1..];
            let children = later
                .iter()
                .take_while(|(_, feature)| is_child(feature))
                .count();
            let end = later
                .get(children)
                .map_or(lane.native_payload.len(), |&(offset, _)| offset);
            let mated = later[..children].iter().any(|(_, child)| is_mate(child));
            let stated =
                transform_record(&lane.native_payload, start, end).map(|record| BodyMove {
                    motion: record.motion().filter(|_| !(mated && record.is_still())),
                    mated,
                    copies: record.copies,
                });
            found.entry(feature.id.as_str()).or_default().push(stated);
        }
    }
    found
        .into_iter()
        .filter_map(|(id, stated)| {
            let (first, rest) = stated.split_first()?;
            let first = (*first)?;
            rest.iter()
                .all(|other| *other == Some(first))
                .then(|| (id.to_owned(), first))
        })
        .collect()
}

#[cfg(test)]
mod tests;
