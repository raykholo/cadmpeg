// SPDX-License-Identifier: Apache-2.0
//! The fields of a `CLSID_JAsmPattern` object (`docs/formats/solidedge.md`
//! §9.14): its seeds, counts and steps, and the placements it stores for the
//! members of the pattern.

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;
use cadmpeg_ir::scalar::Angle;
use cadmpeg_ir::transform::Transform;

use crate::assembly::placement;
use crate::extents::{real_at, MM_PER_M};
use crate::layout::{asm_pattern, asm_pattern_layout as layout, asm_pattern_placement as stored};
use crate::psm::Object;

/// Bytes of one word.
const WORD: usize = 4;
/// Bytes of one UTF-16 code unit.
const CODE_UNIT: usize = 2;
/// Bytes of one item of the list after the pattern's name.
const NAMED_ITEM_LEN: usize = 12;

/// Largest difference of two entries of a rotation that agree.
const EPS_ROTATION: f64 = 1e-6;
/// Largest difference in millimetres of two translations that agree.
const EPS_TRANSLATION_MM: f64 = 1e-6 * MM_PER_M;

/// The fields of a pattern object. A pair holds the value of the first run,
/// then the value of the second.
pub(super) struct PatternObject {
    /// The seed references.
    pub(super) seeds: Vec<u32>,
    /// The object that states the layout.
    pub(super) layout: u32,
    pub(super) counts: [u32; 2],
    /// Metres, or radians for the first run of a circular pattern.
    pub(super) steps: [f64; 2],
    /// The index of the seed in each run.
    pub(super) seed_index: [u32; 2],
    /// The offset after the fixed fields.
    end: usize,
}

/// A circular layout that the stored placements of a pattern state.
pub(super) struct Turns {
    pub(super) count: u32,
    pub(super) step: Angle,
    /// The placement of each member relative to the seed, from the seed on.
    pub(super) placements: Vec<Transform>,
}

impl Turns {
    /// The placement of the member with the index `index`, when the seed has
    /// the index `seed`. The members follow the seed to the end of the run and
    /// go on from its start.
    pub(super) fn member(&self, index: u32, seed: u32) -> Option<&Transform> {
        if index >= self.count {
            return None;
        }
        let member = match index.checked_sub(seed) {
            Some(member) => member,
            None => self.count.checked_sub(seed)?.checked_add(index)?,
        };
        self.placements.get(usize::try_from(member).ok()?)
    }
}

pub(super) fn word(object: &Object<'_>, at: usize, what: &str) -> Result<u32, String> {
    View::u32_le_at(object.bytes, at)
        .ok_or_else(|| format!("the object is too short for the {what}"))
}

/// The offset after `count` items of `size` bytes at `at`.
fn after(at: usize, count: usize, size: usize) -> Result<usize, String> {
    count
        .checked_mul(size)
        .and_then(|bytes| at.checked_add(bytes))
        .ok_or_else(|| "an offset overflows".to_owned())
}

fn size(value: u32) -> Result<usize, String> {
    usize::try_from(value).map_err(|_| "a count does not fit".to_owned())
}

/// The bytes of `object` from the offset `at` on.
fn room(object: &Object<'_>, at: usize) -> Result<usize, String> {
    object
        .bytes
        .len()
        .checked_sub(at)
        .ok_or_else(|| "the object is too short for a list".to_owned())
}

impl PatternObject {
    pub(super) fn read(object: &Object<'_>) -> Result<Self, String> {
        let count = size(word(object, asm_pattern::SEED_COUNT, "seed count")?)?;
        let room = room(object, asm_pattern::FIRST_SEED)? / WORD;
        if count == 0 || count > room {
            return Err(format!("the seed count {count} is not valid"));
        }
        let mut seeds = Vec::new();
        let mut distinct = BTreeSet::new();
        for index in 0..count {
            let seed = word(object, after(asm_pattern::FIRST_SEED, index, WORD)?, "seed")?;
            if !distinct.insert(seed) {
                return Err(format!("the seed {seed:#x} is listed twice"));
            }
            seeds.push(seed);
        }
        let base = after(asm_pattern::FIRST_SEED, count, WORD)?;
        let at = |offset: usize| after(base, 1, offset);
        Ok(Self {
            seeds,
            layout: word(object, at(layout::LAYOUT)?, "layout")?,
            counts: [
                word(object, at(layout::FIRST_COUNT)?, "first count")?,
                word(object, at(layout::SECOND_COUNT)?, "second count")?,
            ],
            steps: [
                real_at(object, at(layout::FIRST_STEP)?, "first step")?,
                real_at(object, at(layout::SECOND_STEP)?, "second step")?,
            ],
            seed_index: [
                word(object, at(layout::FIRST_SEED_INDEX)?, "first seed index")?,
                word(object, at(layout::SECOND_SEED_INDEX)?, "second seed index")?,
            ],
            end: at(layout::LEN)?,
        })
    }

    /// The placements of the members relative to the seed.
    fn placements(&self, object: &Object<'_>) -> Result<Vec<Transform>, String> {
        let units = size(word(object, self.end, "name length")?)?;
        let items_at = after(after(self.end, 1, WORD)?, units, CODE_UNIT)?;
        let items = size(word(object, items_at, "item count")?)?;
        let seeds_at = after(after(items_at, 1, WORD)?, items, NAMED_ITEM_LEN)?;
        let count_at = after(seeds_at, self.seeds.len(), stored::LEN)?;
        let count = size(word(object, count_at, "placement count")?)?;
        let first = after(count_at, 1, WORD)?;
        if count > room(object, first)? / stored::LEN {
            return Err("the placements do not fit in the object".to_owned());
        }
        let mut placements = Vec::new();
        for index in 0..count {
            let at = after(first, index, stored::LEN)?;
            placements.push(placement(
                object.bytes,
                after(at, 1, stored::ROTATION)?,
                after(at, 1, stored::TRANSLATION)?,
                after(at, 1, stored::UNIT)?,
            )?);
        }
        Ok(placements)
    }

    /// The circular layout that the stored placements state: member `k` is the
    /// seed turned `k` steps about one axis.
    pub(super) fn turns(&self, object: &Object<'_>) -> Result<Turns, String> {
        let [count, second_count] = self.counts;
        let step = self.steps[0];
        if second_count != 1 || self.seed_index[1] != 0 || self.seed_index[0] >= count {
            return Err("the counts do not state one circular run".to_owned());
        }
        let placements = self.placements(object)?;
        let [first, second, ..] = placements.as_slice() else {
            return Err("the pattern stores fewer than two placements".to_owned());
        };
        if placements.len() != size(count)? {
            return Err("the placements do not agree with the count".to_owned());
        }
        if !agrees(first, &Transform::identity()) || !turns_by(second, step) {
            return Err("the placements do not turn about an axis by the stored step".to_owned());
        }
        let mut expected = Transform::identity();
        for member in &placements {
            if !agrees(member, &expected) {
                return Err("the placements are not equal steps about one axis".to_owned());
            }
            expected = second
                .compose(expected)
                .map_err(|_| "a placement is not finite".to_owned())?;
        }
        let step = Angle::new(step).ok_or_else(|| "the step is not finite".to_owned())?;
        Ok(Turns {
            count,
            step,
            placements,
        })
    }
}

/// Whether two placements agree.
pub(super) fn agrees(left: &Transform, right: &Transform) -> bool {
    left.affine_rows()
        .iter()
        .zip(&right.affine_rows())
        .all(|(left, right)| {
            left.iter().zip(right).enumerate().all(|(column, (a, b))| {
                let limit = if column == 3 {
                    EPS_TRANSLATION_MM
                } else {
                    EPS_ROTATION
                };
                (a - b).abs() <= limit
            })
        })
}

/// Whether the rigid placement `turn` is a rotation by the angle `step`, in
/// either sense, about a fixed axis, with no translation along that axis.
fn turns_by(turn: &Transform, step: f64) -> bool {
    let rows = turn.affine_rows();
    let trace = rows[0][0] + rows[1][1] + rows[2][2];
    let cosine = step.cos();
    if 1.0 - cosine <= EPS_ROTATION || (trace - 2.0f64.mul_add(cosine, 1.0)).abs() > EPS_ROTATION {
        return false;
    }
    // `R` + `Rᵀ` = 2 cos `I` + 2 (1 - cos) `a aᵀ` for the unit axis `a`.
    (0..3).all(|i| {
        let along: f64 = (0..3)
            .map(|j| {
                let diagonal = if i == j { 2.0 * cosine } else { 0.0 };
                (rows[i][j] + rows[j][i] - diagonal) * rows[j][3]
            })
            .sum();
        (along / (2.0 * (1.0 - cosine))).abs() <= EPS_TRANSLATION_MM
    })
}
