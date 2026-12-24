// SPDX-License-Identifier: Apache-2.0
//! Keyed `feat_defs_911` entries: the placement frame, the placement
//! instructions and the transforms that `FeatDefs` stores for each hole.

use std::collections::BTreeSet;
use std::ops::Range;

use cadmpeg_core::bytes::{find, find_from};

use crate::psb::{self, complete_compact_int, reference_id, token, Cursor};
use crate::scalar::be_f64;

const ARRAY: &[u8] = b"\xe0\x00feat_defs_911\0";
const NEXT_ARRAY: &[u8] = b"\xe0\x00feat_defs_";
/// The array state between the array name and its count.
const ARRAY_STATE: &[u8] = &[0xf2];
/// The class of the entry elements.
const ENTRY_CLASS: u32 = 3;
/// The fields between the key of an entry and its placement frame.
const ENTRY_HEAD: &[u8] = &[0xf6, 0x02, 0xe1, 0xe3];
/// The null `own_ref_id` and the zero `orient` that follow the frame.
const FRAME_END: &[u8] = &[0xf6, 0x00];
/// The array header bytes between the array class and the member class.
const ARRAY_BODY: &[u8] = &[token::ARRAY_CLOSE, token::COMPOUND_CLOSE];

/// What an identifier lane of an instruction holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Operand {
    Null,
    Id(u32),
    /// A reserved value behind `f5`. No record states what it selects.
    Reserved,
}

/// One placement instruction of a hole.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct HoleInstruction {
    pub(crate) kind: u32,
    /// The stored value. `None` states a constant whose value is not read.
    pub(crate) value: Option<f64>,
    pub(crate) dimension: Operand,
    pub(crate) reference: Operand,
    pub(crate) geometry: [Operand; 2],
}

/// Three axes and an origin.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct HoleFrame {
    pub(crate) axes: [[f64; 3]; 3],
    pub(crate) origin: [f64; 3],
}

/// One transform of a hole and the entity it belongs to; zero names none.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct HoleTransform {
    pub(crate) kind: u32,
    pub(crate) entity_id: u32,
    pub(crate) frame: HoleFrame,
}

/// The keyed definition entry of one hole.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct HoleEntry {
    pub(crate) feature_id: u32,
    /// The bytes of the entry, from its opener to the next one, in the file.
    pub(crate) range: Range<usize>,
    pub(crate) frame: HoleFrame,
    pub(crate) instructions: Vec<HoleInstruction>,
    pub(crate) transforms: Vec<HoleTransform>,
}

impl HoleEntry {
    /// The only instruction of `kind`.
    pub(crate) fn instruction(&self, kind: u32) -> Option<&HoleInstruction> {
        let mut rows = self.instructions.iter().filter(|row| row.kind == kind);
        let row = rows.next()?;
        rows.next().is_none().then_some(row)
    }

    /// The only transform of `kind` that belongs to `entity_id`.
    pub(crate) fn transform(&self, kind: u32, entity_id: u32) -> Option<&HoleTransform> {
        let mut rows = self
            .transforms
            .iter()
            .filter(|row| row.kind == kind && row.entity_id == entity_id);
        let row = rows.next()?;
        rows.next().is_none().then_some(row)
    }
}

/// One scalar of the instruction and transform lanes. `Some((None, _))` is a
/// constant whose value is not read. This lane gives `0f`, `10` and `2d` other
/// values than the surface parameter lane does.
fn scalar(data: &[u8], offset: usize) -> Option<(Option<f64>, usize)> {
    let next = offset.checked_add(1)?;
    let constant = |value| Some((value, next));
    match *data.get(offset)? {
        0x18 => constant(Some(0.0)),
        0x0f => constant(Some(1.0)),
        0x10 => constant(Some(-1.0)),
        0x0d => constant(None),
        0x2f | 0x48 => {
            psb::short_form_float(data, offset).map(|(value, next)| (Some(value), next))
        }
        0x2d => {
            let end = offset.checked_add(8)?;
            let mut bytes = <[u8; 8]>::try_from(data.get(offset..end)?).ok()?;
            bytes[0] = 0x40;
            let value = be_f64(bytes);
            value.is_finite().then_some((Some(value), end))
        }
        _ => None,
    }
}

/// How many times a repeat token states the preceding value again.
fn repeats(byte: u8) -> Option<usize> {
    match byte {
        0xe4 => Some(1),
        0xe5 => Some(2),
        0xe6 => Some(3),
        _ => None,
    }
}

/// `N` values, each stored or repeated, that end exactly on a token.
fn lane<const N: usize, T: Copy>(
    data: &[u8],
    mut offset: usize,
    empty: T,
    value: impl Fn(&[u8], usize) -> Option<(T, usize)>,
) -> Option<([T; N], usize)> {
    let mut values = [empty; N];
    let mut slot = 0usize;
    while slot < N {
        if let Some(count) = data.get(offset).copied().and_then(repeats) {
            let previous = *values.get(slot.checked_sub(1)?)?;
            let next = slot.checked_add(count)?;
            values.get_mut(slot..next)?.fill(previous);
            slot = next;
            offset = offset.checked_add(1)?;
        } else {
            let (stored, next) = value(data, offset)?;
            *values.get_mut(slot)? = stored;
            slot = slot.checked_add(1)?;
            offset = next;
        }
    }
    Some((values, offset))
}

fn frame(data: &[u8], offset: usize) -> Option<(HoleFrame, usize)> {
    let known = |data: &[u8], offset| {
        let (value, next) = scalar(data, offset)?;
        Some((value?, next))
    };
    let (slots, end) = lane::<12, f64>(data, offset, 0.0, known)?;
    let [x, y, z, origin] = crate::vecmath::local_system_lanes(slots);
    Some((
        HoleFrame {
            axes: [x, y, z],
            origin,
        },
        end,
    ))
}

fn operand(data: &[u8], offset: usize) -> Option<(Operand, usize)> {
    let after = offset.checked_add(1)?;
    match *data.get(offset)? {
        0xf6 => Some((Operand::Null, after)),
        0xf5 => complete_compact_int(data, after).map(|(_, next)| (Operand::Reserved, next)),
        _ => complete_compact_int(data, offset).map(|(id, next)| (Operand::Id(id), next)),
    }
}

/// `f8 <count> f7 <class> fb e3 f7 <member class>`: the count and the class.
fn array_header(cursor: &mut Cursor<'_>) -> Option<(u32, u32)> {
    let class = |data: &[u8], offset| reference_id(data, offset).ok();
    cursor.take_slice_if(&[token::ARRAY_OPEN]).then_some(())?;
    let count = cursor.take_with(complete_compact_int)?;
    cursor.take_slice_if(&[token::ENTITY_REF]).then_some(())?;
    let array_class = cursor.take_with(class)?;
    cursor.take_slice_if(ARRAY_BODY).then_some(())?;
    cursor.take_slice_if(&[token::ENTITY_REF]).then_some(())?;
    cursor.take_with(class)?;
    Some((count, array_class))
}

/// One instruction up to the class of its `plin_info` array, and that class.
fn instruction(data: &[u8], offset: usize) -> Option<(HoleInstruction, u32, usize)> {
    let mut cursor = Cursor::at(data, offset);
    let kind = cursor.take_with(complete_compact_int)?;
    let value = cursor.take_with(scalar)?;
    let dimension = cursor.take_with(operand)?;
    let reference = cursor.take_with(operand)?;
    let geometry = [cursor.take_with(operand)?, cursor.take_with(operand)?];
    let ([_, _], next) = lane::<2, u32>(data, cursor.pos(), 0, complete_compact_int)?;
    let ([_, _, _, _], next) = lane::<4, u32>(data, next, 0, complete_compact_int)?;
    let mut cursor = Cursor::at(data, next);
    let (_, class) = array_header(&mut cursor)?;
    Some((
        HoleInstruction {
            kind,
            value,
            dimension,
            reference,
            geometry,
        },
        class,
        cursor.pos(),
    ))
}

/// The declared number of instructions. The first one starts at `start`; each
/// later one starts after a compound close and has the same `plin_info` class.
fn instructions(data: &[u8], start: usize, count: usize) -> Option<Vec<HoleInstruction>> {
    let (first, class, mut offset) = instruction(data, start)?;
    let mut rows = vec![first];
    while offset < data.len() {
        let next = offset.checked_add(1)?;
        let row = (data.get(offset) == Some(&token::COMPOUND_CLOSE))
            .then(|| instruction(data, next))
            .flatten()
            .filter(|(_, found, _)| *found == class);
        offset = match row {
            Some((row, _, end)) => {
                (rows.len() < count).then_some(())?;
                rows.push(row);
                end
            }
            None => next,
        };
    }
    (rows.len() == count).then_some(rows)
}

/// The transform array that starts at `offset`, `f2 f7 <class>` and then an
/// array header of that class, up to the `f2 f7` that closes it.
fn transforms(data: &[u8], offset: usize) -> Option<Vec<HoleTransform>> {
    const EDGE: &[u8] = &[0xf2, token::ENTITY_REF];
    const REPEATED_CLASS: &[u8] = &[0xf1, token::ENTITY_REF];
    let class = |data: &[u8], offset| reference_id(data, offset).ok();
    let mut cursor = Cursor::at(data, offset);
    cursor.take_slice_if(EDGE).then_some(())?;
    let opened = cursor.take_with(class)?;
    let (count, array_class) = array_header(&mut cursor)?;
    (opened == array_class && count > 0).then_some(())?;
    let mut rows = Vec::new();
    for ordinal in 0..count {
        if ordinal > 0 {
            if cursor.take_slice_if(REPEATED_CLASS) {
                (cursor.take_with(class)? == array_class).then_some(())?;
            }
            cursor
                .take_slice_if(&[token::COMPOUND_CLOSE])
                .then_some(())?;
        }
        let kind = cursor.take_with(complete_compact_int)?;
        (cursor.take_with(operand)? == Operand::Null).then_some(())?;
        rows.push(HoleTransform {
            kind,
            entity_id: cursor.take_with(complete_compact_int)?,
            frame: cursor.take_with(frame)?,
        });
    }
    cursor.take_slice_if(EDGE).then_some(rows)
}

/// The key of an entry whose key starts at `offset`, and the end of its head.
fn entry_head(data: &[u8], offset: usize) -> Option<(u32, usize)> {
    let mut cursor = Cursor::at(data, offset);
    let key = cursor.take_with(complete_compact_int)?;
    cursor
        .take_slice_if(ENTRY_HEAD)
        .then_some((key, cursor.pos()))
}

/// The entry whose bytes are `range` of `data` and whose head ends at `body`.
fn entry(data: &[u8], feature_id: u32, range: Range<usize>, body: usize) -> Option<HoleEntry> {
    let data = data.get(..range.end)?;
    let mut cursor = Cursor::at(data, body);
    let frame = cursor.take_with(frame)?;
    cursor.take_slice_if(FRAME_END).then_some(())?;
    let (count, _) = array_header(&mut cursor)?;
    let start = cursor.pos();
    // Exactly one place holds a complete transform array.
    let mut arrays = (start..data.len())
        .filter_map(|offset| transforms(data, offset).map(|transforms| (offset, transforms)));
    let (end, transforms) = arrays.next()?;
    arrays.next().is_none().then_some(())?;
    Some(HoleEntry {
        feature_id,
        range,
        frame,
        instructions: instructions(data.get(..end)?, start, usize::try_from(count).ok()?)?,
        transforms,
    })
}

/// The hole entries of one `FeatDefs` payload that starts at `base` in the
/// file. The array occurs once, and its declared count of entries has distinct
/// keys; each entry is complete. Any other form reads no entry.
pub(crate) fn hole_entries(payload: &[u8], base: usize) -> Vec<HoleEntry> {
    read(payload, base).unwrap_or_default()
}

fn read(payload: &[u8], base: usize) -> Option<Vec<HoleEntry>> {
    let array = find(payload, ARRAY)?;
    let after_name = array.checked_add(ARRAY.len())?;
    find_from(payload, ARRAY, after_name)
        .is_none()
        .then_some(())?;
    let end = find_from(payload, NEXT_ARRAY, after_name).unwrap_or(payload.len());
    let data = payload.get(..end)?;
    let mut cursor = Cursor::at(data, after_name);
    cursor.take_slice_if(ARRAY_STATE).then_some(())?;
    cursor.take_slice_if(&[token::ARRAY_OPEN]).then_some(())?;
    let count = usize::try_from(cursor.take_with(complete_compact_int)?).ok()?;
    cursor.take_slice_if(&[token::ENTITY_REF]).then_some(())?;
    cursor.take_with(|data, offset| reference_id(data, offset).ok())?;
    cursor.take_slice_if(ARRAY_BODY).then_some(())?;
    cursor.take_slice_if(&[token::ENTITY_REF]).then_some(())?;
    let member = cursor.take_with(|data, offset| reference_id(data, offset).ok())?;
    (member == ENTRY_CLASS).then_some(())?;

    let first = cursor.pos();
    let (key, body) = entry_head(data, first)?;
    let mut heads = vec![(first, key, body)];
    for offset in body..data.len() {
        if data.get(offset) != Some(&token::COMPOUND_CLOSE) {
            continue;
        }
        if let Some((key, body)) = entry_head(data, offset.checked_add(1)?) {
            (heads.len() < count).then_some(())?;
            heads.push((offset, key, body));
        }
    }
    let keys = heads.iter().map(|(_, key, _)| key).collect::<BTreeSet<_>>();
    (heads.len() == count && keys.len() == count).then_some(())?;

    let ends = heads
        .iter()
        .skip(1)
        .map(|(start, _, _)| *start)
        .chain(std::iter::once(data.len()));
    heads
        .iter()
        .zip(ends)
        .map(|(&(start, key, body), end)| {
            let mut entry = entry(data, key, start..end, body)?;
            entry.range = base.checked_add(start)?..base.checked_add(end)?;
            Some(entry)
        })
        .collect()
}

#[cfg(test)]
mod tests;
