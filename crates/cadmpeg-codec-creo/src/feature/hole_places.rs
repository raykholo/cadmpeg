// SPDX-License-Identifier: Apache-2.0
//! Placement from keyed class-911 definition entries.

use std::collections::BTreeSet;

use cadmpeg_core::bytes::{find, find_from};
use cadmpeg_core::decode::View;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{FinitePoint3, NonzeroVector3};

use crate::psb::{array_header, compact, consume_if, expect, framing, skip_class_ref};
use crate::scalar::frame_scalar;
use crate::vecmath::{add, dot, local_system_columns, points_agree_within, scale, sub};

const ARRAY: &[u8] = b"\xe0\x00feat_defs_911\0";
const NEXT_ARRAY: &[u8] = b"\xe0\x00feat_defs_";
const EPS_FRAME: f64 = 1.0e-9;

const START_FACE: u32 = 5;
const START_PLANE: u32 = 26;
const MIRROR_PLANE: u32 = 98;
const REFERENCE_FRAME: u32 = 29;
/// The placement frame of the hole that a pattern repeats.
const PATTERN_LEADER: u32 = 12;
const PATTERN_COPY: u32 = 20;

/// The geometry identifier that a hole starts on.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum HoleStart {
    Face(u32),
    DatumPlane(u32),
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct HolePlace {
    pub(crate) feature_id: u32,
    pub(crate) position: FinitePoint3,
    pub(crate) direction: NonzeroVector3,
    pub(crate) start: Option<HoleStart>,
    /// The entry names a start that its transforms do not confirm.
    pub(crate) start_unconfirmed: bool,
}

fn scalar(view: &mut View<'_>) -> Option<f64> {
    let head = view.u8()?;
    frame_scalar(head, view)
}

fn slots<const N: usize, T: Copy>(
    view: &mut View<'_>,
    empty: T,
    read: fn(&mut View<'_>) -> Option<T>,
) -> Option<[T; N]> {
    let mut values = [empty; N];
    let mut slot = 0usize;
    while slot < N {
        if let Some((count, _)) = crate::psb::repeat_run(view.unread(), 0, |_, _| None) {
            view.skip(1)?;
            let previous = *values.get(slot.checked_sub(1)?)?;
            let end = slot.checked_add(count)?;
            values.get_mut(slot..end)?.fill(previous);
            slot = end;
        } else {
            *values.get_mut(slot)? = read(view)?;
            slot = slot.checked_add(1)?;
        }
    }
    Some(values)
}

fn head(view: &mut View<'_>) -> Option<u32> {
    let key = compact(view)?;
    expect(view, &[0xf6, 0x02])?;
    if view.unread().first() == Some(&0xe3) {
        view.skip(1)?;
        skip_class_ref(view, compact)?;
        for _ in 0..3 {
            compact(view)?;
        }
    }
    expect(view, &[0xe1])?;
    skip_class_ref(view, compact)?;
    expect(view, &[0xe3])?;
    Some(key)
}

/// An entity identifier, or nothing for a null or a reserved one.
#[derive(Clone, Copy)]
struct Identifier(Option<u32>);

fn operand(view: &mut View<'_>) -> Option<Identifier> {
    Some(Identifier(match view.unread().first()? {
        0xf6 => {
            view.skip(1)?;
            None
        }
        0xf5 => {
            view.skip(1)?;
            compact(view)?;
            None
        }
        _ => Some(compact(view)?),
    }))
}

struct Instruction {
    kind: u32,
    value: f64,
    geometry: Identifier,
    class: Option<u32>,
    end: usize,
}

fn instruction(view: &mut View<'_>, attributes: usize) -> Option<Instruction> {
    let kind = compact(view)?;
    let value = match view.unread().first()? {
        0x0d => {
            view.skip(1)?;
            0.25
        }
        0x0e => {
            view.skip(1)?;
            0.5
        }
        _ => scalar(view)?,
    };
    operand(view)?;
    operand(view)?;
    let geometry = operand(view)?;
    operand(view)?;
    slots::<2, _>(view, Identifier(None), operand)?;
    match attributes {
        3 => {
            slots::<3, _>(view, 0, compact)?;
        }
        4 => {
            slots::<4, _>(view, 0, compact)?;
        }
        _ => return None,
    }
    let class = if view.unread().first() == Some(&0xf6) {
        view.skip(1)?;
        None
    } else {
        let header = array_header(view, compact).ok()?;
        expect(view, &[0xe3])?;
        skip_class_ref(view, compact)?;
        Some(header.class)
    };
    Some(Instruction {
        kind,
        value,
        geometry,
        class,
        end: view.position(),
    })
}

/// The one transform array of an entry: where it starts, how many transforms it
/// declares, and where the first one starts.
struct TransformArray {
    start: usize,
    count: usize,
    body: usize,
}

fn transform_array(data: &[u8]) -> Option<TransformArray> {
    let arrays = (0..data.len()).filter_map(|start| {
        let mut view = View::over_retained(data);
        view.seek(start)?;
        expect(&mut view, &[0xf2, 0xf7])?;
        let class = compact(&mut view)?;
        let array = array_header(&mut view, compact).ok()?;
        let count = array.count.get();
        (array.class == class && count > 0).then_some(())?;
        expect(&mut view, &[0xe3])?;
        Some(TransformArray {
            start,
            count,
            body: view.position(),
        })
    });
    cadmpeg_core::decode::exactly_one(arrays)
}

struct Transform {
    kind: u32,
    entity: Identifier,
    slots: [f64; 12],
}

fn transforms(data: &[u8], array: &TransformArray) -> Option<Vec<Transform>> {
    let mut view = View::over_retained(data);
    view.seek(array.body)?;
    let mut read = Vec::new();
    while read.len() < array.count {
        if !read.is_empty() {
            framing(&mut view)?;
            skip_class_ref(&mut view, compact)?;
            expect(&mut view, &[0xe3])?;
        }
        skip_class_ref(&mut view, compact)?;
        let kind = compact(&mut view)?;
        operand(&mut view)?;
        read.push(Transform {
            kind,
            entity: operand(&mut view)?,
            slots: slots(&mut view, 0.0, scalar)?,
        });
    }
    Some(read)
}

/// Whether the plane of a stored frame holds `position` and is normal to
/// `direction`.
fn starts_on(frame: &Transform, position: [f64; 3], direction: [f64; 3]) -> bool {
    let [_, _, normal, origin] = local_system_columns(frame.slots);
    let close = |value: f64| (value - 1.0).abs() <= EPS_FRAME;
    let height = dot(sub(position, origin), normal);
    close(dot(normal, normal))
        && close(dot(normal, direction).abs())
        && points_agree_within(position, sub(position, scale(normal, height)), EPS_FRAME)
}

/// The geometry that the one start instruction names.
fn named_start(instructions: &[Instruction]) -> Option<HoleStart> {
    let named = cadmpeg_core::decode::exactly_one(
        instructions
            .iter()
            .filter(|row| matches!(row.kind, START_FACE | START_PLANE)),
    )?;
    (named.value == 0.0).then_some(())?;
    let id = named.geometry.0?;
    Some(if named.kind == START_PLANE {
        HoleStart::DatumPlane(id)
    } else {
        HoleStart::Face(id)
    })
}

/// The start point and the unit drilling direction that a placement frame gives.
type Placed = ([f64; 3], [f64; 3]);

/// Whether the transforms confirm the named start. A stored frame of that
/// geometry decides. A datum plane and a mirrored hole need one. A pattern copy
/// names the face of its leader: without a frame, it must start in the plane
/// through the start of the leader, normal to the same drilling direction.
fn start_confirmed(
    start: HoleStart,
    instructions: &[Instruction],
    transforms: &[Transform],
    (position, direction): Placed,
    place: impl Fn([f64; 12]) -> Option<Placed>,
) -> bool {
    let (id, plane) = match start {
        HoleStart::Face(id) => (id, false),
        HoleStart::DatumPlane(id) => (id, true),
    };
    let mut frames = transforms
        .iter()
        .filter(|frame| frame.kind == REFERENCE_FRAME && frame.entity.0 == Some(id))
        .peekable();
    if frames.peek().is_some() {
        return frames.all(|frame| starts_on(frame, position, direction));
    }
    if plane || instructions.iter().any(|row| row.kind == MIRROR_PLANE) {
        return false;
    }
    if transforms.iter().all(|row| row.kind != PATTERN_COPY) {
        return true;
    }
    cadmpeg_core::decode::exactly_one(transforms.iter().filter(|row| row.kind == PATTERN_LEADER))
        .and_then(|leader| place(leader.slots))
        .is_some_and(|(start, drilled)| {
            let shift = dot(sub(position, start), direction);
            (dot(direction, drilled) - 1.0).abs() <= EPS_FRAME
                && points_agree_within(position, sub(position, scale(direction, shift)), EPS_FRAME)
        })
}

/// The axes and the origin of a placement frame with orthonormal axes.
fn rigid(frame: [f64; 12]) -> Option<[[f64; 3]; 4]> {
    let [x, y, z, origin] = local_system_columns(frame);
    let close = |value: f64, target: f64| (value - target).abs() <= EPS_FRAME;
    ([x, y, z]
        .into_iter()
        .all(|axis| close(dot(axis, axis), 1.0))
        && close(dot(x, y), 0.0)
        && close(dot(x, z), 0.0)
        && close(dot(y, z), 0.0))
    .then_some([x, y, z, origin])
}

fn placement(data: &[u8], key: u32) -> Option<HolePlace> {
    let mut view = View::over_retained(data);
    let frame = slots::<12, _>(&mut view, 0.0, scalar)?;
    expect(&mut view, &[0xf6, 0x00])?;
    skip_class_ref(&mut view, compact)?;
    let header = array_header(&mut view, compact).ok()?;
    expect(&mut view, &[0xe3])?;
    skip_class_ref(&mut view, compact)?;
    let first = view.position();
    let array = transform_array(view.unread())?;
    let frames = transforms(view.unread(), &array);
    let end = first.checked_add(array.start)?;
    let before = data.get(..end)?;
    let mut values = [None; 3];
    let mut instructions = Vec::new();
    let mut class = None;
    let attributes = if header.count.get() == 0 {
        4
    } else {
        [4, 3].into_iter().find(|attributes| {
            let mut view = View::over_retained(before);
            view.seek(first)
                .and_then(|()| instruction(&mut view, *attributes))
                .is_some()
        })?
    };
    let mut offset = first;
    while offset < end {
        let mut row_view = View::over_retained(before);
        row_view.seek(offset)?;
        let row = instruction(&mut row_view, attributes)
            .filter(|row| row.class.is_none() || class.is_none() || row.class == class);
        if let Some(row) = row {
            (instructions.len() < header.count.get()).then_some(())?;
            class = class.or(row.class);
            let slot = match row.kind {
                5104 => Some(0),
                5528 => Some(1),
                5538 => Some(2),
                _ => None,
            };
            if let Some(slot) = slot {
                let value = values.get_mut(slot)?;
                value.is_none().then_some(())?;
                *value = Some(row.value);
            }
            offset = row.end;
            instructions.push(row);
        } else if offset == first {
            return None;
        } else {
            offset = offset.checked_add(1)?;
        }
        while offset < end && before.get(offset.checked_sub(1)?) != Some(&0xe3) {
            offset = offset.checked_add(1)?;
        }
    }
    (instructions.len() == header.count.get()).then_some(())?;
    let [diameter, point, length] = values;
    let place = |frame| -> Option<Placed> {
        let [x, y, z, origin] = rigid(frame)?;
        if let Some(length) = length {
            (length > 0.0).then_some(())?;
            let end = if point.is_some() {
                let diameter = diameter.filter(|diameter| *diameter > 0.0)?;
                sub(origin, scale(x, diameter / 2.0))
            } else {
                origin
            };
            Some((add(end, scale(y, length)), scale(y, -1.0)))
        } else {
            point.is_none().then_some((origin, z))
        }
    };
    let placed = place(frame)?;
    let named = named_start(&instructions);
    let start = named.filter(|start| {
        frames
            .as_deref()
            .is_some_and(|frames| start_confirmed(*start, &instructions, frames, placed, place))
    });
    let (position, direction) = placed;
    Some(HolePlace {
        feature_id: key,
        position: FinitePoint3::new(Point3::from(position))?,
        direction: NonzeroVector3::new(Vector3::from(direction))?,
        start,
        start_unconfirmed: named.is_some() && start.is_none(),
    })
}

pub(crate) fn hole_places(payload: &[u8]) -> Vec<HolePlace> {
    read_array(payload).unwrap_or_default()
}

fn read_array(payload: &[u8]) -> Option<Vec<HolePlace>> {
    let array = find(payload, ARRAY)?;
    let start = array.checked_add(ARRAY.len())?;
    find_from(payload, ARRAY, start).is_none().then_some(())?;
    let end = find_from(payload, NEXT_ARRAY, start).unwrap_or(payload.len());
    let data = payload.get(..end)?;
    let mut view = View::over_retained(data);
    view.seek(start)?;
    if view.unread().first() == Some(&0xf4) {
        view.skip(1)?;
        compact(&mut view)?;
    } else {
        consume_if(&mut view, 0xf2)?;
    }
    let header = array_header(&mut view, compact).ok()?;
    expect(&mut view, &[0xe3, 0xf7, 0x03])?;
    let key = head(&mut view)?;
    let mut heads = vec![(key, view.position(), view.position())];
    for offset in view.position()..data.len() {
        if data.get(offset) != Some(&0xe3) {
            continue;
        }
        let mut candidate = View::over_retained(data);
        candidate.seek(offset.checked_add(1)?)?;
        if let Some(key) = head(&mut candidate) {
            (heads.len() < header.count.get()).then_some(())?;
            heads.push((key, offset, candidate.position()));
        }
    }
    let keys = heads
        .iter()
        .map(|(key, _, _)| *key)
        .collect::<BTreeSet<_>>();
    (heads.len() == header.count.get() && keys.len() == header.count.get()).then_some(())?;
    let ends = heads
        .iter()
        .skip(1)
        .map(|(_, start, _)| *start)
        .chain(std::iter::once(end));
    Some(
        heads
            .iter()
            .zip(ends)
            .filter_map(|((key, _, body), end)| placement(data.get(*body..end)?, *key))
            .collect(),
    )
}

#[cfg(test)]
mod tests;
