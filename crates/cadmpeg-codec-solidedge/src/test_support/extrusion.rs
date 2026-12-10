// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::{
    feature_with_streams, part_body, profile_group, slot_object, Member2d, Object, ProfileFrame,
    Slot, Slots, EXTENT_CLASSES, EXTENT_SET, SLOT_OBJECT,
};

pub(crate) fn document(
    function: &str,
    profiles: &[(&ProfileFrame, &[Member2d])],
    slots: Slots,
    streams: &[(&str, Vec<u8>)],
) -> Vec<u8> {
    extent_profiles_and_limits(function, profiles, slots, streams, None)
}

pub(crate) fn plane_limited_document(
    frame: &ProfileFrame,
    members: &[Member2d],
    start: [f64; 3],
    end: [f64; 3],
) -> Vec<u8> {
    extent_profiles_and_limits(
        "JMProtrusionFunction",
        &[(frame, members)],
        Slots {
            kind: Slot::Double(15.0),
            side: Slot::Empty,
            third: Slot::Empty,
            angle: Slot::Empty,
        },
        &[],
        Some((start, end)),
    )
}

fn extent_profiles_and_limits(
    function: &str,
    profiles: &[(&ProfileFrame, &[Member2d])],
    slots: Slots,
    streams: &[(&str, Vec<u8>)],
    limits: Option<([f64; 3], [f64; 3])>,
) -> Vec<u8> {
    let mut body = part_body(function);
    let end = body.len();
    let shift = 20 * profiles.len().saturating_sub(1);
    body.resize(end + if limits.is_some() { 300 } else { 220 } + shift, 0);
    body[end + 60..end + 64].copy_from_slice(&0x80000010_u32.to_le_bytes());
    body[end + 64..end + 68].copy_from_slice(&u32::try_from(profiles.len()).unwrap().to_le_bytes());
    body[end + 68..end + 72].copy_from_slice(&0x80000000_u32.to_le_bytes());
    let mut extra = Vec::new();
    for (i, (frame, members)) in profiles.iter().enumerate() {
        let set = EXTENT_SET + u32::try_from(i).unwrap() * 1000;
        let at = end + 72 + 20 * i;
        body[at..at + 4].copy_from_slice(&(set + 1).to_le_bytes());
        extra.extend(profile_group(set, frame, 1, set + 100, members));
    }
    let table = [
        (100, slots.kind),
        (128, slots.side),
        (184, slots.third),
        (212, slots.angle),
    ];
    for (index, (after, slot)) in table.into_iter().enumerate() {
        let id = SLOT_OBJECT + u32::try_from(index).unwrap();
        if let Some(object) = slot_object(id, slot) {
            let at = end + after + shift;
            body[at..at + 4].copy_from_slice(&id.to_le_bytes());
            extra.push(object);
        }
    }
    if let Some((start, finish)) = limits {
        for (id, after, point) in [(450_u32, 268, start), (451, 296, finish)] {
            body[end + after + shift..end + after + shift + 4].copy_from_slice(&id.to_le_bytes());
            let mut plane = vec![0; 53];
            for (offset, values) in [(5, point), (29, profiles[0].0.normal)] {
                for (i, value) in values.iter().enumerate() {
                    plane[offset + i * 8..offset + (i + 1) * 8]
                        .copy_from_slice(&value.to_le_bytes());
                }
            }
            extra.push(Object {
                id,
                form: 0,
                flags: 0,
                body: plane,
            });
        }
    }
    feature_with_streams(body, extra, &EXTENT_CLASSES, streams)
}
