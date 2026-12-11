// SPDX-License-Identifier: Apache-2.0
use super::{
    feature_with_streams, part_body_with_profile, profile_group, slot_object, Member2d, Object,
    ProfileFrame, Slot, EXTENT_CLASSES, EXTENT_SET,
};

/// An extrude with ordered plane references in its kind-15 slots.
pub(crate) fn from_to_extent_document(
    side: f64,
    proxy: bool,
    geometry: bool,
    points: &[[f64; 3]],
) -> Vec<u8> {
    let mut body = part_body_with_profile("JMProtrusionFunction", 72, EXTENT_SET + 1);
    let end = body.len() - 76;
    body.resize(end + 300, 0);
    let mut extra = profile_group(
        EXTENT_SET,
        &ProfileFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            x_axis: [1.0, 0.0, 0.0],
        },
        1,
        200,
        &[Member2d::Line([0.0, 0.0, 0.01, 0.0])],
    );
    for (after, id, value) in [(100, 400, 15.0), (128, 401, side)] {
        body[end + after..end + after + 4].copy_from_slice(&u32::to_le_bytes(id));
        extra.push(slot_object(id, Slot::Double(value)).unwrap());
    }
    for (index, point) in points.iter().enumerate() {
        let id = 402 + index as u32;
        let after = if proxy {
            240 + 28 * index
        } else {
            268 + 28 * index
        };
        body[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
        let is_proxy = proxy && index == 0;
        if is_proxy && !geometry {
            extra.push(Object {
                id,
                form: 18,
                flags: 0,
                body: vec![0; 24],
            });
            continue;
        }
        let (mut bytes, at) = if is_proxy {
            let mut bytes = vec![0; 16 + 73];
            bytes[..16].copy_from_slice(&[
                0x76, 0xe3, 0xfe, 0x7c, 0x16, 0x3a, 0xce, 0x11, 0x9a, 0x5e, 0x08, 0, 0x36, 0x9b,
                0x41, 0x02,
            ]);
            bytes[16] = 14;
            (bytes, 17)
        } else {
            (vec![0; 61 - 8], 13 - 8)
        };
        for (i, value) in point.iter().chain([0.0, 0.0, 1.0].iter()).enumerate() {
            bytes[at + 8 * i..at + 8 * (i + 1)].copy_from_slice(&value.to_le_bytes());
        }
        if is_proxy {
            bytes[at + 48..at + 56].copy_from_slice(&1.0_f64.to_le_bytes());
        }
        extra.push(Object {
            id,
            form: if is_proxy { 18 } else { 0 },
            flags: 0,
            body: bytes,
        });
    }
    feature_with_streams(body, extra, &EXTENT_CLASSES, &[])
}
