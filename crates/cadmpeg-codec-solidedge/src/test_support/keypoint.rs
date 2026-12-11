// SPDX-License-Identifier: Apache-2.0
use super::{
    feature_with_streams, part_body_with_profile, profile_group, put_words, slot_object, Member2d,
    Object, ProfileFrame, Slot, EXTENT_CLASSES, EXTENT_SET,
};

pub(crate) fn keypoint_extent_document(side: f64, external: bool, point: [f64; 3]) -> Vec<u8> {
    let mut body = part_body_with_profile("JMProtrusionFunction", 72, EXTENT_SET + 1);
    let end = body.len() - 76;
    body.resize(end + 220, 0);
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
    for (after, id, value) in [(100, 400, 72.0), (128, 401, side)] {
        body[end + after..end + after + 4].copy_from_slice(&u32::to_le_bytes(id));
        extra.push(slot_object(id, Slot::Double(value)).unwrap());
    }
    body[end + 184..end + 188].copy_from_slice(&402_u32.to_le_bytes());
    let mut extent = vec![0; 204 - 8];
    put_words(&mut extent, 200, &[403]);
    extra.push(Object {
        id: 402,
        form: 17,
        flags: 0,
        body: extent,
    });
    let mut vertex = vec![0; 40];
    vertex[..16].copy_from_slice(&[
        0x72, 0xc7, 0xd4, 0x1d, 0x15, 0x3a, 0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41,
        0x02,
    ]);
    for (index, value) in point.into_iter().enumerate() {
        vertex[16 + index * 8..24 + index * 8].copy_from_slice(&value.to_le_bytes());
    }
    extra.push(Object {
        id: 403,
        form: if external { 19 } else { 18 },
        flags: 0,
        body: vertex,
    });
    feature_with_streams(body, extra, &EXTENT_CLASSES, &[])
}
