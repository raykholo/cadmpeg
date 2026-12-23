// SPDX-License-Identifier: Apache-2.0
//! Synthetic lofted flange documents (`docs/formats/solidedge.md` §15.8).

use super::loft::{LOFT_CLASSES, LOFT_SET};
use super::{
    feature_with_groups, part_body, profile_group, put_words, slot_object, Member2d, ProfileFrame,
    Slot,
};

/// The first object of the parameter slots.
const SLOT_OBJECTS: u32 = 400;
/// Bytes of the slot area after the function name.
const AREA: usize = 300;

/// A document with one `JMLoftedFlangeAssocFunc` feature, object 10, that
/// stores the section count `count`. Section `k` is the group
/// `LOFT_SET + 10 * k`; `slots` are bytes after the name with their values.
pub(crate) fn lofted_flange_document(
    count: u32,
    sections: &[(ProfileFrame, Vec<Member2d>)],
    slots: &[(usize, Slot)],
) -> Vec<u8> {
    let mut body = part_body("JMLoftedFlangeAssocFunc");
    // `put_words` takes object offsets, which count the 8-byte frame.
    let end = body.len() + 8;
    body.resize(body.len() + AREA, 0);
    put_words(&mut body, end + 60, &[0x8000_0010, count, 0x8000_0000]);
    let mut extra = Vec::new();
    for (index, (frame, members)) in sections.iter().enumerate() {
        let step = 10 * u32::try_from(index).unwrap();
        put_words(&mut body, end + 72 + 20 * index, &[LOFT_SET + step + 1]);
        extra.extend(profile_group(
            LOFT_SET + step,
            frame,
            1,
            500 + step,
            members,
        ));
    }
    for (index, (after, slot)) in slots.iter().enumerate() {
        let id = SLOT_OBJECTS + u32::try_from(index).unwrap();
        if let Some(object) = slot_object(id, *slot) {
            put_words(&mut body, end + after, &[id]);
            extra.push(object);
        }
    }
    feature_with_groups(body, extra, &LOFT_CLASSES)
}
