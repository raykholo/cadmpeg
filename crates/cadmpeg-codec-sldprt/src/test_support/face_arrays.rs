// SPDX-License-Identifier: Apache-2.0
//! Lanes whose extrusion stores its profile in a `moOrderedFaceArray_c`
//! object (`sldprt.md`, Extrusion feature objects).

use super::hops::EdgeLane;
use crate::layout::identity_reference_header::MARKER_VALUE;

/// The class whose first object declares `moFR_c` in place.
pub(crate) const SIDE: &str = "moFromSktEntSurfIdRep_c";
/// The class tag of [`SIDE`]. A class and its first object each take one map
/// index, so `moFR_c` and `moExtObject_c` take the next two class tags at a
/// distance of two.
pub(crate) const SIDE_TAG: u16 = 0x8325;
const RECORD_TAG: u16 = SIDE_TAG + 2;
const DOCUMENT_TAG: u16 = RECORD_TAG + 2;
const REPEATED_DOCUMENT: u16 = 0x038b;
const VERSION: u32 = 10_000;

/// A face array: the count it states, and its one written entry.
#[derive(Clone, Copy)]
pub(crate) struct Array {
    pub(crate) count: u16,
    /// The hop count that the entry's vector states. Six are written.
    pub(crate) hops: u32,
    pub(crate) hop_tag: u16,
    pub(crate) document_tag: u16,
    /// The bytes after the document's configuration name.
    pub(crate) document_tail: usize,
    pub(crate) producer: u32,
    pub(crate) stamp: u32,
    pub(crate) local: u32,
}

impl Default for Array {
    fn default() -> Self {
        Self {
            count: 1,
            hops: 6,
            hop_tag: SIDE_TAG,
            document_tag: DOCUMENT_TAG,
            document_tail: 12,
            producer: 8,
            stamp: 100,
            local: 4,
        }
    }
}

/// The first word of the first object of [`SIDE`] in [`declare_hop_classes`]:
/// a back-reference.
pub(crate) const OPENING: u16 = 0x0323;

/// Write the first object of [`SIDE`], which declares `moFR_c` and
/// `moExtObject_c` in place.
pub(crate) fn declare_hop_classes(lane: &mut EdgeLane) {
    declare_hop_classes_after(lane, OPENING);
}

/// [`declare_hop_classes`], whose first object opens with the word `opening`.
pub(crate) fn declare_hop_classes_after(lane: &mut EdgeLane, opening: u16) {
    lane.declare(SIDE).append_bytes(&opening.to_le_bytes());
    lane.declare("moFR_c").declare("moExtObject_c");
    lane.append_bytes(&[0; 40]);
}

/// Write a start object of type `0` and return the offset of the profile
/// pointer after it.
pub(crate) fn start(lane: &mut EdgeLane) -> usize {
    lane.declare("moFromEndSpec_c").append_bytes(&[0; 24]);
    lane.stream_len()
}

pub(crate) fn write(lane: &mut EdgeLane, array: Array) {
    lane.declare("moOrderedFaceArray_c")
        .append_bytes(&array.count.to_le_bytes());
    lane.declare("moSingleFaceRef_w").declare("moCompFace_c");
    lane.append_bytes(&0x802d_u16.to_le_bytes())
        .append_bytes(&[2, 0, 0, 4, 0, 0, 0])
        .append_words(&[107, 107])
        .append_bytes(&[0; 28])
        .append_bytes(&[0xff; 16])
        .append_bytes(&[0; 21]);
    lane.declare("moFaceRef_c")
        .append_words(&[1, 0, array.hops, 0x0304_0000, 2522])
        .append_bytes(&MARKER_VALUE)
        .append_bytes(&[0; 2]);
    let tags = |lane: &mut EdgeLane, tags: &[u16]| {
        for tag in tags {
            lane.append_bytes(&tag.to_le_bytes());
        }
    };
    tags(
        lane,
        &[
            array.hop_tag,
            0,
            RECORD_TAG,
            array.document_tag,
            0x032c,
            0x032d,
            2,
        ],
    );
    lane.append_bytes(&[0; 5]);
    for _ in 0..3 {
        lane.append_bytes(&[0xff, 0xfe, 0xff, 0]);
    }
    lane.append_bytes(&[0; 18])
        .append_bytes(&[0xff, 0xfe, 0xff, 1, b'A', 0])
        .append_bytes(&vec![0; array.document_tail])
        .append_words(&[array.producer, array.stamp, array.local]);
    for (tag, local) in [
        (0x8330, array.local),
        (0x8333, 1),
        (0x8336, array.local),
        (0x8339, 1),
    ] {
        tags(lane, &[tag, 0, RECORD_TAG, REPEATED_DOCUMENT]);
        lane.append_words(&[array.producer, array.stamp, local]);
    }
    lane.append_bytes(&[0; 10]).append_words(&[VERSION]);
    let handle = (-12_345_i32).cast_unsigned();
    lane.append_bytes(&[0; 18])
        .append_words(&[101, 0, u32::MAX, 0, handle, handle, handle, 0, VERSION])
        .append_bytes(&[0; 12]);
    for corner in [-1.0_f64, 1.0, 1.0, -1.0] {
        lane.append_bytes(&corner.to_le_bytes());
    }
    lane.append_words(&[0, 334, 2, 1, 0]);
    lane.append_bytes(&[0; 2]);
}
