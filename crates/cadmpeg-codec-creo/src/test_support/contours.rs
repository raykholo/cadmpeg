// SPDX-License-Identifier: Apache-2.0
//! Synthetic `contours` arrays of `AllFeatur` rows.

/// The labels of the three arrays: `contours` of class 16, `removed` of class
/// 18 and `inserted` of class 20.
pub(crate) const PROTOTYPE: &[u8] = b"\xe0\x00contours\0\xf2\xf8\x01\xf7\x10\xfb\xe2\xf7\x11\xe0\x00removed\0\xf8\x01\xf7\x12\xfb\xe2\xe0\x00inserted\0\xf2\xf8\x01\xf7\x14\xfb\xe2";

const ENVELOPE: &[u8] = b"\x01\0\x18\x2f\x08\0\x18\x0f";

/// The edges of one contour, whose first edge is the first of them. A contour
/// with an inherited count omits the count.
pub(crate) fn contour(counted: bool, edges: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::new();
    if counted {
        bytes.push(0xf8);
        bytes.push(u8::try_from(edges.len()).expect("edge count"));
    }
    bytes.extend_from_slice(edges);
    bytes.push(edges[0]);
    bytes
}

fn array(class: u8, contours: &[Vec<u8>]) -> Vec<u8> {
    let count = u8::try_from(contours.len()).expect("contour count");
    let mut bytes = vec![0xf8, count, 0xf7, class, 0xfb, 0xe2, 0xf7, 0x15];
    for (index, contour) in contours.iter().enumerate() {
        if index > 0 {
            bytes.push(0xe2);
        }
        bytes.extend_from_slice(contour);
        bytes.extend_from_slice(ENVELOPE);
    }
    bytes
}

/// The record of one changed face.
pub(crate) fn face(id: u8, removed: &[Vec<u8>], inserted: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = vec![id, id, 0xf7, 0x12];
    bytes.extend(array(0x12, removed));
    bytes.extend_from_slice(b"\xf2\xf7\x14");
    bytes.extend(array(0x14, inserted));
    bytes
}

/// A `contours` array between other bytes of its row.
pub(crate) fn contours(faces: &[Vec<u8>]) -> Vec<u8> {
    let count = u8::try_from(faces.len()).expect("face count");
    let mut bytes = vec![0xe3, 0x01, 0xf8, count, 0xf7, 0x10, 0xfb, 0xe2, 0xf7, 0x11];
    bytes.extend(faces.join(&b"\xf3\xf7\x10\xe2"[..]));
    bytes.extend_from_slice(b"\xf1\xe3\xe3");
    bytes
}
