// SPDX-License-Identifier: Apache-2.0

use crate::surface::complete_surface_array_bounds;
use crate::surface::counted_row_bounds;
use crate::surface::rows;

/// Rows 7 and 9 of a three-slot frame around `slot`.
fn frame_around(slot: &[u8]) -> Vec<u8> {
    let mut payload = b"srf_array\0\xf8\x03\xe3".to_vec();
    payload.extend_from_slice(&[7, 0x24, 4, 0x01, 0, 9, 0xe3]);
    payload.extend_from_slice(slot);
    payload.extend_from_slice(&[9, 0x24, 4, 0x01, 0, 0, 0xe3]);
    payload.extend_from_slice(b"crv_array\0\xf8\x00");
    payload
}

#[test]
fn unoriented_plane_slots_complete_a_frame_without_adding_a_row() {
    for slot in [
        b"\x08\x22\x04\x00\xf6\x00\x18\xe6\x18\xe7\x05\xe3".as_slice(),
        b"\x81\x08\x22\x81\x04\x00\xf6\x00\x18\xe6\x18\xe7\x05\xf7\x0c\xe3",
        b"\xc0\x4e\x20\x22\xc0\x42\x68\x00\xf6\x00\x18\xe6\x18\xe7\x05\xe3",
    ] {
        let payload = frame_around(slot);
        assert_eq!(
            rows(&payload).iter().map(|row| row.id).collect::<Vec<_>>(),
            [7, 9]
        );
        assert_eq!(complete_surface_array_bounds(&payload).len(), 1);
        let counted = counted_row_bounds(&payload);
        let [first, last] = counted.as_slice() else {
            panic!("two rows");
        };
        // The slot, not the next row, ends the first row.
        assert_eq!(first.end, first.row.offset + 7);
        assert_eq!(last.row.offset, first.end + slot.len());
        assert_eq!(last.end, last.frame_end);
        assert_eq!(first.frame_end, last.frame_end);
    }
}

#[test]
fn a_slot_with_other_fields_leaves_its_frame_incomplete() {
    for slot in [
        // Another type, boundary, next pointer, and envelope.
        b"\x08\x24\x04\x00\xf6\x00\x18\xe6\x18\xe7\x05\xe3".as_slice(),
        b"\x08\x22\x04\x00\x00\x00\x18\xe6\x18\xe7\x05\xe3",
        b"\x08\x22\x04\x00\xf6\x05\x18\xe6\x18\xe7\x05\xe3",
        b"\x08\x22\x04\x00\xf6\x00\x18\xe6\x18\xe7\x04\xe3",
        // No close after the envelope, and no row close before the slot.
        b"\x08\x22\x04\x00\xf6\x00\x18\xe6\x18\xe7\x05\x18\xe3",
        b"\x18\x08\x22\x04\x00\xf6\x00\x18\xe6\x18\xe7\x05\xe3",
    ] {
        let payload = frame_around(slot);
        assert_eq!(rows(&payload).len(), 2);
        assert!(counted_row_bounds(&payload).is_empty(), "{slot:02x?}");
        assert!(complete_surface_array_bounds(&payload).is_empty());
    }
}
