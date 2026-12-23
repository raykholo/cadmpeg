//! Drafts whose neutral element is a reference plane.

use super::super::{datum_neutral_operands, DraftAnchor, DraftOperands};
use super::{declared_neutral, draft_plane, plane_reference};
use crate::layout::draft_reference_plane_prefix as datum_plane;

const PLANE: u32 = 3;
const PLANE_TOKEN: u16 = 0x80af;
const FACE_TOKEN: u16 = 0x82d0;

/// A reference to the plane with feature identifier `source`.
fn plane(source: u32) -> Vec<u8> {
    let mut bytes = vec![0; datum_plane::LEN];
    bytes[..2].copy_from_slice(&PLANE_TOKEN.to_le_bytes());
    bytes[2..4].copy_from_slice(&0x802d_u16.to_le_bytes());
    bytes[4] = 2;
    bytes[47..63].fill(0xff);
    bytes[71..75].copy_from_slice(&source.to_le_bytes());
    bytes[75..79].copy_from_slice(&0x5b00_0001_u32.to_le_bytes());
    bytes[81] = 3;
    bytes[85] = 1;
    bytes[93..95].copy_from_slice(&0x0217_u16.to_le_bytes());
    bytes
}

/// A drafted-face wrapper with the role `role` and the zero bytes after its path.
fn face(local_id: u32, role: u8) -> Vec<u8> {
    let mut bytes = plane_reference(FACE_TOKEN, [0, 0], 101, local_id);
    bytes[draft_plane::PATH_KIND + 1] = role;
    bytes.extend([0; 16]);
    bytes
}

/// The neutral frame with a zero address and the direction `-z`.
fn frame() -> Vec<u8> {
    let mut bytes = declared_neutral::frame([0.0, 0.0, -1.0]);
    bytes[12..16].fill(0);
    bytes
}

/// A plane reference, its frame, the first face with the declaration of its class, the other
/// faces, and the second copy of the list after its `count`.
fn payload(first: &[u32], count: u32, second: &[u32]) -> Vec<u8> {
    payload_with_roles((first, 3), 0, count, second)
}

/// [`payload`] with the role of the faces of the first copy and the u16 before that copy.
fn payload_with_roles(
    (first, role): (&[u32], u8),
    first_count: u16,
    count: u32,
    second: &[u32],
) -> Vec<u8> {
    let mut bytes = plane(PLANE);
    bytes.extend(frame());
    bytes.extend(first_count.to_le_bytes());
    bytes.extend(crate::test_support::carchive::declaration("moCompFace_c"));
    for (index, local_id) in first.iter().enumerate() {
        let wrapper = face(*local_id, role);
        bytes.extend_from_slice(if index == 0 { &wrapper[2..] } else { &wrapper });
    }
    bytes.extend(count.to_le_bytes());
    bytes.extend(1_u32.to_le_bytes());
    for local_id in second {
        bytes.extend(face(*local_id, 3));
    }
    bytes
}

fn read(bytes: &[u8]) -> Option<DraftOperands> {
    datum_neutral_operands(bytes, 0, bytes.len())
}

fn local_ids(operands: &DraftOperands) -> Vec<Option<u32>> {
    operands
        .faces
        .iter()
        .map(|path| path.last().and_then(|entry| entry.local_id))
        .collect()
}

#[test]
fn a_reference_plane_its_direction_and_the_first_face_list_are_read() {
    let operands = read(&payload(&[7, 8], 2, &[7, 9])).expect("complete operands");
    assert!(matches!(
        operands.anchor,
        Some(DraftAnchor::NeutralDatum(PLANE))
    ));
    assert_eq!(local_ids(&operands), [Some(7), Some(8)]);
    let direction = operands.pull_direction.as_raw();
    assert_eq!([direction.x, direction.y, direction.z], [0.0, 0.0, -1.0]);
    assert!(operands.roles_assumed);
}

#[test]
fn a_list_without_its_count_keeps_every_distinct_face() {
    let operands = read(&payload(&[7, 8], 5, &[7, 9])).expect("complete operands");
    assert_eq!(local_ids(&operands), [Some(7), Some(8), Some(9)]);
}

#[test]
fn a_changed_plane_reference_or_a_second_one_reads_nothing() {
    let valid = payload(&[7], 1, &[7]);
    for at in [1, 3, 4, 20, 47, 63, 79, 81, 85, 89, 95] {
        let mut bytes = valid.clone();
        bytes[at] ^= 0x80;
        assert!(read(&bytes).is_none(), "{at}");
    }
    let mut unnamed = valid.clone();
    unnamed[71] = 0;
    assert!(read(&unnamed).is_none());
    let mut repeated = valid;
    repeated.extend(plane(PLANE + 1));
    assert!(read(&repeated).is_none());
}

#[test]
fn a_truncated_frame_or_a_draft_without_faces_reads_nothing() {
    let valid = payload(&[7], 1, &[7]);
    assert!(read(&valid[..datum_plane::LEN - 1]).is_none());
    assert!(read(&valid[..datum_plane::LEN + 119]).is_none());
    assert!(read(&valid[..datum_plane::LEN + 155]).is_none());
}

#[test]
fn a_later_wrapper_of_another_role_or_class_reads_nothing() {
    let mut role = payload(&[7], 1, &[7]);
    role.extend(face(8, 2));
    assert!(read(&role).is_none());
    let mut class = payload(&[7], 1, &[7]);
    let mut wrapper = face(8, 3);
    wrapper[..2].fill(0);
    class.extend(wrapper);
    assert!(read(&class).is_none());
}

#[test]
fn a_twice_counted_list_can_hold_faces_of_the_other_role() {
    let bytes = payload_with_roles((&[7, 8], 2), 2, 2, &[7, 9]);
    let operands = read(&bytes).expect("complete operands");
    assert_eq!(local_ids(&operands), [Some(7), Some(8)]);
    for bytes in [
        payload_with_roles((&[7, 8], 2), 3, 2, &[7, 9]),
        payload_with_roles((&[7, 8], 2), 2, 5, &[7, 9]),
        payload_with_roles((&[7, 8], 2), 2, 2, &[7]),
        payload_with_roles((&[7, 8], 2), 2, 2, &[]),
    ] {
        assert!(read(&bytes).is_none());
    }
}

#[test]
fn a_twice_counted_list_can_open_with_a_class_tag() {
    let list = |first_count: u16| {
        let mut bytes = plane(PLANE);
        bytes.extend(frame());
        bytes.extend(first_count.to_le_bytes());
        bytes.extend(face(7, 2));
        bytes.extend(1_u32.to_le_bytes());
        bytes.extend(1_u32.to_le_bytes());
        bytes.extend(face(7, 3));
        bytes
    };
    assert_eq!(
        read(&list(1)).map(|operands| local_ids(&operands)),
        Some(vec![Some(7)])
    );
    assert!(read(&list(2)).is_none());
}

#[test]
fn the_normal_of_the_frame_agrees_with_the_principal_plane_selector() {
    let read_with = |selector: u8, normal: [f64; 3]| {
        let mut bytes = payload(&[7], 1, &[7]);
        bytes[81] = selector;
        let frame = declared_neutral::frame(normal);
        bytes[datum_plane::LEN..datum_plane::LEN + frame.len()].copy_from_slice(&frame);
        read(&bytes).is_some()
    };
    let axes = [[1.0, 0.0, 0.0], [0.0, -1.0, 0.0], [0.0, 0.0, 1.0]];
    for (axis, normal) in axes.into_iter().enumerate() {
        for selector in 0..=4_u8 {
            assert_eq!(
                read_with(selector, normal),
                usize::from(selector) == axis + 1,
                "{selector} {normal:?}"
            );
        }
    }
}
