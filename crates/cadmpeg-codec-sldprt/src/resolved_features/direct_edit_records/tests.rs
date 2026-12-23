// SPDX-License-Identifier: Apache-2.0

use super::{
    extends_neighbours, face_list, face_motions, move_heads, only, FaceList, FaceMotion,
    FaceMotionMode,
};
use crate::classification::FeatureClass;
use crate::test_support::direct_edits::{
    delete_list, face, move_list, Document, FACE_MARKER, OBJECT,
};
use cadmpeg_ir::math::Vector3;

const LINE: Option<[f64; 3]> = Some([0.0, -1.0, 0.0]);

fn faces(count: u32) -> Vec<Vec<u8>> {
    (0..count)
        .map(|local| face([4, 4], 9, local, Document::Reference))
        .collect()
}

fn deleted(payload: &[u8]) -> FaceList {
    face_list(payload, FeatureClass::DeleteFace, &(0..payload.len()))
}

fn moved(payload: &[u8]) -> FaceList {
    face_list(payload, FeatureClass::MoveFace, &(0..payload.len()))
}

fn motion(payload: &[u8]) -> Option<FaceMotion> {
    only(move_heads(payload, 0)).map(|(_, _, motion)| motion)
}

/// The markers that `payload` holds.
fn markers(payload: &[u8]) -> Vec<usize> {
    memchr::memmem::find_iter(
        payload,
        &crate::layout::identity_reference_header::MARKER_VALUE,
    )
    .collect()
}

#[test]
fn a_deletion_lists_its_counted_faces() {
    for count in [1, 3] {
        let payload = delete_list(u16::try_from(count).unwrap(), &faces(count));
        let expected = markers(&payload);
        assert_eq!(expected.len(), usize::try_from(count).unwrap());
        assert_eq!(expected[0], 8 + FACE_MARKER);
        assert_eq!(deleted(&payload), FaceList::Read(expected));
    }
}

#[test]
fn unequal_owner_words_do_not_change_a_face_list() {
    let payload = delete_list(1, &[face([12, 7], 9, 0, Document::Reference)]);
    assert_eq!(deleted(&payload), FaceList::Read(markers(&payload)));
}

#[test]
fn a_face_list_with_a_wrong_count_is_unread() {
    for (count, held) in [(3, 2), (1, 2)] {
        assert_eq!(deleted(&delete_list(count, &faces(held))), FaceList::Unread);
        let moved_faces = move_list(0, None, 0, count, &faces(held));
        assert_eq!(moved(&moved_faces), FaceList::Unread);
    }
}

#[test]
fn one_damaged_face_leaves_the_whole_list_unread() {
    let mut payload = delete_list(2, &faces(2));
    let last = markers(&payload)[1];
    payload[last] = 0;
    assert_eq!(deleted(&payload), FaceList::Unread);
}

#[test]
fn two_face_lists_are_unread_and_none_is_absent() {
    let list = delete_list(1, &faces(1));
    assert_eq!(
        deleted(&[list.clone(), list.clone()].concat()),
        FaceList::Unread
    );
    assert_eq!(deleted(&[0; 256]), FaceList::Absent);
    assert_eq!(moved(&list), FaceList::Absent);
    assert_eq!(
        face_list(&list, FeatureClass::Dome, &(0..list.len())),
        FaceList::Absent
    );
}

#[test]
fn a_list_ends_with_its_object() {
    let list = delete_list(1, &faces(1));
    let end = list.len();
    let two = [list.clone(), list].concat();
    let read = face_list(&two, FeatureClass::DeleteFace, &(0..end));
    assert_eq!(read, FaceList::Read(vec![8 + FACE_MARKER]));
    assert_eq!(
        face_list(&two, FeatureClass::DeleteFace, &(0..FACE_MARKER)),
        FaceList::Unread
    );
}

#[test]
fn a_wrapped_face_after_a_move_list_is_not_a_member() {
    let mut payload = move_list(0, None, 0, 2, &faces(2));
    let members = markers(&payload);
    payload.extend([0x31, 0x81]);
    payload.extend(face([4, 4], 9, 5, Document::Reference));
    assert_eq!(moved(&payload), FaceList::Read(members));
}

#[test]
fn a_motion_states_its_mode_its_sense_and_its_direction() {
    for (mode, line, sense, expected, y) in [
        (0, None, 0, FaceMotionMode::Offset, None),
        (0, None, 1, FaceMotionMode::Offset, None),
        (1, LINE, 0, FaceMotionMode::Translate, Some(-1.0)),
        (1, LINE, 1, FaceMotionMode::Translate, Some(1.0)),
        (1, None, 0, FaceMotionMode::Translate, None),
        (2, None, 1, FaceMotionMode::Rotate, None),
        (2, LINE, 0, FaceMotionMode::Rotate, None),
    ] {
        let payload = move_list(mode, line, sense, 1, &faces(1));
        let motion = motion(&payload).unwrap();
        assert_eq!(motion.mode, expected);
        assert_eq!(motion.reversed, sense == 1);
        assert_eq!(
            motion.direction.map(|direction| *direction.as_raw()),
            y.map(|y| Vector3::new(0.0, y, 0.0))
        );
        assert_eq!(motion.distance_m.get(), 0.002);
        assert_eq!(motion.angle_rad.get(), 0.5);
        assert_eq!(moved(&payload), FaceList::Read(markers(&payload)));
    }
}

#[test]
fn an_unknown_mode_or_sense_states_no_motion() {
    for (mode, sense) in [(3, 0), (0, 2)] {
        let payload = move_list(mode, None, sense, 1, &faces(1));
        assert_eq!(motion(&payload), None);
        assert_eq!(moved(&payload), FaceList::Absent);
    }
}

#[test]
fn only_the_complete_tail_extends_the_neighbours() {
    let mut payload = delete_list(1, &faces(1));
    assert!(extends_neighbours(&payload, &(0..payload.len())));
    let tail = payload.len() - 8 - crate::layout::delete_face_list_tail::LEN;
    payload[tail + 12] = 2;
    assert!(!extends_neighbours(&payload, &(0..payload.len())));
}

#[test]
fn lanes_that_disagree_state_no_motion() {
    let history = |lanes: &[_]| {
        face_motions(
            &[crate::test_support::direct_edits::history("moMoveFace_c")],
            lanes,
        )
    };
    let lane = |sense| {
        crate::test_support::direct_edits::lane("Edit", 7, &move_list(1, LINE, sense, 1, &faces(1)))
    };
    let agreed = history(&[lane(0), lane(0)]);
    assert_eq!(
        agreed["edit"].map(|motion| motion.mode),
        Some(FaceMotionMode::Translate)
    );
    assert_eq!(history(&[lane(0), lane(1)])["edit"], None);
    let bare = crate::test_support::direct_edits::lane("Edit", 7, &[0; 64]);
    assert_eq!(history(&[lane(0), bare.clone()])["edit"], None);
    assert_eq!(history(&[bare.clone(), lane(0)])["edit"], None);
    assert!(history(&[bare]).is_empty());
    assert_eq!(lane(0).native_payload[..OBJECT], [0; OBJECT]);
}
