// SPDX-License-Identifier: Apache-2.0

use std::collections::HashMap;

use super::{declared_at, null_profile_pointer, profile_pointer, FaceArray};
use crate::records::FeatureInputLane;
use crate::test_support::face_arrays::{declare_hop_classes_after, start, write, Array, OPENING};
use crate::test_support::hops::EdgeLane;

/// A lane whose one extrusion stores `array`, and the offset of the array.
fn lane(array: Array) -> (FeatureInputLane, usize) {
    lane_after(OPENING, array)
}

/// [`lane`], whose first hop object opens with the word `opening`.
fn lane_after(opening: u16, array: Array) -> (FeatureInputLane, usize) {
    let mut lane = EdgeLane::new();
    declare_hop_classes_after(&mut lane, opening);
    let pointer = start(&mut lane);
    write(&mut lane, array);
    (lane.lane(), pointer)
}

fn read(array: Array, classes: &[(u16, &str)]) -> FaceArray {
    let (lane, pointer) = lane(array);
    let classes = classes
        .iter()
        .map(|&(tag, class)| (tag, class.to_owned()))
        .collect::<HashMap<_, _>>();
    let read = declared_at(&lane, pointer, &classes).unwrap();
    assert_eq!(read.offset, pointer);
    read
}

fn face(array: Array) -> Option<Vec<u32>> {
    read(array, &[]).face
}

#[test]
fn an_array_of_one_face_names_the_list_of_its_first_hop() {
    let read = read(Array::default(), &[]);
    assert_eq!(read.count, 1);
    assert_eq!(read.face, Some(vec![74, 8, 100, 0, 4]));
}

#[test]
fn a_first_hop_object_that_opens_with_an_object_gives_no_class_tag() {
    let face = |opening| {
        let (lane, pointer) = lane_after(opening, Array::default());
        declared_at(&lane, pointer, &HashMap::new()).unwrap().face
    };
    assert_eq!(face(0), Some(vec![74, 8, 100, 0, 4]));
    assert_eq!(face(0x8323), None);
}

#[test]
fn a_document_can_end_sixteen_bytes_after_its_configuration_name() {
    let array = Array {
        document_tail: 16,
        ..Array::default()
    };
    assert_eq!(face(array), Some(vec![74, 8, 100, 0, 4]));
}

#[test]
fn an_array_of_two_faces_keeps_its_count_and_names_no_face() {
    let read = read(
        Array {
            count: 2,
            ..Array::default()
        },
        &[],
    );
    assert_eq!((read.count, read.face), (2, None));
}

#[test]
fn an_empty_array_names_no_face() {
    let array = Array {
        count: 0,
        ..Array::default()
    };
    assert_eq!(face(array), None);
}

#[test]
fn a_hop_count_that_leaves_bytes_or_overruns_names_no_face() {
    for hops in [0, 1, 5, 7, 65] {
        let array = Array {
            hops,
            ..Array::default()
        };
        assert_eq!(face(array), None, "{hops} hops");
    }
}

#[test]
fn a_document_whose_length_does_not_fit_names_no_face() {
    let array = Array {
        document_tail: 14,
        ..Array::default()
    };
    assert_eq!(face(array), None);
}

#[test]
fn a_document_of_another_class_tag_names_no_face() {
    let array = Array {
        document_tag: 0x832b,
        ..Array::default()
    };
    assert_eq!(face(array), None);
}

#[test]
fn a_hop_of_another_class_needs_the_class_of_its_tag() {
    let array = Array {
        hop_tag: 0x8323,
        ..Array::default()
    };
    assert_eq!(face(array), None);
    assert_eq!(
        read(array, &[(0x0323, "moFilletSurfIdRep_c")]).face,
        Some(vec![72, 8, 100, 0, 4])
    );
}

#[test]
fn an_object_of_another_class_or_place_is_no_face_array() {
    let (lane, pointer) = lane(Array::default());
    let classes = HashMap::new();
    assert_eq!(declared_at(&lane, pointer - 2, &classes), None);
    assert_eq!(declared_at(&lane, pointer + 2, &classes), None);

    let mut other = lane;
    for class in &mut other.classes {
        if class.name == "moOrderedFaceArray_c" {
            class.name = "moOrderedEdgeArray_c".into();
        }
    }
    assert_eq!(declared_at(&other, pointer, &classes), None);
}

#[test]
fn the_profile_pointer_follows_the_one_start_object_of_type_zero() {
    let (array, pointer) = lane(Array::default());
    let payload = &array.native_payload;
    let whole = 0..payload.len();
    assert_eq!(profile_pointer(payload, whole.clone(), &[]), Some(pointer));
    assert_eq!(null_profile_pointer(payload, whole, &[]), Some(false));
    assert_eq!(null_profile_pointer(payload, 0..40, &[]), None);

    let mut null = EdgeLane::new();
    let pointer = start(&mut null);
    null.append_bytes(&[0; 12]);
    let null = null.lane();
    let payload = &null.native_payload;
    assert_eq!(
        null_profile_pointer(payload, 0..payload.len(), &[]),
        Some(true)
    );
    assert_eq!(
        null_profile_pointer(&payload[..pointer], 0..pointer, &[]),
        Some(false)
    );
}
