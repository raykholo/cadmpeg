// SPDX-License-Identifier: Apache-2.0
use super::*;

/// The labels of the three arrays: `contours` of class 16, `removed` of class
/// 18 and `inserted` of class 20.
const PROTOTYPE: &[u8] = b"\xe0\x00contours\0\xf2\xf8\x01\xf7\x10\xfb\xe2\xf7\x11\xe0\x00removed\0\xf8\x01\xf7\x12\xfb\xe2\xe0\x00inserted\0\xf2\xf8\x01\xf7\x14\xfb\xe2";

const ENVELOPE: &[u8] = b"\x01\0\x18\x2f\x08\0\x18\x0f";

fn row(
    feature_id: u32,
    offset: usize,
    class: SchemaClass,
    body: impl IntoIterator<Item = u8>,
) -> FeatureRow {
    FeatureRow {
        feature_id,
        root_schema_class: Some(class),
        stream_offset: 100,
        body: body
            .into_iter()
            .collect::<Vec<_>>()
            .try_into()
            .expect("row body"),
        body_offset: offset + 2,
        offset,
    }
}

fn prototype() -> FeatureRow {
    row(7, 200, SchemaClass::Cut, PROTOTYPE.iter().copied())
}

/// The edges of one contour, whose first edge is the first of them. A contour
/// with an inherited count omits the count.
fn contour(counted: bool, edges: &[u8]) -> Vec<u8> {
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

fn face(id: u8, removed: &[Vec<u8>], inserted: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = vec![id, id, 0xf7, 0x12];
    bytes.extend(array(0x12, removed));
    bytes.extend_from_slice(b"\xf2\xf7\x14");
    bytes.extend(array(0x14, inserted));
    bytes
}

/// A `contours` array between other bytes of its row.
fn contours(faces: &[Vec<u8>]) -> Vec<u8> {
    let count = u8::try_from(faces.len()).expect("face count");
    let mut bytes = vec![0xe3, 0x01, 0xf8, count, 0xf7, 0x10, 0xfb, 0xe2, 0xf7, 0x11];
    bytes.extend(faces.join(&b"\xf3\xf7\x10\xe2"[..]));
    bytes.extend_from_slice(b"\xf1\xe3\xe3");
    bytes
}

fn change(
    feature_id: u32,
    surface_id: u32,
    removed: &[&[u32]],
    inserted: &[&[u32]],
) -> FaceContours {
    let owned = |contours: &[&[u32]]| contours.iter().map(|edges| edges.to_vec()).collect();
    FaceContours {
        feature_id,
        surface_id,
        removed: owned(removed),
        inserted: owned(inserted),
    }
}

/// One face, with both counts stated.
fn one_face() -> Vec<u8> {
    contours(&[face(
        1,
        &[contour(true, &[12, 13, 14])],
        &[contour(true, &[19, 33])],
    )])
}

#[test]
fn a_blend_row_states_the_contours_of_each_face() {
    let body = contours(&[
        face(
            1,
            &[contour(true, &[12, 13, 14]), contour(false, &[40, 41, 42])],
            &[contour(true, &[19, 33]), contour(true, &[40, 41, 42])],
        ),
        face(
            2,
            &[contour(false, &[12, 23, 24])],
            &[contour(false, &[29, 43, 44])],
        ),
    ]);
    for class in [SchemaClass::Round, SchemaClass::Chamfer] {
        assert_eq!(
            face_contours(&[prototype(), row(50, 400, class, body.clone())]),
            [
                change(
                    50,
                    1,
                    &[&[12, 13, 14], &[40, 41, 42]],
                    &[&[19, 33], &[40, 41, 42]]
                ),
                change(50, 2, &[&[12, 23, 24]], &[&[29, 43, 44]]),
            ]
        );
    }
}

#[test]
fn an_edge_identifier_can_take_two_bytes() {
    let body = contours(&[face(
        1,
        &[vec![0xf8, 2, 0x89, 0x98, 12, 0x89, 0x98]],
        &[contour(true, &[19])],
    )]);
    assert_eq!(
        face_contours(&[prototype(), row(50, 400, SchemaClass::Round, body)]),
        [change(50, 1, &[&[2456, 12]], &[&[19]])]
    );
}

/// The row of a feature after feature 50 whose first contour omits its count.
fn inheriting() -> FeatureRow {
    let body = contours(&[face(
        3,
        &[contour(false, &[60, 61])],
        &[contour(false, &[62, 63])],
    )]);
    row(51, 800, SchemaClass::Chamfer, body)
}

#[test]
fn a_contour_count_carries_to_the_next_feature_of_the_stream() {
    let first = row(50, 400, SchemaClass::Round, one_face());
    let found = face_contours(&[inheriting(), first.clone(), prototype()]);
    assert_eq!(found.len(), 2);
    assert_eq!(found[1], change(51, 3, &[&[60, 61]], &[&[62, 63]]));

    let mut other_stream = [prototype(), inheriting()];
    for row in &mut other_stream {
        row.stream_offset = 5000;
        row.offset += 5000;
    }
    let [other_prototype, other] = other_stream;
    assert_eq!(
        face_contours(&[prototype(), first, other_prototype, other]).len(),
        1
    );
}

#[test]
fn an_array_that_is_not_read_leaves_the_next_inherited_count_unknown() {
    let first = row(50, 400, SchemaClass::Round, one_face());
    let mut broken = one_face();
    broken.truncate(broken.len() - 14);
    for between in [
        row(60, 600, SchemaClass::Cut, one_face()),
        row(60, 600, SchemaClass::Round, broken),
    ] {
        let stated = row(52, 1000, SchemaClass::Round, one_face());
        let found = face_contours(&[prototype(), first.clone(), between, inheriting(), stated]);
        assert_eq!(
            found.iter().map(|face| face.feature_id).collect::<Vec<_>>(),
            [50, 52]
        );
    }
}

#[test]
fn a_contours_array_without_its_labelled_prototype_is_unread() {
    assert!(face_contours(&[row(50, 400, SchemaClass::Round, one_face())]).is_empty());
}

#[test]
fn a_contours_array_that_departs_from_its_schema_is_unread() {
    let one = |removed: Vec<u8>, inserted: Vec<u8>| contours(&[face(1, &[removed], &[inserted])]);
    let stated = || contour(true, &[19, 33]);
    let mut two_ids = one_face();
    two_ids[11] = 2;
    let mut other_class = one_face();
    other_class[13] = 0x13;
    let mut two_arrays = one_face();
    two_arrays.extend(one_face());
    let mut one_of_two = one_face();
    one_of_two[3] = 2;
    for (case, body) in [
        (
            "the first edge is not in the contour",
            one(vec![0xf8, 2, 12, 13, 14], stated()),
        ),
        (
            "no count comes before the first contour",
            one(contour(false, &[12, 13]), stated()),
        ),
        (
            "the count exceeds the row",
            one(vec![0xf8, 0xbf, 0xff, 12, 13, 12], stated()),
        ),
        ("the two face identifiers differ", two_ids),
        ("the removed contours have another class", other_class),
        ("the row holds two arrays", two_arrays),
        ("the second face is missing", one_of_two),
    ] {
        let found = face_contours(&[prototype(), row(50, 400, SchemaClass::Round, body)]);
        assert!(found.is_empty(), "{case}");
    }
}
