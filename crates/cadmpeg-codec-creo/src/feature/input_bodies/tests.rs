// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::feature::schema::SchemaClass;

const CLASS: &[u8] = b"\xf7\x29";
const STREAM: usize = 100;

/// The labelled record at the start of a stream whose array has class `class`.
fn labelled(class: &[u8]) -> Vec<u8> {
    [
        b"\xe0\0topology_increment\0\xe3\xe0\0body_geom_hdr\0\xe2\xe0\0h_body_geom\0\xf8\x01"
            .as_slice(),
        class,
        b"\xfb\xe2\xe0\x01body_id\0\xf5\x96\x92\xe0\x01first_geom_id\0\xf6\xe0\x01first_hybrid_body_id\0\xf6",
    ]
    .concat()
}

/// A header with the entry fields `fields`.
fn header(count: u8, class: &[u8], fields: &[u8]) -> Vec<u8> {
    [
        [0xe3, 0xe2, 0xf8, count].as_slice(),
        class,
        b"\xfb\xe2\xf7\x2a",
        fields,
    ]
    .concat()
}

fn row(feature_id: u32, body: &[u8]) -> FeatureRow {
    FeatureRow {
        feature_id,
        root_schema_class: Some(SchemaClass::Protrusion),
        stream_offset: STREAM,
        body: body.to_vec().try_into().expect("row body"),
        body_offset: 1001,
        offset: 1000,
    }
}

fn read(stream: &[u8], body: &[u8]) -> Option<Option<u32>> {
    let bodies = input_bodies([(STREAM, stream)], &[row(50, body)]);
    sole_input_body(&bodies, 50).map(|body| body.first_geometry)
}

const SOLID: &[u8] = b"\xf5\x96\x92\x6a\xf6\0";
const EMPTY: &[u8] = b"\xf5\x96\x92\xf6\xf6\0";

#[test]
fn a_row_states_the_first_geometry_of_the_body_before_it() {
    let stream = labelled(CLASS);
    assert_eq!(read(&stream, &header(1, CLASS, SOLID)), Some(Some(0x6a)));
    assert_eq!(read(&stream, &header(1, CLASS, EMPTY)), Some(None));
    let wide = header(1, CLASS, b"\xf5\x96\x92\x88\xd6\xf6\0");
    assert_eq!(read(&stream, &wide), Some(Some(0x8d6)));
    let repeated = header(1, CLASS, SOLID).repeat(3);
    assert_eq!(read(&stream, &repeated), Some(Some(0x6a)));
}

#[test]
fn a_header_that_departs_from_its_form_states_no_body() {
    let stream = labelled(CLASS);
    for (case, body) in [
        ("two bodies", header(2, CLASS, SOLID)),
        ("another body", header(1, CLASS, b"\xf5\x96\x93\x6a\xf6\0")),
        ("a hybrid body", header(1, CLASS, b"\xf5\x96\x92\x6a\x6b\0")),
        ("no end", header(1, CLASS, b"\xf5\x96\x92\x6a")),
        ("another class", header(1, b"\xf7\x2b", SOLID)),
        (
            "two states",
            [header(1, CLASS, SOLID), header(1, CLASS, EMPTY)].concat(),
        ),
        (
            "a second array of two bodies",
            [header(1, CLASS, SOLID), header(2, CLASS, SOLID)].concat(),
        ),
    ] {
        assert_eq!(read(&stream, &body), None, "{case}");
    }
}

#[test]
fn a_stream_without_one_labelled_class_states_no_body() {
    let body = header(1, CLASS, SOLID);
    assert_eq!(read(b"", &body), None);
    let two = [labelled(CLASS), labelled(b"\xf7\x2b")].concat();
    assert_eq!(read(&two, &body), None);
    let mut unnamed = labelled(CLASS);
    let at = find_iter(&unnamed, GEOMETRY_LABEL).next().expect("label");
    unnamed[at + 2] = b'x';
    assert_eq!(read(&unnamed, &body), None);
    let other_stream = input_bodies(
        [(STREAM + 1, labelled(CLASS).as_slice())],
        &[row(50, &body)],
    );
    assert!(other_stream.is_empty());
}

#[test]
fn two_rows_of_one_feature_state_no_sole_body() {
    let body = header(1, CLASS, SOLID);
    let bodies = input_bodies(
        [(STREAM, labelled(CLASS).as_slice())],
        &[row(50, &body), row(50, &body)],
    );
    assert_eq!(sole_input_body(&bodies, 50), None);
}
