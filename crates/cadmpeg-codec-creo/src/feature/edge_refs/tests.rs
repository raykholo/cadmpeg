// SPDX-License-Identifier: Apache-2.0
use super::*;

const CLASS: &[u8] = b"\xf7\x80\xce";

fn row(feature_id: u32, class: SchemaClass, body: &[u8]) -> FeatureRow {
    let offset = 1000 * usize::try_from(feature_id).expect("offset");
    FeatureRow {
        feature_id,
        root_schema_class: Some(class),
        stream_offset: 100,
        body: body.to_vec().try_into().expect("row body"),
        body_offset: offset + 1,
        offset,
    }
}

/// The array `edge_refs` of class `class` with the entries `edges`, each an
/// encoded identifier.
fn array_of(class: &[u8], edges: &[&[u8]]) -> Vec<u8> {
    let count = u8::try_from(edges.len()).expect("edge count");
    let mut bytes = vec![0xf8, count];
    bytes.extend_from_slice(class);
    bytes.extend_from_slice(b"\xfb\xe2\xf7\x80\xb5");
    for (index, edge) in edges.iter().enumerate() {
        match index {
            0 => {}
            1 => bytes.extend([b"\xf1".as_slice(), class, b"\xe2"].concat()),
            _ => bytes.push(0xe2),
        }
        bytes.extend_from_slice(edge);
        bytes.push(1);
    }
    if edges.len() > 1 {
        bytes.extend_from_slice(b"\xf3\xf7\x80\xb7");
    }
    bytes
}

/// The affected bodies and the `SpecTopolRefs` record that holds `array`.
fn record(array: &[u8]) -> Vec<u8> {
    let bodies: &[u8] = b"\x07\xf5\x96\x92\x00\xe3\xe3";
    [bodies, array, b"\xe1\xe1\xe1\0\xe3"].concat()
}

/// The row of another feature that names the class of the array.
fn labelled(class: &[u8]) -> FeatureRow {
    let array = array_of(class, &[b"\x7a"]);
    let body = [
        b"\xc8\x80\x41\xe1\xf7\x41\xe3\xf7\x80\xb3\xe3".as_slice(),
        LABEL,
        &array,
        b"\xe1\xe1\xe1\0\xe3",
    ]
    .concat();
    row(1, SchemaClass::Hole, &body)
}

fn read(rows: &[FeatureRow]) -> Vec<(u32, Vec<u32>)> {
    edge_refs(rows)
        .into_iter()
        .map(|refs| (refs.feature_id, refs.edges))
        .collect()
}

const THREE: &[&[u8]] = &[b"\x0c", b"\x88\xd6", b"\x0d"];

#[test]
fn a_blend_row_lists_the_edges_it_was_given() {
    for class in [SchemaClass::Round, SchemaClass::Chamfer] {
        for (edges, expected) in [(&THREE[..1], vec![12]), (THREE, vec![12, 2262, 13])] {
            let blend = row(50, class, &record(&array_of(CLASS, edges)));
            assert_eq!(read(&[blend, labelled(CLASS)]), [(50, expected)]);
        }
    }
}

#[test]
fn references_can_name_the_fields_around_the_array() {
    let array = array_of(CLASS, THREE);
    for opening in [
        b"\xf5\x96\x92\x00\xe3\xf7\x80\xb3\xe3\xf7\x80\xce".as_slice(),
        b"\xf5\x96\x92\x00\xf7\x41\xe3\xf7\x33\xe3",
    ] {
        let body = [b"\0".as_slice(), opening, &array, b"\xe1"].concat();
        let blend = row(50, SchemaClass::Round, &body);
        assert_eq!(
            read(&[labelled(CLASS), blend]),
            [(50, vec![12, 2262, 13])],
            "{opening:x?}"
        );
    }
}

#[test]
fn a_blend_row_can_carry_the_label() {
    let body = record(&[LABEL, &array_of(CLASS, THREE)].concat());
    let blend = row(50, SchemaClass::Round, &body);
    assert_eq!(read(&[blend]), [(50, vec![12, 2262, 13])]);
}

#[test]
fn a_class_that_no_labelled_row_states_leaves_the_array_unread() {
    let blend = || row(50, SchemaClass::Round, &record(&array_of(CLASS, THREE)));
    assert!(read(&[blend()]).is_empty());
    assert!(read(&[labelled(b"\xf7\x80\xcf"), blend()]).is_empty());
    let mut other_stream = labelled(CLASS);
    other_stream.stream_offset = 9000;
    assert!(read(&[other_stream, blend()]).is_empty());
    // Two labelled rows state two classes, or one of them states none.
    let mut second = labelled(b"\xf7\x80\xcf");
    second.offset += 1;
    assert!(read(&[labelled(CLASS), second, blend()]).is_empty());
    let null = row(
        2,
        SchemaClass::Hole,
        &[b"\xe3".as_slice(), LABEL, b"\xe1"].concat(),
    );
    assert!(read(&[labelled(CLASS), null, blend()]).is_empty());
}

#[test]
fn a_truncated_array_is_unread() {
    let array = record(&array_of(CLASS, THREE));
    let end = array.len() - b"\xe1\xe1\xe1\0\xe3".len();
    let cut = |length: usize| row(50, SchemaClass::Round, &array[..length]);
    for length in 2..=end {
        assert!(read(&[labelled(CLASS), cut(length)]).is_empty(), "{length}");
    }
    assert_eq!(read(&[labelled(CLASS), cut(end + 1)]).len(), 1);
}

#[test]
fn an_array_that_departs_from_its_form_is_unread() {
    let changed = |from: &[u8], to: &[u8]| {
        let array = record(&array_of(CLASS, THREE));
        let at = find_iter(&array, from).next().expect("bytes to change");
        [&array[..at], to, &array[at + from.len()..]].concat()
    };
    let whole = record(&array_of(CLASS, THREE));
    for (case, body) in [
        (
            "another value after an edge",
            changed(b"\x0d\x01", b"\x0d\0"),
        ),
        ("an edge twice", changed(b"\x0d\x01", b"\x0c\x01")),
        (
            "a count above the entries",
            changed(b"\xf8\x03", b"\xf8\x04"),
        ),
        (
            "a count below the entries",
            changed(b"\xf8\x03", b"\xf8\x02"),
        ),
        (
            "a count above the row",
            changed(b"\xf8\x03", b"\xf8\xbf\xff"),
        ),
        ("no entries", changed(b"\xf8\x03", b"\xf8\0")),
        ("no closing reference", changed(b"\xf3\xf7\x80\xb7", b"")),
        // The record is then a later field.
        (
            "a null record before it",
            changed(b"\0\xe3\xe3", b"\0\xe1\xe3\xe3"),
        ),
        ("two arrays", [&whole[..], &whole].concat()),
    ] {
        let blend = row(50, SchemaClass::Round, &body);
        assert!(read(&[labelled(CLASS), blend]).is_empty(), "{case}");
    }
}

#[test]
fn a_row_of_another_feature_class_lists_no_blend_edges() {
    let cut = row(50, SchemaClass::Cut, &record(&array_of(CLASS, THREE)));
    assert!(read(&[labelled(CLASS), cut]).is_empty());
}
