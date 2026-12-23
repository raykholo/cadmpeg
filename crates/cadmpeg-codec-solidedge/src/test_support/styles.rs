// SPDX-License-Identifier: Apache-2.0
//! Synthetic style tables, styled body records and face style attributes
//! (`docs/formats/solidedge.md` §12.3, §12.4).

use cadmpeg_test_support::bytes::put_u32;

fn word(bytes: &mut Vec<u8>, value: u32) {
    bytes.extend(value.to_le_bytes());
}

/// A `StyleManager` object body, frame excluded, whose entries are the style
/// index, the style object and the style name.
pub(crate) fn style_manager(entries: &[(u32, u32, &str)]) -> Vec<u8> {
    let mut bytes = Vec::new();
    word(&mut bytes, u32::try_from(entries.len()).unwrap());
    word(
        &mut bytes,
        entries.iter().map(|entry| entry.0).max().unwrap_or(0),
    );
    for (index, object, name) in entries {
        for value in [*index, *object, 1, 0] {
            word(&mut bytes, value);
        }
        word(
            &mut bytes,
            u32::try_from(name.encode_utf16().count()).unwrap(),
        );
        bytes.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
        bytes.extend([0; 10]);
    }
    bytes
}

/// A `JStyle3d Object` body, frame excluded, with a material whose specular
/// colour is 0.5, ambient colour is 0.25 and emission is 0.
pub(crate) fn surface_style(diffuse: [f32; 3], opacity: f32) -> Vec<u8> {
    let mut bytes = Vec::new();
    for value in [0xffff_fffe, 1, 1] {
        word(&mut bytes, value);
    }
    bytes.extend([1, 3, 0, 0, 0, 0, 0, 1, 0, 0xff, 0xff]);
    bytes.extend(1.0_f32.to_le_bytes());
    bytes.push(1);
    word(&mut bytes, 1);
    let rest = [[0.5; 3], [0.25; 3], [0.0; 3]].concat();
    for value in diffuse.into_iter().chain(rest).chain([0.75, opacity]) {
        bytes.extend(value.to_le_bytes());
    }
    bytes
}

fn header(marker: u8) -> Vec<u8> {
    vec![1, 0, 1, marker]
}

/// A design body record with the marker `0x04`.
pub(crate) fn short_body_record(body: u32, style: u32, features: &[u32]) -> Vec<u8> {
    let mut bytes = header(0x04);
    word(&mut bytes, body);
    word(&mut bytes, style);
    bytes.push(1);
    word(&mut bytes, features[0]);
    word(&mut bytes, u32::try_from(features.len()).unwrap());
    for feature in features {
        word(&mut bytes, *feature);
    }
    bytes
}

/// A design body record with the marker `0x9c`.
pub(crate) fn copied_body_record(body: u32, style: u32, features: &[u32]) -> Vec<u8> {
    let mut bytes = header(0x9c);
    word(&mut bytes, 0x0c);
    word(&mut bytes, body);
    word(&mut bytes, style);
    bytes.push(2);
    word(&mut bytes, 5);
    bytes.extend(b"1+1+1");
    word(&mut bytes, u32::try_from(features.len()).unwrap());
    for feature in features {
        word(&mut bytes, *feature);
    }
    word(&mut bytes, 9);
    bytes.extend(b"Function\0");
    word(&mut bytes, 1);
    bytes
}

/// `owner`, a part owner of §12.3 with its frame, with its own style word.
pub(crate) fn owner_style(mut owner: Vec<u8>, style: u32) -> Vec<u8> {
    let at = 100;
    owner[at..at + 16].copy_from_slice(&crate::layout::part_owner_style::GUID_VALUE);
    put_u32(&mut owner, at + 20, style);
    owner
}

/// `partition` with a `SolidEdge/Styles` attribute of the values `words` on
/// the node `owner`.
pub(crate) fn with_styles(mut partition: Vec<u8>, owner: u16, words: &[u32]) -> Vec<u8> {
    const NAME: &[u8] = b"SolidEdge/Styles";
    const KEY: u16 = 30;
    const DEFINITION: u16 = 31;
    const VALUES: u16 = 32;
    const ATTRIBUTE: u16 = 33;
    partition.truncate(partition.len() - 4);
    let mut node = |kind: u16, count: usize, index: u16, fields: &[u8]| {
        partition.extend(kind.to_be_bytes());
        partition.extend(u32::try_from(count).unwrap().to_be_bytes());
        partition.extend(index.to_be_bytes());
        partition.extend(fields);
    };
    let pointers = |values: &[u16]| {
        values
            .iter()
            .flat_map(|value| value.to_be_bytes())
            .collect::<Vec<_>>()
    };
    node(79, NAME.len(), KEY, NAME);
    let values: Vec<u8> = words.iter().flat_map(|value| value.to_be_bytes()).collect();
    node(82, words.len(), VALUES, &values);
    let mut definition = pointers(&[1, KEY]);
    definition.extend(9_u32.to_be_bytes());
    definition.extend([0; 8]);
    definition.extend(pointers(&[1]));
    definition.extend([1; 14]);
    definition.push(1);
    node(80, 1, DEFINITION, &definition);
    let mut attribute = 7_u32.to_be_bytes().to_vec();
    attribute.extend(pointers(&[DEFINITION, owner, 1, 1, 1, 1, VALUES]));
    node(81, 1, ATTRIBUTE, &attribute);
    partition.extend([0, 1, 0, 1]);
    partition
}
