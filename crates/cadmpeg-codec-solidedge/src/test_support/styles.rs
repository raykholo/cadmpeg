// SPDX-License-Identifier: Apache-2.0
//! Synthetic style tables and styled body records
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

/// A design body record of the short form with a body identifier and a style.
pub(crate) fn styled_body_record(body: u32, style: u32, features: &[u32]) -> Vec<u8> {
    let mut bytes = super::body_record(1, 0x0c, features[0], features, "");
    put_u32(&mut bytes, 8, body);
    put_u32(&mut bytes, 12, style);
    bytes
}
