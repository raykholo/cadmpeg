// SPDX-License-Identifier: Apache-2.0
//! Bytes of a part with one blend feature.

use super::build_prt;

/// The bytes that follow the form in the blend's row: a generated-entity table
/// with a start cap (class `204`) and an end cap (class `203`).
pub(crate) const BOTH_CAPS: &[u8] =
    b"\xf8\x02\xf7\x1d\xfb\xe3\x4d\x80\xcc\x00\xe4\xe3\x4e\x80\xcb\x00\xe4\xe3";
/// The same table with the start cap alone.
pub(crate) const START_CAP: &[u8] = b"\xf8\x01\xf7\x1d\xfb\xe3\x4d\x80\xcc\x00\xe4\xe3";

/// A part whose feature 42 has form 8 (blend).
pub(crate) struct BlendPart<'a> {
    /// The number of sections that the feature owns.
    pub(crate) sections: usize,
    /// The flip that the later sections store for datum plane 4. The first
    /// section stores a clear flip.
    pub(crate) later_flip: u8,
    /// Whether the feature removes material (class 916, not 917).
    pub(crate) cut: bool,
    /// The recipe name of the feature name record.
    pub(crate) recipe: Option<&'a str>,
    /// The bytes of the feature row after the form.
    pub(crate) row_tail: &'a [u8],
}

impl Default for BlendPart<'_> {
    fn default() -> Self {
        Self {
            sections: 2,
            later_flip: 0,
            cut: false,
            recipe: None,
            row_tail: &[],
        }
    }
}

/// A datum plane at zero offset that is normal to `axis`.
fn datum(id: u8, axis: usize) -> Vec<u8> {
    let mut slots: [&[u8]; 6] = [b"\x46\x08\0\0\0\0\0\0"; 6];
    for slot in slots.iter_mut().skip(3) {
        *slot = b"\x2d\x08\0\0\0\0\0\0";
    }
    for offset in [axis, axis + 3] {
        slots[offset] = b"\x18";
    }
    let mut plane = b"\xe0\x01geom_id\0".to_vec();
    plane.push(id);
    plane.extend_from_slice(b"\xe0\x01feat_id\0");
    plane.push(id - 1);
    plane.extend_from_slice(b"outline\0\xf9\x02\x03");
    plane.extend(slots.concat());
    plane
}

/// A positional segment table: the elided prototype, then a triangle of the
/// lines 5, 6 and 7.
fn triangle() -> Vec<u8> {
    let mut segments = b"\xe3S2D0001\0\xf8\x04\xf7\x01\xfb\xe2\xf2\xf7\x01\xe2".to_vec();
    for [start, end, external_id] in [[1, 2, 5], [2, 3, 6], [3, 1, 7]] {
        segments.extend_from_slice(&[2, 0, 0, 0, start, end, 0xf6, 0, 0xf6, 0xf6, 0xf6]);
        segments.extend_from_slice(&[external_id, 0xe2, 0xe3]);
    }
    segments
}

/// A positional placement on `sketch_plane` with the reference planes 2 and 4.
fn placement(name: &[u8], sketch_plane: u8, flip: u8) -> Vec<u8> {
    let mut record = vec![7];
    record.extend_from_slice(name);
    record.extend_from_slice(&[0, 0, 0xf6, 0xe1, 0xf6, sketch_plane, 0]);
    record.extend_from_slice(b"\xf8\x02\xf7\x80\x91\xfb\xe2\xf7\x80\x92");
    record.extend_from_slice(&[2, 5, 0xf6, 0, 0xf6, 0, 0xf2, 0xf7, 0x80, 0x91, 0xe2]);
    record.extend_from_slice(&[4, 5, 0xf6, 1, 0xf6, flip, 0xe3]);
    record
}

/// The first section stores its frame, on `z = 0`. The later sections lie on
/// plane 119 of `NovisGeom`, on `z = 20`. All refer to the datum planes 2 and 4.
pub(crate) fn blend_part(part: &BlendPart<'_>) -> Vec<u8> {
    let identity = b"\x0f\x18\xe4\x18\x0f\x18\x18\x18\x0f";
    let mut plane = b"srf_array\0\xf8\x01\x77\x22\x03\x01\xf6\x00\x18\xe3".to_vec();
    plane.extend_from_slice(identity);
    plane.extend_from_slice(b"\x18\x18\x2f\x34\x00\xe1\xe3");

    let mut definitions = b"feat_defs_917\0template\0".to_vec();
    for section in 0..part.sections {
        definitions.extend_from_slice(b"\xe0\x01feat_id\0\x2a\xe0\x00ref_model_info\0");
        definitions.extend(triangle());
        if section == 0 {
            definitions.extend(placement(b"NONAME", 6, 0));
            definitions.extend_from_slice(b"\xf7\x80\x93");
            definitions.extend_from_slice(identity);
            definitions.extend_from_slice(b"\x18\x18\x18\xe1\xe3\xe1\xe3");
        } else {
            definitions.extend(placement(b"S2D0004", 0x77, part.later_flip));
        }
    }

    let (class, name) = if part.cut {
        ([0x83, 0x94], "Cut")
    } else {
        ([0x83, 0x95], "Protrusion")
    };
    let mut row = vec![42, 0xeb, 0x04, 0xe3, 0xf6];
    row.extend(class);
    row.extend_from_slice(&[0xe1, 8]);
    row.extend_from_slice(part.row_tail);

    let mut status = format!("{name} id 42\0").into_bytes();
    if let Some(recipe) = part.recipe {
        status.extend_from_slice(b"\xf7\x01\x2a");
        status.extend(class);
        status.extend_from_slice(b"\xf6\x01Blend 1\0\xf6\x00");
        status.extend_from_slice(recipe.as_bytes());
        status.push(0);
    }
    build_prt(
        "c",
        &[
            ("ActDatums", datum(2, 0)),
            ("ActDatums", datum(4, 1)),
            ("ActDatums", datum(6, 2)),
            ("NovisGeom", plane),
            ("AllFeatur", row),
            ("FeatDefs", definitions),
            ("MdlStatus", status),
        ],
    )
}
