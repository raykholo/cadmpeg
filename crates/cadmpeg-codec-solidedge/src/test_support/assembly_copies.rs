// SPDX-License-Identifier: Apache-2.0
//! Synthetic assembly copy definitions (`docs/formats/solidedge.md` §9.16).

use super::assembly::{assembly_document_with_objects, OccurrenceSpec, SiteSpec};
use super::{assembly_copy_body, put_reals, put_words, Object};

/// The classes of a copy definition, after the classes of an assembly.
const CLASSES: [&str; 5] = [
    "CLSID_JAssemblyCopyFeature",
    "JAsmRefPlane",
    "CLSID_JExtRefObject",
    "CLSID_JAssemblyCopyReference",
    "CLSID_JMCoordinateSystem",
];
/// The object of the copy definition.
pub(crate) const COPY_OBJECT: u32 = 50;
const COPY_PLANE_OBJECT: u32 = 51;
const COPY_REFERENCE_OBJECT: u32 = 52;
/// The object of the coordinate system of a copy from another assembly.
pub(crate) const COPY_SYSTEM_OBJECT: u32 = 53;
/// The external reference of the first row.
const FIRST_EXTERNAL: u32 = 60;
const NAME: &str = "Synthetic copy";
/// The row-major identity rotation.
const IDENTITY: [f64; 9] = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0];

/// One mirrored occurrence of a copy definition.
pub(crate) struct CopyRow {
    pub(crate) seed: u32,
    pub(crate) result: u32,
    /// The result identifier at the end of the row.
    pub(crate) repeat: u32,
    pub(crate) form: u32,
    pub(crate) rotation: [f64; 9],
    /// In metres.
    pub(crate) translation: [f64; 3],
}

/// An assembly copy definition.
pub(crate) struct AssemblyCopySpec<'a> {
    pub(crate) rows: &'a [CopyRow],
    /// The point of the mirror plane, in metres.
    pub(crate) point: [f64; 3],
    pub(crate) normal: [f64; 3],
    pub(crate) x_axis: [f64; 3],
    /// The site of the source assembly, or `None` for seeds of this assembly.
    pub(crate) source: Option<u32>,
    /// The translation of the closing placement, in metres.
    pub(crate) closing: [f64; 3],
}

fn row_bytes(row: &CopyRow, external: u32) -> Vec<u8> {
    let mut head = Vec::new();
    head.extend_from_slice(&2_u32.to_le_bytes());
    head.extend_from_slice(&20_u32.to_le_bytes());
    head.extend("References".encode_utf16().flat_map(u16::to_le_bytes));
    head.extend_from_slice(&4_u32.to_le_bytes());
    let mut bytes = head.clone();
    for id in [row.seed, row.result, external] {
        bytes.extend_from_slice(&id.to_le_bytes());
    }
    bytes.extend(head);
    bytes.extend_from_slice(&row.repeat.to_le_bytes());
    bytes
}

fn definition_body(spec: &AssemblyCopySpec<'_>) -> Vec<u8> {
    let (reference, system) = match spec.source {
        Some(_) => (COPY_REFERENCE_OBJECT, COPY_SYSTEM_OBJECT),
        None => (0, 0),
    };
    let mut body = assembly_copy_body(NAME, reference, COPY_PLANE_OBJECT);
    body.extend_from_slice(&system.to_le_bytes());
    body.extend([0; 16]);
    body.extend_from_slice(&u32::try_from(spec.rows.len()).unwrap().to_le_bytes());
    for (row, external) in spec.rows.iter().zip(FIRST_EXTERNAL..) {
        body.extend(row_bytes(row, external));
    }
    for value in IDENTITY.iter().chain(&spec.closing).chain(&[1.0]) {
        body.extend_from_slice(&value.to_le_bytes());
    }
    body.extend([0; 3]);
    body
}

fn plane_body(spec: &AssemblyCopySpec<'_>) -> Vec<u8> {
    let mut body = vec![0; 4];
    let name = "Plane";
    body.extend_from_slice(&u32::try_from(name.len()).unwrap().to_le_bytes());
    body.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
    body.extend([0; 8]);
    for value in spec.point.iter().chain(&spec.normal).chain(&spec.x_axis) {
        body.extend_from_slice(&value.to_le_bytes());
    }
    body
}

fn external_body(row: &CopyRow) -> Vec<u8> {
    let mut body = vec![0; 172 - 8];
    put_words(&mut body, 56, &[row.form]);
    put_reals(&mut body, 68, &row.rotation);
    put_reals(&mut body, 140, &row.translation);
    put_reals(&mut body, 164, &[1.0]);
    body
}

/// An assembly document with the copy definition `spec`.
pub(crate) fn assembly_copy_document(
    occurrences: &[OccurrenceSpec],
    sites: &[SiteSpec<'_>],
    spec: &AssemblyCopySpec<'_>,
) -> Vec<u8> {
    let mut objects = vec![
        (0, COPY_OBJECT, definition_body(spec)),
        (1, COPY_PLANE_OBJECT, plane_body(spec)),
    ];
    if let Some(site) = spec.source {
        let mut body = vec![0; 60 - 8];
        put_words(&mut body, 11, &[site]);
        objects.push((3, COPY_REFERENCE_OBJECT, body));
        objects.push((4, COPY_SYSTEM_OBJECT, vec![0; 16]));
    }
    for (row, external) in spec.rows.iter().zip(FIRST_EXTERNAL..) {
        objects.push((2, external, external_body(row)));
    }
    assembly_document_with_objects(occurrences, sites, &CLASSES, |first| {
        objects
            .into_iter()
            .map(|(class, id, body)| Object {
                id,
                form: first + class,
                flags: 0,
                body,
            })
            .collect()
    })
}
