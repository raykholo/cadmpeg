// SPDX-License-Identifier: Apache-2.0
//! Lanes that hold the object of one Delete Face or Move Face.

use super::hops::EdgeLane;
use crate::layout::delete_face_list_tail;
use crate::layout::identity_reference_header::MARKER_VALUE;
use crate::records::{
    Feature, FeatureHistory, FeatureInputLane, FeatureInputName, FeatureSource, ObjectId,
};
use std::collections::BTreeMap;

/// The offset of the path marker from the class tag of a listed face.
pub(crate) const FACE_MARKER: usize = 106;

/// The offset of the first object after the feature name.
pub(crate) const OBJECT: usize = 16;

const LIST_WRAPPER: [u8; 2] = [0x31, 0x81];

/// The document of a face's first hop.
#[derive(Clone, Copy)]
pub(crate) enum Document {
    Reference,
    /// Written in place, the number of bytes after its configuration name.
    InPlace(usize),
}

/// A listed face whose path is one hop of the producer `producer` with the
/// own word `local`.
pub(crate) fn face(owners: [u32; 2], producer: u32, local: u32, document: Document) -> Vec<u8> {
    let mut bytes = vec![0x30, 0x81, 0x2d, 0x80, 2, 0, 0, 0, 0x40, 0, 0];
    bytes.extend(owners.iter().flat_map(|owner| owner.to_le_bytes()));
    bytes.resize(FACE_MARKER - 12, 0);
    bytes.extend(1u32.to_le_bytes());
    bytes.extend([0, 2, 0, 0, 7, 0, 0, 0]);
    bytes.extend(MARKER_VALUE);
    bytes.extend([0, 0]);
    bytes.extend([0x40, 0x81, 0, 0, 0x23, 0x81]);
    match document {
        Document::Reference => bytes.extend([0x31, 0x01]),
        Document::InPlace(tail) => {
            bytes.extend([0x25, 0x81, 0x26, 0x01, 0x27, 0x01, 2, 0, 0]);
            bytes.extend(0x5000_0000u32.to_le_bytes());
            bytes.extend([0xff, 0xfe, 0xff, 0].repeat(3));
            bytes.extend([0; 18]);
            bytes.extend([0xff, 0xfe, 0xff, 1, b'A', 0]);
            bytes.resize(bytes.len() + tail, 0);
        }
    }
    bytes.extend(producer.to_le_bytes());
    bytes.extend(0x5100_0000u32.to_le_bytes());
    bytes.extend(local.to_le_bytes());
    bytes.extend([0; 8]);
    bytes
}

/// The face list of a Delete Face that states `count` faces and holds
/// `faces`, with the tail of a deletion that extends the neighbouring faces.
pub(crate) fn delete_list(count: u16, faces: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = 1u32.to_le_bytes().to_vec();
    bytes.extend(count.to_le_bytes());
    for face in faces {
        bytes.extend(LIST_WRAPPER);
        bytes.extend(face);
    }
    bytes.extend(delete_face_list_tail::WORDS_VALUE);
    bytes.extend([0; 8]);
    bytes
}

/// The motion of `mode` by 2 mm or 0.5 rad, along `line` where it is stored,
/// and the face list of `faces` with the sense `sense`.
pub(crate) fn move_list(
    mode: u32,
    line: Option<[f64; 3]>,
    sense: u32,
    count: u16,
    faces: &[Vec<u8>],
) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend(0.002f64.to_le_bytes());
    bytes.extend(0.5f64.to_le_bytes());
    bytes.extend(mode.to_le_bytes());
    match line {
        None => bytes.extend([0, 0]),
        Some(direction) => {
            bytes.extend([0x50, 0x81, 1, 0, 0, 0, 1, 0, 0x52, 0x81]);
            bytes.extend([0; 60]);
            bytes.extend(
                [0.001, 0.002, 0.003]
                    .into_iter()
                    .chain(direction)
                    .flat_map(f64::to_le_bytes),
            );
            bytes.extend([0; 6]);
            bytes.extend(3u32.to_le_bytes());
        }
    }
    bytes.extend(sense.to_le_bytes());
    bytes.extend(1u32.to_le_bytes());
    bytes.extend(count.to_le_bytes());
    for (index, face) in faces.iter().enumerate() {
        if index > 0 {
            bytes.extend([0, 0]);
        }
        bytes.extend(face);
    }
    bytes.extend([0; 16]);
    bytes
}

/// The lane whose one feature object, named `name` with the source identifier
/// `source`, holds `object`.
pub(crate) fn lane(name: &str, source: u32, object: &[u8]) -> FeatureInputLane {
    let mut lane = EdgeLane::new();
    lane.append_bytes(&[0; OBJECT]).append_bytes(object);
    let mut lane = lane.lane();
    lane.names = vec![FeatureInputName {
        id: "name".into(),
        parent: "lane".into(),
        ordinal: 0,
        offset: 0,
        value: name.into(),
        object_id: ObjectId::from_value(source),
    }];
    lane
}

/// The history whose one feature `edit`, named `Edit` with the source
/// identifier `7`, is of the class `class`.
pub(crate) fn history(class: &str) -> FeatureHistory {
    FeatureHistory {
        id: "history".into(),
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features: vec![Feature {
            id: "edit".into(),
            parent: "history".into(),
            xml_tag: "Feature".into(),
            tree_parent: None,
            source_id: FeatureSource::from_value(7),
            ordinal: 0,
            name: "Edit".into(),
            kind: "Edit".into(),
            input_class: Some(class.into()),
            suppressed: false,
            parameters: BTreeMap::from([(cadmpeg_core::nonblank_literal!("D1"), "2".into())]),
            dimension_properties: BTreeMap::new(),
            properties: BTreeMap::new(),
            text: None,
            content: Vec::new(),
        }],
    }
}
