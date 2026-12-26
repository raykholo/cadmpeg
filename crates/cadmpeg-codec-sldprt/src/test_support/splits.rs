// SPDX-License-Identifier: Apache-2.0
//! The operand lists of split, surface-cut and split-line objects
//! (sldprt.md, "Split operands").

use super::datums::plane_record;
use super::hops::EdgeLane;
use crate::layout::scale_body_reference as reference;
use crate::layout::split_face_tail as face_tail;
use crate::layout::split_plane_tail as plane_tail;
use crate::records::{Feature, FeatureInputLane, FeatureInputName, ObjectId};
use crate::resolved_features::selections::COMPACT_EDGE_VECTOR_MARKER;

const BODY_TAG: u16 = 0x8103;
const PLANE_TAG: u16 = 0x8105;
const FACE_TAG: u16 = 0x8107;
const CHILD_TAG: u16 = 0x8109;
const VECTOR_TAG: u16 = 0x810b;
/// The tag of a repeated pointer to a body.
const BODY_POINTER: u16 = 0x8113;

/// The feature `name` of the class `class` and the feature number `source`.
pub(crate) fn feature(name: &str, class: &str, source: u32) -> Feature {
    let mut record = plane_record(name, source, source, None);
    record.input_class = Some(class.into());
    record
}

/// A lane of named objects whose operands are written in stream order.
pub(crate) struct SplitLane {
    stream: EdgeLane,
    names: Vec<FeatureInputName>,
}

impl SplitLane {
    pub(crate) fn new() -> Self {
        Self {
            stream: EdgeLane::new(),
            names: Vec::new(),
        }
    }

    /// Open the object of the feature `name` with the feature number `source`.
    pub(crate) fn object(&mut self, name: &str, source: u32) -> &mut Self {
        self.names.push(FeatureInputName {
            id: format!("name:{source}"),
            parent: "lane".into(),
            ordinal: u32::try_from(self.names.len()).unwrap(),
            offset: u64::try_from(self.stream.stream_len()).unwrap(),
            object_id: ObjectId::from_value(source),
            value: name.into(),
        });
        self.bytes(&[0; 16])
    }

    pub(crate) fn bytes(&mut self, bytes: &[u8]) -> &mut Self {
        self.stream.append_bytes(bytes);
        self
    }

    pub(crate) fn count(&mut self, count: u16) -> &mut Self {
        self.bytes(&count.to_le_bytes())
    }

    /// Declare `class` as the pointer to the next reference.
    pub(crate) fn declare(&mut self, class: &str) -> &mut Self {
        self.stream.declare(class);
        self
    }

    pub(crate) fn stream_len(&self) -> usize {
        self.stream.stream_len()
    }

    fn head(&mut self, tag: u16, flag: u8, label: u32) -> &mut Self {
        let mut head = [0; reference::LEN];
        head[reference::BODY_TAG..][..2].copy_from_slice(&tag.to_le_bytes());
        head[reference::CHILD_TAG..][..2].copy_from_slice(&CHILD_TAG.to_le_bytes());
        head[reference::FORM..][..4].copy_from_slice(&reference::FORM_VALUE.to_le_bytes());
        head[reference::FLAGS] = flag;
        head[reference::IDENTITY..][..4].copy_from_slice(&label.to_le_bytes());
        head[reference::SENTINEL..].copy_from_slice(&reference::SENTINEL_VALUE);
        self.bytes(&head)
    }

    /// The body `label` and the fields that stand after it.
    pub(crate) fn body(&mut self, label: u32) -> &mut Self {
        self.head(BODY_TAG, 0, label).bytes(&[0; 40])
    }

    /// The reference plane of the feature number `source`.
    pub(crate) fn plane(&mut self, source: u32) -> &mut Self {
        let mut tail = [0; plane_tail::LEN];
        tail[plane_tail::FEATURE..][..4].copy_from_slice(&source.to_le_bytes());
        tail[plane_tail::STAMP..][..4].copy_from_slice(&0x5a10_0001_u32.to_le_bytes());
        self.head(PLANE_TAG, 0, 0).bytes(&tail).bytes(&[0; 12])
    }

    /// The face `local` of the producer `source` on the body `label`, beside
    /// one other face.
    pub(crate) fn face(&mut self, label: u32, source: u32, local: u32) -> &mut Self {
        let mut tail = [0; face_tail::LEN];
        tail[face_tail::VECTOR_TAG..][..2].copy_from_slice(&VECTOR_TAG.to_le_bytes());
        tail[face_tail::ONE..][..4].copy_from_slice(&face_tail::ONE_VALUE.to_le_bytes());
        tail[face_tail::CELL_COUNT..][..4].copy_from_slice(&2_u32.to_le_bytes());
        tail[face_tail::SELECTOR..][..4].copy_from_slice(&[0, 2, 0, 0]);
        tail[face_tail::RECORD..][..4].copy_from_slice(&7_u32.to_le_bytes());
        tail[face_tail::MARKER..].copy_from_slice(&COMPACT_EDGE_VECTOR_MARKER);
        self.head(FACE_TAG, 0x40, label).bytes(&tail).bytes(&[0; 2]);
        for local in [local, local + 1] {
            self.bytes(&[0x3e, 0x80, 0, 0, 0x34, 0x80, 0x37, 0])
                .bytes(&source.to_le_bytes())
                .bytes(&0x5a10_0001_u32.to_le_bytes())
                .bytes(&local.to_le_bytes());
        }
        self.bytes(&[0; 12])
    }

    /// The pointer of a kept piece to the cut body `label`.
    pub(crate) fn piece(&mut self, label: u32) -> &mut Self {
        self.count(1).count(BODY_POINTER).body(label)
    }

    pub(crate) fn lane(&self) -> FeatureInputLane {
        let mut lane = self.stream.lane();
        lane.names.clone_from(&self.names);
        lane
    }
}
