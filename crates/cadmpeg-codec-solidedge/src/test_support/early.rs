// SPDX-License-Identifier: Apache-2.0

use super::{cluster_and_map, type_table, Object};
use crate::layout::early_navigator_view as layout;

pub(crate) fn streams() -> (Vec<u8>, Vec<u8>, Vec<u8>) {
    let mut view = vec![0; layout::LEN];
    view[layout::NAME_COUNT..layout::NAME_COUNT + 4].copy_from_slice(&31_u32.to_le_bytes());
    view[layout::NAME..layout::NAME + 31].copy_from_slice(&layout::NAME_VALUE);
    view[layout::REFERENCE_MARKER..layout::REFERENCE_MARKER + 4]
        .copy_from_slice(&16_u32.to_le_bytes());
    view[layout::REFERENCE_SCOPE..layout::REFERENCE_SCOPE + 4]
        .copy_from_slice(&0x80000000_u32.to_le_bytes());
    view[layout::GRAPHIC_SUPPORT..layout::GRAPHIC_SUPPORT + 4]
        .copy_from_slice(&2_u32.to_le_bytes());
    let function = b"JMProtrusionFunction\0";
    let mut part = vec![0; 124];
    part.extend_from_slice(&0_u32.to_le_bytes());
    part.extend_from_slice(&(function.len() as u32).to_le_bytes());
    part.extend_from_slice(function);
    let objects = [
        Object {
            id: 1,
            form: 0,
            flags: 0x2000,
            body: view[8..].to_vec(),
        },
        Object {
            id: 2,
            form: 1,
            flags: 0x2000,
            body: vec![],
        },
        Object {
            id: 3,
            form: 2,
            flags: 0x2000,
            body: part,
        },
        Object {
            id: 4,
            form: 3,
            flags: 0x2000,
            body: vec![],
        },
    ];
    let (cluster, map) = cluster_and_map(&objects);
    (
        cluster,
        map,
        type_table(
            &[
                "Feature Navigator View",
                "Part Graphic Support Object",
                "PartObject",
                "GrouFeatureObject",
            ],
            &[],
        ),
    )
}
