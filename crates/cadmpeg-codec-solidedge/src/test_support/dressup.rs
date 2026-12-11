// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::{
    cluster_and_map, document, early, feature_with_groups, part_body, profile_group,
    proxy_geometry_prefix, put_reals, put_words, slot_object, type_table, Dress, Member2d, Object,
    ProfileFrame, DRESSUP_CLASSES, EXTENT_SET, MIN_BLOCK, SLOT_OBJECT,
};

/// A document with one feature of `function` whose slots hold `slots`, each
/// by its byte count after the function name. A `profile` is stored 68 bytes
/// after the name, as a hole stores it. The feature is object 10.
pub(crate) fn dressup_document(
    function: &str,
    profile: Option<(&ProfileFrame, &[Member2d])>,
    slots: &[(usize, Dress)],
) -> Vec<u8> {
    dressup_document_form(function, profile, slots, false)
}

pub(crate) fn early_dressup_document(
    function: &str,
    profile: Option<(&ProfileFrame, &[Member2d])>,
    slots: &[(usize, Dress)],
) -> Vec<u8> {
    dressup_document_form(function, profile, slots, true)
}

fn dressup_document_form(
    function: &str,
    profile: Option<(&ProfileFrame, &[Member2d])>,
    slots: &[(usize, Dress)],
    early: bool,
) -> Vec<u8> {
    let mut body = part_body(function);
    let end = body.len();
    let last = slots.iter().map(|(after, _)| *after).max().unwrap_or(0);
    body.resize(end + last.max(MIN_BLOCK) + 4, 0);
    let mut extra = Vec::new();
    if let Some((frame, members)) = profile {
        body[end + 68..end + 72].copy_from_slice(&(EXTENT_SET + 1).to_le_bytes());
        extra = profile_group(EXTENT_SET, frame, 1, 200, members);
    }
    for (index, (after, dress)) in slots.iter().enumerate() {
        let id = SLOT_OBJECT + u32::try_from(index).unwrap();
        let object = match dress {
            Dress::Value(slot) => slot_object(id, *slot),
            Dress::Proxy => Some(Object {
                id,
                form: 19,
                flags: 0,
                body: vec![0; 8],
            }),
            Dress::Edge {
                start,
                direction,
                length,
            } => {
                let mut bytes = proxy_geometry_prefix();
                bytes.push(3);
                for value in start.iter().chain(direction.iter()) {
                    bytes.extend_from_slice(&value.to_le_bytes());
                }
                for value in [0.0, *length, 0.0] {
                    bytes.extend_from_slice(&f64::to_le_bytes(value));
                }
                Some(Object {
                    id,
                    form: 19,
                    flags: 0,
                    body: bytes,
                })
            }
            Dress::Plane {
                len,
                at,
                origin,
                normal,
                axis,
            } => {
                let mut bytes = vec![0_u8; len - 8];
                bytes[at - 18..at - 8]
                    .copy_from_slice(&[0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02]);
                bytes[at - 8] = 14;
                for (index, value) in origin.iter().chain(normal).chain(axis).enumerate() {
                    let start = at - 7 + index * 8;
                    bytes[start..start + 8].copy_from_slice(&value.to_le_bytes());
                }
                Some(Object {
                    id,
                    form: 19,
                    flags: 0,
                    body: bytes,
                })
            }
            Dress::Vertex(point) => {
                let mut bytes = proxy_geometry_prefix();
                for value in point {
                    bytes.extend_from_slice(&value.to_le_bytes());
                }
                Some(Object {
                    id,
                    form: 19,
                    flags: 0,
                    body: bytes,
                })
            }
            Dress::Props(props) => {
                let mut bytes = vec![0_u8; 80 - 8];
                put_words(&mut bytes, 8, &[props.kind]);
                put_reals(&mut bytes, 12, &[props.diameter, props.head_diameter]);
                put_reals(&mut bytes, 28, &[props.head_depth, props.sink_degrees]);
                put_reals(&mut bytes, 72, &[props.depth]);
                if props.thread_depth != 0.0 {
                    bytes.resize(bytes.len().max(100 - 8), 0);
                    put_reals(&mut bytes, 92, &[props.thread_depth]);
                }
                if let Some((minor, major, designation)) = props.thread {
                    let units: Vec<u16> = designation.encode_utf16().collect();
                    bytes.resize(1073 - 8 + units.len() * 2, 0);
                    put_reals(&mut bytes, 1053, &[minor, major]);
                    put_words(&mut bytes, 1069, &[u32::try_from(units.len()).unwrap()]);
                    for (index, unit) in units.iter().enumerate() {
                        let at = 1073 - 8 + index * 2;
                        bytes[at..at + 2].copy_from_slice(&unit.to_le_bytes());
                    }
                }
                Some(Object {
                    id,
                    form: 18,
                    flags: 0,
                    body: bytes,
                })
            }
        };
        if let Some(object) = object {
            body[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
            extra.push(object);
        }
    }
    if early {
        let (view, _, _) = early::streams();
        let mut classes = DRESSUP_CLASSES.to_vec();
        classes[1] = "PartObject";
        classes[6] = "Profile Object";
        classes[7] = "Profile2d Object";
        classes[17] = "Hole2d Object";
        classes[18] = "Hole Data Holder";
        classes[19] = "TopologyProxyObject";
        classes.push("Feature Navigator View");
        classes.push("Part Graphic Support Object");
        extra.push(Object {
            id: 1,
            form: 20,
            flags: 0x2000,
            body: view[16..8 + crate::layout::early_navigator_view::LEN].to_vec(),
        });
        extra.push(Object {
            id: 2,
            form: 21,
            flags: 0x2000,
            body: Vec::new(),
        });
        extra.push(Object {
            id: 10,
            form: 1,
            flags: 0x2000,
            body,
        });
        extra.sort_by_key(|object| object.id);
        let (cluster, map) = cluster_and_map(&extra);
        return document(&[
            ("PSMcluster0", cluster),
            ("PSMspacemap/0x00000000", map),
            ("PSMtypetable", type_table(&classes, &[])),
        ]);
    }
    feature_with_groups(body, extra, &DRESSUP_CLASSES)
}
