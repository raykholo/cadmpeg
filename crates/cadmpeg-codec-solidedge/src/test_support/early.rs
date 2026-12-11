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

pub(crate) fn extrusion_document(depth: f64, compact: bool, function: &str) -> Vec<u8> {
    use super::{part_body_with_profile, profile_group, Member2d, ProfileFrame};
    let (view, _, _) = streams();
    let mut classes = super::EXTENT_CLASSES.to_vec();
    classes[0] = "Feature Navigator View";
    classes[1] = "PartObject";
    classes[2] = "Part Graphic Support Object";
    classes[6] = "Profile Object";
    classes[7] = "Profile2d Object";
    classes[8] = "Line Object";
    classes[15] = "JDim Object";
    let tab = function == "JMBaseTabFunction";
    let base_contour = function == "JMBaseContourFlangeFunction";
    let attached_contour = function == "JMContourFlangeFunction";
    let contour = base_contour || attached_contour;
    if attached_contour {
        classes.push("TopologyProxyObject");
    }
    let profile_after = if tab || contour { 68 } else { 72 };
    let mut body = part_body_with_profile(function, profile_after, 101);
    let end = body.len() - profile_after - 4;
    body.resize(end + 188, 0);
    let depth_slot = if function == "JMExtrudedSurfaceAssocFunc" {
        156
    } else {
        184
    };
    let operands = if base_contour {
        body.resize(end + 212, 0);
        vec![(96, 400), (124, 401), (152, 403), (180, 404), (208, 402)]
    } else if attached_contour {
        body.resize(end + 212, 0);
        vec![(96, 405), (124, 401), (152, 400), (180, 403), (208, 404)]
    } else {
        vec![
            (if tab { 96 } else { 100 }, 400),
            (if tab { 124 } else { 128 }, 401),
            (depth_slot, 402),
        ]
    };
    for (after, id) in operands {
        body[end + after..end + after + 4].copy_from_slice(&u32::to_le_bytes(id));
    }
    let mut objects = vec![
        Object {
            id: 1,
            form: 0,
            flags: 0x2000,
            body: view[16..8 + layout::LEN].to_vec(),
        },
        Object {
            id: 2,
            form: 2,
            flags: 0x2000,
            body: vec![],
        },
        Object {
            id: 10,
            form: 1,
            flags: 0x2000,
            body,
        },
    ];
    objects.extend(profile_group(
        100,
        &ProfileFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            x_axis: [1.0, 0.0, 0.0],
        },
        1,
        200,
        &[Member2d::Line([0.0, 0.0, 0.01, 0.0])],
    ));
    for (id, value) in [
        (400, if tab || contour { depth } else { 13_f64 }),
        (401, 2.0),
    ] {
        objects.push(Object {
            id,
            form: 14,
            flags: 0x2000,
            body: value.to_le_bytes().to_vec(),
        });
    }
    if contour {
        for (id, value) in [
            (403, if base_contour { 13_f64 } else { 14_f64 }),
            (404, if base_contour { 3_f64 } else { 2_f64 }),
        ] {
            objects.push(Object {
                id,
                form: 14,
                flags: 0x2000,
                body: value.to_le_bytes().to_vec(),
            });
        }
    }
    if attached_contour {
        objects.push(Object {
            id: 405,
            form: 17,
            flags: 0x2000,
            body: Vec::new(),
        });
    }
    let (size, at) = if compact { (296, 130) } else { (332, 142) };
    let mut dimension = vec![0; size - 8];
    dimension[at - 8..at].copy_from_slice(&depth.to_le_bytes());
    objects.push(Object {
        id: 402,
        form: 15,
        flags: 0x2000,
        body: dimension,
    });
    objects.sort_by_key(|object| object.id);
    let (cluster, map) = cluster_and_map(&objects);
    super::document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}
