// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::{
    cluster_and_map, document, navigator_body, part_body, part_body_with_profile, profile_group,
    slot_object, type_table, Member2d, Object, ProfileFrame, Slot, EXTENT_CLASSES,
};

pub(crate) type Line = ([f64; 3], [f64; 3], f64);
pub(crate) const LINES: [Line; 2] = [
    ([0.0; 3], [1.0, 0.0, 0.0], 0.010),
    ([0.010, 0.0, 0.0], [0.0, 1.0, 0.0], 0.020),
];

pub(crate) fn line_geometry((start, direction, length): Line) -> Vec<u8> {
    let mut bytes = vec![3];
    for value in start.into_iter().chain(direction).chain([0.0, length]) {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes
}

pub(crate) fn proxy_body(lines: &[Line], sources: &[u32]) -> Vec<u8> {
    let mut body = Vec::new();
    for source in sources {
        for word in [0x10, 0x80000000, *source] {
            body.extend_from_slice(&word.to_le_bytes());
        }
    }
    for line in lines {
        body.extend_from_slice(&[
            0x74, 0x0c, 0x54, 0x25, 0x15, 0x3a, 0xce, 0x11, 0x9a, 0x5e, 8, 0, 0x36, 0x9b, 0x41, 2,
        ]);
        body.extend(line_geometry(*line));
    }
    body
}

fn construction_body(function: &str) -> Vec<u8> {
    let mut body = vec![0; 128];
    body.extend_from_slice(&0_u32.to_le_bytes());
    body.extend_from_slice(&u32::try_from(function.len() + 1).unwrap().to_le_bytes());
    body.extend_from_slice(function.as_bytes());
    body.push(0);
    body
}

fn list(body: &mut Vec<u8>, ids: &[u32]) {
    for word in [0x80000010, u32::try_from(ids.len()).unwrap(), 0x80000000] {
        body.extend_from_slice(&word.to_le_bytes());
    }
    for id in ids {
        body.extend_from_slice(&id.to_le_bytes());
        body.extend_from_slice(&[0xab; 16]);
    }
}

fn model(features: Vec<Object>, mut extra: Vec<Object>) -> Vec<u8> {
    let ids: Vec<_> = features.iter().map(|o| o.id).collect();
    let mut objects = features;
    objects.extend((1..=3).map(|id| Object {
        id,
        form: 0,
        flags: 0,
        body: vec![0; 8],
    }));
    objects.push(Object {
        id: 7,
        form: 3,
        flags: 0,
        body: vec![0; 8],
    });
    objects.push(Object {
        id: 5000,
        form: 4,
        flags: 0,
        body: navigator_body([1, 2, 3], &ids),
    });
    objects.append(&mut extra);
    objects.sort_by_key(|o| o.id);
    let (cluster, map) = cluster_and_map(&objects);
    let mut classes = EXTENT_CLASSES.to_vec();
    classes.extend(["CLSID_JMConstruction", "CLSID_JMTopologyProxy"]);
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

pub(crate) fn construction_sweep_document() -> Vec<u8> {
    let mut sketch = construction_body("JMSketch3DFeatureRecompute");
    sketch.resize(sketch.len() + 422, 0);
    sketch.extend_from_slice(&2_u32.to_le_bytes());
    for line in LINES {
        sketch.extend_from_slice(&[1, 2, 3, 4, 5, 6]);
        sketch.extend(line_geometry(line));
    }
    let mut derived = construction_body("SEDerivedCurveAssocFunction");
    derived.resize(derived.len() + 88, 0);
    list(&mut derived, &[2001, 2002]);
    let mut sweep = part_body("JMMultiSweepProtrusionFunction");
    let end = sweep.len();
    sweep.resize(end + 60, 0);
    list(&mut sweep, &[2003]);
    list(&mut sweep, &[1001]);
    sweep.resize(end + 476, 0);
    sweep[end + 472..end + 476].copy_from_slice(&20_u32.to_le_bytes());
    let mut extra = vec![
        Object {
            id: 2001,
            form: 18,
            flags: 0,
            body: proxy_body(&LINES[..1], &[10]),
        },
        Object {
            id: 2002,
            form: 18,
            flags: 0,
            body: proxy_body(&LINES[1..], &[10]),
        },
        Object {
            id: 2003,
            form: 18,
            flags: 0,
            body: proxy_body(&LINES, &[10, 20]),
        },
    ];
    let frame = ProfileFrame {
        origin: [0.0; 3],
        normal: [1.0, 0.0, 0.0],
        x_axis: [0.0, 1.0, 0.0],
    };
    extra.extend(profile_group(
        1000,
        &frame,
        1,
        1100,
        &[Member2d::Circle([0.0, 0.0, 0.001])],
    ));
    model(
        vec![
            Object {
                id: 10,
                form: 17,
                flags: 0,
                body: sketch,
            },
            Object {
                id: 20,
                form: 17,
                flags: 0,
                body: derived,
            },
            Object {
                id: 30,
                form: 1,
                flags: 0,
                body: sweep,
            },
        ],
        extra,
    )
}

pub(crate) fn plane_boolean_document(side: f64) -> Vec<u8> {
    let frame = ProfileFrame {
        origin: [0.0; 3],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let mut extra = profile_group(
        1000,
        &frame,
        1,
        1100,
        &[Member2d::Circle([0.0, 0.0, 0.004])],
    );
    let mut target = part_body_with_profile("JMProtrusionFunction", 72, 1001);
    let end = target.len() - 76;
    target.resize(end + 188, 0);
    for (after, id, value) in [
        (100, 400_u32, Slot::Double(13.0)),
        (128, 401, Slot::Double(2.0)),
        (184, 402, Slot::Dim(0.025)),
    ] {
        target[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
        extra.push(slot_object(id, value).unwrap());
    }
    let mut boolean = part_body("JMBooleanFunction");
    let end = boolean.len();
    boolean.resize(end + 188, 0);
    for (after, id) in [(72, 2000_u32), (100, 403), (156, 404), (184, 10)] {
        boolean[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
    }
    extra.push(slot_object(403, Slot::Double(1.0)).unwrap());
    extra.push(slot_object(404, Slot::Double(side)).unwrap());
    let mut plane = vec![0; 53];
    for (offset, values) in [(5, [0.0_f64, 0.0, 0.010]), (29, [0.0, 0.0, 1.0])] {
        for (i, value) in values.iter().enumerate() {
            plane[offset + i * 8..offset + (i + 1) * 8].copy_from_slice(&value.to_le_bytes());
        }
    }
    extra.push(Object {
        id: 2000,
        form: 0,
        flags: 0,
        body: plane,
    });
    model(
        vec![
            Object {
                id: 10,
                form: 1,
                flags: 0,
                body: target,
            },
            Object {
                id: 20,
                form: 1,
                flags: 0,
                body: boolean,
            },
        ],
        extra,
    )
}
