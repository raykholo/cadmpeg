// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::*;
use crate::psm::SpaceMap;
use crate::test_support::{
    cluster_and_map, part_body, slot_object, type_table, Object as Stored, Slot,
};
use cadmpeg_ir::design::names::NativeNameValue;

fn body_proxy(identifier: u16) -> Vec<u8> {
    let mut bytes = vec![0; crate::layout::proxy_design_body_name::LEN];
    let at = crate::layout::proxy_design_body_name::IDENTIFIER;
    bytes[at..at + 4].copy_from_slice(&u32::from(identifier).to_le_bytes());
    bytes[8..].to_vec()
}

fn read(plane: bool, operation: f64, flags: [f64; 2]) -> Result<FeatureOperation, String> {
    let mut body = part_body("JMMultibodyBooleanFunction");
    let end = body.len();
    body.resize(end + 212, 0);
    for (after, id) in [
        (72, 10_u32),
        (104, 20),
        (124, 400),
        (152, 401),
        (180, 402),
        (208, 403),
    ] {
        body[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
    }
    let tool = if plane {
        let mut bytes = vec![0; 53];
        for (offset, values) in [(5, [0.0_f64, 0.0, 0.005]), (29, [0.0, 0.0, 1.0])] {
            for (i, value) in values.iter().enumerate() {
                bytes[offset + i * 8..offset + (i + 1) * 8].copy_from_slice(&value.to_le_bytes());
            }
        }
        Stored {
            id: 20,
            form: 2,
            flags: 0,
            body: bytes,
        }
    } else {
        Stored {
            id: 20,
            form: 0,
            flags: 0,
            body: body_proxy(12),
        }
    };
    let mut objects = vec![
        Stored {
            id: 10,
            form: 0,
            flags: 0,
            body: body_proxy(11),
        },
        tool,
        Stored {
            id: 30,
            form: 3,
            flags: 0,
            body,
        },
    ];
    for (id, value) in [
        (400, operation),
        (401, 0.000001),
        (402, flags[0]),
        (403, flags[1]),
    ] {
        let mut number = slot_object(id, Slot::Double(value)).unwrap();
        number.form = 1;
        objects.push(number);
    }
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(
        &[
            "CLSID_JMTopologyProxy",
            "Double Value Object",
            "ReferencePlaneObject",
            "CLSID_JMPart",
        ],
        &[],
    ))
    .unwrap();
    multibody(&cluster, &types, &cluster.object(30).unwrap(), end + 8)
}

fn selected_name<O: MemberOrder>(selection: &Selection<O>) -> &NativeNameValue {
    let Picks::Named(picks) = &selection.picks else {
        panic!("expected a body name");
    };
    &picks.as_slice()[0].native.as_ref().unwrap().value
}

#[test]
fn solid_intersection_names_distinct_design_bodies_and_consumes_the_tool() {
    let FeatureOperation::Combine(combine) = read(false, 44.0, [0.0, 0.0]).unwrap() else {
        panic!("expected a combination");
    };
    assert_eq!(combine.op, Some(BooleanOp::Intersect));
    assert_eq!(combine.tools_after, Some(ToolDisposition::Consumed));
    assert_eq!(
        *selected_name(combine.target.as_ref().unwrap()),
        NativeNameValue::Integers(vec![12])
    );
    assert_eq!(
        *selected_name(&combine.tools),
        NativeNameValue::Integers(vec![11])
    );
}

#[test]
fn plane_intersection_keeps_both_pieces_as_design_bodies() {
    let FeatureOperation::Split(split) = read(true, 44.0, [1.0, 1.0]).unwrap() else {
        panic!("expected a split");
    };
    let SplitMode::ByTools {
        targets: Some(targets),
        tools: SplitTool::Plane(plane),
        kept: Some(Kept::All {
            form: Some(PieceForm::Bodies),
        }),
        ..
    } = &split.mode
    else {
        panic!("expected both body pieces");
    };
    assert_eq!(*selected_name(targets), NativeNameValue::Integers(vec![11]));
    assert!((plane.resolved.as_ref().unwrap().origin.get().z - 5.0).abs() < 1e-9);
}

#[test]
fn an_unknown_operation_or_unpaired_flags_stay_unread() {
    assert!(read(false, 45.0, [0.0, 0.0]).is_err());
    assert!(read(false, 44.0, [0.0, 1.0]).is_err());
}

#[test]
fn a_face_split_keeps_planar_witnesses_on_the_target_feature() {
    let mut owner = part_body("JMSplitFaceAssocFunc");
    let end = owner.len();
    owner.resize(end + 248, 0);
    for (offset, id) in [(72, 10_u32), (104, 20), (244, 5)] {
        owner[end + offset..end + offset + 4].copy_from_slice(&id.to_le_bytes());
    }
    let mut proxy = Vec::new();
    for value in [0x10_u32, 0x80000000, 5] {
        proxy.extend_from_slice(&value.to_le_bytes());
    }
    proxy.extend_from_slice(&[
        0x76, 0xe3, 0xfe, 0x7c, 0x16, 0x3a, 0xce, 0x11, 0x9a, 0x5e, 8, 0, 0x36, 0x9b, 0x41, 2, 14,
    ]);
    for value in [0.0_f64, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0] {
        proxy.extend_from_slice(&value.to_le_bytes());
    }
    let mut plane = vec![0; 53];
    for (offset, values) in [(5, [0.0_f64, 0.0, 0.0]), (29, [1.0, 0.0, 0.0])] {
        for (i, value) in values.iter().enumerate() {
            plane[offset + i * 8..offset + (i + 1) * 8].copy_from_slice(&value.to_le_bytes());
        }
    }
    let (bytes, map) = cluster_and_map(&[
        Stored {
            id: 5,
            form: 3,
            flags: 0,
            body: part_body("JMProtrusionFunction"),
        },
        Stored {
            id: 10,
            form: 0,
            flags: 0,
            body: proxy,
        },
        Stored {
            id: 20,
            form: 2,
            flags: 0,
            body: plane,
        },
        Stored {
            id: 30,
            form: 3,
            flags: 0,
            body: owner,
        },
    ]);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(
        &[
            "CLSID_JMTopologyProxy",
            "Double Value Object",
            "ReferencePlaneObject",
            "CLSID_JMPart",
        ],
        &[],
    ))
    .unwrap();
    let listed = [5, 30].map(|object| Listed {
        object,
        kind: Kind::Function(None),
        suppressed: Some(false),
    });
    let FeatureOperation::Split(split) = split_face(
        &cluster,
        &types,
        &listed,
        30,
        &cluster.object(30).unwrap(),
        end + 8,
    )
    .unwrap() else {
        panic!("expected a face split");
    };
    let SplitMode::ByTools {
        targets: Some(targets),
        tools: SplitTool::Plane(_),
        kept: Some(Kept::All {
            form: Some(PieceForm::Faces),
        }),
        ..
    } = &split.mode
    else {
        panic!("expected all face pieces");
    };
    let Picks::Named(picks) = &targets.picks else {
        panic!("expected face picks");
    };
    let pick = &picks.as_slice()[0];
    assert_eq!(
        pick.target,
        PickTarget::Native {
            within: Some(cadmpeg_ir::design::selection::NativeOwner::Feature(
                feature_id(5)
            ))
        }
    );
    assert!(matches!(
        pick.witness.as_ref().unwrap().surface,
        Some(cadmpeg_ir::geometry::InlineSurface::Plane(_))
    ));
}
