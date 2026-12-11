// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use crate::features::{operand_span, Kind, Listed};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{cluster_and_map, type_table, Object};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::PatternLayout;

fn read(at: usize, seed: u32) -> Result<FeatureOperation, String> {
    let name = b"JMMirrorCopyFunction\0";
    let end = at + 4 + name.len();
    let mut bytes = vec![0; end + 72];
    bytes[at..at + 4].copy_from_slice(&(name.len() as u32).to_le_bytes());
    bytes[at + 4..end].copy_from_slice(name);
    bytes[end + 40..end + 44].copy_from_slice(&seed.to_le_bytes());
    bytes[end + 68..end + 72].copy_from_slice(&20_u32.to_le_bytes());
    let mut plane = vec![0; 61];
    plane[13..21].copy_from_slice(&0.01_f64.to_le_bytes());
    plane[37..45].copy_from_slice(&1_f64.to_le_bytes());
    let objects = [
        Object {
            id: 10,
            form: 1,
            flags: 0x2000,
            body: Vec::new(),
        },
        Object {
            id: 11,
            form: 0,
            flags: 0x2000,
            body: bytes[8..].to_vec(),
        },
        Object {
            id: 20,
            form: 2,
            flags: 0x2000,
            body: plane[8..].to_vec(),
        },
    ];
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let table = type_table(
        &["GrouFeatureObject", "PartObject", "ReferencePlaneObject"],
        &[],
    );
    let types = TypeTable::parse(&table).unwrap();
    let object = cluster.object(11).unwrap();
    let (_, end) = operand_span(&object, &types).unwrap();
    let listed = [Listed {
        object: 10,
        kind: Kind::Function(Some("JMProtrusionFunction".to_owned())),
        suppressed: None,
    }];
    super::read_mirror(&cluster, &types, &listed, &object, end)
}

#[test]
fn early_mirror_reads_its_plane_after_each_counted_name() {
    for at in [224, 237] {
        let FeatureOperation::Pattern(pattern) = read(at, 10).unwrap() else {
            panic!("expected pattern")
        };
        let PatternLayout::Mirror(layout) = &pattern.layout else {
            panic!("expected mirror")
        };
        let plane = layout.plane.resolved.as_ref().unwrap();
        assert!((plane.origin.get().x - 10.0).abs() < 1e-9);
    }
}

#[test]
fn early_mirror_rejects_an_unlisted_seed() {
    assert!(read(224, 999).is_err());
}

#[test]
fn early_circular_pattern_uses_the_short_parameter_prefix() {
    use crate::test_support::{profile_group, Member2d, ProfileFrame};
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::ops::shared::Spacing;
    let frame = ProfileFrame {
        origin: [0.0, 0.0, 0.0],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let mut objects = profile_group(
        100,
        &frame,
        1,
        500,
        &[
            Member2d::Constraint,
            Member2d::Arc([0.01, 0.02, 0.03, 0.0, std::f64::consts::TAU]),
        ],
    );
    let mut parameters = vec![0_u8; 8];
    for word in [16_u32, 0x8000_0000, 501] {
        parameters.extend_from_slice(&word.to_le_bytes());
    }
    parameters.extend_from_slice(&super::super::PATTERN_GUID);
    let after = parameters.len();
    parameters.resize(after + 42, 0);
    parameters[after + 6..after + 10].copy_from_slice(&2_u32.to_le_bytes());
    parameters[after + 18..after + 22].copy_from_slice(&6_u32.to_le_bytes());
    parameters[after + 22..after + 26].copy_from_slice(&1_u32.to_le_bytes());
    parameters[after + 26..after + 34].copy_from_slice(&std::f64::consts::FRAC_PI_3.to_le_bytes());
    let object = objects.iter_mut().find(|object| object.id == 500).unwrap();
    object.form = 20;
    object.flags = 0x2000;
    object.body = parameters[8..].to_vec();
    let mut body = vec![0; 72 - 8];
    body[68 - 8..72 - 8].copy_from_slice(&101_u32.to_le_bytes());
    objects.push(Object {
        id: 10,
        form: 1,
        flags: 0x2000,
        body,
    });
    objects.sort_by_key(|object| object.id);
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let mut classes = crate::test_support::DRESSUP_CLASSES.to_vec();
    classes[6] = "Profile Object";
    classes[7] = "Profile2d Object";
    classes[10] = "Arc Object";
    classes.push("Rectangular Pattern Object");
    let table = type_table(&classes, &[]);
    let types = TypeTable::parse(&table).unwrap();
    let part = cluster.object(10).unwrap();
    let FeatureOperation::Pattern(pattern) =
        super::super::read_pattern_seed(&cluster, &types, 9, &part, 0).unwrap()
    else {
        panic!("expected pattern")
    };
    let PatternLayout::Circular(layout) = &pattern.layout else {
        panic!("expected circular layout")
    };
    let axis = layout.axis.resolved.as_ref().unwrap();
    assert!((axis.origin.get().x - 10.0).abs() < 1e-9);
    assert!((axis.origin.get().y - 20.0).abs() < 1e-9);
    let Spacing::Pitch {
        count: Some(Dimension::Literal(count)),
        pitch: Some(Dimension::Literal(pitch)),
    } = &layout.angular.spacing
    else {
        panic!("expected pitch")
    };
    assert_eq!(*count, 6);
    assert!((pitch.get() - std::f64::consts::FRAC_PI_3).abs() < 1e-9);
}

#[test]
fn user_pattern_members_use_counted_guid_stride() {
    let mut bytes = vec![0_u8; 84];
    bytes[32..36].copy_from_slice(&0x8000_0010_u32.to_le_bytes());
    bytes[36..40].copy_from_slice(&2_u32.to_le_bytes());
    bytes[40..44].copy_from_slice(&0x8000_0000_u32.to_le_bytes());
    bytes[44..48].copy_from_slice(&11_u32.to_le_bytes());
    bytes[64..68].copy_from_slice(&29_u32.to_le_bytes());
    let object = crate::psm::Object {
        id: 1,
        form: 0,
        flags: 0,
        bytes: &bytes,
    };
    assert_eq!(super::user_member_ids(&object, 0).unwrap(), vec![11, 29]);
    for end in [276, 292, 296, 354] {
        let mut shifted = vec![0_u8; end];
        shifted.extend_from_slice(&bytes);
        let shifted = crate::psm::Object {
            bytes: &shifted,
            ..object
        };
        assert_eq!(super::user_member_ids(&shifted, end).unwrap(), vec![11, 29]);
    }
    let short = crate::psm::Object {
        bytes: &bytes[..83],
        ..object
    };
    assert!(super::user_member_ids(&short, 0).is_err());
    assert!(super::user_member_ids(&object, usize::MAX).is_err());
    let mut zero = bytes.clone();
    zero[36..40].copy_from_slice(&0_u32.to_le_bytes());
    let empty = crate::psm::Object {
        bytes: &zero,
        ..object
    };
    assert!(super::user_member_ids(&empty, 0).is_err());
}
