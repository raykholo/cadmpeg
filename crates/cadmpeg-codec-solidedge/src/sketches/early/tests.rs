// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{
    cluster_and_map, profile_group, type_table, Member2d, Object, ProfileFrame,
};

#[test]
fn cached_curves_inherit_their_ordinary_owner_frame() {
    let frame = ProfileFrame {
        origin: [0.01, 0.02, 0.03],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let mut objects = profile_group(
        100,
        &frame,
        1,
        500,
        &[Member2d::Line([0.0, 0.0, 0.01, 0.0])],
    );
    let mut cache = vec![0; 32 - 8];
    cache[12 - 8..16 - 8].copy_from_slice(&1_u32.to_le_bytes());
    cache[16 - 8..20 - 8].copy_from_slice(&500_u32.to_le_bytes());
    cache[20 - 8..24 - 8].copy_from_slice(&16_u32.to_le_bytes());
    cache[24 - 8..28 - 8].copy_from_slice(&0x8000_0000_u32.to_le_bytes());
    cache[28 - 8..32 - 8].copy_from_slice(&400_u32.to_le_bytes());
    objects.push(Object {
        id: 400,
        form: 2,
        flags: 0x2000,
        body: Vec::new(),
    });
    objects.push(Object {
        id: 300,
        form: 20,
        flags: 0x2000,
        body: cache,
    });
    objects.sort_by_key(|object| object.id);
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let mut classes = crate::test_support::DRESSUP_CLASSES.to_vec();
    classes[2] = "GrouFeatureObject";
    classes[6] = "Profile Object";
    classes[7] = "Profile2d Object";
    classes[8] = "Line Object";
    classes.push("Pattern Profile Object");
    let table = type_table(&classes, &[]);
    let types = TypeTable::parse(&table).unwrap();
    assert_eq!(super::generator(&cluster, &types, 300), Some(400));
    let frames = super::pattern_frames(&cluster, &types);
    let profile = super::super::read_profile_with_frames(&cluster, &types, 300, &frames).unwrap();
    let origin = profile.frame.origin.get();
    assert!((origin.x - 10.0).abs() < 1e-9);
    assert!((origin.y - 20.0).abs() < 1e-9);
    assert!((origin.z - 30.0).abs() < 1e-9);
    assert_eq!(profile.curves.len(), 1);
    assert_eq!(profile.curves[0].0, 500);
}

#[test]
fn cached_curve_identities_are_scoped_by_profile() {
    assert_ne!(
        super::super::scoped_entity_id(500, Some(300)),
        super::super::scoped_entity_id(500, Some(301))
    );
    assert_ne!(
        super::super::scoped_entity_id(500, Some(300)),
        super::super::scoped_entity_id(500, None)
    );
}
