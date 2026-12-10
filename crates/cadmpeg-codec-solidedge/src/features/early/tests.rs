// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{counted_function, navigator};
use crate::features::Kind;
use crate::psm::{Cluster, SpaceMap, TypeTable};

#[test]
fn early_view_retains_function_and_unread_group() {
    let (bytes, map, types) = crate::test_support::early::streams();
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&types).unwrap();
    let features = navigator(&cluster, &types).unwrap();
    assert_eq!(features.len(), 2);
    assert_eq!(features[0].object, 3);
    assert_eq!(
        features[0].kind,
        Kind::Function(Some("JMProtrusionFunction".to_owned()))
    );
    assert_eq!(
        features[1].kind,
        Kind::Other("GrouFeatureObject".to_owned())
    );
    assert!(features.iter().all(|entry| entry.suppressed.is_none()));
}

#[test]
fn early_view_requires_graphic_support_class() {
    let (bytes, map, _) = crate::test_support::early::streams();
    let types = crate::test_support::type_table(
        &[
            "Feature Navigator View",
            "Other",
            "PartObject",
            "GrouFeatureObject",
        ],
        &[],
    );
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    assert!(navigator(&cluster, &TypeTable::parse(&types).unwrap()).is_none());
}

#[test]
fn function_requires_count_and_accepts_unterminated_text() {
    let name = b"JMLoftedSurfaceAssocFunc";
    let mut bytes = vec![0; 136];
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.extend_from_slice(&(name.len() as u32).to_le_bytes());
    bytes.extend_from_slice(name);
    assert_eq!(
        counted_function(&bytes, "Construction object").as_deref(),
        Some("JMLoftedSurfaceAssocFunc")
    );
    bytes[140..144].copy_from_slice(&u32::MAX.to_le_bytes());
    assert_eq!(counted_function(&bytes, "Construction object"), None);
}

#[test]
fn group_function_scan_stays_inside_declared_range() {
    let name = b"JMMirrorCopyFunction";
    for at in [223_usize, 224, 323, 324] {
        let mut bytes = vec![0; at];
        bytes.extend_from_slice(&(name.len() as u32).to_le_bytes());
        bytes.extend_from_slice(name);
        assert_eq!(
            counted_function(&bytes, "GrouFeatureObject").is_some(),
            (224..=323).contains(&at)
        );
    }
}
