// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

use super::StyleTable;
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{cluster_and_map, style_manager, surface_style, type_table, Object};

/// The table of a document whose objects are given by class and body.
fn table(objects: &[(u16, Vec<u8>)]) -> Option<StyleTable> {
    let objects: Vec<Object> = (1..)
        .zip(objects)
        .map(|(id, (form, body))| Object {
            id,
            form: *form,
            flags: 0,
            body: body.clone(),
        })
        .collect();
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(
        &["StyleManager", "JStyle3d Object", "Other"],
        &[],
    ))
    .unwrap();
    let arena = DecodeArena::new();
    let policy = DecodePolicy::default();
    let (ctx, _) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
    let table = StyleTable::read(&ctx, &cluster, &types);
    ctx.finish_session().unwrap();
    table
}

#[test]
fn a_style_word_names_the_material_of_its_index() {
    let table = table(&[
        (0, style_manager(&[(4, 2, "Style_A"), (7, 3, "Style_B")])),
        (1, surface_style([1.0, 0.5, 0.0], 0.25)),
        (1, surface_style([0.0, 0.0, 1.0], 1.0)),
    ])
    .unwrap();
    let material = table.material(0x8000_0004).unwrap();
    assert_eq!(material.name, "Style_A");
    assert_eq!(material.diffuse, [1.0, 0.5, 0.0]);
    assert_eq!(material.specular, [0.5; 3]);
    assert_eq!(material.ambient, [0.25; 3]);
    assert_eq!(material.emission, [0.0; 3]);
    assert_eq!((material.shininess, material.opacity), (0.75, 0.25));
    assert_eq!(table.material(0x8000_0007).unwrap().name, "Style_B");
    for word in [0, 4, 0x8000_0000, 0x8000_0005] {
        assert_eq!(table.material(word), None, "{word:#x}");
    }
}

#[test]
fn a_style_without_a_material_names_none() {
    let mut without = surface_style([1.0; 3], 1.0);
    without[crate::layout::surface_style_object::MATERIAL - 8] = 0;
    let bright = surface_style([1.5, 0.0, 0.0], 1.0);
    let table = table(&[
        (
            0,
            style_manager(&[(1, 2, "A"), (2, 3, "B"), (3, 4, "C"), (4, 9, "D")]),
        ),
        (1, without),
        (1, bright),
        (2, surface_style([1.0; 3], 1.0)),
    ])
    .unwrap();
    for index in 1..=4 {
        assert_eq!(table.material(0x8000_0000 | index), None, "{index}");
    }
}

#[test]
fn a_table_needs_one_complete_manager() {
    let manager = style_manager(&[(1, 2, "Style_A")]);
    let style = surface_style([1.0; 3], 1.0);
    assert!(table(&[(0, manager.clone()), (1, style.clone())]).is_some());
    assert!(table(&[(1, style.clone())]).is_none());
    assert!(table(&[
        (0, manager.clone()),
        (1, style.clone()),
        (0, manager.clone())
    ])
    .is_none());
    let short = manager[..manager.len() - 1].to_vec();
    assert!(table(&[(0, short), (1, style)]).is_none());
}
