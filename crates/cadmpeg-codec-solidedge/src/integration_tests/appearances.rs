// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::appearance::AppearanceTarget;
use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::topology::Color;

use crate::loss::SolidEdgeLossCode;
use crate::test_support::{
    cluster_and_map, document, owner_style, part_owner_bodies, property_set,
    role_partition_with_identifier, short_body_record, style_manager, surface_style, type_table,
    with_styles, Object, RecordValue,
};
use crate::SolidEdgeCodec;

/// The face node of the sphere partition.
const FACE: u16 = 4;
/// The style words of the test table: red, translucent green, blue.
const RED: u32 = 0x8000_0001;
const GREEN: u32 = 0x8000_0002;
const BLUE: u32 = 0x8000_0003;

fn red() -> Option<Color> {
    Color::new(1.0, 0.0, 0.0, 1.0)
}
fn green() -> Option<Color> {
    Color::new(0.0, 1.0, 0.0, 0.5)
}
fn blue() -> Option<Color> {
    Color::new(0.0, 0.0, 1.0, 1.0)
}

/// The style words that a synthetic document stores.
#[derive(Clone, Copy)]
struct Words<'a> {
    role: u32,
    part: u32,
    construction: u32,
    owner: u32,
    body: u32,
    node: u16,
    face: &'a [u32],
}

const PLAIN: Words<'static> = Words {
    role: 86,
    part: RED,
    construction: 0,
    owner: 0,
    body: 0,
    node: FACE,
    face: &[2, 0, 0, 0, 0],
};

fn decode(words: Words<'_>) -> DecodeResult {
    let owner = owner_style(
        part_owner_bodies(1, &[short_body_record(1, words.body, &[10])]),
        words.owner,
    );
    let settings = property_set(
        2,
        &[
            ("PartStyle\0\0", RecordValue::Word(2, words.part)),
            (
                "ConstructionStyle\0\0",
                RecordValue::Word(2, words.construction),
            ),
        ],
    );
    let bodies = [
        (0, settings),
        (
            1,
            style_manager(&[(1, 3, "Style_A"), (2, 4, "Style_B"), (3, 5, "Style_C")]),
        ),
        (2, surface_style([1.0, 0.0, 0.0], 1.0)),
        (2, surface_style([0.0, 1.0, 0.0], 0.5)),
        (2, surface_style([0.0, 0.0, 1.0], 1.0)),
        (3, owner[8..].to_vec()),
    ];
    let objects: Vec<Object> = (1..)
        .zip(bodies)
        .map(|(id, (form, body))| Object {
            id,
            form,
            flags: 0,
            body,
        })
        .collect();
    let (cluster, map) = cluster_and_map(&objects);
    let partition = role_partition_with_identifier(
        "MONIKER/BODY_ID_ATTRIB",
        &format!("SE 7.0.0.1 Type{}", words.role),
        Some(1.0),
    );
    let bytes = document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        (
            "PSMtypetable",
            type_table(
                &[
                    "JPrefPersist",
                    "StyleManager",
                    "JStyle3d Object",
                    "CLSID_JMPartOwner",
                ],
                &[],
            ),
        ),
        (
            "PARASOLID/STREAM0.P_B",
            with_styles(partition, words.node, words.face),
        ),
    ]);
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn colors(result: &DecodeResult) -> (Option<Color>, Option<Color>) {
    let geometry = &result.ir().geometry;
    (geometry.bodies[0].color, geometry.faces[0].color)
}

fn charged(result: &DecodeResult, code: SolidEdgeLossCode) -> bool {
    let code = code.note("").code;
    result.report().losses.iter().any(|loss| loss.code == code)
}

#[test]
fn the_part_style_colours_a_body_without_its_own_style() {
    let result = decode(PLAIN);
    assert_eq!(colors(&result), (red(), None));
    let model = &result.ir().model;
    assert_eq!(model.appearances.len(), 1);
    assert_eq!(model.appearances[0].name.as_deref(), Some("Style_A"));
    assert_eq!(model.appearances[0].base_color, red());
    assert_eq!(model.appearance_bindings.len(), 1);
    assert!(matches!(
        model.appearance_bindings[0].target.entity,
        AppearanceTarget::Definition(_)
    ));
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearancePartStyleAssumed
    ));
    assert!(!charged(&result, SolidEdgeLossCode::AttributesPending));
    assert!(cadmpeg_ir::validate::validate_neutral(result.ir())
        .unwrap()
        .is_ok());
}

#[test]
fn a_body_style_wins_over_the_part_style() {
    let result = decode(Words {
        body: GREEN,
        ..PLAIN
    });
    assert_eq!(colors(&result), (green(), None));
    let body = &result.ir().geometry.bodies[0].id;
    assert!(result
        .ir()
        .model
        .appearance_bindings
        .iter()
        .any(|binding| binding.target.entity == AppearanceTarget::Body(body.clone())));
}

#[test]
fn a_face_style_wins_over_a_feature_style_and_the_body() {
    let feature = decode(Words {
        body: GREEN,
        face: &[2, 0, BLUE, 0, 0],
        ..PLAIN
    });
    assert_eq!(colors(&feature), (green(), blue()));
    let own = decode(Words {
        face: &[2, BLUE, 0, 0, 0],
        ..PLAIN
    });
    assert_eq!(colors(&own), (red(), blue()));
    assert!(!charged(
        &own,
        SolidEdgeLossCode::AppearanceFacePrecedenceAssumed
    ));
    let both = decode(Words {
        face: &[2, BLUE, GREEN, 0, 0],
        ..PLAIN
    });
    assert_eq!(colors(&both), (red(), blue()));
    assert!(charged(
        &both,
        SolidEdgeLossCode::AppearanceFacePrecedenceAssumed
    ));
}

#[test]
fn an_unresolved_style_or_owner_is_a_loss() {
    let style = decode(Words {
        face: &[2, 0x8000_0063, GREEN, 0, 0],
        ..PLAIN
    });
    assert_eq!(colors(&style), (red(), None));
    assert!(charged(
        &style,
        SolidEdgeLossCode::AppearanceStyleUnresolved
    ));
    let owner = decode(Words {
        node: 2,
        face: &[2, BLUE, 0, 0, 0],
        ..PLAIN
    });
    assert_eq!(colors(&owner), (red(), None));
    assert!(charged(&owner, SolidEdgeLossCode::AppearanceOwnerUnread));
    let words = decode(Words {
        face: &[2, 0],
        ..PLAIN
    });
    assert!(charged(
        &words,
        SolidEdgeLossCode::AppearanceStyleUnresolved
    ));
}

#[test]
fn a_part_owner_states_the_part_style_when_the_setting_does_not() {
    let result = decode(Words {
        part: 0,
        owner: BLUE,
        ..PLAIN
    });
    assert_eq!(colors(&result), (blue(), None));
    let none = decode(Words { part: 0, ..PLAIN });
    assert_eq!(colors(&none), (None, None));
    assert!(charged(&none, SolidEdgeLossCode::AttributesPending));
}

#[test]
fn a_construction_body_has_the_construction_style() {
    let construction = Words { role: 96, ..PLAIN };
    let result = decode(Words {
        construction: BLUE,
        ..construction
    });
    assert_eq!(colors(&result), (blue(), None));
    let none = decode(construction);
    assert_eq!(colors(&none), (None, None));
    assert!(charged(&none, SolidEdgeLossCode::AttributesPending));
}
