// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::appearance::AppearanceTarget;
use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::topology::Color;

use crate::loss::SolidEdgeLossCode;
use crate::test_support::{
    cluster_and_map, document, part_owner_bodies, property_set, role_partition_with_identifier,
    style_manager, styled_body_record, surface_style, type_table, Object, RecordValue,
};
use crate::SolidEdgeCodec;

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
struct Words {
    role: u32,
    part: u32,
    construction: u32,
    body: u32,
    /// The body identifier in a construction partition, when there is one.
    second: Option<f64>,
}

const PLAIN: Words = Words {
    role: 86,
    part: RED,
    construction: 0,
    body: 0,
    second: None,
};

fn decode(words: Words) -> DecodeResult {
    let owner = part_owner_bodies(1, &[styled_body_record(1, words.body, &[10])]);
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
    let partition = |role: u32, identifier: f64| {
        role_partition_with_identifier(
            "MONIKER/BODY_ID_ATTRIB",
            &format!("SE 7.0.0.1 Type{role}"),
            Some(identifier),
        )
    };
    let classes = [
        "JPrefPersist",
        "StyleManager",
        "JStyle3d Object",
        "CLSID_JMPartOwner",
    ];
    let mut streams = vec![
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
        ("PARASOLID/STREAM0.P_B", partition(words.role, 1.0)),
    ];
    if let Some(identifier) = words.second {
        streams.push(("PARASOLID/CNSTRCT0.P_B", partition(96, identifier)));
    }
    SolidEdgeCodec
        .decode(
            &mut Cursor::new(document(&streams)),
            &DecodeOptions::default(),
        )
        .unwrap()
}

fn colors(result: &DecodeResult) -> (Option<Color>, Option<Color>) {
    let geometry = &result.ir().geometry;
    (geometry.bodies[0].color, geometry.faces[0].color)
}

/// The message that states the unread face colours.
const FACES: &str = "the colours of faces remain undecoded";

/// The messages of the pending attributes.
fn pending(result: &DecodeResult) -> Vec<&str> {
    let code = SolidEdgeLossCode::AttributesPending.note("").code;
    let losses = result.report().losses.iter();
    losses
        .filter(|loss| loss.code == code)
        .map(|loss| loss.message.as_str())
        .collect()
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
    assert_eq!(pending(&result), [FACES]);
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
fn an_unresolved_body_style_is_a_loss() {
    let result = decode(Words {
        body: 0x8000_0063,
        ..PLAIN
    });
    assert_eq!(colors(&result), (None, None));
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearanceStyleUnresolved
    ));
    assert_eq!(pending(&result).len(), 2);
}

#[test]
fn a_document_without_a_part_style_has_no_colour() {
    let none = decode(Words { part: 0, ..PLAIN });
    assert_eq!(colors(&none), (None, None));
    assert!(none.ir().model.appearances.is_empty());
    assert!(!charged(
        &none,
        SolidEdgeLossCode::AppearancePartStyleAssumed
    ));
    assert_eq!(pending(&none).len(), 2);
}

#[test]
fn a_construction_body_has_the_construction_style() {
    let construction = Words {
        role: 96,
        part: 0,
        ..PLAIN
    };
    let result = decode(Words {
        construction: BLUE,
        ..construction
    });
    assert_eq!(colors(&result), (blue(), None));
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearancePartStyleAssumed
    ));
    let none = decode(Words {
        part: RED,
        ..construction
    });
    assert_eq!(colors(&none), (None, None));
    assert_eq!(pending(&none).len(), 2);
}

#[test]
fn a_body_of_a_construction_partition_has_the_construction_style() {
    let result = decode(Words {
        construction: BLUE,
        second: Some(2.0),
        ..PLAIN
    });
    let bodies = &result.ir().geometry.bodies;
    assert_eq!(bodies.len(), 2);
    assert_eq!((bodies[0].color, bodies[1].color), (red(), blue()));
}

#[test]
fn a_body_style_needs_one_body_with_its_identifier() {
    let result = decode(Words {
        body: GREEN,
        second: Some(1.0),
        ..PLAIN
    });
    let bodies = &result.ir().geometry.bodies;
    assert_eq!((bodies[0].color, bodies[1].color), (red(), None));
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearanceBodyStyleUnread
    ));
}
