// SPDX-License-Identifier: Apache-2.0
//! Styles of occurrences and of the bodies of an embedded document
//! (`docs/formats/solidedge.md` §9.2, §9.12 and §12.4).
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::appearance::{AppearanceBinding, AppearancePrecedence, AppearanceTarget};
use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::topology::Color;

use super::charged;
use crate::loss::SolidEdgeLossCode;
use crate::test_support::{
    display_states, part_owner_bodies, property_set, role_partition_with_identifier, style_manager,
    styled_assembly_document, styled_body_record, surface_style, BodyCopySpec, OccurrenceSpec,
    RecordValue, StyleSpec,
};
use crate::SolidEdgeCodec;

const OCCURRENCE: u32 = 10;
/// The body identifier of the body copy in the embedded document.
const BODY: u32 = 20;
/// The first style word of each table: red in the assembly, blue in the
/// embedded document.
const FIRST: u32 = 0x8000_0001;
/// The second style word of the assembly: green.
const SECOND: u32 = 0x8000_0002;
/// A style word that no table states.
const ABSENT: u32 = 0x8000_0063;

/// The flags of an entry that is shown.
const SHOWN: u32 = 0x4000_0000;
const STYLE: u32 = 0x1;
const SECOND_STYLE: u32 = 0x0008_0000;

fn red() -> Option<Color> {
    Color::new(1.0, 0.0, 0.0, 1.0)
}
fn blue() -> Option<Color> {
    Color::new(0.0, 0.0, 1.0, 1.0)
}

/// The style table of the assembly, with the display states `table`.
fn styles(table: Option<Vec<u8>>) -> StyleSpec {
    StyleSpec {
        assembly: vec![
            (
                100,
                "Style Manager",
                style_manager(&[(1, 101, "Style_A"), (2, 102, "Style_B")]),
            ),
            (101, "JStyle3d Object", surface_style([1.0, 0.0, 0.0], 1.0)),
            (102, "JStyle3d Object", surface_style([0.0, 1.0, 0.0], 1.0)),
        ],
        table,
        ..StyleSpec::default()
    }
}

/// As [`styles`], with a style table, the base style `part` and a body record
/// of style `body` in the embedded document.
fn embedded_styles(part: u32, body: u32) -> StyleSpec {
    let owner = part_owner_bodies(1, &[styled_body_record(BODY, body, &[BODY])]);
    StyleSpec {
        embedded: vec![
            (
                100,
                "JPrefPersist",
                property_set(2, &[("PartStyle\0\0", RecordValue::Word(2, part))]),
            ),
            (
                101,
                "CLSID_JStyleManager",
                style_manager(&[(1, 102, "Style_C")]),
            ),
            (102, "CLSID_JStyle3d", surface_style([0.0, 0.0, 1.0], 1.0)),
            (103, "CLSID_JMPartOwner", owner[8..].to_vec()),
        ],
        ..styles(None)
    }
}

/// Decode an assembly of one occurrence, with one body in the embedded
/// document where `body` is set.
fn decode(styles: &StyleSpec, body: bool) -> DecodeResult {
    let copy = BodyCopySpec {
        part: BODY,
        reference: 21,
        node: 70,
        node_reference: 21,
    };
    let partition = body.then(|| {
        role_partition_with_identifier(
            "MONIKER/BODY_ID_ATTRIB",
            "SE 9 Type94",
            Some(f64::from(BODY)),
        )
    });
    let bytes = styled_assembly_document(
        &OccurrenceSpec::at_identity(OCCURRENCE, 50),
        60,
        &copy,
        partition,
        styles,
    );
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
    result
}

/// The bindings with the colour of the appearance that each one names.
fn bindings(result: &DecodeResult) -> Vec<(&AppearanceBinding, Option<Color>)> {
    let model = &result.ir().model;
    model
        .appearance_bindings
        .iter()
        .map(|binding| {
            let appearance = model
                .appearances
                .iter()
                .find(|appearance| appearance.id == binding.appearance)
                .unwrap();
            (binding, appearance.base_color)
        })
        .collect()
}

/// Assert that the one binding gives the occurrence the colour `color`.
fn assert_occurrence_style(result: &DecodeResult, color: Option<Color>) {
    let [(binding, stated)] = bindings(result)[..] else {
        panic!("one binding");
    };
    let occurrence = result.ir().model.occurrences[0].id.clone();
    assert_eq!(
        binding.target.entity,
        AppearanceTarget::Occurrence(occurrence)
    );
    assert_eq!(binding.precedence, Some(AppearancePrecedence::Outer));
    assert_eq!(stated, color);
    assert!(charged(
        result,
        SolidEdgeLossCode::AppearanceOccurrenceStyleAssumed
    ));
}

#[test]
fn an_occurrence_with_a_style_word_has_the_style_of_the_assembly_table() {
    let table = display_states(2, &[vec![SHOWN | STYLE, 0, OCCURRENCE, FIRST]]);
    let result = decode(&styles(Some(table)), false);
    assert_occurrence_style(&result, red());
    assert!(!charged(&result, SolidEdgeLossCode::AttributesPending));
}

#[test]
fn an_occurrence_without_a_style_word_has_the_style_of_its_part() {
    let shown = display_states(2, &[vec![SHOWN, 0, OCCURRENCE]]);
    let zero = display_states(2, &[vec![SHOWN | STYLE, 0, OCCURRENCE, 0]]);
    for table in [None, Some(shown), Some(zero)] {
        let result = decode(&styles(table), false);
        assert!(result.ir().model.appearances.is_empty());
        assert!(result.ir().model.appearance_bindings.is_empty());
        for code in [
            SolidEdgeLossCode::AttributesPending,
            SolidEdgeLossCode::AppearanceOccurrenceStyleAssumed,
        ] {
            assert!(!charged(&result, code));
        }
    }
}

#[test]
fn an_occurrence_style_out_of_the_table_is_a_loss() {
    let table = display_states(2, &[vec![SHOWN | STYLE, 0, OCCURRENCE, ABSENT]]);
    let result = decode(&styles(Some(table)), false);
    assert!(result.ir().model.appearance_bindings.is_empty());
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearanceStyleUnresolved
    ));
    assert!(!charged(
        &result,
        SolidEdgeLossCode::AppearanceOccurrenceStyleAssumed
    ));
}

#[test]
fn a_second_style_word_is_a_loss_and_not_the_style() {
    let both = vec![SHOWN | STYLE | SECOND_STYLE, 0, OCCURRENCE, FIRST, SECOND];
    let result = decode(&styles(Some(display_states(2, &[both]))), false);
    assert_occurrence_style(&result, red());
    assert!(charged(&result, SolidEdgeLossCode::AttributesPending));

    let second = vec![SHOWN | SECOND_STYLE, 0, OCCURRENCE, SECOND];
    let result = decode(&styles(Some(display_states(2, &[second]))), false);
    assert!(result.ir().model.appearance_bindings.is_empty());
    assert!(charged(&result, SolidEdgeLossCode::AttributesPending));
}

#[test]
fn a_style_of_an_object_of_a_referenced_document_is_a_loss() {
    // A node of the occurrence with one member that has the same identifier.
    let node = vec![
        0x9000_0000,
        0,
        OCCURRENCE,
        0,
        1,
        SHOWN | STYLE,
        0,
        OCCURRENCE,
        FIRST,
    ];
    let result = decode(&styles(Some(display_states(2, &[node]))), false);
    assert!(result.ir().model.appearance_bindings.is_empty());
    assert!(charged(&result, SolidEdgeLossCode::AttributesPending));
}

#[test]
fn display_states_that_do_not_read_are_a_loss() {
    let mut table = display_states(2, &[vec![SHOWN | STYLE, 0, OCCURRENCE, FIRST]]);
    table.truncate(table.len() - 4);
    let result = decode(&styles(Some(table)), false);
    assert!(result.ir().model.appearance_bindings.is_empty());
    assert!(charged(&result, SolidEdgeLossCode::AttributesPending));
}

#[test]
fn the_older_occurrence_object_states_a_style_word() {
    let alone = StyleSpec {
        reference: Some(FIRST),
        ..styles(None)
    };
    assert_occurrence_style(&decode(&alone, false), red());

    let record = vec![SHOWN | STYLE, OCCURRENCE, FIRST];
    let stated = StyleSpec {
        reference: Some(SECOND),
        ..styles(Some(display_states(1, &[record])))
    };
    assert_occurrence_style(&decode(&stated, false), red());
}

#[test]
fn an_embedded_body_has_a_style_of_the_embedded_table() {
    let table = display_states(2, &[vec![SHOWN | STYLE, 0, OCCURRENCE, FIRST]]);
    let result = decode(
        &StyleSpec {
            table: Some(table),
            ..embedded_styles(0, FIRST)
        },
        true,
    );
    let body = &result.ir().geometry.bodies[0];
    assert_eq!(body.color, blue());
    // Both tables state index 1; each keeps its own appearance.
    assert_eq!(result.ir().model.appearances.len(), 2);
    let bindings = bindings(&result);
    assert_eq!(bindings.len(), 2);
    for (binding, color) in bindings {
        match &binding.target.entity {
            AppearanceTarget::Occurrence(_) => assert_eq!(color, red()),
            AppearanceTarget::Body(id) => {
                assert_eq!(*id, body.id);
                assert_eq!(color, blue());
            }
            other => panic!("{other:?}"),
        }
    }
    assert!(!charged(
        &result,
        SolidEdgeLossCode::AppearancePartStyleAssumed
    ));
}

#[test]
fn an_embedded_body_without_a_style_has_the_base_style_of_its_document() {
    let result = decode(&embedded_styles(FIRST, 0), true);
    assert_eq!(result.ir().geometry.bodies[0].color, blue());
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearancePartStyleAssumed
    ));

    // The second style is in the table of the assembly only.
    let result = decode(&embedded_styles(FIRST, SECOND), true);
    assert_eq!(result.ir().geometry.bodies[0].color, None);
    assert!(charged(
        &result,
        SolidEdgeLossCode::AppearanceStyleUnresolved
    ));
}
