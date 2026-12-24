// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeMap;

use cadmpeg_ir::attributes::{AttributeTarget, AttributeValue};
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{Identity, ProductDefinitionId};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::AnnotationBuilder;

use super::symbols::tests::{part, payload, row, Row, Set, FEATURE, MATERIAL, PART, UNNAMED};
use super::MAX_TEXT;
use crate::loss::CreoLossCode;
use crate::test_support::build_prt;

/// The stored scalar 0.5.
const HALF: &[u8] = b"\x0e";

/// The transfer of `sections` into `ir`.
fn transferred(mut ir: CadIr, sections: &[(&str, Vec<u8>)]) -> (CadIr, Vec<LossNote>) {
    let scan = crate::container::scan_bytes_ok(build_prt("test", sections));
    let mut losses = Vec::new();
    crate::decode::with_service_context(|ctx| {
        super::transfer(
            ctx,
            &scan,
            &mut ir,
            &mut AnnotationBuilder::new(),
            &mut losses,
        )
        .expect("transfer");
    });
    (ir, losses)
}

fn from_sets(ir: CadIr, sets: &[Set<'_>]) -> (CadIr, Vec<LossNote>) {
    transferred(ir, &[("LargeText", payload(sets))])
}

/// The attributes of a part with the user parameters `rows`.
fn from_part(rows: &[Row<'_>]) -> (CadIr, Vec<LossNote>) {
    from_sets(CadIr::empty(), &[part(rows)])
}

/// The owner, name and value of each attribute.
fn stated(ir: &CadIr) -> Vec<(&AttributeTarget, &str, Option<&AttributeValue>)> {
    ir.model
        .attributes
        .iter()
        .map(|attribute| {
            let [value] = &attribute.values[..] else {
                panic!("one value: {attribute:?}");
            };
            (
                &attribute.target.entity,
                attribute.name.as_str(),
                value.as_ref(),
            )
        })
        .collect()
}

/// The messages of the notes of `code`.
fn notes(losses: &[LossNote], code: CreoLossCode) -> Vec<&str> {
    losses
        .iter()
        .filter(|loss| loss.code == code.kind())
        .map(|loss| loss.message.as_str())
        .collect()
}

fn feature(id: u32) -> Feature {
    Feature {
        unstated: None,
        id: FeatureId::mint(format!("creo:model:feature#{id}")).expect("feature id"),
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation: FeatureOperation::Native {
                kind: CodecName::new(&cadmpeg_ir::codec_id!("creo"), "test").expect("a name"),
                marker: None,
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
            },
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        native_ref: None,
    }
}

fn parameter(id: &str, name: &str) -> DesignParameter {
    DesignParameter {
        id: ParameterId::try_from(id.to_owned()).expect("parameter id"),
        scope: ProductDefinitionId::mint("creo:model:product_definition#root").expect("scope id"),
        owner: None,
        position: None,
        name: cadmpeg_core::text::NonBlankString::new(name),
        kind: None,
        unit: None,
        definition: ParameterDefinition::Unset,
        value: None,
        display: None,
        tolerance: None,
        decimals: None,
        comment: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
        native_ref: None,
    }
}

#[test]
fn part_parameters_are_typed_attributes_of_the_document() {
    let (ir, losses) = from_part(&[
        row(b"DESCRIPTION", 0x33, b"a \xc3\xa9 plate\0"),
        row(b"EMPTY", 0x33, b"\0"),
        row(b"RATIO", 0x32, HALF),
        row(b"COUNT", 0x34, b"\xf5\x07"),
        row(b"RELEASED", 0x35, b"\x01"),
        row(b"VENDOR", 0x3a, b"\xe3"),
    ]);
    let document = &AttributeTarget::Document;
    assert_eq!(
        stated(&ir),
        [
            (
                document,
                "DESCRIPTION",
                Some(&AttributeValue::String("a é plate".to_owned()))
            ),
            (document, "EMPTY", Some(&AttributeValue::String(String::new()))),
            (
                document,
                "RATIO",
                Some(&AttributeValue::Float(
                    FiniteReal::new(0.5).expect("a finite value")
                ))
            ),
            (document, "COUNT", Some(&AttributeValue::Integer(-7))),
            (document, "RELEASED", Some(&AttributeValue::Boolean(true))),
            (document, "VENDOR", None),
        ]
    );
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn one_name_of_three_owners_states_three_attributes() {
    let mut source = CadIr::empty();
    source.design.features.push(feature(40));
    let (ir, losses) = from_sets(
        source,
        &[
            part(&[row(b"NOTE", 0x33, b"part\0")]),
            Set {
                id: b"\x28",
                kind: FEATURE,
                name: UNNAMED,
                symbols: &[row(b"NOTE", 0x33, b"feature\0")],
                alternate: &[],
            },
            Set {
                id: b"\xf5\x05",
                kind: MATERIAL,
                name: b"STEEL\0",
                symbols: &[
                    row(b"NOTE", 0x33, b"material\0"),
                    row(b"PTC_MATERIAL_TYPE", 0x34, b"\x09"),
                ],
                alternate: &[],
            },
        ],
    );
    let [material] = &ir.model.physical_materials[..] else {
        panic!("one material: {:?}", ir.model.physical_materials);
    };
    assert_eq!(material.name.as_deref(), Some("STEEL"));
    let material = AttributeTarget::Record {
        arena: cadmpeg_core::text::NonBlankString::new("physical_materials").expect("an arena"),
        id: Identity::from(material.id.clone()),
    };
    let owner = AttributeTarget::Feature(feature(40).id);
    let text = |text: &str| AttributeValue::String(text.to_owned());
    assert_eq!(
        stated(&ir),
        [
            (&AttributeTarget::Document, "NOTE", Some(&text("part"))),
            (&owner, "NOTE", Some(&text("feature"))),
            (&material, "NOTE", Some(&text("material"))),
            (
                &material,
                "PTC_MATERIAL_TYPE",
                Some(&AttributeValue::Integer(9))
            ),
        ]
    );
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn a_parameter_of_a_feature_that_the_design_does_not_state_is_reported() {
    let (ir, losses) = from_sets(
        CadIr::empty(),
        &[Set {
            id: b"\x28",
            kind: FEATURE,
            name: UNNAMED,
            symbols: &[row(b"NOTE", 0x33, b"feature\0")],
            alternate: &[],
        }],
    );
    assert!(ir.model.attributes.is_empty());
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.contains("NOTE of creo:model:feature#40"), "{note}");
}

#[test]
fn a_parameter_of_an_owner_type_that_is_not_read_is_reported() {
    let (ir, losses) = from_sets(
        CadIr::empty(),
        &[Set {
            id: b"\x01",
            kind: b"\x62",
            name: UNNAMED,
            symbols: &[row(b"NOTE", 0x33, b"other\0")],
            alternate: &[],
        }],
    );
    assert!(ir.model.attributes.is_empty());
    assert_eq!(
        notes(&losses, CreoLossCode::ProductParameterUnresolved).len(),
        1
    );
}

/// The table states that the parameters are the system's, so no name is read
/// for it.
#[test]
fn parameters_of_a_system_table_are_kept_apart_by_their_table() {
    let (ir, losses) = from_sets(
        CadIr::empty(),
        &[
            Set {
                id: b"\xf5\x02",
                kind: PART,
                name: UNNAMED,
                symbols: &[
                    row(b"SOURCE", 0x33, b"GEOMETRY\0"),
                    row(b"MASS", 0x3a, b"\xe3"),
                ],
                alternate: &[],
            },
            Set {
                alternate: &[row(b"MEMBERS", 0x34, b"\x02")],
                ..part(&[row(b"REVISION", 0x33, b"D\0")])
            },
        ],
    );
    assert_eq!(
        stated(&ir)
            .iter()
            .map(|(_, name, _)| *name)
            .collect::<Vec<_>>(),
        ["REVISION"]
    );
    let [note] = notes(&losses, CreoLossCode::ProductSystemParameterOmitted)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": SOURCE, MEMBERS"), "{note}");
    assert!(notes(&losses, CreoLossCode::ProductSystemParameterInferred).is_empty());
}

#[test]
fn a_system_name_in_a_user_table_has_its_own_note() {
    let (ir, losses) = from_part(&[
        row(b"PTC_COMMON_NAME", 0x33, b"plate\0"),
        row(b"PRO_MP_SOURCE", 0x33, b"GEOMETRY\0"),
        row(b"PTCX", 0x34, b"\x01"),
    ]);
    assert_eq!(ir.model.attributes.len(), 1);
    assert_eq!(ir.model.attributes[0].name, "PTCX");
    let [note] = notes(&losses, CreoLossCode::ProductSystemParameterInferred)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": PTC_COMMON_NAME, PRO_MP_SOURCE"), "{note}");
    assert!(notes(&losses, CreoLossCode::ProductSystemParameterOmitted).is_empty());
}

#[test]
fn rows_without_a_name_are_counted() {
    let (ir, losses) = from_part(&[
        row(b"", 0x33, b"left over\0"),
        row(b"", 0x33, b"\0"),
        row(b"REVISION", 0x33, b"D\0"),
    ]);
    assert_eq!(ir.model.attributes.len(), 1);
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.starts_with("2 parameter row(s)"), "{note}");
}

#[test]
fn a_text_that_is_not_utf8_keeps_its_parameter_without_a_value() {
    let (ir, losses) = from_part(&[row(b"REVISION", 0x33, b"\xff\xfe\0")]);
    assert_eq!(stated(&ir), [(&AttributeTarget::Document, "REVISION", None)]);
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": REVISION"), "{note}");
}

#[test]
fn a_name_that_is_not_utf8_is_reported_and_not_stated() {
    let (ir, losses) = from_part(&[row(b"A\xff", 0x33, b"D\0")]);
    assert!(ir.model.attributes.is_empty());
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": A\\xff"), "{note}");
}

#[test]
fn a_text_has_a_length_limit() {
    let mut longest = vec![b'x'; MAX_TEXT];
    longest.push(0);
    let mut longer = vec![b'x'; MAX_TEXT + 1];
    longer.push(0);
    let (ir, losses) = from_part(&[row(b"KEPT", 0x33, &longest), row(b"LONG", 0x33, &longer)]);
    let values = stated(&ir);
    assert!(
        matches!(values[0].2, Some(AttributeValue::String(text)) if text.len() == MAX_TEXT)
    );
    assert_eq!(values[1].2, None);
    assert_eq!(
        notes(&losses, CreoLossCode::ProductParameterUnresolved).len(),
        1
    );
}

/// The byte `e8` before a text is not part of it. In a text that is UTF-8 with
/// it, `e8` starts a character.
#[test]
fn an_escape_byte_before_a_text_is_removed() {
    assert_eq!(
        super::text(b"\xe8\xe2\x8c\x80 0.5", 16).as_deref(),
        Some("\u{2300} 0.5")
    );
    assert_eq!(super::text(b"\xe8\xa8\x80", 16).as_deref(), Some("言"));
    assert_eq!(super::text(b"\xe8\xff", 16), None);
}

#[test]
fn a_description_is_reported() {
    let (ir, losses) = from_part(&[
        row(b"REVISION", 0x33, b"D\0").described(b"the drawing revision\0"),
        row(b"VENDOR", 0x33, b"none\0").described(b"\0"),
    ]);
    assert_eq!(ir.model.attributes.len(), 2);
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.contains("descriptions"), "{note}");
    assert!(note.ends_with(": REVISION"), "{note}");
}

/// The document has no slot for the unit of an attribute.
#[test]
fn a_number_with_a_unit_keeps_the_stored_number_and_reports_the_unit() {
    let (ir, losses) = from_part(&[
        row(b"THICKNESS", 0x32, HALF).unit(11),
        row(b"RATIO", 0x32, HALF),
    ]);
    let half = AttributeValue::Float(FiniteReal::new(0.5).expect("a finite value"));
    assert_eq!(stated(&ir)[0].2, Some(&half));
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnitUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": THICKNESS (unit 11)"), "{note}");
}

#[test]
fn a_parameter_that_a_relation_reads_names_the_design_parameter() {
    let mut source = CadIr::empty();
    source.design.parameters = vec![
        parameter("creo:relsym:parameter#1", "WIDTH"),
        parameter("creo:relsym:dimension#5", "HEIGHT"),
    ];
    let (ir, _) = from_sets(
        source,
        &[part(&[
            row(b"WIDTH", 0x32, HALF).unit(11),
            row(b"HEIGHT", 0x32, HALF),
        ])],
    );
    assert_eq!(ir.design.parameters.len(), 2);
    let values = stated(&ir);
    assert_eq!(
        values[0].2,
        Some(&AttributeValue::Parameter(
            ir.design.parameters[0].id.clone()
        ))
    );
    // `HEIGHT` is the name of a dimension, which is another object.
    assert!(matches!(values[1].2, Some(AttributeValue::Float(_))));
}

/// The neutral list of a part: `rows` after the labeled `PART_NUMBER`.
fn neutral(rows: &[&[u8]]) -> Vec<u8> {
    let mut bytes = b"\xe0\x00attributes\0\xf4\x05\xf8".to_vec();
    bytes.push(u8::try_from(rows.len() + 1).expect("a small list"));
    bytes.extend_from_slice(
        b"\xf7\x1b\xfb\xe3\xe0\x0aname\0PART_NUMBER\0\xe0\x00value\0\xe2\xe0\x01type\0\x33\
\xe0\x0avalue(s_val)\0P1\0\xe0\x01ref_id\0\xf1\xf6\xe0\x01ref_type\0\x02\
\xe0\x0aref_name\0\xe1\xe0\x0aunit\0\xe1\xe0\x01designated\0\x01\xf1\xf7\x1b",
    );
    for row in rows {
        bytes.extend_from_slice(row);
    }
    bytes
}

#[test]
fn a_model_without_symbol_sets_has_the_parameters_of_the_neutral_list() {
    let bytes = neutral(&[
        b"\xe3LENGTH\0\xe2\x32\xe0\x02value(d_val)\0\x0e\xf1\xf7\x20\xf6\x02\xe1mm\0\x00",
        b"\xe3COUNT\0\xe2\x34\xe0\x01value(i_val)\0\xf5\x07\xf1\xf7\x20\xf6\x02\xe1\xe1\x00",
        b"\xe3KIND\0\xe2\x33LINEAR\0\xf6\xeb\x00\x00\x42\x69STEEL\0\xe1\x00",
        // The attribute of an annotation.
        b"\xe3TYPE\0\xe2\x33POSITION\0\x2a\x04\xe1\xe1\x00",
    ]);
    let (ir, losses) = transferred(CadIr::empty(), &[("NeuPrtSld", bytes)]);
    let values = stated(&ir);
    assert_eq!(
        values
            .iter()
            .map(|(_, name, value)| (*name, *value))
            .collect::<Vec<_>>(),
        [
            (
                "PART_NUMBER",
                Some(&AttributeValue::String("P1".to_owned()))
            ),
            (
                "LENGTH",
                Some(&AttributeValue::Float(
                    FiniteReal::new(0.5).expect("a finite value")
                ))
            ),
            ("COUNT", Some(&AttributeValue::Integer(-7))),
            ("KIND", Some(&AttributeValue::String("LINEAR".to_owned()))),
        ]
    );
    assert_eq!(values[0].0, &AttributeTarget::Document);
    assert!(matches!(values[3].0, AttributeTarget::Record { .. }));
    assert_eq!(ir.model.physical_materials.len(), 1);
    let [note] = notes(&losses, CreoLossCode::ProductParameterUnitUnresolved)[..] else {
        panic!("one note: {losses:?}");
    };
    assert!(note.ends_with(": LENGTH (mm)"), "{note}");
}

/// Both sections hold the parameters. The symbol sets state them once.
#[test]
fn the_symbol_sets_take_precedence_over_the_neutral_list() {
    let sets = payload(&[part(&[row(b"PART_NUMBER", 0x33, b"P2\0")])]);
    let (ir, _) = transferred(
        CadIr::empty(),
        &[("LargeText", sets), ("NeuPrtSld", neutral(&[]))],
    );
    assert_eq!(
        stated(&ir),
        [(
            &AttributeTarget::Document,
            "PART_NUMBER",
            Some(&AttributeValue::String("P2".to_owned()))
        )]
    );
}

#[test]
fn a_cut_table_is_reported_where_no_neutral_list_replaces_it() {
    let mut cut = payload(&[part(&[row(b"REVISION", 0x33, b"D\0")])]);
    cut.truncate(cut.len() - 24);
    let (ir, losses) = transferred(CadIr::empty(), &[("LargeText", cut.clone())]);
    assert!(ir.model.attributes.is_empty());
    assert_eq!(
        notes(&losses, CreoLossCode::ProductParameterUnresolved).len(),
        1
    );

    let (ir, losses) = transferred(
        CadIr::empty(),
        &[("LargeText", cut), ("NeuPrtSld", neutral(&[]))],
    );
    assert_eq!(ir.model.attributes.len(), 1);
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn a_model_without_parameters_adds_nothing() {
    let (ir, losses) = transferred(CadIr::empty(), &[]);
    assert!(ir.model.attributes.is_empty());
    assert!(losses.is_empty(), "{losses:?}");
}
