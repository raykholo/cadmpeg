// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{print, Expression};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::scalar::Length;

use super::{bind::Driver, parameter_id};
use crate::features::feature_id;
use crate::test_support::{cluster_and_map, document, type_table, Object};
use crate::SolidEdgeCodec;

/// The declaration order of [`variables_document`].
const CLASSES: [&str; 6] = [
    "Name Manager object",
    "Double Value Object",
    "CLSID_JDim",
    "Assoc subsystem Standard Relation implementation",
    "CLSID_JNameMgr",
    "OtherObject",
];
const TABLE: u16 = 0;
const VALUE: u16 = 1;
const DIMENSION: u16 = 2;
const RELATION: u16 = 3;
const ASSEMBLY_TABLE: u16 = 4;
const OTHER: u16 = 5;

/// The largest difference of a converted value from the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

fn object(id: u32, form: u16, body: Vec<u8>) -> Object {
    Object {
        id,
        form,
        flags: 0,
        body,
    }
}

fn value(id: u32, stored: f64, unit: u16) -> Object {
    let mut body = stored.to_le_bytes().to_vec();
    body.extend_from_slice(&unit.to_le_bytes());
    body.extend_from_slice(&[0; 2]);
    object(id, VALUE, body)
}

fn dimension(id: u32, stored: f64) -> Object {
    let mut body = vec![0_u8; 210 - 8];
    for (at, word) in [(144, 1_u32), (148, 7), (198, 7)] {
        body[at - 8..at - 4].copy_from_slice(&word.to_le_bytes());
    }
    body[202 - 8..].copy_from_slice(&stored.to_le_bytes());
    object(id, DIMENSION, body)
}

fn text(bytes: &mut Vec<u8>, text: &str) {
    for unit in text.encode_utf16() {
        bytes.extend_from_slice(&unit.to_le_bytes());
    }
}

/// An entry of a name table: object, name and member path.
type Named<'a> = (u32, &'a str, &'a [(u32, u32)]);

fn table_body(entries: &[Named<'_>], paths: bool) -> Vec<u8> {
    let mut body = u32::try_from(entries.len()).unwrap().to_le_bytes().to_vec();
    for (object, name, path) in entries {
        body.extend_from_slice(&object.to_le_bytes());
        let units = u32::try_from(name.encode_utf16().count()).unwrap();
        body.extend_from_slice(&units.to_le_bytes());
        text(&mut body, name);
        if paths {
            body.extend_from_slice(&u32::try_from(path.len()).unwrap().to_le_bytes());
            for (kind, code) in *path {
                body.extend_from_slice(&kind.to_le_bytes());
                body.extend_from_slice(&code.to_le_bytes());
            }
            body.push(u8::from(!path.is_empty()));
        }
    }
    body
}

fn variables_document(objects: &[Object]) -> Vec<u8> {
    let (cluster, map) = cluster_and_map(objects);
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&CLASSES, &[])),
    ])
}

fn decode(bytes: Vec<u8>) -> DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// Decode `objects` with a name table of `entries`.
fn decode_named(entries: &[Named<'_>], mut objects: Vec<Object>) -> DecodeResult {
    objects.insert(0, object(1, TABLE, table_body(entries, true)));
    decode(variables_document(&objects))
}

/// The count of losses with the code `code`.
fn losses(result: &DecodeResult, code: &str) -> usize {
    let losses = &result.report().losses;
    losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn named<'a>(result: &'a DecodeResult, name: &str) -> &'a DesignParameter {
    let parameters = &result.ir().design.parameters;
    parameters
        .iter()
        .find(|parameter| parameter.name.as_ref().is_some_and(|n| n.as_str() == name))
        .unwrap()
}

fn number(parameter: &DesignParameter) -> f64 {
    let Some(ParameterValue::Number(value)) = &parameter.value else {
        panic!("a variable states a number");
    };
    value.get()
}

/// The canonical text of a neutral definition.
fn neutral(parameter: &DesignParameter) -> String {
    let ParameterDefinition::Expression(Expression::Neutral(tree)) = &parameter.definition else {
        panic!("{:?} is not neutral", parameter.definition);
    };
    print(&tree.0).unwrap().text
}

#[test]
fn a_variable_states_its_name_quantity_and_value() {
    let result = decode_named(
        &[
            (10, "Width", &[]),
            (11, "Tilt", &[]),
            (12, "Density", &[(3, 0)]),
            (13, "Offset", &[]),
        ],
        vec![
            value(10, 0.025, 1),
            value(11, 0.5, 2),
            value(12, 7800.0, 16),
            value(13, -0.004, 1),
        ],
    );
    let design = &result.ir().design;
    assert_eq!(design.parameters.len(), 4);
    assert_eq!(design.scopes.len(), 1);
    for (name, quantity, expected) in [
        ("Width", Quantity::LENGTH, 25.0),
        ("Tilt", Quantity::ANGLE, 0.5),
        ("Density", Quantity::of(-3, 1, 0, 0), 7.8e-6),
        ("Offset", Quantity::LENGTH, -4.0),
    ] {
        let parameter = named(&result, name);
        assert_eq!(
            parameter.kind,
            Some(ValueKind::Quantity(quantity)),
            "{name}"
        );
        assert!((number(parameter) - expected).abs() <= EPS_VALUE, "{name}");
        assert_eq!(parameter.owner, None);
    }
    assert_eq!(neutral(named(&result, "Width")), "25[mm]");
    assert_eq!(neutral(named(&result, "Offset")), "-4[mm]");
    assert_eq!(losses(&result, "design.variable-unit-unread"), 0);
}

#[test]
fn a_table_without_member_paths_reads() {
    for form in [TABLE, ASSEMBLY_TABLE] {
        let entries: [Named<'_>; 2] = [(10, "Width", &[]), (11, "Height", &[])];
        let result = decode(variables_document(&[
            object(1, form, table_body(&entries, false)),
            value(10, 0.025, 1),
            value(11, 0.5, 1),
        ]));
        assert!((number(named(&result, "Height")) - 500.0).abs() <= EPS_VALUE);
        assert_eq!(losses(&result, "design.variable-table-unread"), 0);
    }
}

#[test]
fn a_table_that_does_not_end_at_the_object_end_is_a_loss() {
    let mut body = table_body(&[(10, "Width", &[])], true);
    body.push(0);
    let result = decode(variables_document(&[
        object(1, TABLE, body),
        value(10, 0.025, 1),
    ]));
    assert!(result.ir().design.parameters.is_empty());
    assert_eq!(losses(&result, "design.variable-table-unread"), 1);
}

#[test]
fn an_entry_without_a_value_is_a_loss_and_the_others_read() {
    let result = decode_named(
        &[(10, "Width", &[]), (11, "Part", &[]), (99, "Gone", &[])],
        vec![value(10, 0.025, 1), object(11, OTHER, vec![0; 40])],
    );
    assert_eq!(result.ir().design.parameters.len(), 1);
    assert_eq!(losses(&result, "design.variable-unread"), 1);
}

#[test]
fn an_unlisted_unit_type_keeps_the_stored_number() {
    let result = decode_named(&[(10, "Load", &[])], vec![value(10, 12.5, 900)]);
    let parameter = named(&result, "Load");
    assert_eq!(parameter.kind, None);
    assert!((number(parameter) - 12.5).abs() <= EPS_VALUE);
    assert_eq!(losses(&result, "design.variable-unit-unread"), 1);
}

#[test]
fn a_member_code_selects_the_quantity_of_a_dimension() {
    let result = decode_named(
        &[
            (10, "Depth", &[(1, 40), (2, 3)]),
            (11, "Turn", &[(1, 40), (2, 12)]),
            (12, "Free", &[]),
        ],
        vec![dimension(10, 0.02), dimension(11, 1.5), dimension(12, 0.03)],
    );
    let kind = |name| named(&result, name).kind.clone();
    assert_eq!(kind("Depth"), Some(ValueKind::Quantity(Quantity::LENGTH)));
    assert_eq!(kind("Turn"), Some(ValueKind::Quantity(Quantity::ANGLE)));
    assert_eq!(kind("Free"), None);
    assert!((number(named(&result, "Free")) - 0.03).abs() <= EPS_VALUE);
}

#[test]
fn a_calculated_property_is_driven() {
    let result = decode_named(
        &[(10, "Volume", &[(7, 1)]), (11, "CutSize", &[(2, 607)])],
        vec![value(10, 2e-6, 56), dimension(11, 0.1)],
    );
    for (name, expected) in [("Volume", 2000.0), ("CutSize", 100.0)] {
        let parameter = named(&result, name);
        assert_eq!(parameter.definition, ParameterDefinition::Driven, "{name}");
        assert!((number(parameter) - expected).abs() <= EPS_VALUE, "{name}");
    }
}

#[test]
fn relations_between_values_are_one_loss() {
    let result = decode_named(
        &[(10, "A", &[]), (11, "B", &[])],
        vec![
            value(10, 0.02, 1),
            value(11, 0.02, 1),
            object(20, RELATION, vec![0; 100]),
            object(21, RELATION, vec![0; 100]),
        ],
    );
    assert_eq!(neutral(named(&result, "A")), "20[mm]");
    assert_eq!(losses(&result, "design.variable-formula-unread"), 1);
}

/// The depth of the extrusion that ends at a distance.
fn depth(result: &DecodeResult) -> &Dimension<Length> {
    let mut features = result.ir().design.features.iter();
    let span = features.find_map(|f| match &f.definition.operation {
        FeatureOperation::Extrude(extrude) => extrude.span.as_ref(),
        _ => None,
    });
    let Some(Span::Between { end, .. }) = span else {
        panic!("a one-sided extent");
    };
    let Limit::Amount(amount) = end.as_ref() else {
        panic!("a finite extent");
    };
    amount
}

#[test]
fn a_variable_drives_a_literal_of_its_quantity_and_value() {
    let id = parameter_id(10);
    let literal = Dimension::Literal(Length::new(2.0).unwrap());
    for (value, quantity, expected) in [
        (2.0, Quantity::LENGTH, Dimension::Parameter(id.clone())),
        (-2.0, Quantity::LENGTH, Dimension::Negated(id.clone())),
        (2.0, Quantity::ANGLE, literal.clone()),
        (f64::INFINITY, Quantity::LENGTH, literal.clone()),
    ] {
        let mut held = literal.clone();
        let id = &id;
        Driver {
            id,
            quantity,
            value,
        }
        .drive(&mut held);
        assert_eq!(held, expected);
    }
}

#[test]
fn a_named_depth_drives_the_extrusion() {
    use crate::test_support::{
        extent_document, extent_document_named, Member2d, ProfileFrame, Slot, Slots, EXTENT_FEATURE,
    };
    let frame = ProfileFrame {
        origin: [0.0, 0.0, 0.0],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let members = [
        Member2d::Line([0.0, 0.0, 0.01, 0.0]),
        Member2d::Line([0.01, 0.0, 0.01, 0.01]),
        Member2d::Line([0.01, 0.01, 0.0, 0.01]),
        Member2d::Line([0.0, 0.01, 0.0, 0.0]),
    ];
    let slots = Slots {
        kind: Slot::Double(13.0),
        side: Slot::Double(2.0),
        third: Slot::Dim(0.025),
        angle: Slot::Empty,
    };
    let function = "JMProtrusionFunction";
    // The slot objects of `extent_document` start at 400; the depth is the third.
    let with_member = |member| {
        let path = [(1, EXTENT_FEATURE), (2, member)];
        let names = table_body(&[(402, "Depth", &path)], true);
        decode(extent_document_named(
            function, &frame, &members, slots, names,
        ))
    };
    let plain = decode(extent_document(function, &frame, &members, slots));
    assert!(matches!(depth(&plain), Dimension::Literal(_)));
    let result = with_member(3);
    assert_eq!(depth(&result), &Dimension::Parameter(parameter_id(402)));
    assert_eq!(
        named(&result, "Depth").owner,
        Some(ParameterOwner::Feature(feature_id(EXTENT_FEATURE)))
    );
    assert!(matches!(depth(&with_member(342)), Dimension::Literal(_)));
}
