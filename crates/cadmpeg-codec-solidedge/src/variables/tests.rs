// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{print, Expression, ExpressionToken};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, ValueKind};

use super::parameter_id;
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

/// A relation that sets operand 0 of `operands`.
fn relation(id: u32, operands: &[u32], formula: &str) -> Object {
    let mut body = vec![0_u8; 70 - 8];
    let mut signature = b"%>i".to_vec();
    for _ in operands.iter().skip(1) {
        signature.extend_from_slice(b"%<i");
    }
    signature.push(0);
    body.extend_from_slice(&u32::try_from(signature.len()).unwrap().to_le_bytes());
    body.extend_from_slice(&signature);
    body.extend_from_slice(&2_u32.to_le_bytes());
    body.extend_from_slice(&0x20_u16.to_le_bytes());
    body.extend_from_slice(&u32::try_from(operands.len()).unwrap().to_le_bytes());
    for (index, operand) in operands.iter().enumerate() {
        let role = if index == 0 {
            0x4000_0000_u32
        } else {
            0x8000_0000
        };
        body.extend_from_slice(&0x20_u32.to_le_bytes());
        body.extend_from_slice(&role.to_le_bytes());
        body.extend_from_slice(&operand.to_le_bytes());
        body.extend_from_slice(&[0xC0; 16]);
    }
    let units = u32::try_from(formula.encode_utf16().count() + 1).unwrap();
    body.extend_from_slice(&units.to_le_bytes());
    text(&mut body, formula);
    body.extend_from_slice(&[0; 2]);
    object(id, RELATION, body)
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
fn a_formula_refers_to_the_variables_of_its_operands() {
    for (formula, stored, unit) in [
        ("0E$1", 0.02, 1),
        ("0E=$1/2", 0.01, 1),
        ("0E$1+5", 0.025, 1),
        ("0E=$1 + 1", 0.0454, 1),
        ("0E=2*($1-$2)", 0.028, 1),
        ("0E=-$2+10", 0.004, 1),
        ("0E=$1 + $2", 0.026, 1),
        ("0E=$1*$2", 0.00012, 13),
        ("0E=$1/$2", 10.0 / 3.0, 58),
    ] {
        let result = decode_named(
            &[(10, "Out", &[]), (11, "A", &[]), (12, "B", &[])],
            vec![
                value(10, stored, unit),
                value(11, 0.02, 1),
                value(12, 0.006, 1),
                relation(20, &[10, 11, 12], formula),
            ],
        );
        let out = named(&result, "Out");
        let ParameterDefinition::Expression(expression) = &out.definition else {
            panic!("{formula} is an expression");
        };
        let Expression::Neutral(tree) = expression else {
            panic!("{formula} is neutral");
        };
        assert!(!print(&tree.0).unwrap().refs.is_empty(), "{formula}");
        assert_eq!(losses(&result, "design.variable-formula-unread"), 0);
    }
}

#[test]
fn an_angle_counts_in_degrees_and_sin_takes_radians() {
    let length = 0.012;
    let angle = std::f64::consts::FRAC_PI_6;
    // The sine of 30 degrees, and the sine of 30 radians.
    for (formula, stored) in [
        ("0E$1 * sin($2 * 3.14159265358979 / 180)", length * 0.5),
        ("0E$1 *SIN( $2 )", length * -0.988_031_624_092_861_8),
    ] {
        let result = decode_named(
            &[(10, "Out", &[]), (11, "A", &[]), (12, "Turn", &[])],
            vec![
                value(10, stored, 1),
                value(11, length, 1),
                value(12, angle, 2),
                relation(20, &[10, 11, 12], formula),
            ],
        );
        let text = neutral(named(&result, "Out"));
        assert!(text.contains("sin("), "{text}");
        assert!(text.contains("1[deg]"), "{text}");
        assert_eq!(losses(&result, "design.variable-formula-unread"), 0);
    }
    // The sine of the angle itself is not what the formula gives.
    let result = decode_named(
        &[(10, "Out", &[]), (11, "A", &[]), (12, "Turn", &[])],
        vec![
            value(10, length * 0.5, 1),
            value(11, length, 1),
            value(12, angle, 2),
            relation(20, &[10, 11, 12], "0E$1 * sin($2)"),
        ],
    );
    assert_eq!(losses(&result, "design.variable-formula-unread"), 1);
}

#[test]
fn a_formula_of_a_sketch_dimension_reads() {
    let mut sketch = vec![0_u8; 466 - 8];
    for (at, word) in [(144, 1_u32), (148, 7)] {
        sketch[at - 8..at - 4].copy_from_slice(&word.to_le_bytes());
    }
    sketch[202 - 8..210 - 8].copy_from_slice(&0.007_f64.to_le_bytes());
    let result = decode_named(
        &[(10, "Height", &[]), (11, "B", &[])],
        vec![
            object(10, DIMENSION, sketch),
            value(11, 0.007, 1),
            relation(20, &[10, 11], "0E$1"),
        ],
    );
    let height = named(&result, "Height");
    assert_eq!(height.kind, Some(ValueKind::Quantity(Quantity::LENGTH)));
    assert!((number(height) - 7.0).abs() <= EPS_VALUE);
    assert_eq!(losses(&result, "design.variable-formula-unread"), 0);
}

#[test]
fn a_formula_gives_its_quantity_to_a_dimension_without_one() {
    let result = decode_named(
        &[(10, "Half", &[]), (11, "Whole", &[])],
        vec![
            dimension(10, 0.01),
            value(11, 0.02, 1),
            relation(20, &[10, 11], "0E=$1/2"),
        ],
    );
    let half = named(&result, "Half");
    assert_eq!(half.kind, Some(ValueKind::Quantity(Quantity::LENGTH)));
    assert!((number(half) - 10.0).abs() <= EPS_VALUE);
    assert_eq!(losses(&result, "design.variable-unit-unread"), 0);
}

#[test]
fn a_formula_that_is_not_proven_stays_source_text() {
    for (formula, reason) in [
        ("0E=SQRT($1)", "a function that is not read"),
        ("0E=SIN($1)", "a function of a length"),
        ("0E=$1/4", "another value"),
        ("0E=$1+$2", "different quantities"),
        ("0E=$1*$3", "an absent operand"),
        ("0E=($1", "an open parenthesis"),
        ("0E=$1^2", "a power"),
    ] {
        let result = decode_named(
            &[(10, "Out", &[]), (11, "A", &[]), (12, "B", &[])],
            vec![
                value(10, 0.01, 1),
                value(11, 0.02, 1),
                value(12, 3.0, 58),
                relation(20, &[10, 11, 12], formula),
            ],
        );
        let out = named(&result, "Out");
        let ParameterDefinition::Expression(Expression::Source { tokens, .. }) = &out.definition
        else {
            panic!("{reason}: the formula is source text");
        };
        let references = tokens.iter().filter_map(ExpressionToken::reference).count();
        assert_eq!(references, 1 + usize::from(formula.contains("$2")));
        assert!((number(out) - 10.0).abs() <= EPS_VALUE, "{reason}");
        assert_eq!(losses(&result, "design.variable-formula-unread"), 1);
    }
}

#[test]
fn a_formula_nested_beyond_the_limit_stays_source_text() {
    let formula = format!("0E={}$1{}", "(".repeat(4000), ")".repeat(4000));
    let result = decode_named(
        &[(10, "Out", &[]), (11, "A", &[])],
        vec![
            value(10, 0.02, 1),
            value(11, 0.02, 1),
            relation(20, &[10, 11], &formula),
        ],
    );
    assert_eq!(losses(&result, "design.variable-formula-unread"), 1);
}

#[test]
fn relations_that_depend_on_themselves_leave_the_values() {
    let result = decode_named(
        &[(10, "A", &[]), (11, "B", &[]), (12, "C", &[])],
        vec![
            value(10, 0.02, 1),
            value(11, 0.02, 1),
            value(12, 0.02, 1),
            relation(20, &[10, 11], "0E$1"),
            relation(21, &[11, 10], "0E$1"),
        ],
    );
    assert_eq!(neutral(named(&result, "A")), "20[mm]");
    assert_eq!(neutral(named(&result, "B")), "20[mm]");
    assert_eq!(losses(&result, "design.variable-formula-unread"), 2);
}

#[test]
fn a_relation_to_an_unnamed_value_is_a_loss() {
    let result = decode_named(
        &[(11, "A", &[])],
        vec![
            value(10, 0.02, 1),
            value(11, 0.02, 1),
            relation(20, &[10, 11], "0E$1"),
        ],
    );
    assert_eq!(result.ir().design.parameters.len(), 1);
    assert_eq!(losses(&result, "design.variable-formula-unread"), 1);
}

#[test]
fn a_named_depth_drives_the_extrusion() {
    use crate::test_support::{
        extent_document, extent_document_named, Member2d, ProfileFrame, Slot, Slots,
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
    let table = |member| {
        table_body(
            &[(
                402,
                "Depth",
                &[(1, crate::test_support::EXTENT_FEATURE), (2, member)],
            )],
            true,
        )
    };
    let amount = |result: &DecodeResult| {
        let feature = result
            .ir()
            .design
            .features
            .iter()
            .find(|f| matches!(f.definition.operation, FeatureOperation::Extrude(_)))
            .unwrap();
        let FeatureOperation::Extrude(extrude) = &feature.definition.operation else {
            panic!("an extrusion");
        };
        let Some(Span::Between { end, .. }) = &extrude.span else {
            panic!("a one-sided extent");
        };
        let Limit::Amount(amount) = end.as_ref() else {
            panic!("a finite extent");
        };
        amount.clone()
    };
    let plain = decode(extent_document(function, &frame, &members, slots));
    assert!(matches!(amount(&plain), Dimension::Literal(_)));
    let result = decode(extent_document_named(
        function,
        &frame,
        &members,
        slots,
        table(3),
    ));
    assert_eq!(amount(&result), Dimension::Parameter(parameter_id(402)));
    assert_eq!(
        named(&result, "Depth").owner,
        Some(ParameterOwner::Feature(feature_id(
            crate::test_support::EXTENT_FEATURE
        )))
    );
    let other = decode(extent_document_named(
        function,
        &frame,
        &members,
        slots,
        table(342),
    ));
    assert!(matches!(amount(&other), Dimension::Literal(_)));
}
