// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{print, Expression};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::scalar::Length;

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
    let mut body = vec![0_u8; 91 - 8];
    let count = u32::try_from(operands.len()).unwrap();
    body[87 - 8..].copy_from_slice(&count.to_le_bytes());
    for (index, operand) in operands.iter().enumerate() {
        let role = if index == 0 {
            0x4000_0000_u32
        } else {
            0x8000_0000
        };
        for word in [0x20, role, *operand] {
            body.extend_from_slice(&word.to_le_bytes());
        }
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

/// Decode `formula` as the relation of `Out`, of value `stored` and unit type
/// `unit`, over the length `A` of 20 mm, the length `B` of 6 mm and the
/// angle `C` of half a radian.
fn decode_formula(formula: &str, stored: f64, unit: u16, inputs: &[u32]) -> DecodeResult {
    let operands: Vec<u32> = std::iter::once(10).chain(inputs.iter().copied()).collect();
    decode_named(
        &[
            (10, "Out", &[]),
            (11, "A", &[]),
            (12, "B", &[]),
            (13, "C", &[]),
        ],
        vec![
            value(10, stored, unit),
            value(11, 0.02, 1),
            value(12, 0.006, 1),
            value(13, 0.5, 2),
            relation(20, &operands, formula),
        ],
    )
}

/// The formula losses of `result`, without the common prefix.
fn formula_losses(result: &DecodeResult) -> Vec<&str> {
    let losses = result.report().losses.iter();
    losses
        .filter_map(|loss| {
            loss.code
                .local_code()
                .strip_prefix("design.variable-formula-")
        })
        .collect()
}

fn assert_valid(result: &DecodeResult) {
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    let errors: Vec<_> = report
        .findings
        .iter()
        .filter(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error)
        .collect();
    assert!(errors.is_empty(), "{errors:?}");
}

#[test]
fn a_copy_and_a_quotient_of_one_input_are_stated_without_a_loss() {
    for (formula, stored) in [("0E$1", 0.02), ("0E=$1/2", 0.01), ("0E$1 / 2.5e1", 0.0008)] {
        let result = decode_formula(formula, stored, 1, &[11]);
        assert!(neutral(named(&result, "Out")).contains('$'), "{formula}");
        assert!(formula_losses(&result).is_empty(), "{formula}");
        assert_valid(&result);
    }
}

#[test]
fn a_formula_with_more_terms_is_stated_as_assumed() {
    for (formula, stored, unit) in [
        ("0E$1+0.005", 0.025, 1),
        ("0E=2*($1-$2)", 0.028, 1),
        ("0E=-$2+(0.004+0.006)", 0.004, 1),
        ("0E=$1*$2", 0.00012, 13),
        ("0E=$1/$2", 10.0 / 3.0, 58),
        ("0E=$1*SIN($3)", 0.02 * 0.5_f64.sin(), 1),
        ("0E=max($1, 0.03)", 0.03, 1),
    ] {
        let result = decode_formula(formula, stored, unit, &[11, 12, 13]);
        let ParameterDefinition::Expression(Expression::Neutral(tree)) =
            &named(&result, "Out").definition
        else {
            panic!("{formula} is neutral");
        };
        assert!(!print(&tree.0).unwrap().refs.is_empty(), "{formula}");
        assert_eq!(formula_losses(&result), ["assumed"], "{formula}");
        assert_valid(&result);
    }
}

#[test]
fn a_formula_that_is_not_proven_leaves_the_stored_value_and_its_text() {
    let deep = format!("0E={}$1{}", "(".repeat(4000), ")".repeat(4000));
    for (formula, loss) in [
        ("0E=$1/4", "value-differs"),
        ("0E=$1/0", "value-differs"),
        ("0E=ASIN(2)*$1", "value-differs"),
        ("0E=FIX($1)", "function-unread"),
        ("0E=$1+$3", "unread"),
        ("0E=$1*$4", "unread"),
        ("0E=($1", "unread"),
        ("0E=$1^2", "unread"),
        ("$1", "unread"),
        (deep.as_str(), "unread"),
    ] {
        let result = decode_formula(formula, 0.01, 1, &[11, 12, 13]);
        let out = named(&result, "Out");
        assert_eq!(neutral(out), "10[mm]", "{loss}");
        assert_eq!(formula_losses(&result), [loss]);
        let options: Vec<_> = out.native_options.iter().collect();
        let [(key, NativeOption::Text(Dimension::Literal(text)))] = options.as_slice() else {
            panic!("the formula text stays a native option");
        };
        assert_eq!(
            (key.as_str(), text.as_str()),
            ("solidedge:formula", formula)
        );
        assert_valid(&result);
    }
}

#[test]
fn an_operand_that_is_no_value_of_the_document_is_external() {
    for input in [99, 1] {
        let result = decode_formula("0E$1", 0.02, 1, &[input]);
        assert_eq!(neutral(named(&result, "Out")), "20[mm]");
        assert_eq!(formula_losses(&result), ["external"]);
    }
}

#[test]
fn a_formula_gives_its_quantity_to_a_dimension_and_to_what_follows_it() {
    let result = decode_named(
        &[(10, "Quarter", &[]), (11, "Half", &[]), (12, "Whole", &[])],
        vec![
            dimension(10, 0.005),
            dimension(11, 0.01),
            value(12, 0.02, 1),
            relation(20, &[10, 11], "0E=$1/2"),
            relation(21, &[11, 12], "0E=$1/2"),
        ],
    );
    for (name, expected) in [("Quarter", 5.0), ("Half", 10.0)] {
        let parameter = named(&result, name);
        assert_eq!(
            parameter.kind,
            Some(ValueKind::Quantity(Quantity::LENGTH)),
            "{name}"
        );
        assert!((number(parameter) - expected).abs() <= EPS_VALUE, "{name}");
    }
    assert_eq!(losses(&result, "design.variable-unit-unread"), 0);
    assert!(formula_losses(&result).is_empty());
}

#[test]
fn a_cycle_keeps_the_values_and_what_follows_it_keeps_its_formula() {
    let names: Vec<Named<'_>> = vec![
        (10, "A", &[]),
        (11, "B", &[]),
        (12, "After", &[]),
        (13, "Self", &[]),
    ];
    let mut objects: Vec<_> = (10..14).map(|id| value(id, 0.02, 1)).collect();
    for (id, operands) in [
        (20, [10, 11]),
        (21, [11, 10]),
        (22, [12, 11]),
        (23, [13, 13]),
    ] {
        objects.push(relation(id, &operands, "0E$1"));
    }
    let result = decode_named(&names, objects);
    for name in ["A", "B", "Self"] {
        assert_eq!(neutral(named(&result, name)), "20[mm]", "{name}");
    }
    assert!(neutral(named(&result, "After")).contains('$'));
    assert_eq!(formula_losses(&result), ["cyclic"; 3]);
    assert_valid(&result);
}

#[test]
fn relations_that_do_not_read_or_set_no_name_are_one_loss() {
    let result = decode_named(
        &[(11, "A", &[])],
        vec![
            value(10, 0.02, 1),
            value(11, 0.02, 1),
            relation(20, &[10, 11], "0E$1"),
            object(21, RELATION, vec![0; 100]),
        ],
    );
    assert_eq!(result.ir().design.parameters.len(), 1);
    assert_eq!(formula_losses(&result), ["unread"]);
}

/// The depth of the extrusion that ends at a distance.
fn depth(result: &DecodeResult) -> &Dimension<Length> {
    let features = &result.ir().design.features;
    let spans = features
        .iter()
        .filter_map(|f| match &f.definition.operation {
            FeatureOperation::Extrude(extrude) => extrude.span.as_ref(),
            _ => None,
        });
    for span in spans {
        if let Span::Between { end, .. } = span {
            if let Limit::Amount(amount) = end.as_ref() {
                return amount;
            }
        }
    }
    panic!("no extrusion ends at a distance");
}

#[test]
fn a_named_depth_drives_the_extrusion() {
    use crate::test_support::{extent_document, extent_document_named, Slots, EXTENT_FEATURE};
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
