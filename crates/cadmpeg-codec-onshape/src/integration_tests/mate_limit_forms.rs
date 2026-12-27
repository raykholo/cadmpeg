// SPDX-License-Identifier: Apache-2.0
//! The stored forms of a mate limit, and the cause of each one not read.
use crate::test_support::{assembly::*, read_bytes, Charge, Report};
use cadmpeg_core::json;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{Expression, ExpressionToken};
use cadmpeg_ir::design::ops::shared::{AxisLimits, JointKind};
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition, ParameterValue};
use serde_json::Value;
use std::path::Path;

const UNRESOLVED: &str = "onshape/assembly.mate-limits-unresolved";
const ASSUMED: &str = "onshape/assembly.mate-limits-assumed";
const TEXT: &str = "onshape/parameter.expression-text";

/// Decodes one mate of `kind` whose feature response states `parameters` and
/// whose evaluated record states `evaluated` as its `mateLimits`.
fn decode(kind: &str, parameters: &Value, evaluated: Value) -> (crate::reader::Model, Report) {
    let mut source = definition();
    let mut limited = mate("limited", kind);
    limited["featureData"]["mateLimits"] = evaluated;
    source["rootAssembly"]["features"] = json!([limited]);
    let bytes = edited(source, |members| {
        members["assemblies/assembly/features.json"]["features"] =
            json!([{"featureId":"limited","parameters":parameters}]);
    });
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    let validation = cadmpeg_check::validate::validate_neutral(&model.ir).unwrap();
    assert!(
        !validation
            .findings
            .iter()
            .any(|finding| finding.severity == cadmpeg_ir::report::Severity::Error),
        "{:?}",
        validation.findings
    );
    (model, report)
}

fn details(report: &Report, code: &str) -> Vec<String> {
    report
        .losses()
        .iter()
        .filter(|loss| loss.states(code, Charge::Any))
        .map(|loss| loss.detail.clone())
        .collect()
}

fn limits(model: &crate::reader::Model) -> &[AxisLimits] {
    let JointKind::Motion { limits, .. } = &joint_of(joint_features(&model.ir)[0]).kind else {
        panic!("expected a motion joint");
    };
    limits
}

/// The parameter that the lower bound of the one translation limit binds.
fn lower(model: &crate::reader::Model) -> &DesignParameter {
    let [AxisLimits::Translation {
        limits: Some(bounds),
        ..
    }] = limits(model)
    else {
        panic!("expected one translation limit: {:?}", limits(model));
    };
    let Some(Dimension::Parameter(id)) = &bounds.min else {
        panic!("expected a bound parameter: {bounds:?}");
    };
    model
        .ir
        .design
        .parameters
        .iter()
        .find(|parameter| parameter.id == *id)
        .unwrap()
}

fn enabled(rows: &[Value]) -> Value {
    let mut parameters = vec![json!({"parameterId":"limitsEnabled","value":true})];
    parameters.extend(rows.iter().cloned());
    json!(parameters)
}

#[test]
fn a_bound_with_an_expression_the_reader_does_not_translate_keeps_its_text() {
    for text in ["#travel / 2", "max(1 mm, 2 mm)", "5"] {
        let row = json!({"parameterId":"limitZMin","isNull":false,"expression":text,"value":0.0,"units":""});
        let (model, report) = decode("SLIDER", &enabled(&[row]), json!({}));
        let parameter = lower(&model);
        let ParameterDefinition::Expression(Expression::Source { tokens, .. }) =
            &parameter.definition
        else {
            panic!("{text}: {:?}", parameter.definition);
        };
        assert_eq!(tokens, &[ExpressionToken::Text(text.to_owned())]);
        assert_eq!(parameter.value, None, "{text}");
        assert_eq!(details(&report, TEXT).len(), 1, "{text}");
        assert_eq!(details(&report, ASSUMED).len(), 1, "{text}");
        assert!(details(&report, UNRESOLVED).is_empty(), "{text}");
        assert_eq!(joint_features(&model.ir)[0].unstated, None);
    }
}

#[test]
fn a_bound_keeps_the_number_its_row_states() {
    for (row, number) in [
        (
            json!({"parameterId":"limitZMin","expression":"-5 mm","value":0.0,"units":""}),
            None,
        ),
        (
            json!({"parameterId":"limitZMin","expression":"#travel","value":-0.005,"units":"meter"}),
            Some(-5.0),
        ),
        (
            json!({"parameterId":"limitZMin","value":-0.005,"units":"meter"}),
            Some(-5.0),
        ),
        (
            json!({"parameterId":"limitZMin","expression":" ","value":0.0,"units":"millimeter"}),
            Some(0.0),
        ),
    ] {
        let (model, report) = decode("SLIDER", &enabled(std::slice::from_ref(&row)), json!({}));
        assert!(details(&report, UNRESOLVED).is_empty(), "{row}");
        match (&lower(&model).value, number) {
            (None, None) => {}
            (Some(ParameterValue::Number(value)), Some(number)) => {
                assert!((value.get() - number).abs() < 1e-12, "{row}");
            }
            (value, _) => panic!("{row}: {value:?}"),
        }
    }
}

#[test]
fn each_limit_not_read_is_named_under_its_cause() {
    let quantity = |name: &str, text: &str| json!({"parameterId":name,"isNull":false,"expression":text,"value":0.0,"units":""});
    for (kind, parameters, evaluated, cause, names) in [
        (
            "SLIDER",
            json!([quantity("limitZMin", "1 mm")]),
            json!({}),
            "no switch states whether the bound applies",
            "limitZMin",
        ),
        (
            "SLIDER",
            enabled(&[json!({"parameterId":"limitZMin","value":0.5,"units":""})]),
            json!({}),
            "the bound states neither an expression nor a number with a unit",
            "limitZMin",
        ),
        (
            "SLIDER",
            enabled(&[quantity("limitZMin", "5 deg")]),
            json!({}),
            "the bound measures a length for an angle or an angle for a length",
            "limitZMin",
        ),
        (
            "REVOLUTE",
            enabled(&[
                quantity("limitAxialZMin", "20 deg"),
                quantity("limitAxialZMax", "10 deg"),
            ]),
            json!({}),
            "the lower bound is above the upper bound",
            "limitAxialZMax, limitAxialZMin",
        ),
        (
            "BALL",
            enabled(&[quantity("limitEulerConeAngleMax", "30 deg")]),
            json!({}),
            "a joint limit holds no cone angle",
            "limitEulerConeAngleMax",
        ),
        (
            "SLIDER",
            enabled(&[]),
            json!({"form":1}),
            "the evaluated limits have no known form",
            "mateLimits",
        ),
        (
            "SLIDER",
            json!([{"parameterId":"mateOffsetEnabled","value":true}, quantity("offsetX", "3 mm")]),
            json!({}),
            "the connector frames do not state whether they include the offset",
            "offsetX",
        ),
        (
            "SLIDER",
            enabled(&[quantity("limitTwist", "3 deg")]),
            json!({}),
            "the axis and side of the limit are not known",
            "limitTwist",
        ),
        (
            "SLIDER",
            json!([{"parameterId":"unknownControl","value":false}]),
            json!({}),
            "the meaning of the parameter is not known",
            "unknownControl",
        ),
    ] {
        let (model, report) = decode(kind, &parameters, evaluated);
        let details = details(&report, UNRESOLVED);
        let [detail] = details.as_slice() else {
            panic!("{cause}: {details:?}");
        };
        assert!(detail.contains(&format!("{cause}: {names}")), "{detail}");
        assert!(limits(&model).is_empty(), "{cause}");
        assert!(model.ir.design.parameters.is_empty(), "{cause}");
        assert_eq!(
            joint_features(&model.ir)[0].unstated,
            Some(cadmpeg_ir::topology::Unstated::Members),
            "{cause}"
        );
    }
}

#[test]
fn a_bound_not_read_leaves_the_other_bounds_of_the_mate() {
    let parameters = enabled(&[
        json!({"parameterId":"limitZMin","expression":"1 mm"}),
        json!({"parameterId":"limitZMax","value":0.5,"units":""}),
        json!({"parameterId":"mateOffsetEnabled","value":true}),
        json!({"parameterId":"offsetZ","expression":"#gap","value":0.0}),
    ]);
    let (model, report) = decode("SLIDER", &parameters, json!({}));
    lower(&model);
    let details = details(&report, UNRESOLVED);
    assert_eq!(details.len(), 1);
    assert!(details[0].contains("limitZMax"), "{details:?}");
    assert!(details[0].contains("offsetZ"), "{details:?}");
    assert!(!details[0].contains("limitZMin"), "{details:?}");
}

#[test]
fn values_without_effect_charge_no_limit_loss() {
    for parameters in [
        json!([{"parameterId":"limitsEnabled","value":false},{"parameterId":"limitZMin","expression":"#travel"}]),
        json!([{"parameterId":"mateOffsetEnabled","value":false},{"parameterId":"offsetX","expression":"3 mm","value":0.0}]),
        json!([{"parameterId":"mateOffsetEnabled","value":true},{"parameterId":"offsetX","expression":"0*mm","value":0.0}]),
        json!([{"parameterId":"limitZMin","isNull":true,"expression":"1 mm"}]),
        enabled(&[json!({"parameterId":"limitXMin","expression":"1 mm"})]),
    ] {
        let (model, report) = decode("SLIDER", &parameters, json!({}));
        assert!(details(&report, UNRESOLVED).is_empty(), "{parameters}");
        assert!(details(&report, ASSUMED).is_empty(), "{parameters}");
        assert!(limits(&model).is_empty(), "{parameters}");
    }
}

#[test]
fn a_bound_that_two_lists_state_binds_one_parameter() {
    let rows = enabled(&[json!({"parameterId":"limitZMin","expression":"1 mm"})]);
    let mut source = definition();
    let mut limited = mate("limited", "SLIDER");
    limited["parameters"] = rows.clone();
    source["rootAssembly"]["features"] = json!([limited]);
    let bytes = edited(source, |members| {
        members["assemblies/assembly/features.json"]["features"] =
            json!([{"featureId":"limited","parameters":rows}]);
    });
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    assert_eq!(model.ir.design.parameters.len(), 1);
}

/// Decodes one slider mate whose own row list states `first` and whose
/// feature response states `last`.
fn decode_lists(first: &Value, last: &Value) -> (crate::reader::Model, Report) {
    let mut source = definition();
    let mut limited = mate("limited", "SLIDER");
    limited["parameters"] = first.clone();
    source["rootAssembly"]["features"] = json!([limited]);
    let bytes = edited(source, |members| {
        members["assemblies/assembly/features.json"]["features"] =
            json!([{"featureId":"limited","parameters":last}]);
    });
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    (model, report)
}

const REPLACED: &str = "the parameter lists state different rows";

fn replaced(report: &Report) -> Vec<String> {
    let mut details = details(report, ASSUMED);
    details.retain(|detail| detail.contains(REPLACED));
    details
}

#[test]
fn the_last_list_that_states_a_bound_wins() {
    let bound =
        |metres: f64| enabled(&[json!({"parameterId":"limitZMin","value":metres,"units":"meter"})]);
    let (model, report) = decode_lists(&bound(0.001), &bound(0.002));
    let Some(ParameterValue::Number(value)) = &lower(&model).value else {
        panic!("expected a number: {:?}", lower(&model));
    };
    assert!((value.get() - 2.0).abs() < 1e-12);
    assert_eq!(model.ir.design.parameters.len(), 1);
    let details = replaced(&report);
    assert_eq!(details.len(), 1, "{:?}", report.losses());
    assert!(details[0].contains("limitZMin"), "{details:?}");
    assert!(!details[0].contains("limitsEnabled"), "{details:?}");
}

#[test]
fn a_replaced_row_neither_charges_nor_silences_an_offset() {
    let offset = |on: bool, text: &str| {
        json!([{"parameterId":"mateOffsetEnabled","value":on},
            {"parameterId":"offsetX","expression":text,"value":0.0}])
    };
    for (first, last, unread) in [
        (offset(true, "3 mm"), offset(true, "0 mm"), false),
        (offset(true, "0 mm"), offset(true, "3 mm"), true),
        (offset(true, "3 mm"), offset(false, "3 mm"), false),
        (offset(false, "3 mm"), offset(true, "3 mm"), true),
    ] {
        let (_, report) = decode_lists(&first, &last);
        assert_eq!(
            details(&report, UNRESOLVED).len(),
            usize::from(unread),
            "{first} {last}"
        );
        assert_eq!(replaced(&report).len(), 1, "{first} {last}");
    }
}

#[test]
fn a_last_row_that_is_not_read_does_not_fall_back_to_an_earlier_list() {
    let (model, report) = decode_lists(
        &enabled(&[json!({"parameterId":"limitZMin","expression":"1 mm"})]),
        &enabled(&[json!({"parameterId":"limitZMin","value":0.5,"units":""})]),
    );
    assert!(limits(&model).is_empty());
    let details = details(&report, UNRESOLVED);
    assert_eq!(details.len(), 1);
    assert!(details[0].contains("limitZMin"), "{details:?}");
}

#[test]
fn a_row_that_only_an_earlier_list_states_stands() {
    let (model, report) = decode_lists(
        &enabled(&[json!({"parameterId":"limitZMin","expression":"1 mm"})]),
        &enabled(&[]),
    );
    lower(&model);
    assert!(details(&report, UNRESOLVED).is_empty());
    assert!(replaced(&report).is_empty());
}

#[test]
fn rows_that_differ_without_effect_charge_no_replacement() {
    let row = |name: &str, node: &str, text: &str| {
        enabled(&[json!({"parameterId":name,"nodeId":node,"expression":text})])
    };
    for (first, last) in [
        (row("limitZMin", "a", "1 mm"), row("limitZMin", "b", "1 mm")),
        (row("limitXMin", "a", "1 mm"), row("limitXMin", "a", "2 mm")),
    ] {
        let (_, report) = decode_lists(&first, &last);
        assert!(replaced(&report).is_empty(), "{first} {last}");
    }
}
