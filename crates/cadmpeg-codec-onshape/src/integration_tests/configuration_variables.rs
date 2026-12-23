// SPDX-License-Identifier: Apache-2.0
//! Configuration quantities of a linked Part Studio as variables.
#![allow(clippy::indexing_slicing)]
use base64::Engine;
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::expr::{Expression, Neutral, Node};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sketch::EntityDefinition;
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition, ParameterValue};
use cadmpeg_ir::scalar::FiniteReal;
use serde_json::Value;

use super::solved_sketch::{grown, solution};
use crate::loss::OnshapeLossCode;
use crate::test_support::{assembly, fixture, review, step};

/// The history of `plate-fillet` up to its extrude. The plate length and the
/// extrude depth read `#plate_length` and `#plate_depth`.
fn plate() -> Value {
    let mut history = Value::Null;
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            history = value.clone();
        }
    });
    history["features"].as_array_mut().unwrap().truncate(2);
    history["rollbackIndex"] = json!(2);
    history["features"][0]["constraints"][1]["parameters"][1]["expression"] =
        json!("#plate_length");
    review::parameter(&mut history["features"][1], "depth")["expression"] = json!("#plate_depth");
    history
}

/// An assembly whose parts are the linked studio `history` in `configuration`,
/// with the further response members `more` of that studio.
fn linked(configuration: &str, history: &Value, more: &[(&str, Value)]) -> Vec<u8> {
    let configuration = base64::engine::general_purpose::STANDARD.encode(configuration);
    let mut definition = assembly::definition();
    for pointer in ["/rootAssembly/instances", "/parts"] {
        for row in definition
            .pointer_mut(pointer)
            .unwrap()
            .as_array_mut()
            .unwrap()
        {
            row["documentId"] = json!("remote");
            row["documentVersion"] = json!("v");
            row["configuration"] = json!(configuration);
        }
    }
    review::members(&assembly::bundle(definition), |members| {
        let manifest = json!({"schema":"dutchman.onshape-bundle/1",
            "document":{"id":"document","microversion":"microversion"},
            "root_element":"assembly","elements":[{"id":"assembly","type":"ASSEMBLY"}],
            "external_format":1,"external":[{"documentId":"remote","elementId":"studio",
                "versionId":"v","configuration":configuration,"fetched":"external/0"}]});
        members.retain(|path, _| !path.starts_with("partstudios/"));
        let bodies = json!({"bodies":[{"id":"part","properties":{"name":"unit cube"}}]});
        for (path, value) in [
            ("manifest.json", &manifest),
            ("external/0/features.json", history),
            ("external/0/bodydetails.json", &bodies),
        ] {
            members.insert(path.into(), json::to_vec(value).unwrap());
        }
        for (name, value) in more {
            members.insert(format!("external/0/{name}"), json::to_vec(value).unwrap());
        }
        members.insert("external/0/export.step".into(), step().to_vec());
    })
}

fn charged(result: &DecodeResult, code: OnshapeLossCode) -> bool {
    result.report().losses.iter().any(|loss| code.matches(loss))
}

fn states(result: &DecodeResult, text: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains(text))
}

fn extruded(result: &DecodeResult) -> bool {
    result
        .ir()
        .design
        .features
        .iter()
        .any(|feature| matches!(feature.definition.operation, FeatureOperation::Extrude(_)))
}

/// Whether the sketch lines have geometry.
fn drawn(result: &DecodeResult) -> bool {
    let entities = &result.ir().design.sketch_entities;
    assert!(!entities.is_empty());
    entities
        .iter()
        .all(|entity| matches!(entity.definition, EntityDefinition::Free(_)))
}

fn variable<'r>(result: &'r DecodeResult, name: &str) -> Option<&'r DesignParameter> {
    result.ir().design.parameters.iter().find(|parameter| {
        parameter.owner.is_none()
            && parameter
                .name
                .as_ref()
                .is_some_and(|stated| stated.as_str() == name)
    })
}

/// The depth of the extrude.
fn depth(result: &DecodeResult) -> &DesignParameter {
    result
        .ir()
        .design
        .parameters
        .iter()
        .find(|parameter| parameter.owner.is_some() && parameter.id.as_str().ends_with("depth"))
        .unwrap()
}

fn number(value: f64) -> Option<ParameterValue> {
    FiniteReal::new(value).map(ParameterValue::Number)
}

#[test]
fn configuration_quantities_drive_the_features_of_a_linked_studio() {
    let result = review::decode(&linked(
        "%40key=a%2Fb;capped=true;plate_depth=0.003+meter;plate_length=0.02+meter",
        &plate(),
        &[],
    ));
    let losses = &result.report().losses;
    assert!(extruded(&result) && drawn(&result), "{losses:?}");
    let source = variable(&result, "plate_depth").unwrap();
    assert_eq!(source.value, number(3.0));
    assert_eq!(source.position, None);
    assert_eq!(depth(&result).value, None);
    let ParameterDefinition::Expression(Expression::Neutral(Neutral(Node::Reference(reference)))) =
        &depth(&result).definition
    else {
        panic!("the depth is no reference: {:?}", depth(&result));
    };
    assert_eq!(
        reference.target,
        cadmpeg_ir::design::dimension::RefTarget::Parameter(source.id.clone())
    );
    assert!(variable(&result, "plate_length").is_some());
    assert!(variable(&result, "capped").is_none());
    assert!(charged(
        &result,
        OnshapeLossCode::ConfigurationVariableAssumed
    ));
    assert!(!charged(&result, OnshapeLossCode::SketchSolutionUnread));
    review::validate(result);
}

#[test]
fn a_sketch_stored_for_another_configuration_gives_no_profile() {
    let configuration = "plate_depth=0.003+meter;plate_length=0.03+meter";
    let result = review::decode(&linked(configuration, &plate(), &[]));
    let losses = &result.report().losses;
    assert!(!extruded(&result) && !drawn(&result), "{losses:?}");
    assert!(charged(&result, OnshapeLossCode::SketchSolutionUnread));
    assert_eq!(
        variable(&result, "plate_length").unwrap().value,
        number(30.0)
    );
    assert!(matches!(
        depth(&result).definition,
        ParameterDefinition::Expression(Expression::Neutral(_))
    ));
    review::validate(result);

    let mut edited = plate();
    grown(&mut edited);
    let solved = [("sketches.json", solution(&edited))];
    let result = review::decode(&linked(configuration, &plate(), &solved));
    let losses = &result.report().losses;
    assert!(extruded(&result) && drawn(&result), "{losses:?}");
    assert!(!charged(&result, OnshapeLossCode::SketchSolutionUnread));
    review::validate(result);
}

#[test]
fn a_dimension_without_a_measure_gives_no_profile() {
    let mut history = plate();
    history["features"][0]["constraints"][1] = json!({"btType":"BTMSketchConstraint-2",
        "constraintType":"ANGLE","entityId":"corner","parameters":[
            {"parameterId":"localFirst","value":"line0"},
            {"parameterId":"localSecond","value":"line1"},
            {"parameterId":"angle","expression":"#corner"}]});
    let result = review::decode(&linked(
        "corner=90.0+degree;plate_depth=0.003+meter",
        &history,
        &[],
    ));
    assert!(!extruded(&result) && !drawn(&result));
    assert!(states(&result, "is not measured against dimension corner"));
}

#[test]
fn a_name_without_a_stored_quantity_refuses() {
    for (configuration, reason) in [
        (
            "plate_depth=true;plate_length=0.02+meter",
            "names a configuration parameter whose stored value is no quantity",
        ),
        (
            "plate_length=0.02+meter",
            "the variable is not defined before this feature",
        ),
    ] {
        let result = review::decode(&linked(configuration, &plate(), &[]));
        assert!(!extruded(&result), "{configuration}");
        assert!(
            states(&result, reason),
            "{configuration}: {:?}",
            result.report().losses
        );
    }
}

#[test]
fn an_assignment_replaces_the_configuration_value_after_it() {
    let mut history = plate();
    history["features"]
        .as_array_mut()
        .unwrap()
        .insert(1, review::variable("plate_depth", "late", "LENGTH", "4 mm"));
    history["rollbackIndex"] = json!(3);
    let result = review::decode(&linked(
        "plate_depth=0.003+meter;plate_length=0.02+meter",
        &history,
        &[],
    ));
    let ParameterDefinition::Expression(Expression::Neutral(Neutral(Node::Reference(reference)))) =
        &depth(&result).definition
    else {
        panic!("the depth is no reference: {:?}", depth(&result));
    };
    let cadmpeg_ir::design::dimension::RefTarget::Parameter(target) = &reference.target else {
        panic!("the depth reads no parameter");
    };
    let read = result
        .ir()
        .design
        .parameters
        .iter()
        .find(|parameter| parameter.id == *target)
        .unwrap();
    assert!(target.as_str().ends_with("late"), "{target:?}");
    assert_eq!(read.name.as_ref().unwrap().as_str(), "plate_depth");
    review::validate(result);
}

#[test]
fn a_variable_table_must_agree_with_the_configuration() {
    let table = |value: &str| {
        [(
            "variables.json",
            json!([{"variables":[{"name":"plate_depth","type":"LENGTH","value":value}]}]),
        )]
    };
    let configuration = "plate_depth=0.003+meter;plate_length=0.02+meter";
    let agreed = review::decode(&linked(configuration, &plate(), &table("0.003 meter")));
    assert!(extruded(&agreed), "{:?}", agreed.report().losses);
    assert!(!charged(&agreed, OnshapeLossCode::VariableAmbiguous));
    let listed = json!([{"variables":[
        {"name":"plate_depth","type":"LENGTH","value":"0.003 meter"},
        {"name":"plate_length","type":"LENGTH","value":"0.03 meter"}]}]);
    let outdated = review::decode(&linked(
        "plate_depth=0.003+meter;plate_length=0.03+meter",
        &plate(),
        &[("variables.json", listed)],
    ));
    assert!(!extruded(&outdated) && !drawn(&outdated));
    assert!(!charged(
        &outdated,
        OnshapeLossCode::ConfigurationVariableAssumed
    ));
    let other = review::decode(&linked(configuration, &plate(), &table("0.005 meter")));
    assert!(!extruded(&other));
    assert!(charged(&other, OnshapeLossCode::VariableAmbiguous));
    assert!(variable(&other, "plate_depth").is_none());
}
