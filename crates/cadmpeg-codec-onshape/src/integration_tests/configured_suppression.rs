// SPDX-License-Identifier: Apache-2.0
//! Suppressions and sketches that depend on the configuration of a linked Part Studio.
#![allow(clippy::indexing_slicing)]
use base64::Engine;
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::codec::DecodeResult;
use serde_json::Value;

use crate::loss::OnshapeLossCode;
use crate::test_support::{assembly, fixture, review, step};

/// An assembly whose parts are the linked studio `history` in `configuration`.
fn linked(configuration: &str, history: &Value) -> Vec<u8> {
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
        members.insert("external/0/export.step".into(), step().to_vec());
    })
}

fn charged(result: &DecodeResult, code: OnshapeLossCode) -> bool {
    result.report().losses.iter().any(|loss| code.matches(loss))
}

/// The plate history whose extrude is suppressed where `capped` is false. Its
/// `suppressed` field states `edited`.
fn capped(edited: bool) -> Value {
    let mut history = Value::Null;
    review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            history = value.clone();
        }
    });
    history["features"].as_array_mut().unwrap().truncate(2);
    history["rollbackIndex"] = json!(2);
    let extrude = &mut history["features"][1];
    extrude["suppressed"] = json!(edited);
    extrude["suppressionState"] = json!({"btType":"BTMSuppressionStateConfigured-2598",
        "configurationParameterId":"capped","values":[
            {"btType":"BTMConfiguredValueByBoolean-1501","booleanValue":false,
                "value":{"btType":"BTMParameterBoolean-144","value":true}},
            {"btType":"BTMConfiguredValueByBoolean-1501","booleanValue":true,
                "value":{"btType":"BTMParameterBoolean-144","value":false}}]});
    history
}

#[test]
fn the_configuration_selects_the_suppression_of_a_feature() {
    use cadmpeg_ir::design::dimension::Dimension;
    for (option, edited, expected, assumed) in [
        ("capped=false", false, true, false),
        ("capped=true", true, false, false),
        ("capped=Large", false, false, true),
        ("", true, true, true),
    ] {
        let result = review::decode(&linked(option, &capped(edited)));
        let read = result
            .ir()
            .design
            .features
            .iter()
            .find(|feature| feature.id.as_str().ends_with(":feature#Plate"))
            .unwrap();
        assert_eq!(
            read.suppressed,
            Some(Dimension::Literal(expected)),
            "{option}"
        );
        assert_eq!(
            charged(&result, OnshapeLossCode::SuppressionConfigurationAssumed),
            assumed,
            "{option}"
        );
        review::validate(result);
    }
}

/// The plate bundle with `history`, and the list parameter `Kind` at `current`.
fn own(history: &Value, current: &str, default: &str) -> Vec<u8> {
    let mut table = json!({"btType":"BTConfigurationResponse-2019",
        "configurationParameters":[{"btType":"BTMConfigurationParameterEnum-105",
            "parameterId":"Kind","enumName":"Kind_conf","defaultValue":default}],
        "currentConfiguration":[{"btType":"BTMParameterEnum-145",
            "parameterId":"Kind","enumName":"Kind_conf","value":current}]});
    review::members(&fixture("plate-fillet"), |members| {
        let folder = members
            .keys()
            .find_map(|path| path.strip_suffix("/features.json"))
            .unwrap()
            .to_owned();
        let manifest: Value = json::from_slice(&members["manifest.json"]).unwrap();
        table["sourceMicroversion"] = manifest["document"]["microversion"].clone();
        for (name, value) in [("features", history), ("configuration", &table)] {
            members.insert(
                format!("{folder}/{name}.json"),
                json::to_vec(value).unwrap(),
            );
        }
    })
}

/// A parameter that states a value for each option reads as the parameter of
/// the saved option.
#[test]
fn the_configuration_response_selects_the_parameters_of_a_feature() {
    let mut plain = capped(false);
    let extrude = plain["features"][1].as_object_mut().unwrap();
    extrude.remove("suppressionState");
    let place = |history: &Value, id: &str| {
        history["features"][1]["parameters"]
            .as_array()
            .unwrap()
            .iter()
            .position(|parameter| parameter["parameterId"] == id)
            .unwrap()
    };
    let operation = |history: &Value, current: &str, default: &str| {
        let result = review::decode(&own(history, current, default));
        let operation = review::design_operation(result.ir(), "Plate");
        let assumed = charged(&result, OnshapeLossCode::ParameterConfigurationAssumed);
        review::validate(result);
        (operation, assumed)
    };
    let mut configured = plain.clone();
    for id in ["depth", "entities", "operationType"] {
        let at = place(&plain, id);
        let row = |option: &str, thick: bool| {
            let mut value = plain["features"][1]["parameters"][at].clone();
            value["parameterId"] = json!("");
            value["nodeId"] = json!(format!("{option}-{id}"));
            if thick && id == "depth" {
                value["expression"] = json!("5 mm");
            }
            json!({"btType":"BTMConfiguredValueByEnum-1923","namespace":"",
                "enumName":"Kind_conf","enumValue":option,"value":value})
        };
        configured["features"][1]["parameters"][at] = json!({
            "btType":"BTMParameterConfigured-2222","parameterId":id,
            "configurationParameterId":"Kind",
            "values":[row("Thin", false), row("Flat", false), row("Thick", true)]});
    }
    let mut thick = plain.clone();
    let depth = place(&plain, "depth");
    thick["features"][1]["parameters"][depth]["expression"] = json!("5 mm");
    let (thin, _) = operation(&plain, "Thin", "Thin");
    let (thick, _) = operation(&thick, "Thin", "Thin");
    assert_eq!(thin["kind"], "extrude");
    assert_ne!(thin, thick);
    for (current, default, expected, assumed) in [
        ("Thin", "Thin", &thin, false),
        ("Thin", "Flat", &thin, false),
        ("Thick", "Thick", &thick, false),
        ("Thick", "Thin", &thick, true),
    ] {
        assert_eq!(
            operation(&configured, current, default),
            (expected.clone(), assumed),
            "{current} {default}"
        );
    }
    let (unstated, _) = operation(&configured, "Other", "Other");
    // The kind of the feature is known without the parameters.
    assert_eq!(unstated["kind"], "unresolved");
    assert_eq!(unstated["value"]["family"], "extrude");
}

/// The document's own Part Studio states its configuration in a response of its
/// own, by option of a list parameter.
#[test]
fn the_configuration_response_selects_the_suppression_of_a_feature() {
    use cadmpeg_ir::design::dimension::Dimension;
    for (current, default, edited, expected, assumed) in [
        ("Capped", "Capped", true, false, false),
        ("Plain", "Plain", false, true, false),
        ("Plain", "Capped", false, true, true),
        ("Capped", "Plain", true, false, true),
        ("Other", "Other", true, true, true),
    ] {
        let row = |option: &str, suppressed: bool| {
            json!({"btType":"BTMConfiguredValueByEnum-1923","namespace":"",
                "enumName":"Kind_conf","enumValue":option,
                "value":{"btType":"BTMParameterBoolean-144","value":suppressed}})
        };
        let mut history = capped(edited);
        history["features"][1]["suppressionState"] = json!({
            "btType":"BTMSuppressionStateConfigured-2598","configurationParameterId":"Kind",
            "values":[row("Capped", false), row("Plain", true)]});
        let bytes = own(&history, current, default);
        let result = review::decode(&bytes);
        let read = result
            .ir()
            .design
            .features
            .iter()
            .find(|feature| feature.id.as_str().ends_with(":feature#Plate"))
            .unwrap();
        assert_eq!(
            read.suppressed,
            Some(Dimension::Literal(expected)),
            "{current} {default}"
        );
        assert_eq!(
            charged(&result, OnshapeLossCode::SuppressionConfigurationAssumed),
            assumed,
            "{current} {default}"
        );
        review::validate(result);
    }
}

#[test]
fn a_configured_studio_without_solved_sketches_charges_each_sketch() {
    for (option, stated, suppressed, charge) in [
        ("capped=true", false, false, true),
        ("", false, false, false),
        ("capped=true", true, false, false),
        ("capped=true", false, true, false),
    ] {
        let mut history = capped(false);
        history["features"][0]["suppressed"] = json!(suppressed);
        let solved = super::solved_sketch::solution(&history);
        let mut bytes = linked(option, &history);
        if stated {
            bytes = review::members(&bytes, |members| {
                members.insert(
                    "external/0/sketches.json".into(),
                    json::to_vec(&solved).unwrap(),
                );
            });
        }
        let result = review::decode(&bytes);
        assert_eq!(
            charged(&result, OnshapeLossCode::SketchSolutionUnread),
            charge,
            "{option} {stated} {suppressed}"
        );
        review::validate(result);
    }
}
