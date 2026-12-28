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
