// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::records::cam::Manufacturing;
use crate::test_support::with_decode_context;
use cadmpeg_core::decode::View;
use serde_json::Value;

const SETUP: &str = r#"<object id="job" strategy="setup"><Parameters><Parameter name="job_stockMode" value="default" expression="'default'"/><Parameter name="job_stockOffsetMode" value="simple" expression="'simple'"/><Parameter name="job_stockOffsetSides" value="2" expression="2mm"/><Parameter name="job_stockOffsetTop" value="3" expression="3mm"/><Parameter name="job_stockOffsetBottom" value="4" expression="4mm"/><Parameter name="wcs_orientation_mode" value="modelOrientation" expression="'modelOrientation'"/><Parameter name="wcs_origin_mode" value="stockPoint" expression="'stockPoint'"/></Parameters></object>"#;

fn decode(text: &str) -> (CadIr, Vec<LossNote>) {
    let mut ir = CadIr::empty();
    let mut losses = Vec::new();
    with_decode_context(|ctx| {
        let mut cam = Manufacturing::default();
        crate::cam::parse(
            ctx,
            View::over_retained(text.as_bytes()),
            "Toolpath/Iron.Document/a.irondoc",
            &mut cam,
            &mut losses,
        )
        .unwrap();
        admit(
            ctx,
            cadmpeg_ir::codec::Codec::native_token(&crate::F3dCodec),
            &mut ir,
            &cam,
            &mut losses,
        )
        .unwrap();
    });
    (ir, losses)
}

fn json<T: serde::Serialize>(value: &T) -> Value {
    cadmpeg_core::serde_erase::json::to_value(value).unwrap()
}

/// The id and cached number of the native parameter `name` of `owner`.
fn parameter(ir: &CadIr, owner: &str, name: &str) -> (String, f64) {
    json(&projection(ir).parameters)
        .as_array()
        .unwrap()
        .iter()
        .find(|parameter| parameter["name"] == name && parameter["owner"]["kind"] == owner)
        .map(|parameter| {
            (
                parameter["id"].as_str().unwrap().to_owned(),
                parameter["value"]["value"].as_f64().unwrap_or(f64::NAN),
            )
        })
        .unwrap()
}

fn bound(id: &str) -> Value {
    cadmpeg_core::json!({"kind":"parameter", "value":{"kind":"native", "value":id}})
}

fn has_loss(losses: &[LossNote], code: F3dLossCode) -> bool {
    losses.iter().any(|loss| loss.code == code.kind())
}

#[test]
fn setup_choices_name_the_parameters_they_are_read_from() {
    let (ir, losses) = decode(&format!(
        r#"<document>{SETUP}<object parent="job" strategy="face"/></document>"#
    ));
    let setup = json(&projection(&ir).setups[0]);
    let id = |name| parameter(&ir, "setup", name).0;
    assert_eq!(
        setup["stock"]["parameters"],
        cadmpeg_core::json!([id("job_stockMode"), id("job_stockOffsetMode")])
    );
    assert_eq!(setup["stock"]["value"]["kind"], "relative");
    let sides = bound(&id("job_stockOffsetSides"));
    let value = &setup["stock"]["value"]["value"];
    assert_eq!(value["low"][0], sides);
    assert_eq!(value["low"][1], sides);
    assert_eq!(value["high"][0], sides);
    assert_eq!(value["high"][1], sides);
    assert_eq!(value["low"][2], bound(&id("job_stockOffsetBottom")));
    assert_eq!(value["high"][2], bound(&id("job_stockOffsetTop")));
    assert_eq!(
        setup["wcs"]["orientation"]["parameters"],
        cadmpeg_core::json!([id("wcs_orientation_mode")])
    );
    assert_eq!(setup["wcs"]["orientation"]["value"]["kind"], "model");
    assert_eq!(
        setup["wcs"]["origin"]["parameters"],
        cadmpeg_core::json!([id("wcs_origin_mode")])
    );
    assert!(!has_loss(&losses, F3dLossCode::CamStockOffsetModeUnread));
    assert_eq!(parameter(&ir, "setup", "job_stockOffsetSides").1, 2.0);
}

#[test]
fn stock_offsets_apply_only_in_the_simple_offset_mode() {
    let (ir, losses) = decode(
        r#"<document><object id="job" strategy="setup"><Parameters><Parameter name="job_stockMode" value="default"/><Parameter name="job_stockOffsetMode" value="absolute"/><Parameter name="job_stockOffsetSides" value="2" expression="2mm"/></Parameters></object></document>"#,
    );
    let setup = json(&projection(&ir).setups[0]);
    assert_eq!(
        setup["stock"]["value"],
        cadmpeg_core::json!({"kind":"native","value":"default"})
    );
    assert!(has_loss(&losses, F3dLossCode::CamStockOffsetModeUnread));
}

#[test]
fn unstated_stock_modes_keep_their_source_name() {
    let (ir, _) = decode(
        r#"<document><object id="job" strategy="setup"><Parameters><Parameter name="job_stockMode" value="fixedbox"/></Parameters></object></document>"#,
    );
    assert_eq!(
        json(&projection(&ir).setups[0])["stock"]["value"],
        cadmpeg_core::json!({"kind":"native","value":"fixedbox"})
    );
}

fn operation_with(parameters: &str) -> (CadIr, Value, Vec<LossNote>) {
    let (ir, losses) = decode(&format!(
        r#"<document><object id="job" strategy="setup"/><object id="op" parent="job" strategy="face"><Parameters>{parameters}</Parameters></object></document>"#
    ));
    let operation = json(&projection(&ir).operations[0]);
    (ir, operation, losses)
}

#[test]
fn technology_binds_parameters_of_the_stated_units() {
    let (ir, operation, losses) = operation_with(
        r#"<Parameter name="tool_feedCutting" value="1200" expression="1200mmpm"/><Parameter name="tool_spindleSpeed" value="9000" expression="9000rpm"/><Parameter name="stepover" value="4.5" expression="4.5mm"/>"#,
    );
    let technology = &operation["technology"];
    let (cutting, value) = parameter(&ir, "operation", "tool_feedCutting");
    assert!((value - 1200.0 / 60.0).abs() < 1e-9);
    let feeds = technology["feeds"].as_array().unwrap();
    assert_eq!(feeds.len(), 1);
    assert_eq!(feeds[0][0]["kind"], "cutting");
    assert_eq!(
        feeds[0][1],
        cadmpeg_core::json!({"kind":"per_time","value":bound(&cutting)})
    );
    let (speed, value) = parameter(&ir, "operation", "tool_spindleSpeed");
    assert!((value - 9000.0 * std::f64::consts::TAU / 60.0).abs() < 1e-9);
    assert_eq!(
        technology["spindle"],
        cadmpeg_core::json!({"kind":"rotation","value":bound(&speed)})
    );
    let (stepover, value) = parameter(&ir, "operation", "stepover");
    assert!((value - 4.5).abs() < 1e-9);
    assert_eq!(technology["stepover"], bound(&stepover));
    assert!(!has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
}

#[test]
fn technology_values_are_canonical_whatever_unit_the_expression_types() {
    let (ir, operation, losses) = operation_with(
        r#"<Parameter name="tool_feedCutting" value="1000" expression="100cmpm"/><Parameter name="tool_feedPlunge" value="999.99999999600004" expression="39.37007874inpm"/><Parameter name="stepover" value="4.5" expression="0.45cm"/><Parameter name="tolerance" value="0.1" expression="0.1m"/>"#,
    );
    let technology = &operation["technology"];
    assert_eq!(technology["feeds"].as_array().unwrap().len(), 2);
    let (_, cutting) = parameter(&ir, "operation", "tool_feedCutting");
    assert!((cutting - 1000.0 / 60.0).abs() < 1e-9);
    let (_, plunge) = parameter(&ir, "operation", "tool_feedPlunge");
    assert!((plunge - 1000.0 / 60.0).abs() < 1e-6);
    let (stepover, value) = parameter(&ir, "operation", "stepover");
    assert!((value - 4.5).abs() < 1e-9);
    assert_eq!(technology["stepover"], bound(&stepover));
    assert!(technology.get("tolerance").is_none());
    assert!(has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
}

#[test]
fn missing_setup_omits_operation_and_keeps_tool() {
    let mut ir = CadIr::empty();
    let mut losses = Vec::new();
    with_decode_context(|ctx| {
        let mut cam = Manufacturing::default();
        crate::cam::parse(
            ctx,
            View::over_retained(
                br#"<document><tool id="t"/><object id="job" strategy="setup"/><object parent="job" strategy="face" toolId="t"/></document>"#,
            ),
            "Toolpath/Iron.Document/a.irondoc",
            &mut cam,
            &mut Vec::new(),
        )
        .unwrap();
        assert_eq!(cam.operations.len(), 1);
        cam.setups.clear();
        admit(
            ctx,
            cadmpeg_ir::codec::Codec::native_token(&crate::F3dCodec),
            &mut ir,
            &cam,
            &mut losses,
        )
        .unwrap();
    });
    assert!(has_loss(&losses, F3dLossCode::CamOperationUnreadable));
    assert!(projection(&ir).setups.is_empty());
    assert!(projection(&ir).operations.is_empty());
    assert_eq!(projection(&ir).tools.len(), 1);
    assert_eq!(projection(&ir).parameters.len(), 1);
    assert_eq!(projection(&ir).parameters[0]["name"], "tool.id");
    assert_eq!(
        projection(&ir).parameters[0]["owner"]["value"],
        projection(&ir).tools[0]["id"]
    );
}

#[test]
fn native_records_need_no_document_definition() {
    let (ir, losses) = decode(&format!("<document>{SETUP}</document>"));
    assert!(has_loss(&losses, F3dLossCode::CamNativeOnly));
    assert!(ir.model.product_definitions.is_empty());
    assert_eq!(retained(&ir).unwrap().setups.len(), 1);
    assert_eq!(projection(&ir).setups.len(), 1);
}

#[test]
fn cam_missing_operation_setup_keeps_other_records() {
    with_decode_context(|ctx| {
        let mut cam = Manufacturing::default();
        let mut losses = Vec::new();
        crate::cam::parse(
            ctx,
            View::over_retained(
                b"<document><object parent=\"missing\" strategy=\"face\"/></document>",
            ),
            "synthetic",
            &mut cam,
            &mut losses,
        )
        .unwrap();
        assert_eq!(cam.operations.len(), 1);
        cam.setups.clear();
        let mut ir = CadIr::empty();
        crate::tree::state_root_definition(
            ctx,
            cadmpeg_ir::codec::Codec::native_token(&crate::F3dCodec),
            &mut ir,
        )
        .unwrap();
        admit(
            ctx,
            cadmpeg_ir::codec::Codec::native_token(&crate::F3dCodec),
            &mut ir,
            &cam,
            &mut losses,
        )
        .unwrap();
        assert!(projection(&ir).operations.is_empty());
        assert!(!ir.model.product_definitions.is_empty());
        assert!(has_loss(&losses, F3dLossCode::CamOperationUnreadable));
    });
}

#[test]
fn tool_canonical_dimensions_match_parameters_in_an_inch_table() {
    let (ir, losses) = decode(
        r#"<document><tool id="t" unit="inches" type="flat end mill"><Parameters><Parameter name="tool_diameter" value="6" expression="6mm"/></Parameters><body diameter="0.2362204724409449" flute-length="1"/></tool></document>"#,
    );
    let cutter = &json(&projection(&ir).tools[0])["cutter"];
    let (_, diameter) = parameter(&ir, "tool", "tool_diameter");
    assert_eq!(diameter, 6.0);
    assert_eq!(
        cutter["diameter"],
        cadmpeg_core::json!({"kind":"literal","value":diameter})
    );
    assert_eq!(
        cutter["flute_length"],
        cadmpeg_core::json!({"kind":"literal","value":25.4})
    );
    assert!(!has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
}

#[test]
fn descriptor_sibling_orders_bind_toolpath_feed() {
    let frame = r#"<toolpathToolView><Parameters><Parameter name="stepover" value="2" expression="2mm"/></Parameters></toolpathToolView>"#;
    let path = r#"<toolpath valid="true"><Parameters><Parameter name="tool_feedCutting" value="1200" expression="1200mmpm"/></Parameters></toolpath>"#;
    for descriptors in [format!("{frame}{path}"), format!("{path}{frame}")] {
        let (ir, losses) = decode(&format!(
            r#"<document><object id="job" strategy="setup"/><object parent="job" strategy="face">{descriptors}</object></document>"#
        ));
        let operation = json(&projection(&ir).operations[0]);
        let (feed, value) = parameter(&ir, "operation", "tool_feedCutting");
        assert_eq!(value, 20.0);
        assert_eq!(
            operation["technology"]["feeds"][0][1],
            cadmpeg_core::json!({"kind":"per_time","value":bound(&feed)})
        );
        let (stepover, _) = parameter(&ir, "operation", "stepover");
        assert_eq!(operation["technology"]["stepover"], bound(&stepover));
        assert_eq!(projection(&ir).parameters.len(), 2);
        assert!(!has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
    }
}

#[test]
fn exponent_literals_keep_canonical_quantities_and_bindings() {
    for exponent in ["e+3", "e-3"] {
        for (name, suffixes, scale) in [
            ("stepover", &["mm", "cm", "in"][..], 1.0),
            (
                "tool_feedCutting",
                &["mmpm", "cmpm", "inpm", "in/min", " in/min"][..],
                1.0 / 60.0,
            ),
            (
                "tool_spindleSpeed",
                &["rpm"][..],
                std::f64::consts::TAU / 60.0,
            ),
        ] {
            for suffix in suffixes {
                for mantissa in ["1.5", "1,5"] {
                    let (ir, operation, losses) = operation_with(&format!(
                        r#"<Parameter name="{name}" value="2" expression="{mantissa}{exponent}{suffix}"/>"#
                    ));
                    let (id, value) = parameter(&ir, "operation", name);
                    assert_eq!(value, 2.0 * scale);
                    let technology = &operation["technology"];
                    match name {
                        "stepover" => assert_eq!(technology["stepover"], bound(&id)),
                        "tool_feedCutting" => assert_eq!(
                            technology["feeds"][0][1],
                            cadmpeg_core::json!({"kind":"per_time","value":bound(&id)})
                        ),
                        _ => assert_eq!(
                            technology["spindle"],
                            cadmpeg_core::json!({"kind":"rotation","value":bound(&id)})
                        ),
                    }
                    assert!(!has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
                }
            }
        }
    }
}

/// A tool record with each element the typed reading takes, in `unit`, with
/// dimensions and feeds given in that unit.
fn element_tool(unit: &str) -> String {
    format!(
        r#"<document><tool id="t" unit="{unit}" type="chamfer mill"><description>Synthetic &amp; cutter</description><manufacturer>Example maker</manufacturer><product-id>P-1</product-id><product-link>https://example.invalid/p-1</product-link><nc number="3"/><coolant mode="mist"/><material name="carbide"/><body diameter="2" tip-diameter="0.5" shaft-diameter="3" flute-length="4" shoulder-length="5" body-length="6" overall-length="7" number-of-flutes="3" thread-pitch="0.25" taper-angle="30"/><motion feed-mode="per-minute" spindle-rpm="6000" ramp-spindle-rpm="3000" cutting-feedrate="60" plunge-feedrate="30" ramp-feedrate="12" entry-feedrate="18" exit-feedrate="24" retract-feedrate="36"/><holder description="Example holder" product-id="H-1" vendor="Example holders"><section diameter="10" length="0"/><section diameter="12" length="1.5"/></holder></tool></document>"#
    )
}

fn tool_record(ir: &CadIr) -> crate::records::cam::ManufacturingTool {
    crate::cam::project::retained(ir).unwrap().tools.remove(0)
}

/// The definition record, which must read back as the CADIR tool record.
fn tool_definition(ir: &CadIr) -> Value {
    let tool = json(&projection(ir).tools[0]);
    cadmpeg_core::serde_erase::json::from_value::<cadmpeg_ir::process::tool::Tool>(tool.clone())
        .unwrap();
    tool
}

#[test]
fn tool_elements_are_typed_in_millimeters_from_the_tool_unit() {
    for (unit, symbol, scale) in [("millimeters", "mm", 1.0), ("inches", "in", 25.4)] {
        let (ir, losses) = decode(&element_tool(unit));
        let tool = tool_definition(&ir);
        assert_eq!(tool["unit"], symbol);
        assert_eq!(tool["name"], "Synthetic & cutter");
        assert_eq!(tool["material"], "carbide");
        assert_eq!(
            tool["catalog"],
            cadmpeg_core::json!({"vendor":"Example maker","product_id":"P-1","link":"https://example.invalid/p-1"})
        );
        for (field, value) in [
            ("diameter", 2.0),
            ("tip_diameter", 0.5),
            ("shank_diameter", 3.0),
            ("flute_length", 4.0),
            ("overall_length", 7.0),
            ("thread_pitch", 0.25),
        ] {
            assert_eq!(tool["cutter"][field]["value"], value * scale, "{field}");
        }
        assert_eq!(tool["cutter"]["flutes"]["value"], 3);
        assert!(tool["cutter"].get("taper_angle").is_none());

        let record = tool_record(&ir);
        assert_eq!(record.shoulder_length, Some(5.0 * scale));
        assert_eq!(record.body_length, Some(6.0 * scale));
        assert_eq!(record.holder_description.as_deref(), Some("Example holder"));
        assert_eq!(record.holder_vendor.as_deref(), Some("Example holders"));
        assert_eq!(record.holder_product_id.as_deref(), Some("H-1"));
        assert_eq!(
            json(&record.holder_sections),
            cadmpeg_core::json!([
                {"length":0.0, "diameter":10.0 * scale},
                {"length":1.5 * scale, "diameter":12.0 * scale}])
        );
        assert_eq!(
            record.technology,
            Some(crate::records::cam::ManufacturingToolTechnology {
                spindle_rpm: Some(6000.0),
                ramp_spindle_rpm: Some(3000.0),
                feed_cutting: Some(60.0 * scale),
                feed_plunge: Some(30.0 * scale),
                feed_ramp: Some(12.0 * scale),
                feed_entry: Some(18.0 * scale),
                feed_exit: Some(24.0 * scale),
                feed_retract: Some(36.0 * scale),
            })
        );
        for code in [
            F3dLossCode::CamToolElementUnread,
            F3dLossCode::CamToolUnitAssumed,
            F3dLossCode::CamToolUnitUnread,
            F3dLossCode::CamRecordFormUnread,
        ] {
            assert!(!has_loss(&losses, code));
        }
    }
}

#[test]
fn tool_without_the_elements_has_no_typed_fields_and_no_loss() {
    let (ir, losses) = decode(r#"<document><tool id="t" type="drill"/></document>"#);
    let tool = tool_definition(&ir);
    for field in ["unit", "name", "material", "holder", "catalog"] {
        assert!(tool.get(field).is_none(), "{field}");
    }
    assert_eq!(tool["cutter"], cadmpeg_core::json!({}));
    let record = tool_record(&ir);
    assert_eq!(record.technology, None);
    assert!(record.holder_sections.is_empty());
    assert!(!has_loss(&losses, F3dLossCode::CamToolElementUnread));
}

#[test]
fn preset_contents_are_not_read_as_the_tools_own() {
    let (ir, losses) = decode(
        r#"<document><tool id="t" type="drill" unit="millimeters"><presets><preset><nc number="9"/><body diameter="7"/><motion feed-mode="per-minute" spindle-rpm="12000" cutting-feedrate="500"/><holder vendor="Preset"/><material name="preset"/><Parameters><Parameter name="tool_diameter" value="8" expression="8mm"/></Parameters></preset></presets></tool></document>"#,
    );
    let tool = tool_definition(&ir);
    assert_eq!(tool["cutter"], cadmpeg_core::json!({}));
    assert_eq!(tool["nc"], cadmpeg_core::json!({}));
    assert!(tool.get("material").is_none());
    let record = tool_record(&ir);
    assert_eq!(record.technology, None);
    assert_eq!(record.holder_vendor, None);
    assert!(has_loss(&losses, F3dLossCode::CamToolElementUnread));
}

#[test]
fn unread_tool_elements_are_named_in_a_loss() {
    let (_, losses) = decode(
        r#"<document><tool id="t" type="drill" unit="millimeters"><presets><preset><motion/></preset></presets><holder><profile/></holder><body><edge/></body></tool></document>"#,
    );
    let notes: Vec<_> = losses
        .iter()
        .filter(|loss| loss.code == F3dLossCode::CamToolElementUnread.kind())
        .collect();
    assert_eq!(notes.len(), 1);
    assert!(
        notes[0].message.contains("(edge, presets, profile)"),
        "{}",
        notes[0].message
    );
}

#[test]
fn tool_values_that_cannot_be_typed_are_losses() {
    for tool in [
        r#"<motion feed-mode="per-revolution" cutting-feedrate="0.1"/>"#,
        r#"<motion feed-mode="per-minute" cutting-feedrate="1e308"/>"#,
        r#"<holder><section diameter="10" length="1"/><section diameter="12"/></holder>"#,
        r#"<holder><section diameter="10" length="1e308"/></holder>"#,
    ] {
        let (ir, losses) = decode(&format!(
            r#"<document><tool id="t" type="drill" unit="inches">{tool}</tool></document>"#
        ));
        let record = tool_record(&ir);
        assert_eq!(record.technology, None, "{tool}");
        assert!(record.holder_sections.is_empty(), "{tool}");
        assert!(
            has_loss(&losses, F3dLossCode::CamToolElementUnread),
            "{tool}"
        );
    }
}

#[test]
fn operation_retract_feed_binds_unless_disabled() {
    for (enabled, feeds) in [("true", 1), ("false", 0)] {
        let (_, operation, _) = operation_with(&format!(
            r#"<Parameter name="tool_feedRetract" value="600" expression="600mmpm" enabled="{enabled}"/>"#
        ));
        let bound = operation["technology"]["feeds"].as_array().unwrap();
        assert_eq!(bound.len(), feeds);
        if feeds == 1 {
            assert_eq!(bound[0][0]["kind"], "retract");
        }
    }
}

#[test]
fn tool_speeds_and_feeds_take_their_unit_from_their_name() {
    let (ir, operation, losses) = operation_with(
        r#"<Parameter name="tool_feedCutting" value="1905" expression="75in/min"/><Parameter name="tool_feedPlunge" value="600" expression="tool_feedCutting/2"/><Parameter name="tool_spindleSpeed" value="9000" expression="9000."/><Parameter name="stepover" value="4.5" expression="4.5 mm"/>"#,
    );
    let technology = &operation["technology"];
    let (_, cutting) = parameter(&ir, "operation", "tool_feedCutting");
    assert!((cutting - 1905.0 / 60.0).abs() < 1e-9);
    let (_, plunge) = parameter(&ir, "operation", "tool_feedPlunge");
    assert!((plunge - 10.0).abs() < 1e-9);
    assert_eq!(technology["feeds"].as_array().unwrap().len(), 2);
    let (speed, value) = parameter(&ir, "operation", "tool_spindleSpeed");
    assert!((value - 9000.0 * std::f64::consts::TAU / 60.0).abs() < 1e-9);
    assert_eq!(
        technology["spindle"],
        cadmpeg_core::json!({"kind":"rotation","value":bound(&speed)})
    );
    let (stepover, _) = parameter(&ir, "operation", "stepover");
    assert_eq!(technology["stepover"], bound(&stepover));
    assert!(!has_loss(&losses, F3dLossCode::CamParameterUnitUnread));
}
