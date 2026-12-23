// SPDX-License-Identifier: Apache-2.0
//! The typed reading of one cutting tool, in the shape of the CADIR tool
//! record.

use cadmpeg_core::json;
use cadmpeg_ir::report::loss::LossNote;
use serde_json::Value;

use super::{definition_id, literal, native_name};
use crate::cam::tool_values::{Reader, ToolUnit};
use crate::records::cam::ManufacturingTool;

fn cutter(reader: &mut Reader<'_, '_>) -> Value {
    let mut cutter = json!({});
    for (names, field) in [
        (["tool_diameter", "body.diameter"], "diameter"),
        (["tool_cornerRadius", "body.corner-radius"], "corner_radius"),
        (["tool_tipDiameter", "body.tip-diameter"], "tip_diameter"),
        (
            ["tool_shaftDiameter", "body.shaft-diameter"],
            "shank_diameter",
        ),
        (["tool_fluteLength", "body.flute-length"], "flute_length"),
        (
            ["tool_overallLength", "body.overall-length"],
            "overall_length",
        ),
        (["tool_threadPitch", "body.thread-pitch"], "thread_pitch"),
    ] {
        if let Some(value) = reader.length(names, field) {
            // A zero pitch is the stored form of a tool with no thread.
            if field != "thread_pitch" || value > 0.0 {
                cutter[field] = literal(value);
            }
        }
    }
    if let Some(flutes) = reader
        .text(&["tool_numberOfFlutes", "body.number-of-flutes"])
        .and_then(|text| text.parse::<u32>().ok())
    {
        cutter["flutes"] = json!({"kind":"literal", "value":flutes});
    }
    cutter
}

pub(super) fn record(tool: &ManufacturingTool, losses: &mut Vec<LossNote>) -> Value {
    let class = match tool.tool_type.as_deref() {
        Some("flat end mill") => "flat_endmill",
        Some("ball end mill") => "ball_endmill",
        Some("face mill") => "face_mill",
        Some("drill") => "drill",
        _ => "unclassified",
    };
    let mut record = json!({"id":definition_id(tool.id.as_str()),"class":class,"native_kind":native_name(tool.tool_type.as_deref().unwrap_or("unknown")),"nc":{},"cutter":{},"native_ref":tool.id});
    if let Some(number) = tool
        .number
        .as_ref()
        .and_then(|number| number.parse::<u32>().ok())
    {
        record["nc"]["number"] = json!({"kind":"literal","value":number});
    }
    let mut reader = Reader::new(&tool.id, &tool.parameters, losses);
    match reader.unit {
        ToolUnit::Millimeter => record["unit"] = json!("mm"),
        ToolUnit::Inch => record["unit"] = json!("in"),
        ToolUnit::Absent | ToolUnit::Unknown(_) => {}
    }
    if let Some(text) = reader.text(&["tool_description", "tool.description"]) {
        record["name"] = json!(text);
    }
    if let Some(text) = reader.text(&["tool_material", "material.name"]) {
        record["material"] = json!(text);
    }
    record["cutter"] = cutter(&mut reader);
    let mut catalog = json!({});
    for (field, text) in [
        ("vendor", tool.vendor.as_deref()),
        ("product_id", tool.product.as_deref()),
        (
            "link",
            reader.text(&["tool_productLink", "tool.product-link"]),
        ),
    ] {
        if let Some(text) = text.filter(|text| !text.trim().is_empty()) {
            catalog[field] = json!(text);
        }
    }
    if catalog != json!({}) {
        record["catalog"] = catalog;
    }
    record
}
