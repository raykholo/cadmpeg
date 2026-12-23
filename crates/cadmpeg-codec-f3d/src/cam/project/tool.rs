// SPDX-License-Identifier: Apache-2.0
//! The typed reading of one cutting tool and its holder.

use std::f64::consts::TAU;

use cadmpeg_core::json;
use cadmpeg_ir::report::loss::LossNote;
use serde_json::Value;

use super::{definition_id, literal, measure, native_name, Dim, LENGTH};
use crate::loss::F3dLossCode;
use crate::records::cam::{ManufacturingParameter, ManufacturingTool};

/// The unit the tool record states for its own `body`, `motion`, and holder
/// section values.
#[derive(Clone, Copy)]
enum ToolUnit<'a> {
    Millimeter,
    Inch,
    Absent,
    Unknown(&'a str),
}

struct Reader<'a, 'l> {
    tool: &'a ManufacturingTool,
    unit: ToolUnit<'a>,
    losses: &'l mut Vec<LossNote>,
}

impl<'a> Reader<'a, '_> {
    fn parameter(&self, name: &str) -> Option<&'a ManufacturingParameter> {
        self.tool
            .parameters
            .iter()
            .find(|parameter| parameter.name == name)
    }

    /// The first value that is not blank among the parameters `names`.
    fn text(&self, names: &[&str]) -> Option<&'a str> {
        names
            .iter()
            .filter_map(|name| self.parameter(name))
            .map(|parameter| parameter.value.as_str())
            .find(|text| !text.trim().is_empty())
    }

    /// Millimeters per tool unit, for the value described by `what`.
    fn scale(&mut self, what: &str) -> Option<f64> {
        match self.unit {
            ToolUnit::Millimeter => Some(1.0),
            ToolUnit::Inch => Some(25.4),
            ToolUnit::Absent => {
                self.losses.push(
                    F3dLossCode::CamToolUnitAssumed
                        .note(format!("Tool {} {what} assumes millimeters", self.tool.id)),
                );
                Some(1.0)
            }
            ToolUnit::Unknown(unit) => {
                self.losses.push(
                    F3dLossCode::CamToolUnitUnread
                        .note(format!("Tool {} {what}: unit {unit}", self.tool.id)),
                );
                None
            }
        }
    }

    /// A cutter length in millimeters from the first of `names` that states one.
    fn length(&mut self, names: [&str; 2], field: &str) -> Option<f64> {
        names.into_iter().find_map(|name| {
            let parameter = self.parameter(name)?;
            if parameter.unit.is_some() {
                return measure(parameter)
                    .filter(|(_, quantity): &(f64, Dim)| *quantity == LENGTH)
                    .map(|(value, _)| value);
            }
            let value = parameter.value.parse::<f64>().ok()?;
            let what = format!("cutter {field}");
            let converted = if name.starts_with("body.") {
                value * self.scale(&what)?
            } else {
                // A named dimension with no unit is not in the tool's unit.
                if matches!(self.unit, ToolUnit::Unknown(_)) {
                    self.scale(&what)?;
                }
                self.losses
                    .push(F3dLossCode::CamToolUnitAssumed.note(format!(
                        "Tool {} {what}: {name} assumes millimeters",
                        self.tool.id
                    )));
                value
            };
            converted.is_finite().then_some(converted)
        })
    }

    fn number(&self, name: &str) -> Option<f64> {
        self.parameter(name)?
            .value
            .parse::<f64>()
            .ok()
            .filter(|value| value.is_finite())
    }

    fn cutter(&mut self) -> Value {
        let mut cutter = json!({});
        for (names, field) in [
            (["tool_diameter", "body.diameter"], "diameter"),
            (["tool_cornerRadius", "body.corner-radius"], "corner_radius"),
            (["tool_tipDiameter", "body.tip-diameter"], "tip_diameter"),
            (
                ["tool_shaftDiameter", "body.shaft-diameter"],
                "shaft_diameter",
            ),
            (["tool_fluteLength", "body.flute-length"], "flute_length"),
            (
                ["tool_shoulderLength", "body.shoulder-length"],
                "shoulder_length",
            ),
            (["tool_bodyLength", "body.body-length"], "body_length"),
            (
                ["tool_overallLength", "body.overall-length"],
                "overall_length",
            ),
            (["tool_threadPitch", "body.thread-pitch"], "thread_pitch"),
        ] {
            if let Some(value) = self.length(names, field) {
                // A zero pitch is the stored form of a tool with no thread.
                if field != "thread_pitch" || value > 0.0 {
                    cutter[field] = literal(value);
                }
            }
        }
        if let Some(flutes) = self
            .text(&["tool_numberOfFlutes", "body.number-of-flutes"])
            .and_then(|text| text.parse::<u32>().ok())
        {
            cutter["flute_count"] = json!({"kind":"literal", "value":flutes});
        }
        cutter
    }

    /// The speeds and feeds of the `motion` element, in radians per second and
    /// millimeters per second.
    fn technology(&mut self) -> Option<Value> {
        let mut result = json!({"feeds":[]});
        for (name, field) in [
            ("motion.spindle-rpm", "spindle"),
            ("motion.ramp-spindle-rpm", "ramp_spindle"),
        ] {
            if let Some(rpm) = self.number(name) {
                result[field] = json!({"kind":"rotation", "value":literal(rpm * TAU / 60.0)});
            }
        }
        let stated: Vec<_> = [
            ("motion.cutting-feedrate", "cutting"),
            ("motion.plunge-feedrate", "plunge"),
            ("motion.ramp-feedrate", "ramp"),
            ("motion.entry-feedrate", "entry"),
            ("motion.exit-feedrate", "exit"),
            ("motion.retract-feedrate", "retract"),
        ]
        .into_iter()
        .filter_map(|(name, role)| Some((self.number(name)?, role)))
        .collect();
        if !stated.is_empty() {
            let mode = self.text(&["motion.feed-mode"]).unwrap_or("");
            if mode != "per-minute" {
                self.losses
                    .push(F3dLossCode::CamToolElementUnread.note(format!(
                        "Tool {} motion element: feed rates with feed mode {mode:?} are not read",
                        self.tool.id
                    )));
            } else if let Some(scale) = self.scale("feed rates") {
                let feeds: Vec<_> = stated
                    .into_iter()
                    .map(|(rate, role)| {
                        json!([{"kind":role},
                            {"kind":"per_time", "value":literal(rate * scale / 60.0)}])
                    })
                    .collect();
                result["feeds"] = json!(feeds);
            }
        }
        (result != json!({"feeds":[]})).then_some(result)
    }

    /// The holder profile. A section that lacks a number drops the whole list,
    /// because the rest would state another shape.
    fn sections(&mut self) -> Option<Value> {
        let tool = self.tool;
        if tool.holder_sections.is_empty() {
            return None;
        }
        let number = |text: &str| text.parse::<f64>().ok().filter(|value| value.is_finite());
        let Some(sections) = tool
            .holder_sections
            .iter()
            .map(|section| Some((number(&section.length)?, number(&section.diameter)?)))
            .collect::<Option<Vec<_>>>()
        else {
            self.losses.push(F3dLossCode::CamToolElementUnread.note(format!(
                "Tool {} holder section element without a numeric length and diameter; the profile is not read",
                tool.id
            )));
            return None;
        };
        let scale = self.scale("holder sections")?;
        let sections: Vec<_> = sections
            .into_iter()
            .map(|(length, diameter)| {
                json!({"length":literal(length * scale), "diameter":literal(diameter * scale)})
            })
            .collect();
        Some(json!(sections))
    }

    fn holder(&mut self) -> Option<Value> {
        let mut holder = json!({});
        for (name, field) in [
            ("holder.description", "description"),
            ("holder.vendor", "vendor"),
            ("holder.product-id", "product_id"),
        ] {
            if let Some(text) = self.text(&[name]) {
                holder[field] = json!(text);
            }
        }
        if let Some(sections) = self.sections() {
            holder["sections"] = sections;
        }
        (holder != json!({})).then_some(holder)
    }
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
    let mut reader = Reader {
        tool,
        unit: ToolUnit::Absent,
        losses,
    };
    reader.unit = match reader
        .parameter("tool.unit")
        .map(|unit| unit.value.as_str())
    {
        Some("inches" | "inch" | "in") => ToolUnit::Inch,
        Some("millimeters" | "millimeter" | "mm") => ToolUnit::Millimeter,
        Some(unit) => ToolUnit::Unknown(unit),
        None => ToolUnit::Absent,
    };
    match reader.unit {
        ToolUnit::Millimeter => record["unit"] = json!("millimeter"),
        ToolUnit::Inch => record["unit"] = json!("inch"),
        ToolUnit::Absent | ToolUnit::Unknown(_) => {}
    }
    if let Some(text) = reader.text(&["tool_description", "tool.description"]) {
        record["description"] = json!(text);
    }
    if let Some(text) = reader.text(&["tool_material", "material.name"]) {
        record["material"] = json!(text);
    }
    record["cutter"] = reader.cutter();
    if let Some(technology) = reader.technology() {
        record["technology"] = technology;
    }
    if let Some(holder) = reader.holder() {
        record["holder"] = holder;
    }
    let mut catalog = json!({});
    for (field, text) in [
        ("vendor", tool.vendor.as_deref()),
        ("product_id", tool.product.as_deref()),
        (
            "product_link",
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
