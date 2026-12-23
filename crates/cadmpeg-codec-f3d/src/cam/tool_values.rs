// SPDX-License-Identifier: Apache-2.0
//! Values of a tool record in canonical units.

use cadmpeg_core::decode::{u64_from_index, DecodeContext};
use cadmpeg_core::CodecError;
use cadmpeg_ir::ids::Identity as NativeId;
use cadmpeg_ir::report::loss::LossNote;

use super::owned;
use super::project::{measure, Dim, LENGTH};
use crate::loss::F3dLossCode;
use crate::records::cam::{
    ManufacturingHolderSection, ManufacturingParameter, ManufacturingToolTechnology,
};

/// The unit the tool record states for its own `body`, `motion`, and holder
/// section values.
#[derive(Clone, Copy)]
pub(super) enum ToolUnit<'a> {
    Millimeter,
    Inch,
    Absent,
    Unknown(&'a str),
}

/// The parameters of one tool, read in its unit.
pub(super) struct Reader<'a, 'l> {
    id: &'a NativeId,
    parameters: &'a [ManufacturingParameter],
    pub(super) unit: ToolUnit<'a>,
    losses: &'l mut Vec<LossNote>,
}

impl<'a, 'l> Reader<'a, 'l> {
    pub(super) fn new(
        id: &'a NativeId,
        parameters: &'a [ManufacturingParameter],
        losses: &'l mut Vec<LossNote>,
    ) -> Self {
        let mut reader = Self {
            id,
            parameters,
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
        reader
    }

    fn parameter(&self, name: &str) -> Option<&'a ManufacturingParameter> {
        self.parameters
            .iter()
            .find(|parameter| parameter.name == name)
    }

    /// The first value that is not blank among the parameters `names`.
    pub(super) fn text(&self, names: &[&str]) -> Option<&'a str> {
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
                        .note(format!("Tool {} {what} assumes millimeters", self.id)),
                );
                Some(1.0)
            }
            ToolUnit::Unknown(unit) => {
                self.losses.push(
                    F3dLossCode::CamToolUnitUnread
                        .note(format!("Tool {} {what}: unit {unit}", self.id)),
                );
                None
            }
        }
    }

    /// A cutter length in millimeters from the first of `names` that states one.
    pub(super) fn length(&mut self, names: [&str; 2], field: &str) -> Option<f64> {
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
                        self.id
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

    fn unread(&mut self, what: &str) {
        self.losses
            .push(F3dLossCode::CamToolElementUnread.note(format!("Tool {} {what}", self.id)));
    }

    /// The speeds and feeds of the `motion` element.
    fn technology(&mut self) -> Option<ManufacturingToolTechnology> {
        let mut result = ManufacturingToolTechnology {
            spindle_rpm: self.number("motion.spindle-rpm"),
            ramp_spindle_rpm: self.number("motion.ramp-spindle-rpm"),
            ..Default::default()
        };
        let stated = [
            "motion.cutting-feedrate",
            "motion.plunge-feedrate",
            "motion.ramp-feedrate",
            "motion.entry-feedrate",
            "motion.exit-feedrate",
            "motion.retract-feedrate",
        ]
        .map(|name| self.number(name));
        if stated.iter().any(Option::is_some) {
            let mode = self.text(&["motion.feed-mode"]).unwrap_or("");
            if mode != "per-minute" {
                self.unread(&format!(
                    "motion element: feed rates with feed mode {mode:?} are not read"
                ));
            } else if let Some(scale) = self.scale("feed rates") {
                let feeds = stated.map(|rate| rate.map(|rate| rate * scale));
                if feeds.iter().flatten().any(|rate| !rate.is_finite()) {
                    self.unread("motion element: a feed rate is out of range");
                }
                let [cutting, plunge, ramp, entry, exit, retract] =
                    feeds.map(|rate| rate.filter(|rate| rate.is_finite()));
                result.feed_cutting = cutting;
                result.feed_plunge = plunge;
                result.feed_ramp = ramp;
                result.feed_entry = entry;
                result.feed_exit = exit;
                result.feed_retract = retract;
            }
        }
        (result != ManufacturingToolTechnology::default()).then_some(result)
    }

    /// The holder profile in millimeters. A section that lacks a number drops
    /// the whole list, because the rest would state another shape.
    fn sections(&mut self, source: &[(&str, &str)]) -> Vec<ManufacturingHolderSection> {
        if source.is_empty() {
            return Vec::new();
        }
        let Some(scale) = self.scale("holder sections") else {
            return Vec::new();
        };
        let number = |text: &str| {
            text.parse::<f64>()
                .ok()
                .map(|value| value * scale)
                .filter(|value| value.is_finite())
        };
        let sections: Option<Vec<_>> = source
            .iter()
            .map(|(length, diameter)| {
                Some(ManufacturingHolderSection {
                    length: number(length)?,
                    diameter: number(diameter)?,
                })
            })
            .collect();
        sections.unwrap_or_else(|| {
            self.unread(
                "holder section element without a finite length and diameter; the profile is not read",
            );
            Vec::new()
        })
    }
}

/// The values of a tool that the typed tool record of CADIR has no place for.
pub(super) struct Values {
    pub(super) holder_sections: Vec<ManufacturingHolderSection>,
    pub(super) holder_description: Option<String>,
    pub(super) holder_vendor: Option<String>,
    pub(super) holder_product_id: Option<String>,
    pub(super) shoulder_length: Option<f64>,
    pub(super) body_length: Option<f64>,
    pub(super) technology: Option<ManufacturingToolTechnology>,
}

pub(super) fn read(
    ctx: &DecodeContext<'_>,
    id: &NativeId,
    parameters: &[ManufacturingParameter],
    sections: &[(&str, &str)],
    losses: &mut Vec<LossNote>,
) -> Result<Values, CodecError> {
    ctx.retain_bytes(
        u64_from_index(std::mem::size_of::<ManufacturingHolderSection>())
            .checked_mul(u64_from_index(sections.len()))
            .ok_or_else(|| CodecError::malformed("CAM holder section size overflow"))?,
        "retain CAM holder sections",
    )?;
    let mut reader = Reader::new(id, parameters, losses);
    let text = |reader: &Reader<'_, '_>, name: &str| {
        reader
            .text(&[name])
            .map(|text| owned(ctx, text))
            .transpose()
    };
    Ok(Values {
        holder_description: text(&reader, "holder.description")?,
        holder_vendor: text(&reader, "holder.vendor")?,
        holder_product_id: text(&reader, "holder.product-id")?,
        shoulder_length: reader.length(
            ["tool_shoulderLength", "body.shoulder-length"],
            "shoulder_length",
        ),
        body_length: reader.length(["tool_bodyLength", "body.body-length"], "body_length"),
        technology: reader.technology(),
        holder_sections: reader.sections(sections),
    })
}
