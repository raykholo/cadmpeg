// SPDX-License-Identifier: Apache-2.0
//! Source manufacturing definitions with ordered native parameters.

use cadmpeg_ir::ids::Identity as NativeId;
use cadmpeg_ir::native::bytes::NativeBytes;
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(bound(serialize = "T: AsRef<[u8]>", deserialize = "T: TryFrom<Vec<u8>>"))]
pub(crate) struct CamToolDocument<T = Vec<u8>> {
    pub(crate) id: String,
    pub(crate) stream: String,
    pub(crate) bytes: NativeBytes<T>,
}

/// Manufacturing definitions retained before geometry selection resolution.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct Manufacturing {
    /// Setups in source order.
    pub setups: Vec<ManufacturingSetup>,
    /// Operations in source order.
    pub operations: Vec<ManufacturingOperation>,
    /// Cutting tools in source order.
    pub tools: Vec<ManufacturingTool>,
}

impl Manufacturing {
    /// True when the section holds no records.
    pub(crate) fn is_empty(&self) -> bool {
        self.setups.is_empty() && self.operations.is_empty() && self.tools.is_empty()
    }
}

/// A named parameter with its exact stored representation.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingParameter {
    /// Source parameter name.
    pub name: String,
    /// Source value text, including expressions.
    pub value: String,
    /// Source unit symbol; absent units remain absent.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_unit"
    )]
    pub unit: Option<String>,
    /// Source value type.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_kind"
    )]
    pub kind: Option<String>,
    /// Source XML element that carries this value, including additional attributes.
    pub native_xml: String,
}

/// Byte provenance of one native XML record.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingSource {
    /// Exactness of the source record interpretation.
    pub exactness: cadmpeg_ir::Exactness,
    /// Archive member path, including an enclosing document when present.
    pub member: String,
    /// Start byte in the XML stream.
    pub start: u64,
    /// Exclusive end byte in the XML stream.
    pub end: u64,
    /// Complete source record XML.
    pub native_xml: String,
}

/// Unresolved source geometry selection.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingSelection {
    /// Native selection element name.
    pub kind: String,
    /// Exact XML containing the native references.
    pub native_xml: String,
}

/// Stock dimensions and offsets in source units.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingStock {
    /// Source stock mode or shape selector.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_kind"
    )]
    pub kind: Option<String>,
    /// Box sizes, round diameters, and stock lengths, with units.
    pub dimensions: Vec<ManufacturingParameter>,
    /// Stock offsets, with units.
    pub offsets: Vec<ManufacturingParameter>,
    /// Complete stock parameters in source order.
    pub parameters: Vec<ManufacturingParameter>,
}

/// A source work coordinate system definition.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingWcs {
    /// Orientation mode, axes, and frame parameters in source order.
    pub orientation: Vec<ManufacturingParameter>,
    /// Source origin mode.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_origin_mode"
    )]
    pub origin_mode: Option<String>,
    /// Origin point and placement parameters, with units.
    pub origin: Vec<ManufacturingParameter>,
    /// Complete WCS parameters in source order.
    pub parameters: Vec<ManufacturingParameter>,
}

/// A source setup.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingSetup {
    /// Typed setup identity.
    pub id: NativeId,
    /// Source name.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_name"
    )]
    pub name: Option<String>,
    /// Stock shape, dimensions, and offsets.
    pub stock: ManufacturingStock,
    /// WCS orientation, origin mode, and point.
    pub wcs: ManufacturingWcs,
    /// Native model and fixture selections.
    pub model_refs: Vec<ManufacturingSelection>,
    /// All source parameters, in order.
    pub parameters: Vec<ManufacturingParameter>,
    /// Source byte range and exact XML.
    pub source: ManufacturingSource,
}

/// Normalized machining strategy.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
#[serde(deny_unknown_fields)]
pub(crate) enum ManufacturingStrategy {
    /// Planar face milling.
    Face,
    /// Planar adaptive clearing.
    Adaptive2d,
    /// Planar pocket milling.
    Pocket2d,
    /// Planar contour milling.
    Contour2d,
    /// Drilling cycles.
    Drilling,
    /// Spatial adaptive clearing.
    Adaptive3d,
    /// Parallel finishing.
    Parallel,
    /// Scallop finishing.
    Scallop,
    /// Another source strategy.
    Other,
}

/// A source machining operation.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingOperation {
    /// Typed operation identity.
    pub id: NativeId,
    /// Owning setup.
    pub setup: NativeId,
    /// Zero-based order within the setup.
    pub order: u64,
    /// Source name.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_name"
    )]
    pub name: Option<String>,
    /// Strategy name as stored.
    pub strategy: String,
    /// Normalized strategy family.
    pub family: ManufacturingStrategy,
    /// Referenced cutting tool, when resolved.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tool"
    )]
    pub tool: Option<NativeId>,
    /// All source parameters in order.
    pub parameters: Vec<ManufacturingParameter>,
    /// Native geometry selections.
    pub geometry: Vec<ManufacturingSelection>,
    /// A computed-path descriptor is present.
    pub computed_path_present: bool,
    /// Source computed-path validity flag.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_computed_path_valid"
    )]
    pub computed_path_valid: Option<bool>,
    /// Source byte range and exact XML.
    pub source: ManufacturingSource,
}

/// One `section` of a holder profile, in millimeters.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingHolderSection {
    /// The section's `length`.
    pub length: f64,
    /// The section's one `diameter`.
    pub diameter: f64,
}

/// A tool's own speeds in revolutions per minute and feeds in millimeters per
/// minute.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingToolTechnology {
    /// Spindle speed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_spindle_rpm"
    )]
    pub spindle_rpm: Option<f64>,
    /// Spindle speed while ramping.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_ramp_spindle_rpm"
    )]
    pub ramp_spindle_rpm: Option<f64>,
    /// Cutting feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_cutting"
    )]
    pub feed_cutting: Option<f64>,
    /// Plunge feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_plunge"
    )]
    pub feed_plunge: Option<f64>,
    /// Ramp feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_ramp"
    )]
    pub feed_ramp: Option<f64>,
    /// Entry feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_entry"
    )]
    pub feed_entry: Option<f64>,
    /// Exit feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_exit"
    )]
    pub feed_exit: Option<f64>,
    /// Retract feed.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_feed_retract"
    )]
    pub feed_retract: Option<f64>,
}

/// A source cutting tool and holder.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct ManufacturingTool {
    /// Typed tool identity.
    pub id: NativeId,
    /// Source tool number text.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_number"
    )]
    pub number: Option<String>,
    /// Source tool type.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tool_type"
    )]
    pub tool_type: Option<String>,
    /// Tool geometry, cutting data, and remaining source parameters.
    pub parameters: Vec<ManufacturingParameter>,
    /// Holder geometry and source parameters.
    pub holder: Vec<ManufacturingParameter>,
    /// Sections of the holder profile, in source order. The end of the holder
    /// at which the list starts is not stated.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub holder_sections: Vec<ManufacturingHolderSection>,
    /// The holder's description.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_holder_description"
    )]
    pub holder_description: Option<String>,
    /// The holder's vendor.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_holder_vendor"
    )]
    pub holder_vendor: Option<String>,
    /// The holder's product identifier.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_holder_product_id"
    )]
    pub holder_product_id: Option<String>,
    /// Shoulder length in millimeters.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_shoulder_length"
    )]
    pub shoulder_length: Option<f64>,
    /// Body length in millimeters.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_body_length"
    )]
    pub body_length: Option<f64>,
    /// The speeds and feeds of the tool's `motion` element.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_technology"
    )]
    pub technology: Option<ManufacturingToolTechnology>,
    /// Vendor text.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_vendor"
    )]
    pub vendor: Option<String>,
    /// Product identifier.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_product"
    )]
    pub product: Option<String>,
    /// Source byte range and exact XML.
    pub source: ManufacturingSource,
}

cadmpeg_core::named_optional_field!(deserialize_name, String, "name");
cadmpeg_core::named_optional_field!(deserialize_unit, String, "unit");
cadmpeg_core::named_optional_field!(deserialize_kind, String, "kind");
cadmpeg_core::named_optional_field!(deserialize_origin_mode, String, "origin_mode");
cadmpeg_core::named_optional_field!(deserialize_tool, NativeId, "tool");
cadmpeg_core::named_optional_field!(deserialize_computed_path_valid, bool, "computed_path_valid");
cadmpeg_core::named_optional_field!(deserialize_number, String, "number");
cadmpeg_core::named_optional_field!(deserialize_tool_type, String, "tool_type");
cadmpeg_core::named_optional_field!(deserialize_vendor, String, "vendor");
cadmpeg_core::named_optional_field!(deserialize_product, String, "product");
cadmpeg_core::named_optional_field!(deserialize_holder_description, String, "holder_description");
cadmpeg_core::named_optional_field!(deserialize_holder_vendor, String, "holder_vendor");
cadmpeg_core::named_optional_field!(deserialize_holder_product_id, String, "holder_product_id");
cadmpeg_core::named_optional_field!(deserialize_shoulder_length, f64, "shoulder_length");
cadmpeg_core::named_optional_field!(deserialize_body_length, f64, "body_length");
cadmpeg_core::named_optional_field!(
    deserialize_technology,
    ManufacturingToolTechnology,
    "technology"
);
cadmpeg_core::named_optional_field!(deserialize_spindle_rpm, f64, "spindle_rpm");
cadmpeg_core::named_optional_field!(deserialize_ramp_spindle_rpm, f64, "ramp_spindle_rpm");
cadmpeg_core::named_optional_field!(deserialize_feed_cutting, f64, "feed_cutting");
cadmpeg_core::named_optional_field!(deserialize_feed_plunge, f64, "feed_plunge");
cadmpeg_core::named_optional_field!(deserialize_feed_ramp, f64, "feed_ramp");
cadmpeg_core::named_optional_field!(deserialize_feed_entry, f64, "feed_entry");
cadmpeg_core::named_optional_field!(deserialize_feed_exit, f64, "feed_exit");
cadmpeg_core::named_optional_field!(deserialize_feed_retract, f64, "feed_retract");
