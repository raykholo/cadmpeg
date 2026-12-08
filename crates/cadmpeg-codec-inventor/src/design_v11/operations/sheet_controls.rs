// SPDX-License-Identifier: Apache-2.0
//! Native Cut and Corner Seam controls.

use crate::feature::{FeatureInventory, PmDcFeaturePropertyKind as Kind};
use crate::loss::InventorLossCode;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sheet_metal::{SheetMetal, SheetMetalKind};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};

pub(in crate::design_v11) fn project(
    ir: &mut cadmpeg_ir::CadIr,
    inventory: &FeatureInventory,
    parameters: &[crate::design::PmDcParameter],
    losses: &mut Vec<cadmpeg_ir::report::loss::LossNote>,
) {
    let properties = super::super::sheet_metal::property_index(inventory);
    for target in &mut ir.design.features {
        let Some(record) = inventory
            .features
            .iter()
            .find(|r| Some(r.id().as_str()) == target.native_ref.as_deref())
        else {
            continue;
        };
        let at = |slot: usize| {
            let ordinal = record.properties.references().get(slot)?.record_ordinal()?;
            Some(
                &properties
                    .get(&(record.identity.segment_token.as_str(), ordinal))?
                    .as_ref()?
                    .kind,
            )
        };
        let binding = |slot: usize| {
            let ordinal = record.properties.references().get(slot)?.record_ordinal()?;
            let raw = parameters.iter().find(|p| {
                p.identity.segment_token == record.identity.segment_token
                    && p.identity.record_ordinal == ordinal
            })?;
            ir.design
                .parameters
                .iter()
                .find(|p| p.native_ref.as_deref() == Some(raw.id().as_str()))
                .map(|p| p.id.clone())
        };
        if let FeatureOperation::Extrude(extrude) = &mut target.definition.operation {
            if inventory.labels.iter().any(|label| {
                label.identity.segment_token == record.identity.segment_token
                    && label.header.owner.record_ordinal() == Some(record.identity.record_ordinal)
                    && label.class_id() == crate::feature::sheet_cut::CLASS_ID
            }) {
                let [across, normal] = crate::feature::sheet_cut::control_slots(record);
                for (slot, key) in [
                    (across, cadmpeg_ir::codec_name!("inventor:cut_across_bends")),
                    (
                        normal,
                        cadmpeg_ir::codec_name!("inventor:cut_normal_to_flat"),
                    ),
                ] {
                    if let Some(Kind::Boolean { value, .. }) = at(slot) {
                        extrude
                            .native_options
                            .insert(key, NativeOption::Bool(Dimension::Literal(*value)));
                    }
                }
            }
        }
        let seam = ir.model.features.iter().find(|f| f.id == target.id).is_some_and(|f| matches!(f.evaluation.definition().operation(), cadmpeg_ir::features::FeatureOperation::Native { kind: cadmpeg_ir::features::NativeFeatureKind::Other(kind), .. } if kind == "SheetMetalCornerSeam"));
        if !seam {
            continue;
        }
        let mut options = NativeOptions::new();
        for slot in [7, 8, 10, 14, 15] {
            if let Some(Kind::Boolean { value, .. }) = at(slot) {
                if let Some(key) = cadmpeg_ir::design::names::CodecName::new(
                    &cadmpeg_ir::codec_id!("inventor"),
                    &format!("property_{slot}_boolean"),
                ) {
                    options.insert(key, NativeOption::Bool(Dimension::Literal(*value)));
                }
            }
        }

        for (slot, key) in [
            (0, cadmpeg_ir::codec_name!("inventor:seam_option")),
            (0, cadmpeg_ir::codec_name!("inventor:gap_measure")),
            (13, cadmpeg_ir::codec_name!("inventor:relief_shape")),
        ] {
            if let Some(Kind::SheetMetal {
                definition:
                    crate::feature::sheet_metal::SheetMetalProperty::Enumeration { value, .. },
            }) = at(slot)
            {
                let name = match (slot, key.as_str(), *value) {
                    (0, "inventor:seam_option", 0 | 3) => Some("no_overlap"),
                    (0, "inventor:seam_option", 6) => Some("overlap"),
                    (0, _, 0) => Some("face_edge_distance"),
                    (0, _, 3 | 6) => Some("maximum_gap"),
                    (13, _, 100) => Some("round"),
                    (13, _, 101) => Some("square"),
                    (13, _, 102) => Some("tear"),
                    (13, _, 103) => Some("trim_to_bend"),
                    (13, _, 4) => Some("linear_weld"),
                    (13, _, 5) => Some("arc_weld"),
                    _ => None,
                };
                let option = name
                    .and_then(cadmpeg_core::text::NonBlankString::new)
                    .map_or_else(
                        || NativeOption::Integer(Dimension::Literal(i64::from(*value))),
                        |text| NativeOption::Text(Dimension::Literal(text)),
                    );
                options.insert(key, option);
            }
        }
        if let Some(Kind::Boolean { value, .. }) = at(1) {
            options.insert(
                cadmpeg_ir::codec_name!("inventor:overlap_side"),
                NativeOption::Bool(Dimension::Literal(*value)),
            );
        }
        for (slot, key) in [
            (3, cadmpeg_ir::codec_name!("inventor:gap")),
            (2, cadmpeg_ir::codec_name!("inventor:thickness")),
            (4, cadmpeg_ir::codec_name!("inventor:auxiliary_length")),
            (12, cadmpeg_ir::codec_name!("inventor:relief_size")),
        ] {
            if let Some(id) = binding(slot) {
                options.insert(key, NativeOption::Length(Dimension::Parameter(id)));
            }
        }
        if let Some(id) = binding(18) {
            options.insert(
                cadmpeg_ir::codec_name!("inventor:overlap_ratio"),
                NativeOption::Real(Dimension::Parameter(id)),
            );
        }
        if let Some(reference) = record.properties.references().get(5) {
            if let Some(ordinal) = reference.record_ordinal() {
                if let Some(Some(property)) =
                    properties.get(&(record.identity.segment_token.as_str(), ordinal))
                {
                    if let Ok(edges) = super::selections::native(&property.id()) {
                        options.insert(
                            cadmpeg_ir::codec_name!("inventor:seam_edges"),
                            NativeOption::OrderedSelection(edges),
                        );
                    }
                }
            }
        }
        target.definition.operation = FeatureOperation::SheetMetal(Box::new(SheetMetal {
            kind: SheetMetalKind::Native(cadmpeg_core::nonblank_literal!(
                "inventor:SheetMetalCornerSeam"
            )),
            native_options: options,
            source_settings: NativeOptions::new(),
        }));
        losses.push(
            InventorLossCode::FeatureCornerSeamNative
                .note("Corner Seam retains its native sheet-metal controls."),
        );
        losses.push(
            InventorLossCode::FeatureCornerSeamControlsAssumed
                .note("Corner Seam retains unresolved controls in its source record."),
        );
        if matches!(
            at(0),
            Some(Kind::SheetMetal {
                definition: crate::feature::sheet_metal::SheetMetalProperty::Enumeration {
                    value: 6,
                    ..
                }
            })
        ) {
            losses.push(
                InventorLossCode::FeatureCornerSeamGapMeasureAssumed
                    .note("Overlap seam uses maximum-gap measurement."),
            );
        }
    }
}
