// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::shared::Span;
use cadmpeg_ir::design::ops::sheet_metal::{BendSpec, SheetMetal, SheetMetalKind};
use cadmpeg_ir::design::options::{NativeOption, SymmetricMeasure, Thickness};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, Length};
use std::collections::BTreeMap;

use crate::extents::{
    double_slot, is, measure_slot, named, profile_of, profile_selection, slot, MM_PER_M,
};
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::layout::{
    early_attached_contour_operands as attached, early_base_contour_operands as base,
};
use crate::loss::SolidEdgeLossCode;
use crate::proxy::edge_selection;
use crate::psm::{Cluster, Object, TypeTable};

fn key(name: &str) -> Result<CodecName, String> {
    CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)
        .ok_or_else(|| "the contour option name does not read".to_owned())
}

fn read(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    base_flange: bool,
    ir: &CadIr,
) -> Result<FeatureOperation, String> {
    let id = feature_id(object.id);
    let profile =
        profile_of(ir, &id).ok_or_else(|| "the contour profile does not read".to_owned())?;
    let thickness = double_slot(
        cluster,
        types,
        object,
        end,
        if base_flange {
            base::THICKNESS
        } else {
            attached::THICKNESS
        },
        "contour thickness",
    )?;
    if thickness <= 0.0 {
        return Err("the contour thickness is not positive".to_owned());
    }
    let thickness = Length::new(thickness * MM_PER_M)
        .ok_or_else(|| "the contour thickness is not finite".to_owned())?;
    let mut native_options = BTreeMap::new();
    native_options.insert(
        key("thickness")?,
        NativeOption::Length(Dimension::Literal(thickness)),
    );
    for (name, at) in if base_flange {
        [
            ("material-side", base::MATERIAL_SIDE),
            ("extent-kind", base::EXTENT_KIND),
            ("extent-side", base::EXTENT_SIDE),
        ]
    } else {
        [
            ("material-side", attached::MATERIAL_SIDE),
            ("extent-kind", attached::EXTENT_KIND),
            ("extent-side", attached::EXTENT_SIDE),
        ]
    } {
        let value = double_slot(cluster, types, object, end, at, name)?;
        let value =
            FiniteReal::new(value).ok_or_else(|| "the contour option is not finite".to_owned())?;
        native_options.insert(key(name)?, NativeOption::Real(Dimension::Literal(value)));
    }
    let mut extent = None;
    let edges = if base_flange {
        let kind = double_slot(
            cluster,
            types,
            object,
            end,
            base::EXTENT_KIND,
            "contour extent kind",
        )?;
        if is(kind, 13.0) {
            native_options.insert(
                key("depth-object")?,
                NativeOption::Integer(Dimension::Literal(i64::from(slot(
                    object,
                    end,
                    base::DEPTH,
                )?))),
            );
            if let Ok(depth) =
                measure_slot(cluster, types, object, end, base::DEPTH, "contour depth")
            {
                let amount = Length::new(depth * MM_PER_M)
                    .ok_or_else(|| "the contour depth is not finite".to_owned())?;
                native_options.insert(
                    key("depth")?,
                    NativeOption::Length(Dimension::Literal(amount)),
                );
                let side = double_slot(
                    cluster,
                    types,
                    object,
                    end,
                    base::EXTENT_SIDE,
                    "contour extent side",
                )?;
                if depth > 0.0 && is(side, 3.0) {
                    extent = Some(Span::Symmetric {
                        amount: Some(Dimension::Literal(amount)),
                        measure: Some(SymmetricMeasure::Total),
                    });
                }
            }
        }
        None
    } else {
        let (proxy, class) = named(
            cluster,
            types,
            slot(object, end, attached::EDGE)?,
            "contour edge",
        )?;
        if class != "TopologyProxyObject" {
            return Err(format!("the contour edge is of class {class}"));
        }
        Some(edge_selection(&proxy, None).0)
    };
    let native = NonBlankString::new("solidedge:early-contour-material-side")
        .ok_or_else(|| "the contour thickness kind does not read".to_owned())?;
    Ok(FeatureOperation::SheetMetal(Box::new(SheetMetal {
        kind: SheetMetalKind::ContourFlange {
            profile: profile_selection(&profile.id)?,
            edges,
            width: None,
            extent,
            thickness: Some(Thickness::Native(native)),
            bend: BendSpec {
                radius: None,
                radius_side: None,
                relief: None,
            },
            vertex_bends: Vec::new(),
            rule: ir
                .design
                .sheet_metal_rules
                .first()
                .map(|rule| rule.id.clone()),
        },
        native_options,
        source_settings: BTreeMap::new(),
    })))
}

pub(super) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        if !matches!(
            function.as_str(),
            "JMBaseContourFlangeFunction" | "JMContourFlangeFunction"
        ) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        if types.class_name(object.form, object.flags) != Some("PartObject") {
            continue;
        }
        let Some((_, end)) = operand_span(&object, types) else {
            continue;
        };
        match read(cluster, types, &object, end, function == "JMBaseContourFlangeFunction", ir) {
            Ok(operation) => {
                if let Some(feature) = ir.design.features.iter_mut().find(|feature| feature.id == feature_id(entry.object)) {
                    feature.definition.operation = operation;
                    losses.push(SolidEdgeLossCode::SheetMetalContourFlangeFieldUnread.note(
                        "the early contour flange retains its material side and thickness in native options; bend parameters, unmapped extent fields and attached width are unstated (DR-1271)"
                    ));
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::SheetMetalContourFlangeUnread.note(format!(
                "the early contour flange operands do not read: {reason}; the feature retains its previous operation"
            ))),
        }
    }
}
