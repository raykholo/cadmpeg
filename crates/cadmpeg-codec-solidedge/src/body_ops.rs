// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeMap;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::body::{Kept, Split, SplitMethod, SplitMode, SplitTool};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use crate::construction;
use crate::extents::{double_slot, is, named, slot, PART_CLASS};
use crate::features::{feature_id, function_span, Kind, Listed};
use crate::layout::plane_boolean_slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

fn plane_split(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    owner: u32,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let method = double_slot(
        cluster,
        types,
        object,
        end,
        plane_boolean_slots::METHOD,
        "plane operation",
    )?;
    if !is(method, 1.0) {
        return Err("the plane Boolean operation is not 1".to_owned());
    }
    let side = double_slot(
        cluster,
        types,
        object,
        end,
        plane_boolean_slots::SIDE,
        "kept side",
    )?;
    if !is(side, 1.0) && !is(side, 2.0) {
        return Err("the kept side is not 1 or 2".to_owned());
    }
    let target = slot(object, end, plane_boolean_slots::TARGET)?;
    if !listed
        .iter()
        .take_while(|entry| entry.object != owner)
        .any(|entry| entry.object == target)
    {
        return Err("the plane Boolean target is not a preceding feature".to_owned());
    }
    let (_, class) = named(cluster, types, target, "target")?;
    if class != PART_CLASS {
        return Err("the plane Boolean target is not a part function".to_owned());
    }
    let (plane, class) = named(
        cluster,
        types,
        slot(object, end, plane_boolean_slots::PLANE)?,
        "tool plane",
    )?;
    if class != "ReferencePlaneObject" {
        return Err("the plane Boolean tool is not a reference plane".to_owned());
    }
    let plane = construction::reference_plane(&plane)?;
    let mut native_options = BTreeMap::new();
    if slot(object, end, plane_boolean_slots::OPTION)? != 0 {
        let value = double_slot(
            cluster,
            types,
            object,
            end,
            plane_boolean_slots::OPTION,
            "plane option",
        )?;
        let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "plane-option")
            .ok_or_else(|| "the plane option name is invalid".to_owned())?;
        let value =
            FiniteReal::new(value).ok_or_else(|| "the plane option is not finite".to_owned())?;
        native_options.insert(key, NativeOption::Real(Dimension::Literal(value)));
    }
    let picks = Members::new(vec![Picked {
        target: PickTarget::FeatureResult(feature_id(target)),
        context: None,
        native: None,
        domain: None,
        witness: None,
        resolved: None,
    }])
    .map_err(|_| "the target selection is invalid".to_owned())?;
    Ok(FeatureOperation::Split(Box::new(Split {
        mode: SplitMode::ByTools {
            targets: Some(Selection {
                at: Anchor::Input,
                picks: Picks::Named(picks),
                native: None,
            }),
            tools: SplitTool::Plane(Box::new(plane)),
            method: Some(SplitMethod::Intersect),
            kept: Some(Kept::Side {
                side: Dimension::Literal(is(side, 2.0)),
            }),
        },
        native_options,
        source_settings: BTreeMap::new(),
    })))
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        if !matches!(&entry.kind, Kind::Function(Some(name)) if name == "JMBooleanFunction") {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = function_span(&object) else {
            continue;
        };
        match plane_split(cluster, types, listed, entry.object, &object, end) {
            Ok(operation) => {
                if let Some(feature) = ir
                    .design
                    .features
                    .iter_mut()
                    .find(|feature| feature.id == feature_id(entry.object))
                {
                    feature.definition.operation = operation;
                    losses.push(SolidEdgeLossCode::FeatureBooleanAssumed.note(
                        "plane Boolean operation 1 cuts the target; side 1 keeps the plane normal side and side 2 keeps the opposite side",
                    ));
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeatureBooleanUnread.note(reason)),
        }
    }
}
