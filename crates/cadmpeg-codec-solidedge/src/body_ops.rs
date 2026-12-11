// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeMap;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::body::{
    Combine, Kept, PieceForm, Split, SplitMethod, SplitMode, SplitTool,
};
use cadmpeg_ir::design::ops::shared::ToolDisposition;
use cadmpeg_ir::design::options::{BooleanOp, NativeOption};
use cadmpeg_ir::design::selection::{
    Anchor, MemberOrder, Members, PickTarget, Picked, Picks, Selection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use crate::construction;
use crate::extents::{double_slot, is, named, slot, PART_CLASS};
use crate::features::{feature_id, function_span, Kind, Listed};
use crate::layout::{multibody_slots, plane_boolean_slots, split_face_slots};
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

fn split_face(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    owner: u32,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let target = slot(object, end, split_face_slots::TARGET)?;
    if !listed
        .iter()
        .take_while(|entry| entry.object != owner)
        .any(|entry| entry.object == target)
    {
        return Err("the split face target is not a preceding feature".to_owned());
    }
    let (faces, class) = named(
        cluster,
        types,
        slot(object, end, split_face_slots::FACES)?,
        "split faces",
    )?;
    if class != "CLSID_JMTopologyProxy" {
        return Err("the split faces are not a topology proxy".to_owned());
    }
    let source =
        crate::proxy::source_feature(faces.bytes, &std::collections::BTreeSet::from([target]))
            .ok_or_else(|| "the split face proxy does not name its target".to_owned())?;
    let faces = crate::proxy::face_selections(faces.bytes, source)?;
    let (tool, class) = named(
        cluster,
        types,
        slot(object, end, split_face_slots::TOOL)?,
        "split tool",
    )?;
    if class != "ReferencePlaneObject" {
        return Err("the face split tool is not a plane".to_owned());
    }
    Ok(FeatureOperation::Split(Box::new(Split {
        mode: SplitMode::ByTools {
            targets: Some(faces),
            tools: SplitTool::Plane(Box::new(construction::reference_plane(&tool)?)),
            method: Some(SplitMethod::Intersect),
            kept: Some(Kept::All {
                form: Some(PieceForm::Faces),
            }),
        },
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

fn body_selection<O: MemberOrder>(proxy: &Object<'_>) -> Result<Selection<O>, String> {
    let identifier = crate::body_names::proxy_identifier(proxy.bytes)
        .ok_or_else(|| "the design-body proxy name does not read".to_owned())?;
    Ok(Selection {
        at: Anchor::Input,
        native: None,
        picks: Picks::Named(
            Members::new(vec![Picked {
                target: PickTarget::Native { within: None },
                context: None,
                native: Some(crate::body_names::native_name(identifier)),
                domain: None,
                witness: None,
                resolved: None,
            }])
            .map_err(|_| "the body selection is invalid".to_owned())?,
        ),
    })
}

fn multibody(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let (first, class) = named(
        cluster,
        types,
        slot(object, end, multibody_slots::FIRST_BODY)?,
        "first body",
    )?;
    if class != "CLSID_JMTopologyProxy" {
        return Err("the first input is not a design-body proxy".to_owned());
    }
    let first_name = crate::body_names::proxy_identifier(first.bytes)
        .ok_or_else(|| "the first input design-body name does not read".to_owned())?;
    let operation = double_slot(
        cluster,
        types,
        object,
        end,
        multibody_slots::OPERATION,
        "body operation",
    )?;
    if !is(operation, 44.0) {
        return Err("the multibody operation is not intersection 44".to_owned());
    }
    let flag_a = double_slot(
        cluster,
        types,
        object,
        end,
        multibody_slots::FLAG_A,
        "first Boolean flag",
    )?;
    let flag_b = double_slot(
        cluster,
        types,
        object,
        end,
        multibody_slots::FLAG_B,
        "second Boolean flag",
    )?;
    let mut native_options = BTreeMap::new();
    for (name, value) in [
        ("operation-code", operation),
        ("flag-a", flag_a),
        ("flag-b", flag_b),
        (
            "boolean-option",
            double_slot(
                cluster,
                types,
                object,
                end,
                multibody_slots::OPTION,
                "Boolean option",
            )?,
        ),
    ] {
        let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)
            .ok_or_else(|| "the Boolean option name is invalid".to_owned())?;
        let value =
            FiniteReal::new(value).ok_or_else(|| "a Boolean option is not finite".to_owned())?;
        native_options.insert(key, NativeOption::Real(Dimension::Literal(value)));
    }
    let (second, class) = named(
        cluster,
        types,
        slot(object, end, multibody_slots::SECOND_INPUT)?,
        "second input",
    )?;
    if class == "ReferencePlaneObject" && is(flag_a, 1.0) && is(flag_b, 1.0) {
        return Ok(FeatureOperation::Split(Box::new(Split {
            mode: SplitMode::ByTools {
                targets: Some(body_selection(&first)?),
                tools: SplitTool::Plane(Box::new(construction::reference_plane(&second)?)),
                method: Some(SplitMethod::Intersect),
                kept: Some(Kept::All {
                    form: Some(PieceForm::Bodies),
                }),
            },
            native_options,
            source_settings: BTreeMap::new(),
        })));
    }
    if class != "CLSID_JMTopologyProxy" || !is(flag_a, 0.0) || !is(flag_b, 0.0) {
        return Err("the body intersection tool or paired flags do not read".to_owned());
    }
    let second_name = crate::body_names::proxy_identifier(second.bytes)
        .ok_or_else(|| "the second input design-body name does not read".to_owned())?;
    if first_name == second_name {
        return Err("the body intersection target and tool have the same name".to_owned());
    }
    Ok(FeatureOperation::Combine(Box::new(Combine {
        target: Some(body_selection(&second)?),
        tools: body_selection(&first)?,
        op: Some(BooleanOp::Intersect),
        tools_after: Some(ToolDisposition::Consumed),
        new_component: None,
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
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        if !matches!(
            function.as_str(),
            "JMBooleanFunction" | "JMSplitFaceAssocFunc" | "JMMultibodyBooleanFunction"
        ) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = function_span(&object) else {
            continue;
        };
        let read = if function == "JMMultibodyBooleanFunction" {
            multibody(cluster, types, &object, end)
        } else if function == "JMSplitFaceAssocFunc" {
            split_face(cluster, types, listed, entry.object, &object, end)
        } else {
            plane_split(cluster, types, listed, entry.object, &object, end)
        };
        match read {
            Ok(operation) => {
                if let Some(feature) = ir
                    .design
                    .features
                    .iter_mut()
                    .find(|feature| feature.id == feature_id(entry.object))
                {
                    feature.definition.operation = operation;
                    if function == "JMMultibodyBooleanFunction" {
                        losses.push(SolidEdgeLossCode::FeatureMultibodyBooleanAssumed.note(
                            "operation 44 intersects the first body with the second body, keeping the second body identity and consuming the first, or splits the first body by a plane with both pieces retained",
                        ));
                    } else if function == "JMSplitFaceAssocFunc" {
                        losses.push(SolidEdgeLossCode::FeatureSplitFaceAssumed.note(
                            "the selected planar faces are split by the reference plane and all pieces remain faces of their body",
                        ));
                    } else {
                        losses.push(SolidEdgeLossCode::FeatureBooleanAssumed.note(
                        "plane Boolean operation 1 cuts the target; side 1 keeps the plane normal side and side 2 keeps the opposite side",
                    ));
                    }
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeatureBooleanUnread.note(reason)),
        }
    }
}

#[cfg(test)]
mod tests;
