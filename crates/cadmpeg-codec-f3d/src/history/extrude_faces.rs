// SPDX-License-Identifier: Apache-2.0
//! The faces that limit extrusions, where a current plane shows them.

use std::collections::HashMap;

use crate::design::face_resolve::FaceSelection;
use cadmpeg_core::CodecError;

use super::extrude_target::across_travel::{can_end, ProfileNormals};
use super::extrude_target::{in_group, other_component, Targets};
use super::face_recipe::common_operand::{common_operand_face, common_operand_loss};
use super::face_recipe::FaceRecipeIndex;
use super::face_selections::extrude_selection_state;
use crate::design::decode::operands::limit_places::LimitPlaces;
use crate::design::extrude_travel::{TravelEnd, TravelSides, TravelStart};
use crate::design::extrusions::Extrusion;
use crate::design::face_resolve::{
    extrude_start_plane_candidate, extrude_target_plane_candidate, retain_face_operand_resolution,
    selected_limit, ExtrudeFaceResolution,
};
use crate::design::sketches::Sketch;
use cadmpeg_core::decode::unique_index;
use cadmpeg_f3d_native::history_records::{AsmHistoricalTopology, AsmHistory};
use cadmpeg_f3d_native::ids::native_stream;
use cadmpeg_f3d_native::records::topology::construction::DesignConstructionOperandGroup;
use cadmpeg_f3d_native::records::topology::extrude_selection::DesignExtrudeFaceRole;
use cadmpeg_f3d_native::records::topology::face::DesignFaceOperand;
use cadmpeg_ir::report::loss::LossNote;

pub(crate) struct Inputs<'a> {
    pub(crate) resolution: ExtrudeFaceResolution<'a>,
    pub(crate) targets: &'a Targets,
    pub(crate) limits: &'a HashMap<String, LimitPlaces>,
    pub(crate) normals: &'a ProfileNormals,
    pub(crate) histories: &'a [AsmHistory],
    pub(crate) scope_histories: &'a HashMap<String, String>,
}

/// A face that an operand selects because every node of its recipe names it.
pub(crate) struct CommonOperandFace {
    pub(crate) operand: String,
    pub(crate) face: i64,
}

impl CommonOperandFace {
    pub(crate) fn charge(held: &[Self], operands: &[DesignFaceOperand]) -> Vec<LossNote> {
        held.iter()
            .filter(|common| {
                operands.iter().any(|operand| {
                    operand.id == common.operand && operand.resolved_face_slots == [common.face]
                })
            })
            .map(|common| common_operand_loss(&common.operand, common.face))
            .collect()
    }
}

/// State on the operands of each start and end group that selects no face yet
/// the face that a plane shows, else the face that every recipe node names.
/// The result holds the faces that the recipe nodes give.
pub(crate) fn bind(
    extrusions: &[Extrusion<'_>],
    sketches: &[Sketch],
    inputs: &mut Inputs<'_>,
) -> Result<Vec<CommonOperandFace>, CodecError> {
    let groups = inputs.resolution.groups;
    let groups = unique_index(groups.iter().map(|group| (group.id.as_str(), group)));
    let held = |id: &str, role| {
        let group = groups.get(id).copied().flatten()?;
        (group.extrude_face_role() == Some(role)).then_some(group)
    };
    for extrusion in extrusions {
        let Some(sketch) = extrusion
            .profile
            .planar()
            .and_then(|planar| planar.sketch())
            .and_then(|id| sketches.iter().find(|sketch| sketch.id == *id))
        else {
            continue;
        };
        if let TravelStart::Faces { group, .. } = &extrusion.travel.start {
            if let Some(group) = held(group, DesignExtrudeFaceRole::Start) {
                if unselected(extrusion, group, inputs)? {
                    if let Some(face) =
                        extrude_start_plane_candidate(group, &inputs.resolution, sketch)
                    {
                        retain_face_operand_resolution(group, inputs.resolution.operands, &face);
                    }
                }
            }
        }
        let ends = match &extrusion.travel.sides {
            TravelSides::One(end) => vec![(end, 1.0)],
            TravelSides::Two(first, second) => vec![(first, 1.0), (second, -1.0)],
            TravelSides::Symmetric(_) | TravelSides::Unread => Vec::new(),
        };
        let Some(sign) = extrusion.travel.sign() else {
            continue;
        };
        for (end, side) in ends {
            let TravelEnd::Faces { group, .. } = end else {
                continue;
            };
            let Some(group) = held(group, DesignExtrudeFaceRole::Termination) else {
                continue;
            };
            if !unselected(extrusion, group, inputs)? {
                continue;
            }
            let sweep = sketch.frame.normal.get().scale(sign * side);
            let origin = sketch.frame.origin.get();
            if let Some(face) =
                extrude_target_plane_candidate(group, &inputs.resolution, origin, sweep)
            {
                retain_face_operand_resolution(group, inputs.resolution.operands, &face);
            }
        }
    }
    bind_common_operands(extrusions, inputs)
}

/// Give each operand of a start or end group that no other rule selects a face
/// for the face that every node of its recipe names. A one-sided end with an
/// entry in the targets has its answer there. A face whose plane runs along the
/// travel ends no side.
fn bind_common_operands(
    extrusions: &[Extrusion<'_>],
    inputs: &mut Inputs<'_>,
) -> Result<Vec<CommonOperandFace>, CodecError> {
    let groups = inputs.resolution.groups;
    let histories = inputs.histories;
    let mut selected = Vec::new();
    for extrusion in extrusions {
        let scope = extrusion.scope;
        for group in groups.iter().filter(|group| {
            group.extrude_face_role().is_some()
                && group.scope_record_index == scope.record_index
                && native_stream(&group.id) == native_stream(&scope.id)
        }) {
            let settled = inputs
                .targets
                .get(&scope.id)
                .is_some_and(|target| target.group == group.id);
            if settled
                || other_component::is_elsewhere(&group.id, inputs.limits)
                || !inputs
                    .resolution
                    .operands
                    .iter()
                    .any(|operand| common_face(operand, group).is_some())
                || !unselected(extrusion, group, inputs)?
            {
                continue;
            }
            let Some(state) = extrude_selection_state(scope, inputs.scope_histories, histories)
            else {
                continue;
            };
            let history = &histories[state.history];
            let Some(topology) = history.topology(&history.states()[state.previous]) else {
                continue;
            };
            let normal = inputs
                .normals
                .get(&scope.id)
                .filter(|_| group.extrude_face_role() == Some(DesignExtrudeFaceRole::Termination));
            let angular_tolerance = inputs.resolution.angular_tolerance;
            selected.extend(select_common_operand_faces(
                group,
                inputs.resolution.operands,
                &topology,
                |face| {
                    normal.is_none_or(|normal| {
                        can_end(scope, *normal, &topology, face, angular_tolerance)
                    })
                },
            ));
        }
    }
    Ok(selected)
}

/// The face that every recipe node of the member `operand` of `group` names,
/// where the operand shows no face.
fn common_face(operand: &DesignFaceOperand, group: &DesignConstructionOperandGroup) -> Option<i64> {
    let open = in_group(operand, group)
        && group
            .members()
            .iter()
            .any(|member| member.value == operand.record_index())
        && operand.resolved_face_slots.is_empty()
        && operand.resolved_active_face.is_none();
    open.then(|| common_operand_face(operand)).flatten()
}

/// Give each operand of `group` that shows no face the common operand face that
/// `admits` allows and that has a complete boundary in `topology`.
pub(super) fn select_common_operand_faces(
    group: &DesignConstructionOperandGroup,
    operands: &mut [DesignFaceOperand],
    topology: &AsmHistoricalTopology,
    admits: impl Fn(i64) -> bool,
) -> Vec<CommonOperandFace> {
    let mut index = None;
    let mut selected = Vec::new();
    for operand in operands {
        let Some(face) = common_face(operand, group).filter(|face| {
            admits(*face)
                && index
                    .get_or_insert_with(|| FaceRecipeIndex::new(topology))
                    .holds_boundary(*face)
        }) else {
            continue;
        };
        operand.resolved_face_slots = vec![face];
        selected.push(CommonOperandFace {
            operand: operand.id.clone(),
            face,
        });
    }
    selected
}

fn unselected(
    extrusion: &Extrusion<'_>,
    group: &DesignConstructionOperandGroup,
    inputs: &Inputs<'_>,
) -> Result<bool, CodecError> {
    let scope = extrusion.scope;
    if let Some(target) = inputs
        .targets
        .get(&scope.id)
        .filter(|target| target.group == group.id)
    {
        return Ok(target.face.is_none());
    }
    let operands = inputs.resolution.places.list(inputs.resolution.operands);
    let mut selection = selected_limit(scope, group, &operands)?;
    if let Some(state) = extrude_selection_state(scope, inputs.scope_histories, inputs.histories) {
        let history = &inputs.histories[state.history];
        let transition = history.states()[state.state].transition.as_ref();
        if let Some(transition) = transition.filter(|_| {
            history
                .topology(&history.states()[state.previous])
                .is_some()
        }) {
            super::selection::bind_face_selection(
                &mut selection,
                scope,
                inputs.resolution.groups,
                &operands,
                &transition.topology.faces.updated,
            );
        }
    }
    Ok(matches!(selection, FaceSelection::Native(_)))
}

#[cfg(test)]
mod tests;
