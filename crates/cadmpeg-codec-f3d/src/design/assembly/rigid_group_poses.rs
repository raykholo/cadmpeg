// SPDX-License-Identifier: Apache-2.0
//! Rigid-group member pose propagation into `Occurrence.transform`.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::operand_keys::OperandKeys;
use super::{release_joint_placed, rigid_as_built_scope};
use crate::records::feature::assembly_features::DesignComponentOccurrence;
use crate::records::feature::scope::DesignParameterScope;
use crate::records::feature::scope_joint::{
    first_by_scope, Connector, Operand, OperandContainer, ScopeJoint,
};
use crate::records::xref::XrefReference;

const POSE_TRANSLATION_MM: f64 = 1.0e-4;
const POSE_ROTATION: f64 = 1.0e-7;
const ZERO_GUID: &str = "00000000-0000-0000-0000-000000000000";

/// Propagate active rigid-group locator frames to direct members.
pub(crate) fn state_member_poses(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    joints: &[ScopeJoint],
    protected: &BTreeSet<OccurrenceId>,
    instance_scopes: &BTreeMap<OccurrenceId, String>,
    losses: &mut Vec<LossNote>,
) -> Result<usize, CodecError> {
    if joints.is_empty() || ir.model.occurrences.is_empty() {
        return Ok(0);
    }
    let Some(namespace) = ir.native.namespace("f3d") else {
        return Ok(0);
    };
    let scopes = namespace
        .arena_iter_as_for_decode::<DesignParameterScope>(ctx, "design_parameter_scopes")
        .collect::<Result<Vec<_>, _>>()?;
    let carriers = namespace
        .arena_iter_as_for_decode::<DesignComponentOccurrence>(ctx, "design_component_occurrences")
        .collect::<Result<Vec<_>, _>>()?;
    let references = namespace
        .arena_iter_as_for_decode::<XrefReference>(ctx, "xref_references")
        .collect::<Result<Vec<_>, _>>()?;

    let active_scopes = scopes
        .iter()
        .filter(|scope| {
            rigid_as_built_scope(scope)
                && !scope
                    .tail_flags
                    .as_ref()
                    .is_some_and(|flags| flags.suppressed() || flags.rolled_back || flags.no_result)
        })
        .map(|scope| scope.id.as_str())
        .collect::<BTreeSet<_>>();
    if active_scopes.is_empty() {
        return Ok(0);
    }

    let explicit_pose_refs = explicit_pose_native_refs(&carriers, &references);
    let keys = OperandKeys::new(&carriers, &references, &scopes);
    let parents = crate::tree::parent_ids_in_members(
        &ir.model.product_definitions,
        &ir.model.occurrences,
        instance_scopes,
    );
    let primary = first_by_scope(joints);
    let mut by_scope: BTreeMap<&str, Vec<&ScopeJoint>> = BTreeMap::new();
    for joint in joints {
        if active_scopes.contains(joint.scope.as_str()) {
            by_scope
                .entry(joint.scope.as_str())
                .or_default()
                .push(joint);
        }
    }

    let occ_index = ir
        .model
        .occurrences
        .iter()
        .enumerate()
        .map(|(idx, occ)| (&occ.id, idx))
        .collect::<HashMap<_, _>>();
    let identity = Transform::identity();
    let mut candidates: BTreeMap<usize, Vec<(&str, u32, Transform)>> = BTreeMap::new();

    for (scope_id, scope_joints) in by_scope {
        let Some(&first) = primary.get(scope_id) else {
            continue;
        };
        if first.refused {
            continue;
        }
        let scope_member = crate::ids::member_key(scope_id)
            .map(|key| format!("{}{key}", crate::ids::SCHEME_PREFIX));
        let mut connectors: Vec<&Connector> = vec![&first.connectors[0], &first.connectors[1]];
        for member in scope_joints {
            if member.id != first.id {
                connectors.push(&member.connectors[1]);
            }
        }
        let direct_ids = connectors
            .iter()
            .filter_map(|c| reach_occurrence(&keys, &ir.model.occurrences, &parents, &c.operand))
            .collect::<BTreeSet<_>>();
        let ordinal = scopes
            .iter()
            .find(|s| s.id == scope_id)
            .map(|s| s.feature_ordinal.get())
            .unwrap_or(0);
        let mut resolved = Vec::with_capacity(connectors.len());
        for connector in connectors {
            if is_owner_root_operand(connector) {
                resolved.push(ResolvedMember {
                    occ_idx: None,
                    parent_world: identity,
                    member_world: identity,
                    locator: connector.frame,
                    contained: identity,
                    anchor_explicit: true,
                    unplaced_identity: false,
                });
                continue;
            }
            let Some(occ_id) =
                reach_occurrence(&keys, &ir.model.occurrences, &parents, &connector.operand)
            else {
                continue;
            };
            let mut ancestor = parents.get(&occ_id);
            let mut depth = 0;
            let mut descendant = false;
            while let Some(id) = ancestor {
                if direct_ids.contains(id) {
                    descendant = true;
                    break;
                }
                depth += 1;
                if depth > parents.len() {
                    break;
                }
                ancestor = parents.get(id);
            }
            if descendant {
                continue;
            }
            let Some(&idx) = occ_index.get(&occ_id) else {
                continue;
            };
            let Some(parent_world) = compose_parent_world(
                &occ_id,
                scope_member.as_deref(),
                &parents,
                &occ_index,
                &ir.model.occurrences,
                instance_scopes,
            )?
            else {
                continue;
            };
            let occ = &ir.model.occurrences[idx];
            let local = occ.transform.unwrap_or(identity);
            let contained = contained_local(ir, idx, &parents);
            let member_world = parent_world.compose(local).map_err(|_| {
                CodecError::malformed("F3D rigid-group occurrence transform overflow")
            })?;
            let has_explicit = !is_identity(local)
                || protected.contains(&occ.id)
                || occ
                    .native_ref
                    .as_ref()
                    .is_some_and(|r| explicit_pose_refs.contains(r.as_str()));
            resolved.push(ResolvedMember {
                occ_idx: Some(idx),
                parent_world,
                member_world,
                locator: connector.frame,
                contained,
                anchor_explicit: has_explicit,
                unplaced_identity: !has_explicit,
            });
        }

        let plain = agreed_group_frame(&resolved, false)?;
        let agreed = match plain {
            Some(frame) => Some(frame),
            None => agreed_group_frame(&resolved, true)?,
        };
        let use_contained = plain.is_none();
        let assumed = agreed.is_none();
        let group_frame = match agreed {
            Some(frame) => frame,
            None => {
                let explicit_count = resolved
                    .iter()
                    .filter(|member| member.anchor_explicit)
                    .count();
                let anchor_count = if explicit_count == 0 {
                    resolved
                        .iter()
                        .filter(|member| is_identity(member.locator))
                        .count()
                } else {
                    explicit_count
                };
                if anchor_count < 2 {
                    continue;
                }
                let Some(reference) = resolved.first() else {
                    continue;
                };
                let reference_id = reach_occurrence(
                    &keys,
                    &ir.model.occurrences,
                    &parents,
                    &first.connectors[0].operand,
                );
                if reference.occ_idx.map(|i| &ir.model.occurrences[i].id) != reference_id.as_ref() {
                    continue;
                }
                losses.push(crate::loss::F3dLossCode::AssemblyRigidGroupFirstMemberAssumed.note(
                    format!("{scope_id}: disagreeing rigid-group poses assume the first member holds the group")
                ));
                reference
                    .member_world
                    .compose(reference.contained)
                    .and_then(|world| world.compose(reference.locator))
                    .map_err(|_| CodecError::malformed("F3D rigid-group reference overflow"))?
            }
        };
        for member in resolved {
            let Some(idx) = member.occ_idx else {
                continue;
            };
            if !assumed && !member.unplaced_identity {
                continue;
            }
            let locator = if use_contained {
                member.contained.compose(member.locator).map_err(|_| {
                    CodecError::malformed("F3D rigid-group contained frame overflow")
                })?
            } else {
                member.locator
            };
            let Ok(inv_locator) = locator.try_inverse_affine() else {
                continue;
            };
            let Ok(inv_parent) = member.parent_world.try_inverse_affine() else {
                continue;
            };
            let target_world = group_frame
                .compose(inv_locator)
                .map_err(|_| CodecError::malformed("F3D rigid-group solved pose overflow"))?;
            let local = inv_parent
                .compose(target_world)
                .map_err(|_| CodecError::malformed("F3D rigid-group local pose overflow"))?;
            candidates.entry(idx).or_default().push((
                scope_id
                    .split(":design-parameter-scope")
                    .next()
                    .unwrap_or(scope_id),
                ordinal,
                local,
            ));
        }
    }

    let mut updated = 0usize;
    let mut left_identity = 0usize;
    for (idx, proposed) in candidates {
        let Some(&(domain, latest, first)) = proposed.iter().max_by_key(|(_, order, _)| order)
        else {
            continue;
        };
        if proposed.iter().any(|(other_domain, order, pose)| {
            (*other_domain != domain || *order == latest || latest == 0)
                && !frames_agree(first, *pose)
        }) {
            continue;
        }
        if let Some(occ) = ir.model.occurrences.get_mut(idx) {
            if !frames_agree(occ.transform.unwrap_or(identity), first) {
                if places_linked_design(&occ.prototype)
                    && is_identity(occ.transform.unwrap_or(identity))
                {
                    left_identity += 1;
                }
                occ.transform = Some(first);
                updated += 1;
            }
        }
    }
    release_joint_placed(losses, left_identity);
    Ok(updated)
}

/// Whether an occurrence of `prototype` holds a linked design, before or after
/// the archive member that stores the design is merged.
fn places_linked_design(prototype: &cadmpeg_ir::ids::ProductDefinitionId) -> bool {
    crate::xref::is_document_definition(prototype)
        || crate::ids::member_definition_key(prototype.as_str()).is_some()
}

fn contained_local(
    ir: &CadIr,
    idx: usize,
    parents: &BTreeMap<OccurrenceId, OccurrenceId>,
) -> Transform {
    let holder = &ir.model.occurrences[idx];
    if !places_linked_design(&holder.prototype) {
        return Transform::identity();
    }
    let mut children = ir
        .model
        .occurrences
        .iter()
        .filter(|o| parents.get(&o.id) == Some(&holder.id));
    let Some(child) = children.next() else {
        return Transform::identity();
    };
    if children.next().is_some() {
        return Transform::identity();
    }
    child.transform.unwrap_or_default()
}

struct ResolvedMember {
    occ_idx: Option<usize>,
    parent_world: Transform,
    member_world: Transform,
    locator: Transform,
    contained: Transform,
    anchor_explicit: bool,
    unplaced_identity: bool,
}

fn explicit_pose_native_refs<'a>(
    carriers: &'a [DesignComponentOccurrence],
    references: &'a [XrefReference],
) -> BTreeSet<&'a str> {
    let mut set = BTreeSet::new();
    for carrier in carriers {
        if carrier.current_pose.is_some() || carrier.operation_pose.is_some() {
            set.insert(carrier.id.as_str());
        }
    }
    for reference in references {
        if reference.transform.is_some()
            || reference.current_pose.is_some()
            || reference.operation_pose.is_some()
            || !reference.contained_poses.is_empty()
            || !reference.owned_poses.is_empty()
        {
            set.insert(reference.id.as_str());
        }
    }
    set
}

fn is_owner_root_operand(connector: &Connector) -> bool {
    let operand = &connector.operand;
    if operand.object != ZERO_GUID || !operand.subelements.is_empty() {
        return false;
    }
    match &operand.container {
        OperandContainer::Root => true,
        OperandContainer::Occurrence {
            occurrence_path, ..
        } => {
            connector.member_root.is_some()
                && occurrence_path.len() == 1
                && occurrence_path[0] == ZERO_GUID
        }
        OperandContainer::External { .. } => false,
    }
}

fn reach_occurrence(
    keys: &OperandKeys<'_>,
    occurrences: &[cadmpeg_ir::products::Occurrence],
    parents: &BTreeMap<OccurrenceId, OccurrenceId>,
    operand: &Operand,
) -> Option<OccurrenceId> {
    let OperandContainer::Occurrence {
        occurrence,
        occurrence_path,
    } = &operand.container
    else {
        return None;
    };
    let mut occurrence = occurrence.clone();
    let mut path = occurrence_path
        .iter()
        .chain(&operand.subelements)
        .cloned()
        .collect::<Vec<_>>();
    keys.descend(occurrences, parents, &mut occurrence, &mut path);
    path.is_empty().then_some(occurrence)
}

fn compose_parent_world(
    occ_id: &OccurrenceId,
    scope_member: Option<&str>,
    parents: &BTreeMap<OccurrenceId, OccurrenceId>,
    occ_index: &HashMap<&OccurrenceId, usize>,
    occurrences: &[cadmpeg_ir::products::Occurrence],
    instance_scopes: &BTreeMap<OccurrenceId, String>,
) -> Result<Option<Transform>, CodecError> {
    let mut chain = Vec::new();
    let mut at = occ_id;
    let mut in_scope = scope_member.is_none();
    while let Some(parent) = parents.get(at) {
        if chain.len() > occurrences.len() {
            return Err(CodecError::malformed("F3D rigid-group occurrence cycle"));
        }
        if let Some(expected_scope) = scope_member {
            if instance_scopes
                .get(parent)
                .is_some_and(|scope| scope == expected_scope)
            {
                in_scope = true;
                break;
            }
        }
        let Some(&idx) = occ_index.get(parent) else {
            return Ok(None);
        };
        chain.push(occurrences[idx].transform.unwrap_or_default());
        at = parent;
    }
    if !in_scope {
        // Fallback when `scope_member` root is already the top of `parents`.
        if let Some(expected_scope) = scope_member {
            let occ_scope = crate::ids::member_key(occ_id.as_str())
                .map(|key| format!("{}{key}", crate::ids::SCHEME_PREFIX));
            if occ_scope.as_deref() != Some(expected_scope) {
                return Ok(None);
            }
        }
    }
    chain
        .into_iter()
        .rev()
        .try_fold(Transform::identity(), |world, local| {
            world
                .compose(local)
                .map_err(|_| CodecError::malformed("F3D rigid-group parent transform overflow"))
        })
        .map(Some)
}

fn agreed_group_frame(
    resolved: &[ResolvedMember],
    contained: bool,
) -> Result<Option<Transform>, CodecError> {
    let frame = |member: &ResolvedMember| {
        let world = if contained {
            member.member_world.compose(member.contained)?
        } else {
            member.member_world
        };
        world.compose(member.locator)
    };
    let mut anchor_frames = resolved
        .iter()
        .filter(|member| member.anchor_explicit)
        .map(frame)
        .collect::<Result<Vec<_>, _>>()
        .map_err(|_| CodecError::malformed("F3D rigid-group frame overflow"))?;
    if anchor_frames.is_empty() {
        anchor_frames = resolved
            .iter()
            .filter(|member| is_identity(member.locator))
            .map(frame)
            .collect::<Result<Vec<_>, _>>()
            .map_err(|_| CodecError::malformed("F3D rigid-group frame overflow"))?;
    }
    let Some(&first) = anchor_frames.first() else {
        return Ok(None);
    };
    Ok(anchor_frames
        .iter()
        .skip(1)
        .all(|&other| frames_agree(first, other))
        .then_some(first))
}

fn is_identity(transform: Transform) -> bool {
    frames_agree(transform, Transform::identity())
}

fn frames_agree(left: Transform, right: Transform) -> bool {
    left.rows()
        .iter()
        .flatten()
        .zip(right.rows().iter().flatten())
        .enumerate()
        .all(|(idx, (a, b))| {
            let tolerance = if idx % 4 == 3 {
                POSE_TRANSLATION_MM
            } else {
                POSE_ROTATION
            };
            (a - b).abs() <= tolerance
        })
}

#[cfg(test)]
mod tests;
