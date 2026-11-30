// SPDX-License-Identifier: Apache-2.0
//! Whole-body operand groups whose members are body browser-node references.
//!
//! A group of role `BODIES_A` or `BODIES_B` stores, per member, a
//! whole-body reference tail. When no whole-body recipe operand binds the
//! member, the tail's single second-run reference is a typed local reference
//! to the body's browser node, whose entity is the body entity suffix plus
//! one. The body-map pair with that suffix names the solved body.

use crate::records::{
    bodies::DesignBodyBinding,
    body_reference_tail::DesignBodyReferenceTail,
    feature::scope::DesignParameterScope,
    topology::{
        construction::DesignConstructionOperandGroup, extrude_selection::DesignOperandRole,
    },
};
use cadmpeg_ir::features::{
    patterns::PatternSeed,
    selections::{BodySelection, DistinctMembers},
    FeatureDefinition, FeatureOperation,
};
use cadmpeg_ir::ids::BodyId;

/// Native records that name bodies through browser-node references.
pub(crate) struct Inputs<'a> {
    /// Decoded Design feature scopes.
    pub(crate) scopes: &'a [DesignParameterScope],
    /// Counted Design construction-operand groups.
    pub(crate) groups: &'a [DesignConstructionOperandGroup],
    /// Whole-body reference tails.
    pub(crate) tails: &'a [DesignBodyReferenceTail],
    /// Body-map pairs.
    pub(crate) bindings: &'a [DesignBodyBinding],
}

/// Resolve the native whole-body selections of `DeleteBody` and `Shell`
/// features and of body-seeded patterns that no whole-body recipe operand
/// bound.
pub(crate) fn bind(features: &mut [cadmpeg_ir::features::Feature], inputs: &Inputs<'_>) {
    for feature in features {
        let Some(native_ref) = feature.native_ref.as_deref() else {
            continue;
        };
        let mut matching_scopes = inputs.scopes.iter().filter(|scope| scope.id == native_ref);
        let (Some(scope), None) = (matching_scopes.next(), matching_scopes.next()) else {
            continue;
        };
        feature.evaluation.edit(|definition, _| match definition {
            FeatureDefinition::Operation(FeatureOperation::DeleteBody { bodies, .. }) => {
                bind_selection(bodies, scope, inputs);
            }
            FeatureDefinition::Operation(FeatureOperation::Shell {
                bodies: Some(bodies),
                ..
            }) => {
                bind_selection(bodies, scope, inputs);
            }
            FeatureDefinition::Operation(FeatureOperation::Pattern { seeds, .. }) => {
                for seed in seeds.as_mut_slice() {
                    if let PatternSeed::Bodies(selection) = seed {
                        bind_selection(selection, scope, inputs);
                    }
                }
            }
            _ => {}
        });
    }
}

fn bind_selection(
    selection: &mut BodySelection,
    scope: &DesignParameterScope,
    inputs: &Inputs<'_>,
) {
    let BodySelection::Native(group_id) = &*selection else {
        return;
    };
    let group_id = group_id.clone();
    let stream = crate::ids::native_stream(&scope.id);
    let mut matching_groups = inputs.groups.iter().filter(|group| {
        group.id == group_id
            && group.scope_record_index == scope.record_index
            && matches!(
                group.role(),
                DesignOperandRole::BODIES_A | DesignOperandRole::BODIES_B
            )
            && crate::ids::native_stream(&group.id) == stream
    });
    let (Some(group), None) = (matching_groups.next(), matching_groups.next()) else {
        return;
    };
    if group.members().is_empty() {
        return;
    }
    let mut selected: Vec<BodyId> = Vec::new();
    for member in group.members() {
        let Some(body) = member_body(u64::from(member.value), stream, inputs) else {
            return;
        };
        if selected.contains(&body) {
            return;
        }
        selected.push(body);
    }
    let Ok(bodies) = DistinctMembers::try_from(selected) else {
        return;
    };
    *selection = BodySelection::Resolved {
        bodies,
        native: group_id,
    };
}

/// The solved body that the whole-body reference tail of record
/// `record_index` names through its browser node.
fn member_body(record_index: u64, stream: Option<&str>, inputs: &Inputs<'_>) -> Option<BodyId> {
    let mut tails = inputs.tails.iter().filter(|tail| {
        tail.record_index == record_index && crate::ids::native_stream(&tail.id) == stream
    });
    let (Some(tail), None) = (tails.next(), tails.next()) else {
        return None;
    };
    let ([], [reference]) = (
        tail.first_references.as_slice(),
        tail.second_references.as_slice(),
    ) else {
        return None;
    };
    let node = reference.typed_target(crate::design::presentation::BROWSER_NODE_TYPE_GUID)?;
    let suffix = u64::from(node).checked_sub(1)?;
    let mut bodies = inputs
        .bindings
        .iter()
        .filter(|binding| {
            binding.entity_suffix == suffix && crate::ids::native_stream(binding.id()) == stream
        })
        .filter_map(|binding| binding.body.clone());
    let body = bodies.next()?;
    bodies.all(|other| other == body).then_some(body)
}

#[cfg(test)]
mod tests;
