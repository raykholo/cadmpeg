// SPDX-License-Identifier: Apache-2.0
//! Shell body selections whose group members are whole-body reference tails.
//!
//! A Shell whose body group stores more than one member, or whose recipes bind
//! no operand, keeps its group native after the body selections bind. When
//! every member is a whole-body reference tail that names body browser nodes,
//! the Design body-map pairs of those nodes name the solved bodies.

use super::body_selections::FeatureBodySelectionInputs;
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureOperation};

/// Bind the native body group of each Shell in `features` to the solved bodies
/// that the browser nodes of its tails name.
pub(crate) fn bind(features: &mut [Feature], inputs: &FeatureBodySelectionInputs<'_>) {
    for feature in features {
        let Some(native_ref) = feature.native_ref.as_deref() else {
            continue;
        };
        let mut scopes = inputs.scopes.iter().filter(|scope| scope.id == native_ref);
        let (Some(scope), None) = (scopes.next(), scopes.next()) else {
            continue;
        };
        feature.evaluation.edit(|definition, _| {
            if let FeatureDefinition::Operation(FeatureOperation::Shell {
                bodies: Some(bodies),
                ..
            }) = definition
            {
                super::tail_bodies::bind_tail_model_bodies(bodies, scope, inputs);
            }
        });
    }
}

#[cfg(test)]
mod tests;
