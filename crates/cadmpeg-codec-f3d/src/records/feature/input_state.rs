// SPDX-License-Identifier: Apache-2.0
//! What a scope reads of the history states before its feature.

use cadmpeg_ir::design::selection::Witness;
use serde::{Deserialize, Serialize};

use crate::records::topology::construction::DesignGroupEntity;

/// A history state that a scope reads.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct DesignInputState {
    pub(crate) state_id: i64,
    /// Whether the state before the feature holds no entity.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub(crate) empty: bool,
    /// The entities that the operands of the scope select.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub(crate) entities: Vec<DesignInputEntity>,
}

/// The geometry of one entity of a history state.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct DesignInputEntity {
    pub(crate) entity: DesignGroupEntity,
    pub(crate) slot: i64,
    pub(crate) witness: Witness,
    /// Whether a face looks against the normal of its surface.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub(crate) reversed: bool,
    /// Whether an edge that a Chamfer treats is a convex edge of a closed shell
    /// between two plane faces with straight boundaries, each the only face in
    /// its plane.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub(crate) plain_edge: bool,
}

/// The geometry of the entity `slot` of the state `state_id` in `states`.
pub(crate) fn held(
    states: &[DesignInputState],
    state_id: i64,
    entity: DesignGroupEntity,
    slot: i64,
) -> Option<&DesignInputEntity> {
    let state = states.binary_search_by_key(&state_id, |held| held.state_id);
    let entities = &states.get(state.ok()?)?.entities;
    let held = entities.binary_search_by_key(&(entity, slot), |held| (held.entity, held.slot));
    entities.get(held.ok()?)
}

rewrite_native_scalar!(DesignInputState);
