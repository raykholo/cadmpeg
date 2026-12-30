// SPDX-License-Identifier: Apache-2.0
//! Placements of external occurrences that follow from the component paths of
//! the occurrences inside them
//! ([spec §1.4](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/f3d.md#14-external-references)).

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use std::collections::BTreeSet;

use cadmpeg_core::CodecError;
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::transform::Transform;

use crate::tree::{pose_below, InstanceTree};
use crate::xref::operation_pose::agree;

pub(super) struct ImpliedPlacement {
    /// The implied placement in the owner's frame.
    pub(super) local: Transform,
    /// The placement that the external occurrence's own record stores.
    pub(super) stored: Transform,
    /// The contained occurrences whose component paths give the placement.
    pub(super) targets: BTreeSet<usize>,
}

impl ImpliedPlacement {
    /// `below`, the pose of `external` in an outer frame, with `external` at
    /// its stored placement.
    pub(super) fn stored_below(
        &self,
        occurrences: &[Occurrence],
        external: usize,
        below: Transform,
    ) -> Result<Transform, CodecError> {
        let local = occurrences
            .get(external)
            .and_then(|occurrence| occurrence.transform)
            .unwrap_or_default();
        below
            .compose(pose_below(local, self.stored)?)
            .map_err(|_| CodecError::malformed("F3Z contained source frame overflow"))
    }

    /// The local placements that keep the targets at their stated poses when a
    /// component path puts `external` back at its stored placement. Empty when
    /// `after` is another placement.
    pub(super) fn moved_targets(
        &self,
        occurrences: &[Occurrence],
        tree: &InstanceTree,
        external: usize,
        after: Transform,
    ) -> Result<Vec<(usize, Transform)>, CodecError> {
        let local = |position: usize| {
            occurrences
                .get(position)
                .and_then(|occurrence| occurrence.transform)
                .unwrap_or_default()
        };
        if !agree(local(external), self.local)
            || !agree(after, self.stored)
            || agree(after, self.local)
        {
            return Ok(Vec::new());
        }
        let shift = pose_below(after, self.local)?;
        let mut moved = Vec::new();
        for &target in &self.targets {
            // A target inside another target moves with it.
            if tree
                .owners(target)
                .take_while(|&owner| owner != external)
                .any(|owner| self.targets.contains(&owner))
            {
                continue;
            }
            let frame = tree.owner_world(occurrences, target, Some(external))?;
            let pose = shift
                .compose(frame)
                .and_then(|shifted| shifted.compose(local(target)))
                .map_err(|_| {
                    CodecError::malformed("F3Z contained occurrence transform is not finite")
                })?;
            moved.push((target, pose_below(frame, pose)?));
        }
        Ok(moved)
    }
}
