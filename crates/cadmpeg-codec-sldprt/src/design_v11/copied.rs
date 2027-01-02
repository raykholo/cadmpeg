// SPDX-License-Identifier: Apache-2.0
//! The sketches that a configuration holds as copies of its own.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]
#![cfg_attr(not(test), deny(clippy::disallowed_methods))]

use std::collections::HashMap;

use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{FeatureId, SketchEntityId, SketchId};
use cadmpeg_ir::design::ids::{SpatialSketchEntityId, SpatialSketchId};
use cadmpeg_ir::design::ops::sketch::{SketchEntity, SketchSpace};

use super::swept::Context;
use crate::design_read::nodes::Node;
use crate::records::FeatureInputLane;
use crate::sole::unanimous;

/// The sketches of the lane of one configuration that are no sketches of the timeline, each with
/// the sketch that its feature has there.
#[derive(Default)]
pub(super) struct Copied {
    planar: HashMap<SketchId, Option<SketchId>>,
    spatial: HashMap<SpatialSketchId, Option<SpatialSketchId>>,
}

impl Copied {
    pub(super) fn new(
        nodes: &[Node],
        planar: &HashMap<FeatureId, SketchId>,
        spatial: &HashMap<FeatureId, SpatialSketchId>,
    ) -> Self {
        let mut copied = Self::default();
        for node in nodes {
            if let Some(own) = node.sketch() {
                if !planar.values().any(|held| held == own) {
                    let held = planar.get(&node.id).cloned();
                    copied.planar.insert(own.clone(), held);
                }
            }
            if let Some(own) = node.spatial_sketch() {
                if !spatial.values().any(|held| held == own) {
                    let held = spatial.get(&node.id).cloned();
                    copied.spatial.insert(own.clone(), held);
                }
            }
        }
        copied
    }
}

/// The spatial sketch of each of `features` that has one.
pub(super) fn spatial_of(features: &[Feature]) -> HashMap<FeatureId, SpatialSketchId> {
    let sketches = features
        .iter()
        .filter_map(|feature| match &feature.definition.operation {
            FeatureOperation::SpatialSketch(sketch) => Some((feature.id.clone(), sketch.clone())),
            _ => None,
        });
    sketches.collect()
}

/// The chain identifier of each curve record of `lanes`.
pub(super) fn chain_identifiers(lanes: &[FeatureInputLane]) -> HashMap<String, u32> {
    let curves = lanes.iter().flat_map(|lane| {
        lane.sketch_entities.iter().filter_map(|marker| {
            let (payload, offset) = (&lane.native_payload, marker.offset());
            let identifier =
                crate::resolved_features::sketch_lists::chain_identifier(payload, offset)?;
            Some((marker.id().to_owned(), identifier))
        })
    });
    curves.collect()
}

impl Context<'_> {
    fn chain_identifier<S: SketchSpace>(&self, entity: &SketchEntity<S>) -> Option<u32> {
        let record = entity.native_ref.as_ref()?;
        self.chain_identifiers.get(record.as_str()).copied()
    }

    /// The curve that its sketch keeps for `id`, where two records state one curve.
    pub(super) fn kept_curve<'i>(&'i self, id: &'i SketchEntityId) -> &'i SketchEntityId {
        let mut merged = self.merged.iter();
        merged
            .find(|(dropped, _)| dropped.id == *id)
            .map_or(id, |(_, kept)| kept)
    }

    /// Whether a copy of a sketch holds the curve `id`, which its sketch keeps.
    pub(super) fn copies_curve(&self, id: &SketchEntityId) -> bool {
        let mut entities = self.entities.iter();
        entities.any(|entity| entity.id == *id && self.copied.planar.contains_key(&entity.sketch))
    }

    /// [`Self::copies_curve`] of a spatial sketch.
    pub(super) fn copies_spatial_curve(&self, id: &SpatialSketchEntityId) -> bool {
        let mut entities = self.spatial.iter().flat_map(|sketch| &sketch.entities);
        entities.any(|entity| entity.id == *id && self.copied.spatial.contains_key(&entity.sketch))
    }

    /// The curve `id`, or, where a copy of a sketch holds it, the curve of the timeline's sketch
    /// with its chain identifier.
    pub(super) fn held_curve(&self, id: &SketchEntityId) -> Option<SketchEntityId> {
        let entity = self.entities.iter().find(|entity| entity.id == *id)?;
        let Some(held) = self.copied.planar.get(&entity.sketch) else {
            return Some(id.clone());
        };
        let held = held.as_ref()?;
        let identifier = self.chain_identifier(entity)?;
        let kept = self.entities.iter().map(|entity| (entity, &entity.id));
        // The sketch keeps one entity of two records that state one curve.
        let merged = self.merged.iter().map(|(dropped, kept)| (dropped, kept));
        let named = kept.chain(merged).filter(|(entity, _)| {
            entity.sketch == *held && self.chain_identifier(entity) == Some(identifier)
        });
        unanimous(named.map(|(_, id)| id)).cloned()
    }

    /// [`Self::held_curve`] of a spatial sketch.
    pub(super) fn held_spatial_curve(
        &self,
        id: &SpatialSketchEntityId,
    ) -> Option<SpatialSketchEntityId> {
        let entities = || self.spatial.iter().flat_map(|sketch| &sketch.entities);
        let entity = entities().find(|entity| entity.id == *id)?;
        let Some(held) = self.copied.spatial.get(&entity.sketch) else {
            return Some(id.clone());
        };
        let held = held.as_ref()?;
        let identifier = self.chain_identifier(entity)?;
        let named = entities().filter(|entity| {
            entity.sketch == *held && self.chain_identifier(entity) == Some(identifier)
        });
        unanimous(named.map(|entity| &entity.id)).cloned()
    }
}
