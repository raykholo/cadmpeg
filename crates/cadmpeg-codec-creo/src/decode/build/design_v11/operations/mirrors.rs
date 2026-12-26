// SPDX-License-Identifier: Apache-2.0
//! A mirrored copy as a mirror of its source feature.

use cadmpeg_ir::design::construction::{Construction, ConstructionInput, InputReference};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::body::{Pattern, PatternInstances, PatternSeeds};
use cadmpeg_ir::design::ops::shared::{MirrorLayout, PatternLayout};
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::selection::{OrderedSelection, PickTarget, Picked};

use crate::decode::operation::PlaneFrame;

use super::{selections, Projected, Stated};

/// The result of `feature`, where the timeline lists it before `holder`.
fn result_of(feature: &FeatureId, holder: &FeatureId, stated: &Stated<'_>) -> OrderedSelection {
    stated
        .names
        .precedes(feature, holder)
        .then(|| {
            selections::named(vec![Picked::new(PickTarget::FeatureResult(
                feature.clone(),
            ))])
        })
        .flatten()
        .unwrap_or_else(selections::unread)
}

pub(super) fn copy(
    source: &FeatureId,
    plane_feature: &FeatureId,
    plane: &PlaneFrame,
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    let input = ConstructionInput {
        role: None,
        reference: Some(InputReference::Picks(result_of(
            plane_feature,
            holder,
            stated,
        ))),
        value: None,
        reversed: None,
    };
    Projected::whole(FeatureOperation::Pattern(Box::new(Pattern {
        seeds: PatternSeeds::Features {
            features: result_of(source, holder, stated),
            method: None,
        },
        layout: PatternLayout::Mirror(MirrorLayout {
            plane: Construction::new(vec![input], plane.value()),
            stitch_tolerance: None,
        }),
        instances: PatternInstances::Implicit(Vec::new()),
        native_options,
        source_settings: NativeOptions::new(),
    })))
}
