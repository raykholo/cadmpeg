// SPDX-License-Identifier: Apache-2.0
//! A mirrored copy as a mirror of its source feature.

use cadmpeg_ir::design::construction::{ConstructionInput, InputReference};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::body::{Pattern, PatternInstances, PatternSeeds};
use cadmpeg_ir::design::ops::shared::{MirrorLayout, PatternLayout};
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::selection::{OrderedSelection, PickTarget};

use crate::decode::operation::PlaneFrame;

use super::{selections, Projected};

/// The result of one feature.
fn result_of(feature: &FeatureId) -> OrderedSelection {
    selections::named(vec![selections::picked(PickTarget::FeatureResult(
        feature.clone(),
    ))])
    .unwrap_or_else(selections::unread)
}

pub(super) fn copy(
    source: &FeatureId,
    plane_feature: &FeatureId,
    plane: &PlaneFrame,
    native_options: NativeOptions,
) -> Projected {
    let input = ConstructionInput {
        role: None,
        reference: Some(InputReference::Picks(result_of(plane_feature))),
        value: None,
        reversed: None,
    };
    Projected::whole(FeatureOperation::Pattern(Box::new(Pattern {
        seeds: PatternSeeds::Features {
            features: result_of(source),
            method: None,
        },
        layout: PatternLayout::Mirror(MirrorLayout {
            plane: cadmpeg_ir::design::construction::Construction::new(vec![input], plane.value()),
            stitch_tolerance: None,
        }),
        instances: PatternInstances::Implicit(Vec::new()),
        native_options,
        source_settings: NativeOptions::new(),
    })))
}
