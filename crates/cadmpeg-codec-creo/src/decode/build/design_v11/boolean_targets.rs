// SPDX-License-Identifier: Apache-2.0
//! The body that a joining or cutting feature changes.
//!
//! The row of a feature states the bodies of the model before it. Where they
//! are one body, that body is the target. The row names the body by its first
//! geometry, and the feature that generated this geometry made the body. The
//! target is stated only where that feature is the one feature before the
//! holder that makes a new body.

use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::NameKind;
use cadmpeg_ir::design::options::{Boolean, SolidOutput, Targets};
use cadmpeg_ir::design::selection::{Anchor, PickTarget};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::container::ContainerScan;
use crate::feature::input_bodies::sole_input_body;
use crate::identity::numbered_identity;

use super::names::{Names, FEATURE};
use super::operations::selections;

fn output(operation: &FeatureOperation) -> Option<&SolidOutput> {
    match operation {
        FeatureOperation::Extrude(extrude) => Some(&extrude.output),
        FeatureOperation::Revolve(revolve) => Some(&revolve.output),
        FeatureOperation::Sweep(sweep) => Some(&sweep.output),
        FeatureOperation::Loft(loft) => Some(&loft.output),
        _ => None,
    }
}

fn output_mut(operation: &mut FeatureOperation) -> Option<&mut SolidOutput> {
    match operation {
        FeatureOperation::Extrude(extrude) => Some(&mut extrude.output),
        FeatureOperation::Revolve(revolve) => Some(&mut revolve.output),
        FeatureOperation::Sweep(sweep) => Some(&mut sweep.output),
        FeatureOperation::Loft(loft) => Some(&mut loft.output),
        _ => None,
    }
}

fn makes_body(feature: &Feature) -> bool {
    output(&feature.definition.operation)
        .is_some_and(|output| output.boolean == Some(Boolean::NewBody))
}

/// Whether the feature changes bodies that are not read.
fn has_unread_targets(feature: &Feature) -> bool {
    let unread = Targets::unread(Anchor::Input);
    output(&feature.definition.operation).is_some_and(|output| {
        matches!(
            &output.boolean,
            Some(Boolean::Apply { targets: Some(targets), .. }) if *targets == unread
        )
    })
}

/// The feature that made the one body before `holder`.
fn body_maker(
    scan: &ContainerScan,
    features: &[Feature],
    names: &Names,
    holder: &FeatureId,
) -> Option<FeatureId> {
    let number = numbered_identity(holder.as_str(), FEATURE)?;
    let body = sole_input_body(&scan.features.input_bodies, number)?;
    let maker = names.producer(NameKind::Surface, body.first_geometry?)?;
    let mut makers = features
        .iter()
        .filter(|feature| makes_body(feature) && names.precedes(&feature.id, holder));
    let only = makers.next()?;
    (makers.next().is_none() && only.id == maker).then_some(maker)
}

/// States the target of each joining or cutting feature whose row proves it,
/// and notes these features.
pub(super) fn apply(
    scan: &ContainerScan,
    ir: &mut CadIr,
    names: &Names,
    losses: &mut Vec<LossNote>,
) {
    let features = &ir.design.features;
    let makers = features
        .iter()
        .map(|feature| {
            has_unread_targets(feature)
                .then(|| body_maker(scan, features, names, &feature.id))
                .flatten()
        })
        .collect::<Vec<_>>();
    let mut stated = Vec::new();
    for (feature, maker) in ir.design.features.iter_mut().zip(makers) {
        let Some(selection) = maker.and_then(|maker| {
            selections::named(vec![selections::picked(PickTarget::FeatureResult(maker))])
        }) else {
            continue;
        };
        if let Some(Boolean::Apply { targets, .. }) =
            output_mut(&mut feature.definition.operation).and_then(|output| output.boolean.as_mut())
        {
            *targets = Some(Targets::Selected(selection));
            stated.push(feature.id.to_string());
        }
    }
    for ids in stated.chunks(crate::loss::NAMED_INSTANCES_PER_NOTE) {
        losses.push(
            crate::loss::CreoLossCode::FeatureBooleanTargetInferred.note(format!(
                "The one body before each feature is its Boolean target; the feature that generated the first geometry of the body is taken as the maker of the body: {}",
                ids.join(", ")
            )),
        );
    }
}

#[cfg(test)]
mod tests;
