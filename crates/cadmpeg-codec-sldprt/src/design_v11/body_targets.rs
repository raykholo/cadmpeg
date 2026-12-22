// SPDX-License-Identifier: Apache-2.0
//! Targets proved from the ordered construction program.

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::options::{BodyForm, Boolean, BooleanOp, SolidOutput, Targets};
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picks};

pub(super) fn project(features: &mut [Feature]) {
    let effects = features.iter().map(effect).collect::<Vec<_>>();
    for (feature, single) in features.iter_mut().zip(single_body_before(&effects, None)) {
        if !single || feature.suppressed != Some(Dimension::Literal(false)) {
            continue;
        }
        let targets = match &mut feature.definition.operation {
            FeatureOperation::Extrude(op) => boolean_targets(&mut op.output),
            FeatureOperation::Revolve(op) => boolean_targets(&mut op.output),
            FeatureOperation::Hole(op) => Some(&mut op.targets),
            _ => None,
        };
        if let Some(targets) = targets {
            resolve(targets);
        }
    }
}

fn boolean_targets(output: &mut SolidOutput) -> Option<&mut Option<Targets>> {
    match &mut output.boolean {
        Some(Boolean::Apply { targets, .. }) => Some(targets),
        _ => None,
    }
}

fn resolve(targets: &mut Option<Targets>) {
    let Some(Targets::Selected(selection)) = targets else {
        return;
    };
    if selection.at != Anchor::Input {
        return;
    }
    let unresolved = match &selection.picks {
        Picks::Unread => true,
        Picks::Named(picks) => matches!(
            picks.as_slice(),
            [pick] if matches!(pick.target, PickTarget::Native { within: None })
                && pick.resolved.is_none()
                && pick.resolution.is_none()
        ),
        Picks::Rule { .. } => false,
    };
    if unresolved {
        *targets = Some(Targets::All);
    }
}

fn effect(feature: &Feature) -> BodyEffect {
    match feature.suppressed {
        Some(Dimension::Literal(true)) => return BodyEffect::None,
        Some(Dimension::Literal(false)) => {}
        _ => return BodyEffect::Unknown,
    }
    match &feature.definition.operation {
        FeatureOperation::Sketch(_)
        | FeatureOperation::SpatialSketch(_)
        | FeatureOperation::Spreadsheet(_)
        | FeatureOperation::Datum(_) => BodyEffect::None,
        FeatureOperation::Extrude(op) => output_effect(&op.output),
        FeatureOperation::Revolve(op) => output_effect(&op.output),
        FeatureOperation::Hole(_) => BodyEffect::MaySplit,
        _ => BodyEffect::Unknown,
    }
}

fn output_effect(output: &SolidOutput) -> BodyEffect {
    if output.body != Some(BodyForm::Solid) {
        return BodyEffect::Unknown;
    }
    match &output.boolean {
        Some(Boolean::NewBody) => BodyEffect::Add,
        Some(Boolean::Apply {
            op: BooleanOp::Cut, ..
        }) => BodyEffect::MaySplit,
        Some(Boolean::Apply { .. }) => BodyEffect::MayMergeOrRemove,
        None => BodyEffect::Unknown,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sole_body_resolves_unread_target() {
        let mut targets = Some(Targets::unread(Anchor::Input));
        resolve(&mut targets);
        assert_eq!(targets, Some(Targets::All));
    }

    #[test]
    fn absent_target_stays_absent() {
        let mut targets = None;
        resolve(&mut targets);
        assert_eq!(targets, None);
    }

    #[test]
    fn native_single_pick_resolves_but_two_picks_stay_unread() {
        use cadmpeg_ir::design::selection::{Members, Selection};

        for count in [1, 2] {
            let picks = (0..count)
                .map(|_| super::super::sketch::pick(PickTarget::Native { within: None }))
                .collect();
            let mut targets = Some(Targets::Selected(Selection {
                at: Anchor::Input,
                picks: Picks::Named(Members::new(picks).unwrap()),
                native: None,
            }));
            let before = targets.clone();
            resolve(&mut targets);
            assert_eq!(
                targets,
                if count == 1 {
                    Some(Targets::All)
                } else {
                    before
                }
            );
        }
    }

    #[test]
    fn solid_result_effects_bound_the_proof() {
        let output = SolidOutput {
            body: Some(BodyForm::Solid),
            boolean: Some(Boolean::NewBody),
        };
        assert_eq!(output_effect(&output), BodyEffect::Add);
        let cut = SolidOutput {
            boolean: Some(Boolean::Apply {
                op: BooleanOp::Cut,
                targets: Some(Targets::All),
            }),
            ..output
        };
        assert_eq!(output_effect(&cut), BodyEffect::MaySplit);
        let unknown = SolidOutput {
            boolean: None,
            ..cut
        };
        assert_eq!(output_effect(&unknown), BodyEffect::Unknown);
    }
}
