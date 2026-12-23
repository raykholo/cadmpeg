// SPDX-License-Identifier: Apache-2.0
//! The bodies that a Move/Copy Body and a Delete Body pick.

use std::collections::{HashMap, HashSet};

use cadmpeg_ir::design::evaluation::Evaluation;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{ConfigurationId, FeatureId};
use cadmpeg_ir::design::names::{NameKind, NativeName, TopoName};
use cadmpeg_ir::design::ops::body::Retention;
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};
use cadmpeg_ir::design::selection::{Members, PickTarget, Picks, SetSelection};
use cadmpeg_ir::ids::FaceId;
use cadmpeg_ir::topology::Face;

use super::super::names::native;
use super::super::sketch::pick;
use super::super::states::stateless;
use super::picks::named;
use super::Reader;

#[cfg(test)]
mod tests;

/// The feature that made each body a step picks, by the native name of the
/// pick.
#[derive(Debug, Clone)]
pub(in crate::design_v11) struct BodyMakers {
    pub(in crate::design_v11) feature: FeatureId,
    pub(in crate::design_v11) makers: Vec<(NativeName, FeatureId)>,
}

impl Reader<'_> {
    /// The bodies that the data object of the step lists, each by its identity
    /// in the input state. `None` where its lanes hold no body reference.
    pub(super) fn listed_bodies(&mut self) -> Option<SetSelection> {
        let context = self.context;
        let listed = context.read.objects.picked_bodies.get(&self.record.id)?;
        let picks = listed.as_ref().and_then(|bodies| {
            named(bodies.iter().map(|body| {
                let mut picked = pick(PickTarget::Native { within: None });
                picked.native = Some(native(&[body.identity]));
                Some(picked)
            }))
        });
        let (Some(bodies), Some(picks)) = (listed, picks) else {
            return Some(self.unread_picks("the bodies"));
        };
        let makers = bodies.iter().map(|body| {
            let maker = context.names.producer_feature(body.maker?)?;
            let earlier = context.order.get(maker) < context.order.get(&self.feature.id);
            earlier.then(|| (native(&[body.identity]), maker.clone()))
        });
        if let Some(makers) = makers.collect::<Option<Vec<_>>>() {
            self.out.body_makers.push(BodyMakers {
                feature: self.feature.id.clone(),
                makers,
            });
        }
        Some(self.selection(picks))
    }
}

/// Name the picked bodies of each step of `steps` by the features that made
/// them, where the state before the step is not among `evaluations`, the
/// states of the configuration `active`, and no other body can be the one
/// that the feature made. `made_by` holds the feature that made each of
/// `faces`, the faces of the current geometry.
pub(in crate::design_v11) fn name_by_makers(
    features: &mut [Feature],
    steps: &[BodyMakers],
    (evaluations, active): (&[Evaluation], Option<&ConfigurationId>),
    (faces, made_by): (&[Face], &HashMap<&FaceId, &FeatureId>),
) {
    let mut sole_makers = Vec::new();
    for step in steps {
        let Some(at) = features
            .iter()
            .position(|feature| feature.id == step.feature)
        else {
            continue;
        };
        if input_is_stored(&features[..at], evaluations, active) {
            continue;
        }
        let deletes = matches!(
            &features[at].definition.operation,
            FeatureOperation::DeleteBodies(delete) if delete.retain != Some(Retention::KeepSelected)
        );
        let distinct = step.makers.iter().map(|(_, maker)| maker);
        let distinct = distinct.collect::<HashSet<_>>();
        let sole = distinct.len() == step.makers.len()
            && distinct.iter().all(|maker| {
                let shells = faces
                    .iter()
                    .filter(|face| made_by.get(&face.id) == Some(maker))
                    .map(|face| &face.shell)
                    .collect::<HashSet<_>>();
                let from = features.iter().position(|feature| feature.id == **maker);
                let later = from.and_then(|from| features.get(from + 1..));
                shells.len() <= usize::from(!deletes)
                    && later.is_some_and(|later| {
                        later
                            .iter()
                            .all(|feature| feature.id == step.feature || keeps_bodies(feature))
                    })
            });
        if sole {
            sole_makers.push((at, &step.makers));
        }
    }
    for (at, makers) in sole_makers {
        let bodies = match &mut features[at].definition.operation {
            FeatureOperation::DeleteBodies(delete) => &mut delete.bodies,
            FeatureOperation::TransformBodies(moved) => &mut moved.bodies,
            _ => continue,
        };
        name_picks(bodies, makers);
    }
}

/// Whether `evaluations` hold the state that the feature after `before` reads:
/// the state after the last feature that can change one, or after a later one.
fn input_is_stored(
    before: &[Feature],
    evaluations: &[Evaluation],
    active: Option<&ConfigurationId>,
) -> bool {
    for feature in before.iter().rev() {
        let after = Evaluated::State(Position::After(Member::Feature(feature.id.clone())));
        if evaluations.iter().any(|evaluation| {
            evaluation.of == after
                && evaluation.configuration.as_ref() == active
                && evaluation.content.is_some()
        }) {
            return true;
        }
        if !stateless(feature) {
            return false;
        }
    }
    false
}

/// Whether `feature` can neither remove a body nor join or divide bodies.
fn keeps_bodies(feature: &Feature) -> bool {
    stateless(feature)
        || matches!(
            &feature.definition.operation,
            FeatureOperation::Fillet(_)
                | FeatureOperation::Chamfer(_)
                | FeatureOperation::Draft(_)
                | FeatureOperation::Thread(_)
        )
}

/// Name each of `bodies` by its feature in `makers`, where none is resolved
/// and each has one.
fn name_picks(bodies: &mut SetSelection, makers: &[(NativeName, FeatureId)]) {
    let Picks::Named(members) = &mut bodies.picks else {
        return;
    };
    let picks = members.as_slice().iter().map(|picked| {
        let native = picked.native.as_ref()?;
        let (_, maker) = makers.iter().find(|(name, _)| name == native)?;
        let mut picked = picked.clone();
        if picked.resolved.is_some() {
            return None;
        }
        picked.target = PickTarget::Entity(TopoName::Generated {
            kind: NameKind::Body,
            feature: maker.clone(),
            role: None,
            generator: None,
            index: None,
        });
        Some(picked)
    });
    if let Some(Ok(picks)) = picks.collect::<Option<Vec<_>>>().map(Members::new) {
        *members = picks;
    }
}
