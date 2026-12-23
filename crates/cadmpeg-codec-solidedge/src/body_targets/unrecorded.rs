// SPDX-License-Identifier: Apache-2.0
//! Targets of an older document that stores no body record
//! (`docs/formats/solidedge.md` §12.2).

use cadmpeg_core::body_count::BodyEffect;
use cadmpeg_ir::design::options::Targets;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use super::{creates_body, effects, first_creator, group_seeds, targets_of};
use crate::features::{feature_id, Listed};
use crate::loss::SolidEdgeLossCode;

/// Whether `targets` names no body that the decoder read.
fn unread(targets: &Targets) -> bool {
    matches!(targets, Targets::Selected(selection)
        if matches!(selection.picks, Picks::Unread) && selection.native.is_none())
}

/// State the one design body as the target of each active Boolean feature and
/// hole that has no target yet. The caller has proved one design body in the
/// final state.
pub(crate) fn state(listed: &[Listed], ir: &mut CadIr, losses: &mut Vec<LossNote>) {
    let effects = effects(listed, &group_seeds(listed, ir));
    let Some(first) = first_creator(listed, &effects)
        .filter(|index| listed.get(*index).is_some_and(creates_body))
    else {
        return;
    };
    if effects
        .iter()
        .skip(first + 1)
        .any(|effect| *effect == BodyEffect::Unknown)
    {
        return;
    }
    let constructed = crate::construction_features::active(listed)
        .next()
        .map(|entry| entry.object);
    let mut assumed = 0_usize;
    for entry in listed
        .iter()
        .take_while(|entry| Some(entry.object) != constructed)
        .skip(first + 1)
        .filter(|entry| entry.suppressed == Some(false))
    {
        let targets = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
            .and_then(|feature| targets_of(&mut feature.definition.operation))
            .filter(|targets| targets.as_ref().is_none_or(unread));
        if let Some(targets) = targets {
            *targets = Some(Targets::All);
            assumed += 1;
        }
    }
    if assumed > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetAssumed.note(format!(
            "{assumed} feature(s) take the one design body of a document that stores no body \
             record; the reader assumes that each earlier protrusion and pattern joined that body"
        )));
    }
}
