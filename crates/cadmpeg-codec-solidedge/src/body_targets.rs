// SPDX-License-Identifier: Apache-2.0
//! Targets read from body entries, body records and ordered feature effects.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::{NameKind, TopoName};
use cadmpeg_ir::design::ops::body::PatternSeeds;
use cadmpeg_ir::design::options::{Boolean, Targets};
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::body_records::DesignBody;
use crate::features::{feature_id, Kind, Listed};
use crate::loss::SolidEdgeLossCode;

/// State the target of each Boolean feature and hole of a document that has one
/// design body in its final state. `record` is the body record of that body.
pub(crate) fn project(
    listed: &[Listed],
    record: Option<&DesignBody>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let effects = effects(listed, &group_seeds(listed, ir));
    let proved = proofs(listed, &effects);
    let record = record.filter(|record| holds_one_body(listed, &effects, record));
    let mut assumed = 0_usize;
    for (entry, single) in listed.iter().zip(proved) {
        let recorded = !single
            && entry.suppressed == Some(false)
            && record.is_some_and(|record| record.features.contains(&entry.object));
        if !(single || recorded) || entry.suppressed.is_none() {
            continue;
        }
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|f| f.id == feature_id(entry.object))
        else {
            continue;
        };
        if let Some(targets) = targets_of(&mut feature.definition.operation) {
            *targets = Some(Targets::All);
            assumed += usize::from(recorded);
        }
    }
    if assumed > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetAssumed.note(format!(
            "{assumed} feature(s) take the one design body whose record lists them; the reader \
             assumes that no earlier pattern or protrusion made a second body at their position"
        )));
    }
}

/// State the target of each active Boolean feature and hole of a document whose
/// body entries do not prove one design body, from the design body records that
/// list the feature.
pub(crate) fn project_recorded(
    listed: &[Listed],
    bodies: &[DesignBody],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    if bodies.is_empty() {
        return;
    }
    let recorded_creator = |entry: &Listed| {
        creates_body(entry) && bodies.iter().any(|body| body.creator == entry.object)
    };
    let known = listed
        .iter()
        .zip(effects(listed, &group_seeds(listed, ir)))
        .all(|(entry, effect)| effect != BodyEffect::Unknown || recorded_creator(entry));
    let (mut assumed, mut unlisted, mut unproved) = (0_usize, 0_usize, 0_usize);
    for (index, entry) in listed.iter().enumerate() {
        if entry.suppressed != Some(false) {
            continue;
        }
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|f| f.id == feature_id(entry.object))
        else {
            continue;
        };
        let operation = &mut feature.definition.operation;
        if targets_of(operation).is_none() {
            continue;
        }
        match recorded(listed, index, bodies) {
            Recorded::Creates if creates_body(entry) => {
                if let Some(boolean @ Boolean::Apply { .. }) = boolean_of(operation) {
                    *boolean = Boolean::NewBody;
                    assumed += 1;
                }
            }
            Recorded::Changes(selected) if known => {
                if let Some(targets) = targets_of(operation) {
                    *targets = Some(selected);
                    assumed += 1;
                }
            }
            Recorded::Unlisted => unlisted += 1,
            _ => unproved += 1,
        }
    }
    if assumed > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetAssumed.note(format!(
            "{assumed} feature(s) take the design bodies whose records list them, and a \
             protrusion that created a listed body takes none; the reader assumes that no later \
             feature joined or removed another input body"
        )));
    }
    if unlisted > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetUnread.note(format!(
            "no design body record lists {unlisted} active Boolean feature(s) or hole(s); their \
             target bodies are not transferred"
        )));
    }
    if unproved > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetUnread.note(format!(
            "design body records list {unproved} active Boolean feature(s) or hole(s), but the \
             feature order does not give one creator before the feature for each body, or a \
             feature has an unread effect on bodies; their target bodies are not transferred"
        )));
    }
}

/// What the design body records state about one feature.
enum Recorded {
    /// The feature created a body and changed no other body.
    Creates,
    /// The feature changed these bodies.
    Changes(Targets),
    /// No record names the feature.
    Unlisted,
    /// A record names the feature, but not a body that exists before it.
    Unproved,
}

/// The bodies that the feature at `index` changed. A body that a later feature
/// created, or that the feature itself created, is not an input body.
fn recorded(listed: &[Listed], index: usize, bodies: &[DesignBody]) -> Recorded {
    let object = listed[index].object;
    let mut creates = false;
    let mut later = false;
    let mut creators = Vec::new();
    for body in bodies {
        if body.creator == object {
            creates = true;
            continue;
        }
        if !body.features.contains(&object) {
            continue;
        }
        match listed
            .iter()
            .position(|entry| entry.object == body.creator && entry.suppressed != Some(true))
        {
            Some(at) if at < index => creators.push(body.creator),
            Some(_) => later = true,
            None => return Recorded::Unproved,
        }
    }
    if creators.is_empty() {
        return if creates {
            Recorded::Creates
        } else if later {
            Recorded::Unproved
        } else {
            Recorded::Unlisted
        };
    }
    let picks = creators.into_iter().map(created_body).collect();
    Members::new(picks).map_or(Recorded::Unproved, |picks| {
        Recorded::Changes(Targets::Selected(Selection {
            at: Anchor::Input,
            picks: Picks::Named(picks),
            native: None,
        }))
    })
}

/// The body that the feature `creator` created.
fn created_body(creator: u32) -> Picked {
    Picked {
        target: PickTarget::Entity(TopoName::Generated {
            kind: NameKind::Body,
            feature: feature_id(creator),
            role: None,
            generator: None,
            index: None,
        }),
        context: None,
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

/// The Boolean of an operation that can have one.
fn boolean_of(operation: &mut FeatureOperation) -> Option<&mut Boolean> {
    match operation {
        FeatureOperation::Extrude(op) => op.output.boolean.as_mut(),
        FeatureOperation::Revolve(op) => op.output.boolean.as_mut(),
        FeatureOperation::Sweep(op) => op.output.boolean.as_mut(),
        FeatureOperation::HelicalSweep(op) => op.output.boolean.as_mut(),
        FeatureOperation::Loft(op) => op.output.boolean.as_mut(),
        _ => None,
    }
}

/// The target slot of a hole or of an operation that combines with bodies.
fn targets_of(operation: &mut FeatureOperation) -> Option<&mut Option<Targets>> {
    match operation {
        FeatureOperation::Hole(op) => Some(&mut op.targets),
        other => match boolean_of(other)? {
            Boolean::Apply { targets, .. } => Some(targets),
            Boolean::NewBody => None,
        },
    }
}

/// The seed objects of each pattern and mirror group that states feature seeds.
/// A group whose operation is unresolved states none.
fn group_seeds(listed: &[Listed], ir: &CadIr) -> BTreeMap<u32, Vec<u32>> {
    let objects = listed
        .iter()
        .map(|entry| (feature_id(entry.object), entry))
        .collect::<BTreeMap<FeatureId, _>>();
    ir.design
        .features
        .iter()
        .filter_map(|feature| {
            let entry = objects.get(&feature.id)?;
            let FeatureOperation::Pattern(pattern) = &feature.definition.operation else {
                return None;
            };
            let PatternSeeds::Features { features, .. } = &pattern.seeds else {
                return None;
            };
            let Picks::Named(picks) = &features.picks else {
                return None;
            };
            let seeds = picks
                .as_slice()
                .iter()
                .map(|pick| match &pick.target {
                    PickTarget::FeatureResult(id) => objects.get(id).map(|seed| seed.object),
                    _ => None,
                })
                .collect::<Option<Vec<_>>>()?;
            Some((entry.object, seeds))
        })
        .collect()
}

/// The effect of each listed feature. A group changes bodies in place where
/// each of its seeds does, whether or not a seed is suppressed.
fn effects(listed: &[Listed], seeds: &BTreeMap<u32, Vec<u32>>) -> Vec<BodyEffect> {
    let mut in_place = BTreeSet::new();
    listed
        .iter()
        .map(|entry| {
            let of_seeds = entry.kind == Kind::Group
                && seeds.get(&entry.object).is_some_and(|seeds| {
                    !seeds.is_empty() && seeds.iter().all(|seed| in_place.contains(seed))
                });
            let effect = if of_seeds {
                BodyEffect::InPlace
            } else {
                kind_effect(&entry.kind)
            };
            if effect == BodyEffect::InPlace {
                in_place.insert(entry.object);
            }
            match (entry.suppressed, &entry.kind) {
                (Some(true), _) => BodyEffect::None,
                (None, Kind::Function(_) | Kind::Group) => BodyEffect::Unknown,
                _ => effect,
            }
        })
        .collect()
}

/// Whether the body of `record` comes from the first feature that can change a
/// body, and no listed feature has an unread effect on bodies.
fn holds_one_body(listed: &[Listed], effects: &[BodyEffect], record: &DesignBody) -> bool {
    let mut changes = listed
        .iter()
        .zip(effects)
        .filter(|(_, effect)| **effect != BodyEffect::None);
    changes
        .next()
        .is_some_and(|(first, _)| creates_body(first) && first.object == record.creator)
        && changes.all(|(_, effect)| *effect != BodyEffect::Unknown)
}

/// Whether each listed feature has the sole design body as its input. The
/// first feature that can change a body creates that body, or is a part copy
/// whose effect on the body count stays unknown.
fn proofs(listed: &[Listed], effects: &[BodyEffect]) -> Vec<bool> {
    let Some(first) = effects
        .iter()
        .position(|effect| *effect != BodyEffect::None)
    else {
        return vec![false; listed.len()];
    };
    let mut effects = effects.to_vec();
    if creates_body(&listed[first]) {
        effects[first] = BodyEffect::First;
    } else if !copies_part(&listed[first]) {
        return vec![false; listed.len()];
    }
    single_body_before(&effects, Some(1))
}

/// Whether the active feature is a part copy.
fn copies_part(entry: &Listed) -> bool {
    entry.suppressed == Some(false)
        && matches!(&entry.kind, Kind::Function(Some(name)) if name == "JMPartCopyFunction")
}

/// Whether the active feature can create the first body of a part.
fn creates_body(entry: &Listed) -> bool {
    entry.suppressed == Some(false)
        && matches!(&entry.kind, Kind::Function(Some(name)) if matches!(
            name.as_str(),
            "JMProtrusionFunction"
                | "JMRevolvedProtrusionFunction"
                | "JMMultiSweepProtrusionFunction"
                | "JMHelixProtrusionFunction"
                | "JMLoftedProtrusionFunction"
                | "JMBaseTabFunction"
                | "JMBaseContourFlangeFunction"
        ))
}

/// The effect of an active feature of `kind`. A group has this effect where its
/// seeds do not prove another one.
fn kind_effect(kind: &Kind) -> BodyEffect {
    match kind {
        Kind::Folder(_) => BodyEffect::None,
        // A construction object makes a construction body, not a design body.
        Kind::Other(class)
            if matches!(
                class.as_str(),
                "CLSID_JProfile" | "ReferencePlaneObject" | "CLSID_JMConstruction"
            ) =>
        {
            BodyEffect::None
        }
        Kind::Group => BodyEffect::MayMergeOrRemove,
        Kind::Function(Some(name)) => match name.as_str() {
            "JMProtrusionFunction"
            | "JMRevolvedProtrusionFunction"
            | "JMMultiSweepProtrusionFunction"
            | "JMHelixProtrusionFunction"
            | "JMLoftedProtrusionFunction" => BodyEffect::MayMergeOrRemove,
            // A design body can have separate regions, so a cut adds no design body.
            "JMCutoutFunction"
            | "JMRevolvedCutoutFunction"
            | "JMHoleFunction"
            | "JMThinwallAssocFunctionNew"
            | "JMRoundFunction"
            | "JMChamferFunction" => BodyEffect::InPlace,
            _ => BodyEffect::Unknown,
        },
        _ => BodyEffect::Unknown,
    }
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use std::collections::BTreeMap;

    use cadmpeg_core::body_count::BodyEffect;

    use crate::features::{Kind, Listed};

    fn proofs(listed: &[Listed]) -> Vec<bool> {
        super::proofs(listed, &super::effects(listed, &BTreeMap::new()))
    }

    #[test]
    fn one_body_proof_stops_at_a_feature_that_can_combine_bodies() {
        let listed = [
            "JMProtrusionFunction",
            "JMProtrusionFunction",
            "JMCutoutFunction",
            "JMHoleFunction",
        ]
        .into_iter()
        .enumerate()
        .map(|(i, name)| Listed {
            object: u32::try_from(i).unwrap(),
            kind: Kind::Function(Some(name.to_owned())),
            suppressed: Some(false),
        })
        .collect::<Vec<_>>();
        assert_eq!(proofs(&listed), [false, true, true, true]);
        let mut later = listed.clone();
        later[3].kind = Kind::Function(Some("JMBodyStateToggleAssocFunction".to_owned()));
        assert_eq!(proofs(&later), [false, true, false, false]);
        later[3].suppressed = Some(true);
        assert_eq!(proofs(&later), [false, true, true, true]);
        let mut cuts = listed.clone();
        cuts[1].kind = cuts[2].kind.clone();
        cuts[3].kind = Kind::Group;
        assert_eq!(proofs(&cuts), [false, true, true, true]);
        let mut joins = listed.clone();
        joins[2].kind = joins[1].kind.clone();
        assert_eq!(proofs(&joins), [false, true, false, true]);
        let mut cut_between = listed.clone();
        cut_between.swap(1, 2);
        assert_eq!(proofs(&cut_between), [false, true, true, true]);
        cut_between[3].kind = cut_between[2].kind.clone();
        assert_eq!(proofs(&cut_between), [false, true, true, false]);
        let mut cut_first = listed;
        cut_first.swap(0, 2);
        assert_eq!(proofs(&cut_first), [false; 4]);
    }

    const JOIN: &str = "JMProtrusionFunction";
    const CUT: &str = "JMCutoutFunction";

    /// The effects of the features `names`, by object number. An empty name is
    /// a group with the seeds that `seeds` gives.
    fn group_effects(
        names: &[&str],
        seeds: &[(u32, &[u32])],
        suppressed: &[u32],
    ) -> (Vec<Listed>, Vec<BodyEffect>) {
        let listed = (0_u32..)
            .zip(names)
            .map(|(object, name)| Listed {
                object,
                kind: if name.is_empty() {
                    Kind::Group
                } else {
                    Kind::Function(Some((*name).to_owned()))
                },
                suppressed: Some(suppressed.contains(&object)),
            })
            .collect::<Vec<_>>();
        let seeds = seeds
            .iter()
            .map(|(group, seeds)| (*group, seeds.to_vec()))
            .collect();
        let effects = super::effects(&listed, &seeds);
        (listed, effects)
    }

    #[test]
    fn a_group_of_in_place_features_keeps_the_body_count() {
        for seed in [
            CUT,
            "JMRevolvedCutoutFunction",
            "JMHoleFunction",
            "JMRoundFunction",
            "JMChamferFunction",
        ] {
            // A protrusion after the second cut prevents a proof from the final state.
            let (listed, effects) = group_effects(&[JOIN, seed, "", CUT, JOIN], &[(2, &[1])], &[]);
            assert_eq!(effects[2], BodyEffect::InPlace);
            assert_eq!(
                super::proofs(&listed, &effects),
                [false, true, true, true, true]
            );
        }
    }

    #[test]
    fn a_part_copy_proves_only_the_steps_that_keep_the_count_to_the_final_state() {
        const COPY: &str = "JMPartCopyFunction";
        let hole = "JMHoleFunction";
        for (names, suppressed, proved) in [
            ([COPY, CUT, "", hole], &[][..], [false, true, true, true]),
            (
                [COPY, CUT, JOIN, hole],
                &[][..],
                [false, false, false, true],
            ),
            ([JOIN, CUT, COPY, hole], &[][..], [false, true, true, true]),
            ([COPY, CUT, "", hole], &[0][..], [false; 4]),
        ] {
            let (listed, effects) = group_effects(&names, &[(2, &[1])], suppressed);
            assert_eq!(super::proofs(&listed, &effects), proved);
        }
    }

    #[test]
    fn a_group_with_a_protrusion_seed_does_not_keep_the_body_count() {
        let (listed, effects) = group_effects(
            &[JOIN, JOIN, CUT, "", CUT, ""],
            &[(3, &[2, 1]), (5, &[1])],
            &[],
        );
        assert_eq!(effects[3], BodyEffect::MayMergeOrRemove);
        assert_eq!(
            super::proofs(&listed, &effects),
            [false, true, false, false, false, false]
        );
    }

    #[test]
    fn a_group_of_a_group_has_the_effect_of_the_inner_seeds() {
        let (_, effects) = group_effects(
            &[JOIN, CUT, "", "", JOIN, "", ""],
            &[(2, &[1]), (3, &[2]), (5, &[4]), (6, &[5])],
            &[],
        );
        assert_eq!(effects[2..4], [BodyEffect::InPlace; 2]);
        assert_eq!(effects[5..], [BodyEffect::MayMergeOrRemove; 2]);
    }

    #[test]
    fn a_group_with_an_unread_or_later_seed_does_not_keep_the_body_count() {
        let (_, effects) = group_effects(&[JOIN, CUT, "", "", CUT], &[(3, &[4])], &[]);
        assert_eq!(effects[2..4], [BodyEffect::MayMergeOrRemove; 2]);
    }

    #[test]
    fn a_group_of_a_suppressed_seed_has_the_effect_of_the_seed_kind() {
        let (_, effects) = group_effects(
            &[JOIN, CUT, "", JOIN, "", CUT, ""],
            &[(2, &[1]), (4, &[3]), (6, &[5])],
            &[1, 3, 6],
        );
        assert_eq!(effects[1], BodyEffect::None);
        assert_eq!(effects[2], BodyEffect::InPlace);
        assert_eq!(effects[4], BodyEffect::MayMergeOrRemove);
        assert_eq!(effects[6], BodyEffect::None);
    }
}
