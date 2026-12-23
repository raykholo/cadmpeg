// SPDX-License-Identifier: Apache-2.0
//! Targets proved from body entries, body records and ordered feature effects.

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{Boolean, Targets};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::body_records::DesignBody;
use crate::features::part_copy::FUNCTION as PART_COPY_FUNCTION;
use crate::features::{feature_id, Kind, Listed};
use crate::loss::SolidEdgeLossCode;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::{NameKind, TopoName};
use cadmpeg_ir::design::ops::body::PatternSeeds;
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks, Selection};
use std::collections::{BTreeMap, BTreeSet};

pub(crate) mod unrecorded;

/// State the target of each Boolean feature and hole. `one_design_body` states
/// that the body entries prove one design body in the final state, and `bodies`
/// are the design body records.
pub(crate) fn state(
    listed: &[Listed],
    one_design_body: bool,
    bodies: &[DesignBody],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    if one_design_body {
        let record = match bodies {
            [body] => Some(body),
            _ => None,
        };
        project(listed, record, ir, losses);
        if crate::construction_features::active(listed)
            .next()
            .is_none()
        {
            return;
        }
    }
    project_recorded(listed, bodies, ir, losses);
}

/// The function of a contour flange that grows from edges of a body. A copy of
/// it adds material where no edge of the body is proved.
const ATTACHED_FLANGE_FUNCTION: &str = "JMContourFlangeFunction";

/// State the target of each Boolean feature and hole of a document that has one
/// design body in its final state. `record` is the body record of that body.
/// After an active construction the state also holds a construction body, so
/// that all bodies are not the target.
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
    let constructed = crate::construction_features::active(listed).next();
    for (entry, single) in listed.iter().zip(proved) {
        if constructed.is_some_and(|first| first.object == entry.object) {
            break;
        }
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
             assumes that no earlier pattern, protrusion or part copy made a second body at their \
             position"
        )));
    }
}

/// State the target of each active Boolean feature and hole that the body
/// entries do not prove, from the design body records that list the feature.
fn project_recorded(
    listed: &[Listed],
    bodies: &[DesignBody],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    if bodies.is_empty() {
        return;
    }
    let recorded_creator = |entry: &Listed| {
        starts_body(entry) && bodies.iter().any(|body| body.creator == Some(entry.object))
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
        if matches!(targets_of(operation), None | Some(Some(Targets::All))) {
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
        if body.creator == Some(object) {
            creates = true;
            continue;
        }
        if !body.features.contains(&object) {
            continue;
        }
        let Some(creator) = body.creator else {
            return Recorded::Unproved;
        };
        match listed
            .iter()
            .position(|entry| entry.object == creator && entry.suppressed != Some(true))
        {
            Some(at) if at < index => creators.push(creator),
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
        .map(|entry| (feature_id(entry.object), entry.object))
        .collect::<BTreeMap<FeatureId, _>>();
    ir.design
        .features
        .iter()
        .filter_map(|feature| {
            let group = objects.get(&feature.id)?;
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
                    PickTarget::FeatureResult(id) => objects.get(id).copied(),
                    _ => None,
                })
                .collect::<Option<Vec<_>>>()?;
            Some((*group, seeds))
        })
        .collect()
}

/// The effect of each listed feature on the design bodies. A group keeps the
/// number of bodies where each of its seeds is a feature that a copy can
/// repeat in place, whether or not the seed is suppressed.
fn effects(listed: &[Listed], seeds: &BTreeMap<u32, Vec<u32>>) -> Vec<BodyEffect> {
    let mut repeatable = BTreeSet::new();
    listed
        .iter()
        .map(|entry| {
            let repeats = match &entry.kind {
                Kind::Group => seeds.get(&entry.object).is_some_and(|seeds| {
                    !seeds.is_empty() && seeds.iter().all(|seed| repeatable.contains(seed))
                }),
                Kind::Function(Some(name)) if name == ATTACHED_FLANGE_FUNCTION => false,
                kind => kind_effect(kind) == BodyEffect::InPlace,
            };
            if repeats {
                repeatable.insert(entry.object);
            }
            match (entry.suppressed, &entry.kind) {
                (Some(true), _) => BodyEffect::None,
                (None, Kind::Function(_) | Kind::Group) => BodyEffect::Unknown,
                (_, Kind::Group) if repeats => BodyEffect::InPlace,
                (_, kind) => kind_effect(kind),
            }
        })
        .collect()
}

/// The position of the first feature that can change a body, where that
/// feature starts a design body.
fn first_creator(listed: &[Listed], effects: &[BodyEffect]) -> Option<usize> {
    effects
        .iter()
        .position(|effect| *effect != BodyEffect::None)
        .filter(|index| starts_body(&listed[*index]))
}

/// Whether the body of `record` comes from the first feature that can change a
/// body, and no other listed feature has an unread effect on bodies.
fn holds_one_body(listed: &[Listed], effects: &[BodyEffect], record: &DesignBody) -> bool {
    first_creator(listed, effects).is_some_and(|first| {
        record.creator == Some(listed[first].object)
            && effects
                .iter()
                .skip(first)
                .skip(1)
                .all(|effect| *effect != BodyEffect::Unknown)
    })
}

/// Whether each listed feature has the sole design body as its input. The
/// first feature that can change a body starts that body. The number of bodies
/// that a part copy makes is not read, so only the final state bounds the
/// steps after it.
fn proofs(listed: &[Listed], effects: &[BodyEffect]) -> Vec<bool> {
    let Some(first) = first_creator(listed, effects) else {
        return vec![false; listed.len()];
    };
    let mut effects = effects.to_vec();
    if creates_body(&listed[first]) {
        effects[first] = BodyEffect::First;
    }
    single_body_before(&effects, Some(1))
}

/// Whether the active feature can be the first one that makes a design body: a
/// feature that creates one body, or a part copy.
fn starts_body(entry: &Listed) -> bool {
    creates_body(entry)
        || (entry.suppressed == Some(false)
            && matches!(&entry.kind, Kind::Function(Some(name)) if name == PART_COPY_FUNCTION))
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
                | "JMLoftedFlangeAssocFunc"
        ))
}

/// Whether an active listed feature can change a body.
pub(crate) fn can_change_body(listed: &[Listed]) -> bool {
    effects(listed, &BTreeMap::new())
        .iter()
        .any(|effect| *effect != BodyEffect::None)
}

/// The effect of an active feature of `kind`. A group has this effect where its
/// seeds do not prove another one.
fn kind_effect(kind: &Kind) -> BodyEffect {
    match kind {
        Kind::Folder(_) => BodyEffect::None,
        Kind::Other(class)
            if matches!(class.as_str(), "CLSID_JProfile" | "ReferencePlaneObject") =>
        {
            BodyEffect::None
        }
        // The counted bodies are design bodies; a construction object makes a
        // construction body.
        Kind::Construction(_) => BodyEffect::None,
        Kind::Group => BodyEffect::MayMergeOrRemove,
        Kind::Function(Some(name)) => match name.as_str() {
            "JMProtrusionFunction"
            | "JMRevolvedProtrusionFunction"
            | "JMMultiSweepProtrusionFunction"
            | "JMHelixProtrusionFunction"
            | "JMLoftedProtrusionFunction" => BodyEffect::MayMergeOrRemove,
            // A design body can have separate regions, so a cut adds no design body.
            // An attached contour flange grows from edges of the existing body.
            "JMCutoutFunction"
            | "JMRevolvedCutoutFunction"
            | crate::features::SHEET_CUTOUT_FUNCTION
            | "JMHoleFunction"
            | ATTACHED_FLANGE_FUNCTION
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
    use crate::features::{Kind, Listed};
    use cadmpeg_core::body_count::BodyEffect;
    use std::collections::BTreeMap;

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
        let mut flange = listed.clone();
        flange[0].kind = Kind::Function(Some("JMBaseTabFunction".to_owned()));
        flange[1].kind = Kind::Function(Some("JMContourFlangeFunction".to_owned()));
        assert_eq!(proofs(&flange), [false, true, true, true]);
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

    #[test]
    fn sheet_metal_cutouts_keep_the_one_body_of_a_contour_flange() {
        let listed = [
            "JMBaseContourFlangeFunction",
            "JMSheetMetalCutoutFunction",
            "JMSheetMetalCutoutFunction",
        ]
        .into_iter()
        .enumerate()
        .map(|(i, name)| crate::features::Listed {
            object: u32::try_from(i).unwrap(),
            kind: crate::features::Kind::Function(Some(name.to_owned())),
            suppressed: Some(false),
        })
        .collect::<Vec<_>>();
        assert_eq!(proofs(&listed), [false, true, true]);
    }

    #[test]
    fn a_construction_keeps_the_design_body_count() {
        let entry = |object, kind| Listed {
            object,
            kind,
            suppressed: Some(false),
        };
        let construction = |name: Option<&str>| Kind::Construction(name.map(str::to_owned));
        let part = |name: &str| Kind::Function(Some(name.to_owned()));
        let mut listed = [
            entry(0, part("JMProtrusionFunction")),
            entry(1, construction(Some("JMOffsetSurfaceAssocFunc"))),
            entry(2, part("JMCutoutFunction")),
            entry(3, part("JMProtrusionFunction")),
        ];
        assert_eq!(proofs(&listed), [false, true, true, true]);
        for name in [Some("JMMysteryFunction"), None] {
            listed[1].kind = construction(name);
            assert_eq!(proofs(&listed), [false, true, true, true]);
        }
        listed[1].suppressed = None;
        assert_eq!(proofs(&listed), [false, true, true, true]);
        assert!(!super::can_change_body(&listed[1..2]));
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
            crate::features::SHEET_CUTOUT_FUNCTION,
            "JMHoleFunction",
            "JMThinwallAssocFunctionNew",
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
    fn a_group_of_an_attached_flange_or_an_offset_copy_does_not_keep_the_body_count() {
        let seeds = BTreeMap::from([(3, vec![1]), (4, vec![2])]);
        let kinds = [
            Kind::Function(Some("JMBaseTabFunction".to_owned())),
            Kind::Function(Some("JMContourFlangeFunction".to_owned())),
            Kind::Construction(Some("JMOffsetSurfaceAssocFunc".to_owned())),
            Kind::Group,
            Kind::Group,
        ];
        let listed = (0_u32..)
            .zip(kinds)
            .map(|(object, kind)| Listed {
                object,
                kind,
                suppressed: Some(false),
            })
            .collect::<Vec<_>>();
        let effects = super::effects(&listed, &seeds);
        assert_eq!(effects[1..3], [BodyEffect::InPlace, BodyEffect::None]);
        assert_eq!(effects[3..], [BodyEffect::MayMergeOrRemove; 2]);
    }

    #[test]
    fn a_folder_over_the_seeds_of_a_group_has_no_effect() {
        let entry = |object, kind| Listed {
            object,
            kind,
            suppressed: Some(false),
        };
        let part = |name: &str| Kind::Function(Some(name.to_owned()));
        let folder = Listed {
            suppressed: None,
            ..entry(1, Kind::Folder(Some(vec![2, 3])))
        };
        let mut listed = [
            entry(0, part(JOIN)),
            folder,
            entry(2, part(CUT)),
            entry(3, part("JMHoleFunction")),
            entry(4, Kind::Group),
            entry(5, part(CUT)),
            entry(6, part(JOIN)),
        ];
        let seeds = BTreeMap::from([(4, vec![2, 3])]);
        let effects = super::effects(&listed, &seeds);
        assert_eq!(effects[1], BodyEffect::None);
        assert_eq!(effects[4], BodyEffect::InPlace);
        assert_eq!(
            super::proofs(&listed, &effects),
            [false, true, true, true, true, true, true]
        );
        listed[3].kind = part(JOIN);
        let effects = super::effects(&listed, &seeds);
        assert_eq!(effects[4], BodyEffect::MayMergeOrRemove);
    }

    #[test]
    fn a_part_copy_that_the_record_names_holds_one_body() {
        const COPY: &str = "JMPartCopyFunction";
        let record = |creator| crate::body_records::DesignBody {
            creator: Some(creator),
            features: [creator].into(),
        };
        for (names, creator, suppressed, held) in [
            (&[COPY, CUT, "JMHoleFunction"][..], 0, &[][..], true),
            (&[COPY, CUT, "JMHoleFunction"][..], 1, &[][..], false),
            (&[COPY, CUT, JOIN, CUT][..], 0, &[][..], true),
            (&[COPY, CUT, "", JOIN][..], 0, &[][..], true),
            (&[COPY, COPY, CUT][..], 0, &[][..], false),
            (&[COPY, COPY, CUT][..], 0, &[1][..], true),
            (&[JOIN, COPY, CUT][..], 0, &[][..], false),
            (&[COPY, CUT, "JMHoleFunction"][..], 0, &[0][..], false),
        ] {
            let (listed, effects) = group_effects(names, &[(2, &[1])], suppressed);
            assert_eq!(
                super::holds_one_body(&listed, &effects, &record(creator)),
                held
            );
        }
        let (copies, effects) = group_effects(&[COPY, COPY, CUT], &[], &[]);
        assert_eq!(super::proofs(&copies, &effects), [false, false, true]);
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

    #[test]
    fn construction_surfaces_and_curves_add_no_design_body() {
        let entry = |object, kind| crate::features::Listed {
            object,
            kind,
            suppressed: Some(false),
        };
        let construction = |object, name: &str| {
            entry(
                object,
                crate::features::Kind::Construction(Some(name.to_owned())),
            )
        };
        let function = |object, name: &str| {
            entry(
                object,
                crate::features::Kind::Function(Some(name.to_owned())),
            )
        };
        let listed = [
            construction(1, "JMExtrudedSurfaceAssocFunc"),
            construction(2, "JMIntersectionCurveAssocFunc"),
            function(3, "JMProtrusionFunction"),
            function(4, "JMCutoutFunction"),
        ];
        let effects = super::effects(&listed, &std::collections::BTreeMap::new());
        assert_eq!(
            super::proofs(&listed, &effects),
            [false, false, false, true]
        );
    }
}
