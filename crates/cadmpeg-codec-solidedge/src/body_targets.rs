// SPDX-License-Identifier: Apache-2.0
//! Targets read from body entries, body records and ordered feature effects.

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NameKind, TopoName};
use cadmpeg_ir::design::options::{Boolean, Targets};
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::body_records::DesignBody;
use crate::features::{feature_id, Kind, Listed};
use crate::loss::SolidEdgeLossCode;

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
    let proved = proofs(listed);
    let record = record.filter(|record| holds_one_body(listed, record));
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
             assumes that no earlier pattern or protrusion made a second body at their position"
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
        creates_body(entry) && bodies.iter().any(|body| body.creator == Some(entry.object))
    };
    let known = listed
        .iter()
        .all(|entry| effect(entry) != BodyEffect::Unknown || recorded_creator(entry));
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

/// Whether the body of `record` comes from the first feature that can change a
/// body, and no listed feature has an unread effect on bodies.
fn holds_one_body(listed: &[Listed], record: &DesignBody) -> bool {
    effects_after_first(listed).is_some_and(|(first, effects)| {
        record.creator == Some(listed[first].object) && !effects.contains(&BodyEffect::Unknown)
    })
}

/// The position of the feature that creates the first body, and the effect of
/// each listed feature. `None` where the first feature that can change a body
/// does not create one.
fn effects_after_first(listed: &[Listed]) -> Option<(usize, Vec<BodyEffect>)> {
    let mut effects = listed.iter().map(effect).collect::<Vec<_>>();
    let first = effects
        .iter()
        .position(|effect| *effect != BodyEffect::None)
        .filter(|index| creates_body(&listed[*index]))?;
    effects[first] = BodyEffect::First;
    Some((first, effects))
}

/// Whether each listed feature has the sole design body as its input. The
/// first feature that can change a body creates that body.
fn proofs(listed: &[Listed]) -> Vec<bool> {
    effects_after_first(listed).map_or_else(
        || vec![false; listed.len()],
        |(_, effects)| single_body_before(&effects, Some(1)),
    )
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
    listed.iter().any(|entry| effect(entry) != BodyEffect::None)
}

fn effect(entry: &Listed) -> BodyEffect {
    if entry.suppressed == Some(true) {
        return BodyEffect::None;
    }
    if entry.suppressed.is_none() && matches!(entry.kind, Kind::Function(_) | Kind::Group) {
        return BodyEffect::Unknown;
    }
    match &entry.kind {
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
            | "JMContourFlangeFunction"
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
        .map(|(i, name)| crate::features::Listed {
            object: u32::try_from(i).unwrap(),
            kind: crate::features::Kind::Function(Some(name.to_owned())),
            suppressed: Some(false),
        })
        .collect::<Vec<_>>();
        assert_eq!(super::proofs(&listed), [false, true, true, true]);
        let mut later = listed.clone();
        later[3].kind =
            crate::features::Kind::Function(Some("JMBodyStateToggleAssocFunction".to_owned()));
        assert_eq!(super::proofs(&later), [false, true, false, false]);
        later[3].suppressed = Some(true);
        assert_eq!(super::proofs(&later), [false, true, true, true]);
        let mut cuts = listed.clone();
        cuts[1].kind = cuts[2].kind.clone();
        cuts[3].kind = crate::features::Kind::Group;
        assert_eq!(super::proofs(&cuts), [false, true, true, true]);
        let mut flange = listed.clone();
        flange[0].kind = crate::features::Kind::Function(Some("JMBaseTabFunction".to_owned()));
        flange[1].kind =
            crate::features::Kind::Function(Some("JMContourFlangeFunction".to_owned()));
        assert_eq!(super::proofs(&flange), [false, true, true, true]);
        let mut joins = listed.clone();
        joins[2].kind = joins[1].kind.clone();
        assert_eq!(super::proofs(&joins), [false, true, false, true]);
        let mut cut_between = listed.clone();
        cut_between.swap(1, 2);
        assert_eq!(super::proofs(&cut_between), [false, true, true, true]);
        cut_between[3].kind = cut_between[2].kind.clone();
        assert_eq!(super::proofs(&cut_between), [false, true, true, false]);
        let mut cut_first = listed;
        cut_first.swap(0, 2);
        assert_eq!(super::proofs(&cut_first), [false; 4]);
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
        assert_eq!(super::proofs(&listed), [false, true, true]);
    }

    #[test]
    fn a_construction_keeps_the_design_body_count() {
        use crate::features::{Kind, Listed};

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
        assert_eq!(super::proofs(&listed), [false, true, true, true]);
        for name in [Some("JMMysteryFunction"), None] {
            listed[1].kind = construction(name);
            assert_eq!(super::proofs(&listed), [false, true, true, true]);
        }
        assert!(!super::can_change_body(&listed[1..2]));
    }
}
