// SPDX-License-Identifier: Apache-2.0
//! Targets proved from body entries, body records and ordered feature effects.

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{Boolean, Targets};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::body_records::{CopiedBody, DesignBody};
use crate::construction_features::{EXTRUDE_FUNCTION, INTERSECTION_FUNCTION};
use crate::features::part_copy::FUNCTION as PART_COPY_FUNCTION;
use crate::features::{feature_id, Kind, Listed};
use crate::loss::SolidEdgeLossCode;

pub(crate) mod unrecorded;

/// State the target of each Boolean feature and hole of a document that has one
/// design body in its final state. `record` is the body record of that body.
pub(crate) fn project(
    listed: &[Listed],
    record: Option<&DesignBody>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let proved = proofs(listed);
    let record = record.filter(|record| holds_one_body(listed, record));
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
             assumes that no earlier pattern, protrusion or part copy made a second body at their \
             position"
        )));
    }
}

/// The target slot of a hole or of an operation that combines with bodies.
fn targets_of(operation: &mut FeatureOperation) -> Option<&mut Option<Targets>> {
    let output = match operation {
        FeatureOperation::Extrude(op) => &mut op.output,
        FeatureOperation::Revolve(op) => &mut op.output,
        FeatureOperation::Sweep(op) => &mut op.output,
        FeatureOperation::HelicalSweep(op) => &mut op.output,
        FeatureOperation::Loft(op) => &mut op.output,
        FeatureOperation::Hole(op) => return Some(&mut op.targets),
        _ => return None,
    };
    match &mut output.boolean {
        Some(Boolean::Apply { targets, .. }) => Some(targets),
        _ => None,
    }
}

/// Whether the body of `record` comes from the first feature that can change a
/// body, and no other listed feature has an unread effect on bodies.
fn holds_one_body(listed: &[Listed], record: &DesignBody) -> bool {
    effects_after_first(listed).is_some_and(|(first, effects)| {
        record.creator == Some(listed[first].object)
            && effects
                .iter()
                .skip(first + 1)
                .all(|effect| *effect != BodyEffect::Unknown)
    })
}

/// The position of the feature that starts the first body, and the effect of
/// each listed feature. `None` where the first feature that can change a body
/// does not start one. The number of bodies that a part copy makes is not read,
/// so its effect stays unknown.
fn effects_after_first(listed: &[Listed]) -> Option<(usize, Vec<BodyEffect>)> {
    let mut effects = listed.iter().map(effect).collect::<Vec<_>>();
    let first = effects
        .iter()
        .position(|effect| *effect != BodyEffect::None)
        .filter(|index| starts_body(&listed[*index]))?;
    if creates_body(&listed[first]) {
        effects[first] = BodyEffect::First;
    }
    Some((first, effects))
}

/// Whether each listed feature has the sole design body as its input. The
/// first feature that can change a body starts that body. Only the final state
/// bounds the steps after a part copy.
fn proofs(listed: &[Listed]) -> Vec<bool> {
    effects_after_first(listed).map_or_else(
        || vec![false; listed.len()],
        |(_, effects)| single_body_before(&effects, Some(1)),
    )
}

/// Whether the records prove that no feature after the part copy at `index`
/// changed the body `made` of that copy. The record must list no other feature
/// that is not suppressed, and each later feature that can change a body must
/// be proved to have made or changed another body.
pub(crate) fn copy_is_unchanged(
    listed: &[Listed],
    index: usize,
    made: &CopiedBody,
    bodies: &[DesignBody],
) -> bool {
    let lists_no_other = made.features.iter().all(|&object| {
        object == made.copy
            || listed
                .iter()
                .any(|entry| entry.object == object && entry.suppressed == Some(true))
    });
    lists_no_other
        && listed
            .iter()
            .skip(index + 1)
            .all(|entry| effect(entry) == BodyEffect::None || works_elsewhere(entry, bodies))
}

/// Whether the body records state the body that `entry` made or changed. A part
/// copy makes its own body. The lists hold protrusions, base features,
/// cutouts, holes, rounds and chamfers (§12.3), so that one of these that
/// another record lists did not change the body of a record that omits it.
fn works_elsewhere(entry: &Listed, bodies: &[DesignBody]) -> bool {
    if entry.suppressed != Some(false) {
        return false;
    }
    let Kind::Function(Some(name)) = &entry.kind else {
        return false;
    };
    if name == PART_COPY_FUNCTION {
        return bodies.iter().any(|body| body.creator == Some(entry.object));
    }
    let listed_kind = creates_body(entry)
        || matches!(
            name.as_str(),
            "JMCutoutFunction"
                | "JMRevolvedCutoutFunction"
                | crate::features::SHEET_CUTOUT_FUNCTION
                | "JMHoleFunction"
                | "JMRoundFunction"
                | "JMChamferFunction"
        );
    listed_kind
        && bodies
            .iter()
            .any(|body| body.features.contains(&entry.object))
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
        // A construction surface or curve is not a design body.
        Kind::Construction(Some(name))
            if matches!(name.as_str(), EXTRUDE_FUNCTION | INTERSECTION_FUNCTION) =>
        {
            BodyEffect::None
        }
        Kind::Other(class)
            if matches!(class.as_str(), "CLSID_JProfile" | "ReferencePlaneObject") =>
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
            | crate::features::SHEET_CUTOUT_FUNCTION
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

    use crate::body_records::{CopiedBody, DesignBody};
    use crate::features::{Kind, Listed};

    const COPY: &str = "JMPartCopyFunction";
    const JOIN: &str = "JMProtrusionFunction";
    const CUT: &str = "JMCutoutFunction";
    const HOLE: &str = "JMHoleFunction";

    /// Listed functions with their positions as objects. An empty name is a
    /// group.
    fn functions(names: &[&str], suppressed: &[u32]) -> Vec<Listed> {
        (0_u32..)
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
            .collect()
    }

    fn record(creator: u32, features: &[u32]) -> DesignBody {
        DesignBody {
            creator: Some(creator),
            features: features.iter().copied().collect(),
        }
    }

    #[test]
    fn a_part_copy_proves_only_the_steps_that_keep_the_count_to_the_final_state() {
        for (names, suppressed, proved) in [
            ([COPY, CUT, CUT, HOLE], &[][..], [false, true, true, true]),
            (
                [COPY, CUT, JOIN, HOLE],
                &[][..],
                [false, false, false, true],
            ),
            ([JOIN, CUT, COPY, HOLE], &[][..], [false, true, true, true]),
            ([COPY, CUT, CUT, HOLE], &[0][..], [false; 4]),
        ] {
            assert_eq!(super::proofs(&functions(&names, suppressed)), proved);
        }
        assert_eq!(
            super::proofs(&functions(&[COPY, COPY, CUT], &[])),
            [false, false, true]
        );
    }

    #[test]
    fn a_part_copy_that_the_record_names_holds_one_body() {
        for (names, creator, suppressed, held) in [
            (&[COPY, CUT, HOLE][..], 0, &[][..], true),
            (&[COPY, CUT, HOLE][..], 1, &[][..], false),
            (&[COPY, CUT, JOIN, CUT][..], 0, &[][..], true),
            (&[COPY, CUT, "", JOIN][..], 0, &[][..], true),
            (&[COPY, COPY, CUT][..], 0, &[][..], false),
            (&[COPY, COPY, CUT][..], 0, &[1][..], true),
            (&[JOIN, COPY, CUT][..], 0, &[][..], false),
            (&[COPY, CUT, HOLE][..], 0, &[0][..], false),
        ] {
            let record = record(creator, &[creator]);
            assert_eq!(
                super::holds_one_body(&functions(names, suppressed), &record),
                held
            );
        }
    }

    #[test]
    fn a_copied_body_is_unchanged_where_each_later_feature_works_elsewhere() {
        const THIN_WALL: &str = "JMThinwallAssocFunctionNew";
        // The parts hold a protrusion, the copy and one last feature. `list` is
        // the record of the copied body, and `other` the record of another body.
        let unchanged = |last: &str, suppressed: &[u32], list: &[u32], other: DesignBody| {
            let made = CopiedBody {
                body: 1,
                copy: 1,
                features: list.iter().copied().collect(),
            };
            let listed = functions(&[JOIN, COPY, last], suppressed);
            super::copy_is_unchanged(&listed, 1, &made, &[record(1, list), other])
        };
        assert!(unchanged(CUT, &[], &[1], record(0, &[0, 2])));
        // No record lists the cut, or the record of the copy does.
        assert!(!unchanged(CUT, &[], &[1], record(0, &[0])));
        assert!(!unchanged(CUT, &[], &[1, 2], record(0, &[0])));
        assert!(unchanged(CUT, &[2], &[1, 2], record(0, &[0])));
        // The lists are not known to hold a thin wall or a group.
        assert!(!unchanged(THIN_WALL, &[], &[1], record(0, &[0, 2])));
        assert!(!unchanged("", &[], &[1], record(0, &[0, 2])));
        // A later part copy makes the body whose record names it.
        assert!(unchanged(COPY, &[], &[1], record(2, &[2])));
        assert!(!unchanged(COPY, &[], &[1], record(0, &[0, 2])));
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
        assert_eq!(super::proofs(&listed), [false, false, false, true]);
    }
}
