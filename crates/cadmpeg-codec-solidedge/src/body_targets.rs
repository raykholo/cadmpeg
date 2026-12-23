// SPDX-License-Identifier: Apache-2.0
//! Targets proved from body entries and ordered feature effects.

use cadmpeg_core::body_count::{single_body_before, BodyEffect};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::Targets;
use cadmpeg_ir::document::CadIr;

use crate::features::{feature_id, Kind, Listed};

/// State the target of each Boolean feature and hole of a document that has one
/// design body in its final state. After an active construction the state also
/// holds a construction body, so that all bodies are not the target.
pub(crate) fn project(listed: &[Listed], ir: &mut CadIr) {
    let proved = proofs(listed);
    let constructed = crate::construction_features::active(listed).next();
    for (entry, single) in listed.iter().zip(proved) {
        if constructed.is_some_and(|first| first.object == entry.object) {
            break;
        }
        if !single || entry.suppressed.is_none() {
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
        let output = match &mut feature.definition.operation {
            FeatureOperation::Extrude(op) => &mut op.output,
            FeatureOperation::Revolve(op) => &mut op.output,
            FeatureOperation::Sweep(op) => &mut op.output,
            FeatureOperation::HelicalSweep(op) => &mut op.output,
            FeatureOperation::Loft(op) => &mut op.output,
            FeatureOperation::Hole(op) => {
                op.targets = Some(Targets::All);
                continue;
            }
            _ => continue,
        };
        if let Some(cadmpeg_ir::design::options::Boolean::Apply { targets, .. }) =
            &mut output.boolean
        {
            *targets = Some(Targets::All);
        }
    }
}

/// Whether each listed feature has the sole design body as its input. The
/// first feature that can change a body creates that body.
fn proofs(listed: &[Listed]) -> Vec<bool> {
    let Some(first) = listed
        .iter()
        .position(|entry| effect(entry) != BodyEffect::None)
        .filter(|index| creates_body(&listed[*index]))
    else {
        return vec![false; listed.len()];
    };
    let mut effects = listed.iter().map(effect).collect::<Vec<_>>();
    effects[first] = BodyEffect::First;
    single_body_before(&effects, Some(1))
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

fn effect(entry: &Listed) -> BodyEffect {
    if entry.suppressed == Some(true) {
        return BodyEffect::None;
    }
    if entry.suppressed.is_none() && matches!(entry.kind, Kind::Function(_) | Kind::Group) {
        return BodyEffect::Unknown;
    }
    match &entry.kind {
        // The counted bodies are design bodies; a construction object makes a
        // construction body.
        Kind::Folder(_) | Kind::Construction(_) => BodyEffect::None,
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
        listed[1].suppressed = None;
        assert_eq!(super::proofs(&listed), [false, true, true, true]);
    }
}
