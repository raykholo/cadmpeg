// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::ops::sketch::{Derivation, DerivationMode, EntityDefinition, EntityForm};
use cadmpeg_ir::design::selection::{PickTarget, Picks};

use super::super::Incidence;
use super::*;
use crate::records::sketch_geometry::SketchDerivation;

/// A derivation record of flag `projected` and kind word `kind` that made
/// the records `results`.
fn derivation(projected: bool, kind: u32, results: &[u32]) -> SketchDerivation {
    SketchDerivation {
        id: format!("{STREAM}:sketch-derivation#100"),
        record_index: 100,
        byte_offset: 100,
        version: 4,
        projected,
        kind,
        sketch_reference: 20,
        source_reference: 101,
        results: results.iter().copied().map(Some).collect(),
    }
}

/// The model's sketch with the line, the circle, and the point `p0` stored
/// as the curve records 10 and 11 and the point record 1, restated with the
/// derivations `derivations`.
fn derived(derivations: &[SketchDerivation]) -> (super::super::Sketches, Vec<LossNote>) {
    let mut model = model();
    for (entity, record) in model
        .entities
        .iter_mut()
        .zip(["point#1", "point#2", "curve#10", "curve#11"])
    {
        *entity = recorded(entity.clone(), record);
    }
    let records = [("point", 1), ("point", 2), ("curve", 10), ("curve", 11)]
        .map(|(kind, index)| (format!("{STREAM}:sketch-{kind}#{index}"), index));
    let mut incidence = Incidence::default();
    let mut losses = Vec::new();
    incidence.derive(
        derivations,
        records.iter().map(|(id, index)| (id.as_str(), *index)),
        &mut losses,
    );
    let (out, restated_losses) = restated(&model, &incidence);
    losses.extend(restated_losses);
    (out, losses)
}

fn derivation_of<'a>(out: &'a super::super::Sketches, key: &str) -> Option<&'a Derivation> {
    let entity = out
        .entities
        .iter()
        .find(|candidate| candidate.id.as_str() == entity(key))
        .unwrap();
    match &entity.definition {
        EntityDefinition::Defined { form, solved } => {
            assert!(solved.is_some(), "a derived entity keeps its solved curve");
            match &**form {
                EntityForm::Derived(derivation) => Some(derivation),
                _ => None,
            }
        }
        EntityDefinition::Free(_) => None,
    }
}

#[test]
fn the_results_of_a_projection_are_numbered_pieces_of_one_native_source() {
    let (out, losses) = derived(&[derivation(true, 1, &[11, 10])]);
    let circle = derivation_of(&out, "circle").expect("the circle is derived");
    let line = derivation_of(&out, "line").expect("the line is derived");
    assert_eq!(circle.mode, DerivationMode::Project);
    assert_eq!((circle.piece, line.piece), (Some(0), Some(1)));
    assert_eq!(circle.source, line.source);
    assert_eq!(circle.link, None);
    assert_eq!(circle.source.at, Anchor::Input);
    let Picks::Named(picks) = &circle.source.picks else {
        panic!("a named source: {:?}", circle.source);
    };
    let [pick] = picks.as_slice() else {
        panic!("one pick: {picks:?}");
    };
    assert_eq!(pick.target, PickTarget::Native { within: None });
    assert_eq!(
        pick.native.as_ref().map(|name| &name.value),
        Some(&NativeNameValue::Integers(vec![101]))
    );
    assert!(derivation_of(&out, "p0").is_none());
    assert!(names(
        &losses,
        F3dLossCode::DesignSketchDerivationSourceNative,
        &format!("2 derived entities of sketch {SKETCH}")
    ));
    assert!(!losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::DesignSketchDerivationModeNative.kind()));
}

#[test]
fn the_flag_and_kind_word_state_the_mode_of_a_single_result() {
    for (projected, kind, mode) in [
        (false, 1, DerivationMode::Include),
        (false, 2, DerivationMode::Include),
        (true, 3, DerivationMode::Project),
        (true, 2, DerivationMode::Intersect),
    ] {
        let (out, losses) = derived(&[derivation(projected, kind, &[1])]);
        let point = derivation_of(&out, "p0").expect("the point is derived");
        assert_eq!(point.mode, mode, "flag {projected} kind {kind}");
        assert_eq!(point.piece, None);
        assert!(!losses
            .iter()
            .any(|loss| loss.code == F3dLossCode::DesignSketchDerivationModeNative.kind()));
    }
}

#[test]
fn a_whole_body_projection_states_its_native_kind() {
    let (out, losses) = derived(&[derivation(true, 4, &[10])]);
    let line = derivation_of(&out, "line").expect("the line is derived");
    assert_eq!(
        line.mode,
        DerivationMode::Native(cadmpeg_core::nonblank_literal!("f3d:project_body"))
    );
    assert!(names(
        &losses,
        F3dLossCode::DesignSketchDerivationModeNative,
        &entity("line")
    ));
}

#[test]
fn a_result_that_names_no_decoded_record_is_charged_and_the_others_derive() {
    let (out, losses) = derived(&[derivation(true, 3, &[10, 12])]);
    assert_eq!(
        derivation_of(&out, "line").map(|line| line.piece),
        Some(Some(0))
    );
    assert!(derivation_of(&out, "circle").is_none());
    assert!(names(
        &losses,
        F3dLossCode::SketchDerivationUndecoded,
        "first record 100 result 12"
    ));
}

#[test]
fn an_entry_that_names_no_result_takes_no_piece() {
    let mut record = derivation(true, 1, &[11]);
    record.results = vec![None, Some(11), None, Some(10)];
    let (out, losses) = derived(&[record]);
    let circle = derivation_of(&out, "circle").expect("the circle is derived");
    let line = derivation_of(&out, "line").expect("the line is derived");
    assert_eq!((circle.piece, line.piece), (Some(0), Some(1)));
    assert!(!losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::SketchDerivationUndecoded.kind()));
}

#[test]
fn binding_derivation_sources_keeps_the_anchor_pieces_and_solved_curves() {
    let (mut out, _) = derived(&[derivation(true, 1, &[11, 10])]);
    let before = out.entities.clone();
    let source = super::super::super::read::record(202_u32);
    let updates = out.entities.iter().enumerate().filter_map(|(index, entity)| {
        matches!(&entity.definition, EntityDefinition::Defined { form, .. } if matches!(form.as_ref(), EntityForm::Derived(_)))
            .then_some((index, source.clone()))
    }).collect();
    super::super::bind_derivation_sources(&mut out, updates);
    for (old, new) in before.iter().zip(&out.entities) {
        if let (
            EntityDefinition::Defined {
                form: old_form,
                solved: old_solved,
            },
            EntityDefinition::Defined {
                form: new_form,
                solved: new_solved,
            },
        ) = (&old.definition, &new.definition)
        {
            if let (EntityForm::Derived(old), EntityForm::Derived(new)) =
                (old_form.as_ref(), new_form.as_ref())
            {
                assert_eq!(old_solved, new_solved);
                assert_eq!(old.mode, new.mode);
                assert_eq!(old.piece, new.piece);
                assert_eq!(old.source.at, new.source.at);
                assert_eq!(new.source.picks, source.picks);
            }
        }
    }
}

#[test]
fn unresolved_source_loss_remains_until_each_native_pick_resolves() {
    use cadmpeg_ir::design::refs::EntityRef;
    use cadmpeg_ir::design::selection::Members;
    use cadmpeg_ir::ids::EdgeId;

    let (out, mut losses) = derived(&[derivation(true, 1, &[11, 10])]);
    let mut ir = cadmpeg_ir::CadIr::empty();
    ir.design.sketch_entities = out.entities;
    super::super::charge_derivation_sources(&ir, &mut losses);
    assert_eq!(
        losses
            .iter()
            .filter(|loss| loss.code == F3dLossCode::DesignSketchDerivationSourceNative.kind())
            .count(),
        1
    );
    for entity in &mut ir.design.sketch_entities {
        let EntityDefinition::Defined { form, .. } = &mut entity.definition else {
            continue;
        };
        let EntityForm::Derived(derivation) = form.as_mut() else {
            continue;
        };
        let Picks::Named(members) = &mut derivation.source.picks else {
            panic!("named picks");
        };
        let mut picks = members.as_slice().to_vec();
        picks[0].resolved = Some(vec![EntityRef::Edge(
            EdgeId::mint("f3d:brep:entity#20").unwrap(),
        )]);
        *members = Members::new(picks).unwrap();
    }
    super::super::charge_derivation_sources(&ir, &mut losses);
    assert!(!losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::DesignSketchDerivationSourceNative.kind()));
}
