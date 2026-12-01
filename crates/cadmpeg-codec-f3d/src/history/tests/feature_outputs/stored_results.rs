// SPDX-License-Identifier: Apache-2.0

use super::{history_in_source, native_base_feature};
use crate::loss::F3dLossCode;
use crate::test_support::producers::bind_feature_outputs;
use cadmpeg_ir::features::selections::{BodySelection, DistinctMembers};
use cadmpeg_ir::features::{FeatureDefinition, FeatureOperation};

#[test]
fn feature_outputs_keep_complete_stored_body_selection() {
    for bound in [false, true] {
        let (mut feature, scope, _, body) = native_base_feature();
        if bound {
            feature
                .evaluation
                .set_definition(FeatureDefinition::Operation(
                    FeatureOperation::BaseFeature {
                        bodies: BodySelection::Resolved {
                            bodies: DistinctMembers::try_from(vec![body.id.clone()]).unwrap(),
                            native: scope.id.clone(),
                        },
                    },
                ));
        }
        let losses = bind_feature_outputs(
            std::slice::from_mut(&mut feature),
            std::slice::from_ref(&scope),
            &mut [history_in_source("selected.smbh", &[1, 2])],
            std::slice::from_ref(&body),
            &Default::default(),
            Some("BREP.selected.smbh"),
        )
        .unwrap()
        .losses;
        assert_eq!(feature.evaluation.outputs().as_slice(), [body.id]);
        assert_eq!(
            losses
                .iter()
                .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
                .count(),
            usize::from(!bound)
        );
        let stored = crate::history::stored_bodies::losses(&[feature], &[scope]);
        assert_eq!(stored.len(), 1);
        assert_eq!(
            stored[0].code,
            if bound {
                F3dLossCode::FeatureStoredBodiesRecipeAbsent.kind()
            } else {
                F3dLossCode::FeatureStoredBodiesUnbound.kind()
            }
        );
    }
}

#[test]
fn feature_outputs_keep_the_copies_of_a_base_feature_copy() {
    use crate::records::feature::scope::DesignFeatureKind;
    for kind in [DesignFeatureKind::BaseFeature, DesignFeatureKind::Move] {
        let (mut feature, base_scope, history, body) = native_base_feature();
        let mut scope = crate::records::feature::scope::DesignParameterScope::empty(
            &base_scope.id,
            kind.clone(),
            1,
        );
        scope
            .try_edit(|draft| {
                draft.history_state_id = base_scope.history_state_id();
                draft.previous_history_state_id = base_scope.previous_history_state_id();
                draft.layout_fixture_tail();
            })
            .unwrap();
        let copy = cadmpeg_ir::ids::BodyId::mint("test:model:body#9").unwrap();
        feature
            .evaluation
            .set_definition(FeatureDefinition::Operation(FeatureOperation::MoveBody {
                bodies: BodySelection::Resolved {
                    bodies: DistinctMembers::try_from(vec![body.id.clone()]).unwrap(),
                    native: scope.id.clone(),
                },
                translation: cadmpeg_ir::features::geometry::FiniteVector3::new(
                    cadmpeg_ir::math::Vector3::new(0.0, 0.0, 0.0),
                )
                .unwrap(),
                rotation: None,
                copies: 1,
            }));
        feature
            .evaluation
            .set_outputs(DistinctMembers::try_from(vec![copy.clone()]).unwrap());
        bind_feature_outputs(
            std::slice::from_mut(&mut feature),
            std::slice::from_ref(&scope),
            &mut [history],
            std::slice::from_ref(&body),
            &Default::default(),
            None,
        )
        .unwrap();
        let expected = if kind == DesignFeatureKind::BaseFeature {
            copy
        } else {
            body.id
        };
        assert_eq!(
            feature.evaluation.outputs().as_slice(),
            [expected],
            "{kind:?}"
        );
    }
}

#[test]
fn feature_outputs_keep_the_copies_that_a_paste_into_another_component_inserts() {
    let (mut feature, scope, _, body) = native_base_feature();
    let copy = cadmpeg_ir::ids::BodyId::mint("test:model:body#9").unwrap();
    feature
        .evaluation
        .set_definition(FeatureDefinition::Operation(
            FeatureOperation::InsertBodies {
                bodies: cadmpeg_ir::features::selections::InsertedBodies::Resolved {
                    native: scope.id.clone(),
                },
            },
        ));
    feature
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![copy.clone()]).unwrap());
    // Slot 2 of the chain has no active body, so a re-derived output set
    // would be partial and charged.
    let losses = bind_feature_outputs(
        std::slice::from_mut(&mut feature),
        std::slice::from_ref(&scope),
        &mut [history_in_source("selected.smbh", &[1, 2])],
        std::slice::from_ref(&body),
        &Default::default(),
        Some("BREP.selected.smbh"),
    )
    .unwrap()
    .losses;
    assert_eq!(feature.evaluation.outputs().as_slice(), [copy]);
    assert!(losses
        .iter()
        .all(|loss| loss.code != F3dLossCode::FeatureOutputBodyUnbound.kind()));
}

/// A history of the blob `selected.smbh` that inserts bodies 1 and 2 at state
/// 1, and deletes body 2 at a later state when `delete_later` holds.
fn pattern_history(delete_later: bool) -> crate::history_records::AsmHistory {
    use super::{bodies_topology, state};
    let stream = "f3d:asset/Breps.BlobParts/BREP.selected.smbh";
    let id = format!("{stream}:asm-history#1");
    let mut states = Vec::new();
    if delete_later {
        states.push(state(2, 2, Some(1), bodies_topology(&[1])));
    }
    states.push(state(1, 1, Some(0), bodies_topology(&[1, 2])));
    states.push(state(0, 0, None, bodies_topology(&[])));
    for (state, _, _) in &mut states {
        state.id = format!("{stream}:asm-delta-state#{}", state.state_id);
        state.parent = id.clone();
    }
    crate::test_support::history::history(id, 0, None, false, states)
}

fn body_pattern_feature() -> (
    cadmpeg_ir::features::Feature,
    crate::records::feature::scope::DesignParameterScope,
    cadmpeg_ir::topology::Body,
) {
    use cadmpeg_ir::features::patterns::{PatternKind, PatternSeed};
    let (mut feature, scope, _, body) = native_base_feature();
    feature
        .evaluation
        .set_definition(FeatureDefinition::Operation(FeatureOperation::Pattern {
            seeds: vec![PatternSeed::Bodies(BodySelection::Native(
                "test:group#1".into(),
            ))],
            pattern: PatternKind::UNRESOLVED_LINEAR,
        }));
    (feature, scope, body)
}

#[test]
fn a_body_pattern_leaves_out_an_inserted_body_that_the_body_map_does_not_select() {
    let (mut feature, scope, body) = body_pattern_feature();
    let losses = bind_feature_outputs(
        std::slice::from_mut(&mut feature),
        std::slice::from_ref(&scope),
        &mut [pattern_history(false)],
        std::slice::from_ref(&body),
        &Default::default(),
        Some("BREP.selected.smbh"),
    )
    .unwrap()
    .losses;
    assert_eq!(feature.evaluation.outputs().as_slice(), [body.id]);
    assert!(losses
        .iter()
        .all(|loss| loss.code != F3dLossCode::FeatureOutputBodyUnbound.kind()));
    assert_eq!(
        feature
            .source_properties
            .get(&cadmpeg_core::nonblank_literal!("history_only_bodies"))
            .map(String::as_str),
        Some("2")
    );
}

#[test]
fn a_body_pattern_charges_an_unselected_body_that_a_later_state_deletes() {
    let (mut feature, scope, body) = body_pattern_feature();
    let losses = bind_feature_outputs(
        std::slice::from_mut(&mut feature),
        std::slice::from_ref(&scope),
        &mut [pattern_history(true)],
        std::slice::from_ref(&body),
        &Default::default(),
        Some("BREP.selected.smbh"),
    )
    .unwrap()
    .losses;
    assert_eq!(
        losses
            .iter()
            .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
            .count(),
        1
    );
    assert!(!feature
        .source_properties
        .contains_key(&cadmpeg_core::nonblank_literal!("history_only_bodies")));
}

#[test]
fn a_loft_leaves_out_an_inserted_body_that_the_body_map_does_not_select() {
    use cadmpeg_ir::features::operation_settings::BooleanOp;
    use cadmpeg_ir::features::LoftGuidance;
    for deleted_later in [false, true] {
        let (mut feature, scope, _, body) = native_base_feature();
        feature
            .evaluation
            .set_definition(FeatureDefinition::Operation(FeatureOperation::Loft {
                sections: Vec::new(),
                guidance: LoftGuidance::Guides(Vec::new()),
                op: BooleanOp::NewBody,
                closed: false,
                solid: true,
                ruled: false,
                linearize: false,
                max_degree: None,
                allow_multi_profile_faces: None,
            }));
        let losses = bind_feature_outputs(
            std::slice::from_mut(&mut feature),
            std::slice::from_ref(&scope),
            &mut [pattern_history(deleted_later)],
            std::slice::from_ref(&body),
            &Default::default(),
            Some("BREP.selected.smbh"),
        )
        .unwrap()
        .losses;
        let unbound = losses
            .iter()
            .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
            .count();
        assert_eq!(unbound, usize::from(deleted_later));
        assert_eq!(
            feature
                .source_properties
                .contains_key(&cadmpeg_core::nonblank_literal!("history_only_bodies")),
            !deleted_later
        );
    }
}

/// The records of a scope decide its outputs: the arena has no feature here.
#[test]
fn outputs_follow_the_records_of_a_scope() {
    let (_, scope, _, body) = native_base_feature();
    for stated in [false, true] {
        let bound = crate::history::feature_outputs::bind_feature_outputs(
            &mut [],
            &[crate::design::stored_results::Producer {
                scope: &scope,
                id: crate::ids::neutral_feature_id(&scope),
                group: None,
                results: stated.then(|| vec![body.id.clone()]),
            }],
            std::slice::from_ref(&scope),
            &mut [history_in_source("selected.smbh", &[1])],
            std::slice::from_ref(&body),
            &Default::default(),
            Some("BREP.selected.smbh"),
        )
        .unwrap();
        let expected = (!stated).then(|| (scope.id.clone(), vec![body.id.clone()]));
        assert_eq!(bound.bodies, expected.into_iter().collect());
    }
}
