// SPDX-License-Identifier: Apache-2.0

use super::{bodies_topology, history_in_source, native_base_feature, state};
use crate::loss::F3dLossCode;
use crate::records::bodies::DesignBodyBinding;
use crate::test_support::producers::{bind_feature_outputs, Made};
use cadmpeg_asm::brep::records::BodyNativeKey;

/// The messages of the unbound output slots when the one Base Feature, which
/// touches the body slots 1 and 2, is bound.
fn unbound_messages(
    later: Option<&[i64]>,
    bodies: &[cadmpeg_ir::topology::Body],
    (keys, bindings): (&[BodyNativeKey], &[DesignBodyBinding]),
) -> Vec<String> {
    let (_, scope, _, body) = native_base_feature();
    let history = match later {
        Some(later) => history_with_later_state(later),
        None => history_in_source("selected.smbh", &[1, 2]),
    };
    let bound = crate::history::feature_outputs::bind_source_outputs(
        &[crate::design::stored_results::Producer {
            scope: &scope,
            id: crate::record_ids::neutral_feature_id(&scope),
            history_bindings: None,
            group: None,
            results: None,
        }],
        &mut [history],
        bodies,
        &Default::default(),
        Some("BREP.selected.smbh"),
        (keys, bindings),
    )
    .unwrap();
    assert_eq!(bound.bodies.get(&scope.id), Some(&vec![body.id]));
    bound
        .losses
        .into_iter()
        .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
        .map(|loss| loss.message)
        .collect()
}

/// `history_in_source` with the body slots 1 and 2, and one later state that
/// holds the body slots `later`.
fn history_with_later_state(later: &[i64]) -> crate::history_records::AsmHistory {
    let stream = "f3d:asset/Breps.BlobParts/BREP.selected.smbh";
    let id = format!("{stream}:asm-history#1");
    let mut states = vec![
        state(2, 2, Some(1), bodies_topology(later)),
        state(1, 1, Some(0), bodies_topology(&[1, 2])),
        state(0, 0, None, bodies_topology(&[])),
    ];
    for (state, _, _) in &mut states {
        state.id = format!("{stream}:asm-delta-state#{}", state.state_id);
        state.parent = id.clone();
    }
    crate::test_support::history::history(id, 0, None, false, states)
}

#[test]
fn a_slot_that_a_later_state_deletes_is_not_charged() {
    let (_, _, _, body) = native_base_feature();
    let bodies = [body];
    assert_eq!(
        unbound_messages(Some(&[1]), &bodies, (&[], &[])),
        Vec::<String>::new()
    );
    // A later state that keeps the slot removes nothing.
    assert_eq!(
        unbound_messages(Some(&[1, 2]), &bodies, (&[], &[])).len(),
        1
    );
}

#[test]
fn a_slot_of_a_history_only_body_map_pair_is_not_charged() {
    let (_, _, _, body) = native_base_feature();
    let binding: DesignBodyBinding =
        cadmpeg_core::serde_erase::json::from_value(cadmpeg_core::json!({
            "id": "f3d:Design/BulkStream.dat:design-body-binding#0",
            "stream": "Design/BulkStream.dat", "pair_count": 1, "pair_ordinal": 0,
            "asm_body_key": 42, "asm_body_key_offset": 0,
            "entity_suffix": 20, "entity_suffix_offset": 8,
            "blob_name": "BREP.selected.smbh", "blob_name_offset": 16, "history_only": true
        }))
        .unwrap();
    let keys = [BodyNativeKey {
        record_index: 2,
        source_namespace: cadmpeg_asm::brep::records::identity::NativeRecordNamespace::new(
            crate::ids::ID_FORMAT,
        ),
        body: cadmpeg_ir::ids::BodyId::mint("f3d:brep/selected.smbh/brep:entity#2").unwrap(),
        body_ordinal: 0,
        source_brep: Some("BREP.selected.smbh".into()),
        asm_body_key: Some(42),
    }];
    assert_eq!(
        unbound_messages(None, &[body], (&keys, &[binding])),
        Vec::<String>::new()
    );
}

#[test]
fn each_unbound_slot_states_its_case() {
    let (_, scope, _, body) = native_base_feature();
    let id = crate::record_ids::neutral_feature_id(&scope);
    let message = |reason: &str| {
        vec![format!(
            "{id} has 1 affected body slot(s) without a unique active body in its BREP namespace: 1 {reason}."
        )]
    };
    let at_slot_two = |id: &str| {
        let mut other = body.clone();
        other.id = cadmpeg_ir::ids::BodyId::mint(id).unwrap();
        other
    };
    assert_eq!(
        unbound_messages(None, std::slice::from_ref(&body), (&[], &[])),
        message("that no current body has and no decoded record removes")
    );
    let foreign = [
        body.clone(),
        at_slot_two("f3d:brep/other.smbh/brep:entity#2"),
    ];
    assert_eq!(
        unbound_messages(None, &foreign, (&[], &[])),
        message("that only current bodies of another BREP source have")
    );
    let several = [
        body.clone(),
        at_slot_two("f3d:brep:entity#2"),
        at_slot_two("f3d:brep/selected.smbh/brep:entity#2"),
    ];
    assert_eq!(
        unbound_messages(None, &several, (&[], &[])),
        message("with no unique result body among its current bodies")
    );
}

#[test]
fn feature_outputs_keep_complete_stored_body_selection() {
    for bound in [false, true] {
        let (mut feature, scope, _, body) = native_base_feature();
        if bound {
            feature.made = Made::Stored(vec![body.id.clone()]);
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
        assert_eq!(feature.outputs.as_slice(), [body.id]);
        assert_eq!(
            losses
                .iter()
                .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
                .count(),
            usize::from(!bound)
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
        feature.made = Made::Moved;
        feature.outputs = vec![copy.clone()];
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
        assert_eq!(feature.outputs.as_slice(), [expected], "{kind:?}");
    }
}

#[test]
fn feature_outputs_keep_the_copies_that_a_paste_into_another_component_inserts() {
    let (mut feature, scope, _, body) = native_base_feature();
    let copy = cadmpeg_ir::ids::BodyId::mint("test:model:body#9").unwrap();
    feature.made = Made::Inserted;
    feature.outputs = vec![copy.clone()];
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
    assert_eq!(feature.outputs.as_slice(), [copy]);
    assert!(losses
        .iter()
        .all(|loss| loss.code != F3dLossCode::FeatureOutputBodyUnbound.kind()));
}

/// The records of a scope decide its outputs: the arena has no feature here.
#[test]
fn outputs_follow_the_records_of_a_scope() {
    let (_, scope, _, body) = native_base_feature();
    for stated in [false, true] {
        let bound = crate::history::feature_outputs::bind_source_outputs(
            &[crate::design::stored_results::Producer {
                scope: &scope,
                id: crate::record_ids::neutral_feature_id(&scope),
                history_bindings: None,
                group: None,
                results: stated.then(|| vec![body.id.clone()]),
            }],
            &mut [history_in_source("selected.smbh", &[1])],
            std::slice::from_ref(&body),
            &Default::default(),
            Some("BREP.selected.smbh"),
            (&[], &[]),
        )
        .unwrap();
        let expected = (!stated).then(|| (scope.id.clone(), vec![body.id.clone()]));
        assert_eq!(bound.bodies, expected.into_iter().collect());
    }
}

#[test]
fn a_scope_that_changes_no_active_body_has_inactive_outputs() {
    let (_, scope, _, body) = native_base_feature();
    for (slots, active, inactive) in [
        (&[1][..], &[][..], true),
        (&[1][..], std::slice::from_ref(&body), false),
        (&[1, 2][..], std::slice::from_ref(&body), false),
        // No history holds the states of the scope.
        (&[][..], &[][..], false),
    ] {
        let mut histories = match slots {
            [] => Vec::new(),
            slots => vec![history_in_source("selected.smbh", slots)],
        };
        let bound = crate::history::feature_outputs::bind_source_outputs(
            &[crate::design::stored_results::Producer {
                scope: &scope,
                id: crate::record_ids::neutral_feature_id(&scope),
                history_bindings: None,
                group: None,
                results: None,
            }],
            &mut histories,
            active,
            &Default::default(),
            Some("BREP.selected.smbh"),
            (&[], &[]),
        )
        .unwrap();
        let expected = inactive.then(|| scope.id.clone());
        assert_eq!(
            bound.inactive,
            expected.into_iter().collect(),
            "{slots:?} {}",
            active.len()
        );
    }
}

#[test]
fn history_only_base_bindings_require_one_active_body_in_their_namespace() {
    let (_, scope, _, mut body) = native_base_feature();
    body.id = cadmpeg_ir::ids::BodyId::mint("f3d:brep/selected.smbh/brep:entity#1").unwrap();
    let binding: crate::records::bodies::DesignBodyBinding =
        cadmpeg_core::serde_erase::json::from_value(cadmpeg_core::json!({
            "id": "f3d:Design/BulkStream.dat:design-body-binding#0",
            "stream": "Design/BulkStream.dat", "pair_count": 1, "pair_ordinal": 0,
            "asm_body_key": 1, "asm_body_key_offset": 0, "entity_suffix": 20, "entity_suffix_offset": 8,
            "blob_name": "BREP.selected.smbh", "blob_name_offset": 16, "history_only": true
        }))
        .unwrap();
    let keys = [cadmpeg_asm::brep::records::BodyNativeKey {
        record_index: 1,
        source_namespace: cadmpeg_asm::brep::records::identity::NativeRecordNamespace::new(
            crate::ids::ID_FORMAT,
        ),
        body: body.id.clone(),
        body_ordinal: 0,
        source_brep: Some("BREP.selected.smbh".into()),
        asm_body_key: Some(42),
    }];
    for selector in [42, 0] {
        let mut binding = binding.clone();
        binding.asm_body_key = selector;
        for mode in 0..4 {
            let mut decoy = body.clone();
            decoy.id =
                cadmpeg_ir::ids::BodyId::mint("f3d:brep/selected.smbh/brep:entity#42").unwrap();
            let mut bodies = vec![body.clone(), decoy];
            if mode == 1 {
                bodies.clear();
            }
            if mode == 2 {
                let mut other = body.clone();
                other.id = cadmpeg_ir::ids::BodyId::mint("f3d:brep:entity#1").unwrap();
                bodies.push(other);
            }
            if mode == 3 {
                bodies[0].id =
                    cadmpeg_ir::ids::BodyId::mint("f3d:brep/other.smbh/brep:entity#1").unwrap();
            }
            let bound = crate::history::feature_outputs::bind_source_outputs(
                &[crate::design::stored_results::Producer {
                    scope: &scope,
                    id: crate::record_ids::neutral_feature_id(&scope),
                    group: None,
                    results: None,
                    history_bindings: Some(vec![&binding]),
                }],
                &mut [],
                &bodies,
                &Default::default(),
                Some("BREP.selected.smbh"),
                (&keys, &[]),
            )
            .unwrap();
            assert_eq!(
                bound.bodies.get(&scope.id),
                (mode == 0).then(|| vec![body.id.clone()]).as_ref()
            );
            assert_eq!(
                bound
                    .losses
                    .iter()
                    .filter(|loss| loss.code == F3dLossCode::FeatureOutputBodyUnbound.kind())
                    .count(),
                usize::from(mode != 0)
            );
        }
    }
}
