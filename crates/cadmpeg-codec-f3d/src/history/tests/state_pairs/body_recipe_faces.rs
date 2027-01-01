// SPDX-License-Identifier: Apache-2.0
//! Scope history binding through the faces of a scope's body recipes where
//! another history links the state pair without states between them.

use crate::history::scope_histories::bind_scope_histories;
use crate::history_records::{AsmDeltaState, AsmHistoricalTopology, AsmHistory};
use crate::loss::F3dLossCode;
use crate::records::bodies::{DesignBodyBinding, DesignBodyBindingWire};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::topology::body_recipe::{
    DesignBodyRecipeOperand, DesignBodyRecipeOperandDraft, DesignBodyRecipeReference,
    DesignOperandOwner,
};
use cadmpeg_ir::ids::FaceId;

const STREAM: &str = "f3d:Design/BulkStream.dat";

/// A history of the BREP blob `source` whose states are `chain`, oldest first.
fn history(source: &str, chain: &[i64]) -> AsmHistory {
    let id = format!("f3d:asset/Breps.BlobParts/BREP.{source}.smbh:asm-history#1");
    let state = |position: usize| {
        (
            AsmDeltaState {
                id: format!("{id}:asm-delta-state#{}", chain[position]),
                parent: id.clone(),
                byte_offset: 0,
                state_id: chain[position],
                version_flag: 1,
                state_flag: 0,
                previous_ref: None,
                next_ref: position.checked_sub(1).map(|earlier| chain[earlier]),
                node_index: chain[position],
                partner_ref: None,
                owner_ref: 0,
                bulletin_boards: Vec::new(),
                records: Vec::new(),
                transition: None,
            },
            Some(AsmHistoricalTopology::default()),
            Vec::new(),
        )
    };
    let states = (0..chain.len()).rev().map(state).collect();
    crate::test_support::history::history(id.clone(), 0, None, false, states)
}

/// An `Extrude` whose tail states the pair `4 -> 10`.
fn scope() -> DesignParameterScope {
    let mut scope = DesignParameterScope::empty(
        &format!("{STREAM}:design-parameter-scope#100"),
        DesignFeatureKind::Extrude,
        100,
    );
    scope
        .try_edit(|draft| {
            draft.history_state_id = Some(10);
            draft.previous_history_state_id = Some(4);
            draft.layout_fixture_tail();
        })
        .unwrap();
    scope
}

fn operand(faces: &[&str]) -> DesignBodyRecipeOperand {
    let guid = |text: &str| {
        crate::records::mesh::DesignRelaxedGuidText::try_from(text.to_owned()).unwrap()
    };
    DesignBodyRecipeOperand::try_new(DesignBodyRecipeOperandDraft {
        id: format!("{STREAM}:design-body-recipe-operand#120"),
        scope_record_index: 100,
        owner: DesignOperandOwner::ScopeReference {
            scope_reference_ordinal: 0,
        },
        record_index: 120,
        byte_offset: 0,
        class_tag: crate::records::references::DesignClassTag::try_from("300".to_owned()).unwrap(),
        asset_id: guid("0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d"),
        asset_id_offset: 56,
        context_id: guid("1b2c3d4e-5f6a-4b7c-8d9e-0f1a2b3c4d5e"),
        context_id_offset: 132,
        selector_tail: None,
        references: vec![DesignBodyRecipeReference {
            design_reference: 1,
            design_reference_offset: 25,
            form: 4,
            form_offset: 33,
            candidate_faces: faces
                .iter()
                .map(|face| FaceId::mint(*face).unwrap())
                .collect(),
            preceding_candidate_faces: Vec::new(),
            preceding_body_slots: Vec::new(),
        }],
        nested_record_index: 123,
        nested_record_index_offset: 38,
        recipe_id: format!("{STREAM}:construction-recipe#1"),
        resolved_face_slot: None,
        resolved_body_state_id: None,
        resolved_body_slot: None,
        resolved_body_face_slots: Vec::new(),
        next_record_index: 124,
        next_byte_offset: 256,
    })
    .unwrap()
}

/// A body that the document makes between the scope and the next one.
fn result_body(blob: &str) -> DesignBodyBinding {
    DesignBodyBinding::try_from(DesignBodyBindingWire {
        component_owner: None,
        component_owner_unresolved: false,
        history_only: false,
        selector_ordinal: false,
        consumers: Vec::new(),
        id: format!("{STREAM}:design-body-binding#0"),
        stream: "Design/BulkStream.dat".into(),
        pair_count: 1,
        pair_ordinal: 0,
        asm_body_key: 1,
        asm_body_key_offset: 0,
        entity_suffix: 150,
        entity_suffix_offset: 8,
        blob_name: format!("BREP.{blob}.smbh"),
        blob_name_offset: 16,
        body: None,
    })
    .unwrap()
}

/// The history that the scope binds and the number of inferences charged for it.
fn bind(
    histories: &[AsmHistory],
    bodies: &[DesignBodyBinding],
    faces: &[&str],
) -> (Option<String>, usize) {
    let scope = scope();
    let mut losses = Vec::new();
    let bound = bind_scope_histories(
        std::slice::from_ref(&scope),
        bodies,
        &[operand(faces)],
        Default::default(),
        histories,
        &mut losses,
    );
    assert!(losses
        .iter()
        .all(|loss| loss.code == F3dLossCode::HistoricalBodyRecipeHistoryInferred.kind()));
    (bound.get(&scope.id).cloned(), losses.len())
}

const IN_STEPPED: [&str; 2] = [
    "f3d:brep/stepped.smbh/brep:entity#1",
    "f3d:brep/stepped.smbh/brep:entity#4",
];

#[test]
fn the_recipe_faces_select_a_history_with_states_between_the_pair() {
    let histories = [
        history("direct", &[2, 4, 10]),
        history("stepped", &[2, 4, 7, 10]),
    ];
    assert_eq!(
        bind(&histories, &[], &IN_STEPPED),
        (Some(histories[1].id.clone()), 1)
    );
}

#[test]
fn a_direct_state_pair_stays_bound_without_faces_of_one_other_history() {
    let histories = [
        history("direct", &[2, 4, 10]),
        history("stepped", &[2, 4, 7, 10]),
        history("short", &[2, 4]),
    ];
    let direct = (Some(histories[0].id.clone()), 0);
    for faces in [
        &[][..],
        &["f3d:brep/direct.smbh/brep:entity#1", IN_STEPPED[0]],
        &["f3d:brep/short.smbh/brep:entity#1"],
        &["f3d:brep/short.smbh/brep:entity#1", IN_STEPPED[0]],
        &["f3d:brep:entity#1"],
    ] {
        assert_eq!(bind(&histories, &[], faces), direct, "{faces:?}");
    }
}

#[test]
fn a_result_body_of_the_scope_keeps_the_direct_state_pair() {
    let histories = [
        history("direct", &[2, 4, 10]),
        history("stepped", &[2, 4, 7, 10]),
    ];
    assert_eq!(
        bind(&histories, &[result_body("direct")], &IN_STEPPED),
        (Some(histories[0].id.clone()), 0)
    );
}
