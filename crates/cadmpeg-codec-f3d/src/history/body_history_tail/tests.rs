// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::history_records::{
    AsmDeltaState, AsmHistoricalCarrierBinding, AsmHistoricalRelation, AsmHistoricalTopology,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::products::ProductDefinition;

fn body(slot: i64) -> BodyId {
    BodyId::mint(format!("f3d:brep/panel.smbh/brep:entity#{slot}")).unwrap()
}

fn topology(extra_face: bool) -> AsmHistoricalTopology {
    let relation = |owner_ref, member_refs| AsmHistoricalRelation {
        owner_ref,
        member_refs,
    };
    let faces = if extra_face {
        vec![10, 11, 20]
    } else {
        vec![10, 20]
    };
    AsmHistoricalTopology {
        bodies: vec![1, 2],
        regions: vec![3, 4],
        shells: vec![5, 6],
        body_regions: vec![relation(1, vec![3]), relation(2, vec![4])],
        region_shells: vec![relation(3, vec![5]), relation(4, vec![6])],
        shell_faces: vec![
            relation(5, if extra_face { vec![10, 11] } else { vec![10] }),
            relation(6, vec![20]),
        ],
        shell_wire_edges: vec![relation(5, Vec::new()), relation(6, Vec::new())],
        shell_free_vertices: vec![relation(5, Vec::new()), relation(6, Vec::new())],
        face_loops: faces
            .iter()
            .map(|&face| relation(face, Vec::new()))
            .collect(),
        face_surfaces: faces
            .iter()
            .map(|&entity| AsmHistoricalCarrierBinding {
                entity,
                carrier: entity + 100,
            })
            .collect(),
        surfaces: faces.iter().map(|face| face + 100).collect(),
        faces,
        ..Default::default()
    }
}

fn history() -> AsmHistory {
    history_at("panel.smbh", Some(59))
}

fn history_at(source: &str, previous: Option<i64>) -> AsmHistory {
    let history_id = format!("f3d:BREP.{source}:asm-history#0");
    let states = std::iter::once((64, 1, previous.map(|_| 0), true))
        .chain(previous.map(|previous| (previous, 0, None, false)))
        .map(|(state_id, node_index, next_ref, extra)| {
            (
                AsmDeltaState {
                    id: format!("f3d:BREP.{source}:asm-delta-state#{state_id}"),
                    parent: history_id.clone(),
                    byte_offset: 0,
                    state_id,
                    node_index,
                    next_ref,
                    previous_ref: None,
                    version_flag: 1,
                    state_flag: 0,
                    partner_ref: None,
                    owner_ref: 0,
                    bulletin_boards: Vec::new(),
                    records: Vec::new(),
                    transition: None,
                },
                Some(topology(extra)),
                Vec::new(),
            )
        })
        .collect();
    crate::test_support::history::history(history_id, 0, None, false, states)
}

/// A two-state chain whose every slot carries a record revision: the older
/// state revises slot `s` as `s`, the newer as `s + 1000`.
fn versioned_history() -> AsmHistory {
    use crate::history_records::AsmEntityVersion;

    let history_id = "f3d:BREP.panel.smbh:asm-history#0".to_owned();
    let states = [(64, 1, Some(0), 1000), (59, 0, None, 0)]
        .into_iter()
        .map(|(state_id, node_index, next_ref, offset)| {
            let topology = topology(false);
            let versions = topology
                .slots()
                .into_iter()
                .map(|slot| AsmEntityVersion {
                    entity_ref: slot,
                    record_ref: slot + offset,
                })
                .collect();
            (
                AsmDeltaState {
                    id: format!("f3d:BREP.panel.smbh:asm-delta-state#{state_id}"),
                    parent: history_id.clone(),
                    byte_offset: 0,
                    state_id,
                    node_index,
                    next_ref,
                    previous_ref: None,
                    version_flag: 1,
                    state_flag: 0,
                    partner_ref: None,
                    owner_ref: 0,
                    bulletin_boards: Vec::new(),
                    records: Vec::new(),
                    transition: None,
                },
                Some(topology),
                versions,
            )
        })
        .collect();
    crate::test_support::history::history(history_id, 0, None, false, states)
}

fn collect(
    features: &[Feature],
    scopes: &[DesignParameterScope],
    histories: &[AsmHistory],
    scope_histories: &HashMap<String, String>,
    primary_brep: Option<&str>,
) -> BodyHistoryTails {
    let bound = crate::history::feature_outputs::bind_feature_outputs(
        &mut features.to_vec(),
        scopes,
        &mut histories.to_vec(),
        &[],
        scope_histories,
        primary_brep,
    )
    .unwrap();
    super::collect(features, histories, &[], &bound.placements, primary_brep)
}

fn scope(current: i64) -> DesignParameterScope {
    let mut scope = DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:design-parameter-scope#1",
        DesignFeatureKind::Extrude,
        1,
    );
    scope
        .try_edit(|draft| {
            draft.history_state_id = Some(current);
            draft.previous_history_state_id = Some(2);
            draft.layout_fixture_tail();
        })
        .unwrap();
    scope
}

fn feature(scope: &DesignParameterScope, slot: i64) -> Feature {
    Feature {
        id: FeatureId::mint(format!("test:model:feature#{slot}")).unwrap(),
        ordinal: 1,
        product_definition: None,
        name: Some("Panel feature".into()),
        suppressed: Some(false),
        dependencies: Default::default(),
        source_properties: Default::default(),
        source_tag: None,
        source_text: None,
        source_content: FeatureContent::default(),
        evaluation: FeatureEvaluation::new(
            FeatureDefinition::Operation(FeatureOperation::Native {
                kind: "Synthetic".into(),
                parameters: BTreeMap::new(),
            }),
            DistinctMembers::try_from(vec![body(slot)]).unwrap(),
        ),
        native_ref: Some(scope.id.clone()),
    }
}

fn definition() -> ProductDefinition {
    json::from_value(cadmpeg_core::json!({
        "id": "test:model:component#panel", "kind": "part", "bodies": [body(1)],
        "bom_properties": {}, "storage": {"kind": "embedded"},
        "occurrences": [], "instance_bodies": []
    }))
    .unwrap()
}

/// One body history tail, and the body it retains, as `collect` finds it.
pub(crate) fn one_tail() -> (BodyHistoryTails, BodyId) {
    let scope = scope(59);
    let found = collect(
        &[feature(&scope, 1)],
        &[scope],
        &[history()],
        &Default::default(),
        None,
    );
    assert_eq!(found.tails.len(), 1);
    (found, body(1))
}

/// A feature whose histories link its state to different previous states
/// still states that state, so a body whose history ends at it retains no
/// change after it.
#[test]
fn a_feature_at_the_head_state_retains_no_change_when_its_previous_state_is_unlinked() {
    let mut scope = scope(64);
    scope
        .try_edit(|draft| {
            draft.previous_history_state_id = None;
            draft.layout_fixture_tail();
        })
        .unwrap();
    let bound_history = history_at("panel.smbh", None);
    let binding = HashMap::from([(scope.id.clone(), bound_history.id.clone())]);
    let conflicting_histories = [
        bound_history.clone(),
        history_at("other.smbh", Some(7)),
        history_at("third.smbh", Some(59)),
    ];
    let found = collect(
        &[feature(&scope, 1)],
        &[scope],
        &conflicting_histories,
        &binding,
        None,
    );
    assert!(found.tails.is_empty());
    assert!(found.unread.is_empty());
}

#[test]
fn a_stored_result_in_another_history_retains_its_unproved_tail() {
    use cadmpeg_ir::features::selections::BodySelection;

    let mut scope = DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:design-parameter-scope#1",
        DesignFeatureKind::BaseFeature,
        1,
    );
    scope
        .try_edit(|draft| {
            draft.history_state_id = Some(64);
            draft.layout_fixture_tail();
        })
        .unwrap();
    let mut feature = feature(&scope, 1);
    let across = BodyId::mint("f3d:brep/other.smbh/brep:entity#1").unwrap();
    let results = DistinctMembers::try_from(vec![body(1), across.clone()]).unwrap();
    feature.evaluation = FeatureEvaluation::new(
        FeatureDefinition::Operation(FeatureOperation::BaseFeature {
            bodies: BodySelection::Resolved {
                bodies: results.clone(),
                native: scope.id.clone(),
            },
        }),
        Default::default(),
    );
    let mut histories = [
        history_at("panel.smbh", None),
        history_at("other.smbh", Some(59)),
        history_at("third.smbh", Some(7)),
    ];
    let bindings = HashMap::from([(scope.id.clone(), histories[0].id.clone())]);
    let mut model = Model::default();
    model.features.push(feature);
    let mut owner = definition();
    owner.bodies = results.as_slice().to_vec();
    model.product_definitions.push(owner);
    let bound = crate::history::feature_outputs::bind_feature_outputs(
        &mut model.features,
        &[scope],
        &mut histories,
        &[],
        &bindings,
        None,
    )
    .unwrap();
    assert_eq!(
        model.features[0].evaluation.outputs().as_slice(),
        results.as_slice()
    );
    assert!(bound.losses.is_empty());
    let found = super::collect(&model.features, &histories, &[], &bound.placements, None);
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(model.features.len(), 2);
    assert_eq!(
        model.features[1].evaluation.outputs().as_slice(),
        std::slice::from_ref(&across),
    );
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureBodyHistoryIncomplete.kind()
    );
    assert!(losses[0].message.contains("from an unread state to 64"));
}

#[test]
fn a_repeated_state_id_does_not_place_the_feature_at_the_history_head() {
    let mut scope = scope(64);
    scope
        .try_edit(|draft| {
            draft.previous_history_state_id = None;
            draft.layout_fixture_tail();
        })
        .unwrap();
    let mut history = history();
    history.states_mut()[1].state_id = 64;
    history.states_mut()[0]
        .transition
        .as_mut()
        .unwrap()
        .previous_state_id = Some(64);
    let mut model = Model::default();
    model.features.push(feature(&scope, 1));
    model.product_definitions.push(definition());
    let found = collect(
        &model.features,
        &[scope],
        &[history],
        &Default::default(),
        None,
    );
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(
        model.features[1].evaluation.outputs().as_slice(),
        &[body(1)]
    );
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureBodyHistoryIncomplete.kind()
    );
    assert!(losses[0]
        .message
        .contains("from an ambiguous occurrence of state 64 to 64"));
}

#[test]
fn a_later_body_change_retains_a_native_operation_owned_by_the_target() {
    let scope = scope(59);
    let before = feature(&scope, 1);
    let mut foreign = feature(&scope, 2);
    foreign.id = FeatureId::mint("test:model:feature#foreign-cut").unwrap();
    foreign.ordinal = 2;
    foreign.product_definition = Some("test:model:component#guide".try_into().unwrap());
    foreign.evaluation.set_outputs(Default::default());
    let features = vec![before, foreign];
    let found = collect(&features, &[scope], &[history()], &Default::default(), None);
    assert_eq!(found.tails.len(), 1);
    let definition = definition();
    let mut guide = definition.clone();
    guide.id = features[1].product_definition.clone().unwrap();
    guide.bodies.clear();
    let mut model = Model::default();
    model.features.clone_from(&features);
    model.product_definitions = vec![definition.clone(), guide];
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(&model.features[..2], features.as_slice());
    let retained = &model.features[2];
    assert_eq!(retained.product_definition, Some(definition.id.clone()));
    assert_eq!(retained.evaluation.outputs(), &[body(1)]);
    assert_eq!(
        retained.dependencies.as_slice(),
        std::slice::from_ref(&features[0].id)
    );
    assert_eq!(retained.ordinal, 3);
    assert_eq!(
        retained.native_ref.as_deref(),
        Some("f3d:BREP.panel.smbh:asm-delta-state#64")
    );
    assert!(matches!(
        retained.evaluation.definition(),
        FeatureDefinition::Operation(FeatureOperation::Native { .. })
    ));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureBodyHistoryIncomplete.kind()
    );
    assert!(losses[0].message.contains(&format!(
        "Product definition {} holds the body and owns the native history interval.",
        definition.id
    )));
}

#[test]
fn a_change_to_another_body_preserves_the_linked_history() {
    let scope = scope(59);
    assert!(collect(
        &[feature(&scope, 2)],
        &[scope],
        &[history()],
        &Default::default(),
        None
    )
    .tails
    .is_empty());
}

#[test]
fn a_feature_that_reaches_the_head_has_no_tail() {
    let scope = scope(64);
    assert!(collect(
        &[feature(&scope, 1)],
        &[scope],
        &[history()],
        &Default::default(),
        None
    )
    .tails
    .is_empty());
}

#[test]
fn a_change_between_two_features_of_a_body_is_retained_though_the_final_state_is_placed() {
    for (middle_changes, feature_count) in [(true, 3), (false, 2)] {
        let old = scope(59);
        let mut new = scope(64);
        new.id.push_str("-last");
        let first = feature(&old, 1);
        let mut last = feature(&new, 1);
        last.id = FeatureId::mint("test:model:feature#last").unwrap();
        last.ordinal = 2;
        let features = vec![first.clone(), last];
        let found = collect(
            &features,
            &[old, new],
            &[three_state_history(middle_changes)],
            &Default::default(),
            None,
        );
        let mut model = Model::default();
        model.features = features;
        model.product_definitions.push(definition());
        let mut losses = vec![];
        append(&mut model, &found, &mut losses).unwrap();
        assert_eq!(model.features.len(), feature_count);
        assert_eq!(losses.len(), usize::from(middle_changes));
        if middle_changes {
            assert_eq!(
                losses[0].code,
                F3dLossCode::FeatureBodyHistoryIncomplete.kind()
            );
            assert!(losses[0].message.contains("from state 59 to 61"));
            assert!(losses[0].message.contains(first.id.as_str()));
        }
    }
}

#[test]
fn a_geometry_unchanged_tail_preserves_the_linked_history() {
    let scope = scope(59);
    let mut history = history();
    history.states_mut()[0]
        .transition
        .as_mut()
        .unwrap()
        .geometry_unchanged = true;
    assert!(collect(
        &[feature(&scope, 1)],
        &[scope],
        &[history],
        &Default::default(),
        None
    )
    .tails
    .is_empty());
}

#[test]
fn a_suppressed_feature_does_not_claim_the_tail() {
    let old = scope(59);
    let mut new = scope(64);
    new.id.push_str("-suppressed");
    let before = feature(&old, 1);
    let mut suppressed = feature(&new, 1);
    suppressed.ordinal = 2;
    suppressed.suppressed = Some(true);
    assert_eq!(
        collect(
            &[before, suppressed],
            &[old, new],
            &[history()],
            &Default::default(),
            None
        )
        .tails
        .len(),
        1
    );
}

#[test]
fn an_unproved_interval_or_exhausted_work_keeps_the_tail_native() {
    let history = history();
    let histories = std::slice::from_ref(&history);
    assert!(changed_after(
        &history,
        histories,
        58,
        64,
        1,
        &WorkBudget::new(MAX_HISTORY_TAIL_WORK)
    ));
    assert!(changed_after(
        &history,
        histories,
        59,
        64,
        1,
        &WorkBudget::new(0)
    ));
}

#[test]
fn matching_state_numbers_in_another_brep_do_not_claim_the_target() {
    let scope = scope(59);
    let mut other = history();
    other.id = "f3d:BREP.other.smbh:asm-history#0".into();
    assert!(collect(
        &[feature(&scope, 1)],
        &[scope],
        &[other],
        &Default::default(),
        None
    )
    .tails
    .is_empty());
}

#[test]
fn a_body_no_decoded_history_holds_gets_no_interval_and_the_unread_loss() {
    let scope = scope(59);
    let before = feature(&scope, 1);
    let mut other = history();
    other.id = "f3d:BREP.other.smbh:asm-history#0".into();
    let found = collect(
        std::slice::from_ref(&before),
        &[scope],
        &[other],
        &Default::default(),
        None,
    );
    assert!(found.tails.is_empty());
    assert_eq!(found.unread, vec![(body(1), before.id.clone())]);
    let mut model = Model::default();
    model.features.push(before.clone());
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(model.features.len(), 1);
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code, F3dLossCode::FeatureBodyHistoryUnread.kind());
    assert!(losses[0].message.contains(&body(1).to_string()));
}

#[test]
fn a_body_in_zero_product_definitions_retains_an_unowned_native_operation() {
    assert_unresolved_owner(Vec::new(), "no owner");
}

#[test]
fn a_body_in_two_product_definitions_retains_an_unowned_native_operation() {
    let first = definition();
    let mut second = first.clone();
    second.id = "test:model:component#guide".try_into().unwrap();
    assert_unresolved_owner(vec![first, second], "several owners");
}

fn assert_unresolved_owner(definitions: Vec<ProductDefinition>, gap: &str) {
    let scope = scope(59);
    let before = feature(&scope, 1);
    let found = collect(
        std::slice::from_ref(&before),
        &[scope],
        &[history()],
        &Default::default(),
        None,
    );
    assert_eq!(found.tails.len(), 1);
    let mut model = Model::default();
    model.features.push(before.clone());
    model.product_definitions = definitions;
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(model.features.len(), 2);
    assert_eq!(model.features[0], before);
    let retained = &model.features[1];
    assert_eq!(retained.product_definition, None);
    assert_eq!(retained.evaluation.outputs(), &[body(1)]);
    assert_eq!(retained.dependencies.as_slice(), &[before.id]);
    assert_eq!(retained.ordinal, 2);
    assert_eq!(
        retained.native_ref.as_deref(),
        Some("f3d:BREP.panel.smbh:asm-delta-state#64")
    );
    assert!(matches!(
        retained.evaluation.definition(),
        FeatureDefinition::Operation(FeatureOperation::Native { .. })
    ));
    assert_eq!(losses.len(), 2);
    let ownership = losses
        .iter()
        .find(|loss| loss.code == F3dLossCode::FeatureBodyHistoryOwnerUnresolved.kind())
        .unwrap();
    assert_eq!(
        ownership.message,
        format!(
            "Body {} has {gap} in product definitions; the native history interval from state 59 to 64 remains unowned and retains the imported final shape.",
            body(1)
        )
    );
    assert!(losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::FeatureBodyHistoryIncomplete.kind()));
}

fn assert_unproved(
    features: &[Feature],
    scopes: &[DesignParameterScope],
    histories: &[AsmHistory],
    native: &str,
) {
    let found = collect(features, scopes, histories, &Default::default(), None);
    assert_eq!(found.tails.len(), 1);
    let mut model = Model::default();
    model.features.extend_from_slice(features);
    let mut owner = definition();
    owner.bodies = features[0].evaluation.outputs().clone();
    model.product_definitions = vec![owner];
    let mut losses = Vec::new();
    append(&mut model, &found, &mut losses).unwrap();
    let retained = model.features.last().unwrap();
    assert_eq!(retained.source_tag.as_deref(), Some("Body history change"));
    assert_eq!(retained.native_ref.as_deref(), Some(native));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureBodyHistoryIncomplete.kind()
    );
}

#[test]
fn a_feature_without_a_readable_history_state_retains_the_tail_native() {
    let scope = scope(59);
    assert_unproved(
        &[feature(&scope, 1)],
        &[],
        &[history()],
        "f3d:BREP.panel.smbh:asm-delta-state#64",
    );
}

#[test]
fn a_history_without_a_state_order_retains_the_tail_native() {
    let scope = scope(59);
    let empty = crate::test_support::history::history(
        "f3d:BREP.panel.smbh:asm-history#0".into(),
        0,
        None,
        false,
        Vec::new(),
    );
    assert_unproved(
        &[feature(&scope, 1)],
        &[scope],
        &[empty],
        "f3d:BREP.panel.smbh:asm-history#0",
    );
}

#[test]
fn a_body_with_an_unknown_slot_retains_the_tail_native() {
    let scope = scope(59);
    let mut feature = feature(&scope, 1);
    let unknown = BodyId::mint("f3d:brep/panel.smbh/brep:entity#unread").unwrap();
    feature
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![unknown]).unwrap());
    assert_unproved(
        &[feature],
        &[scope],
        &[history()],
        "f3d:BREP.panel.smbh:asm-delta-state#64",
    );
}

#[test]
fn a_projected_result_omits_only_an_interval_whose_final_state_it_produces() {
    for (result_state, feature_count) in [(59, 3), (64, 2)] {
        use cadmpeg_ir::features::evaluation::{FeatureResultMembers, FeatureResultTopology};

        let earlier = scope(64);
        let later = scope(59);
        let mut producer = feature(&earlier, 2);
        producer.ordinal = 1;
        let mut last = feature(&later, 1);
        last.ordinal = 2;
        let features = vec![producer.clone(), last];
        let histories = vec![history()];
        let placements = vec![
            Some(PlacedState {
                history: 0,
                state_id: 64,
            }),
            Some(PlacedState {
                history: 0,
                state_id: 59,
            }),
        ];
        let result = FeatureResultTopology::new(
            crate::ids::history_result_state_id(&producer.id, result_state),
            producer.id,
            FeatureResultMembers::new(
                vec![cadmpeg_core::text::NonBlankString::new("1").unwrap()],
                vec![],
                vec![],
                vec![],
            )
            .unwrap(),
            None,
        );
        let found = super::collect(&features, &histories, &[result], &placements, None);
        let mut model = Model::default();
        model.features = features;
        model.product_definitions.push(definition());
        let mut losses = vec![];
        append(&mut model, &found, &mut losses).unwrap();
        assert_eq!(model.features.len(), feature_count);
        assert_eq!(losses.len(), 1);
        assert_eq!(
            losses[0].code,
            F3dLossCode::FeatureBodyHistoryIncomplete.kind()
        );
    }
}
/// A history of one body whose states 59, 61 and 64 follow in that order;
/// state 61 adds a face to the body when `middle_changes` is set.
fn three_state_history(middle_changes: bool) -> AsmHistory {
    let history_id = "f3d:BREP.panel.smbh:asm-history#0".to_owned();
    let states = [
        (64, 2, Some(1), true),
        (61, 1, Some(0), middle_changes),
        (59, 0, None, false),
    ]
    .into_iter()
    .map(|(state_id, node_index, next_ref, extra)| {
        (
            AsmDeltaState {
                id: format!("f3d:BREP.panel.smbh:asm-delta-state#{state_id}"),
                parent: history_id.clone(),
                byte_offset: 0,
                state_id,
                node_index,
                next_ref,
                previous_ref: None,
                version_flag: 1,
                state_flag: 0,
                partner_ref: None,
                owner_ref: 0,
                bulletin_boards: Vec::new(),
                records: Vec::new(),
                transition: None,
            },
            Some(topology(extra)),
            Vec::new(),
        )
    })
    .collect();
    crate::test_support::history::history(history_id, 0, None, false, states)
}

#[test]
fn a_change_between_two_features_of_a_body_is_retained_though_the_final_state_is_produced() {
    use cadmpeg_ir::features::evaluation::{FeatureResultMembers, FeatureResultTopology};

    for (middle_changes, feature_count) in [(true, 3), (false, 2)] {
        let mut first = feature(&scope(59), 1);
        first.ordinal = 2;
        let mut producer = feature(&scope(64), 1);
        producer.id = FeatureId::mint("test:model:feature#producer").unwrap();
        producer.ordinal = 1;
        let features = vec![producer.clone(), first.clone()];
        let histories = vec![three_state_history(middle_changes)];
        let placements = vec![
            Some(PlacedState {
                history: 0,
                state_id: 64,
            }),
            Some(PlacedState {
                history: 0,
                state_id: 59,
            }),
        ];
        let result = FeatureResultTopology::new(
            crate::ids::history_result_state_id(&producer.id, 64),
            producer.id,
            FeatureResultMembers::new(
                vec![cadmpeg_core::text::NonBlankString::new("1").unwrap()],
                vec![],
                vec![],
                vec![],
            )
            .unwrap(),
            None,
        );
        let found = super::collect(&features, &histories, &[result], &placements, None);
        let mut model = Model::default();
        model.features = features;
        model.product_definitions.push(definition());
        let mut losses = vec![];
        append(&mut model, &found, &mut losses).unwrap();
        assert_eq!(model.features.len(), feature_count);
        assert_eq!(losses.len(), 1);
        assert_eq!(
            losses[0].code,
            F3dLossCode::FeatureBodyHistoryIncomplete.kind()
        );
        if middle_changes {
            assert!(losses[0].message.contains("from state 59 to 61"));
            assert!(losses[0].message.contains(first.id.as_str()));
        }
    }
}

#[test]
fn the_last_projected_feature_names_the_owner_of_a_history_body() {
    let scope = scope(59);
    let mut before = feature(&scope, 1);
    let mut owner = definition();
    owner.bodies.clear();
    before.product_definition = Some(owner.id.clone());
    let found = collect(
        &[before.clone()],
        &[scope],
        &[history()],
        &Default::default(),
        None,
    );
    let mut model = Model::default();
    model.features.push(before);
    model.product_definitions.push(owner.clone());
    let mut losses = vec![];
    append(&mut model, &found, &mut losses).unwrap();
    assert_eq!(model.features.len(), 2);
    assert_eq!(model.features[1].product_definition, Some(owner.id));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureBodyHistoryIncomplete.kind()
    );
}

#[test]
fn body_record_equality_ignores_attribute_links_and_native_keys_and_keeps_changed_geometry() {
    use crate::history_records::CachedRecordArchive;
    use cadmpeg_asm::sab::{Record, Token};

    for changed_geometry in [false, true] {
        let history = versioned_history();
        let mut archive = crate::history::HistoricalRecordArchive::new();
        for slot in topology(false).slots() {
            for revision in [slot, slot + 1000] {
                archive.insert(
                    revision,
                    Record {
                        index: usize::try_from(revision).unwrap(),
                        name: "face".into(),
                        tokens: vec![
                            Token::Ref(revision),
                            Token::Long(revision),
                            Token::Long(i64::from(
                                changed_geometry && slot == 10 && revision > 1000,
                            )),
                        ]
                        .into(),
                        offset: 0,
                        len: 0,
                    },
                );
            }
        }
        history.cache_record_archive(CachedRecordArchive {
            archive,
            subtypes: cadmpeg_asm::nurbs::toks::SubtypeTable::from_records(&[]),
        });
        assert_eq!(
            same_body(
                &history,
                &history.states()[1],
                &history.states()[0],
                1,
                &WorkBudget::new(MAX_HISTORY_TAIL_WORK)
            ),
            !changed_geometry
        );
        let scope = scope(59);
        let before = feature(&scope, 1);
        let found = super::collect(
            std::slice::from_ref(&before),
            &[history],
            &[],
            &[Some(PlacedState {
                history: 0,
                state_id: 59,
            })],
            None,
        );
        let mut model = Model::default();
        model.features.push(before);
        model.product_definitions.push(definition());
        let mut losses = Vec::new();
        append(&mut model, &found, &mut losses).unwrap();
        assert_eq!(model.features.len(), if changed_geometry { 2 } else { 1 });
    }
}

#[test]
fn body_record_equality_ignores_the_leading_name_of_an_archived_record() {
    use cadmpeg_asm::sab::{Record, Token};

    let body = |archived: bool, attribute: i64, lump: i64| {
        let mut tokens = Vec::new();
        if archived {
            tokens.push(Token::Ident("body".into()));
        }
        tokens.extend([
            Token::Ref(attribute),
            Token::Long(0),
            Token::Ref(-1),
            Token::Ref(lump),
            Token::Ref(-1),
            Token::Ref(4),
        ]);
        Record {
            index: 1,
            name: "body".into(),
            tokens: tokens.into(),
            offset: 0,
            len: 0,
        }
    };
    assert!(same_body_record(&body(true, 671, 3), &body(false, 2, 3)));
    assert!(!same_body_record(&body(true, 671, 3), &body(false, 2, 7)));
    let other = |archived: bool, attribute: i64, carrier: i64| {
        let mut tokens = Vec::new();
        if archived {
            tokens.push(Token::Ident("loop".into()));
        }
        tokens.extend([Token::Ref(attribute), Token::Ref(carrier)]);
        Record {
            index: 2,
            name: "loop".into(),
            tokens: tokens.into(),
            offset: 0,
            len: 0,
        }
    };
    assert!(same_body_record(&other(true, 9, 5), &other(false, 1, 5)));
    assert!(!same_body_record(&other(true, 9, 5), &other(false, 1, 6)));
}

fn large_body_history() -> AsmHistory {
    let template = history();
    let states = (0..140)
        .rev()
        .map(|index| {
            let mut state = template.states()[0].clone();
            state.state_id = index;
            state.node_index = index;
            state.next_ref = index.checked_sub(1).filter(|&previous| previous >= 0);
            state.previous_ref = None;
            state.id = format!("{}:state#{index}", template.id);
            state.transition = None;
            let mut topology = topology(index % 2 == 1);
            for face in 1000..9192 {
                topology.faces.push(face);
                topology.shell_faces[1].member_refs.push(face);
                topology.face_loops.push(AsmHistoricalRelation {
                    owner_ref: face,
                    member_refs: Vec::new(),
                });
                topology.face_surfaces.push(AsmHistoricalCarrierBinding {
                    entity: face,
                    carrier: face + 100_000,
                });
                topology.surfaces.push(face + 100_000);
            }
            (state, Some(topology), Vec::new())
        })
        .collect();
    crate::test_support::history::history(template.id, 0, None, false, states)
}

#[test]
fn a_large_untouched_body_has_a_complete_interval() {
    let history = large_body_history();
    let histories = std::slice::from_ref(&history);
    let work = tail_work(histories);
    assert!(!changed_after(&history, histories, 0, 139, 2, &work));
    assert!(!work.exhausted());

    let feature = FeatureId::mint("test:model:feature#base").unwrap();
    let bodies = [body(2)];
    let found = collect_changes(
        &[Change {
            feature: &feature,
            ordinal: 0,
            bodies: &bodies,
            placement: Some(PlacedState {
                history: 0,
                state_id: 0,
            }),
        }],
        histories,
        None,
    );
    assert!(found.tails.is_empty());
    assert!(found.unread.is_empty());
    let final_feature = FeatureId::mint("test:model:feature#final").unwrap();
    let found = collect_changes(
        &[
            Change {
                feature: &feature,
                ordinal: 0,
                bodies: &bodies,
                placement: Some(PlacedState {
                    history: 0,
                    state_id: 0,
                }),
            },
            Change {
                feature: &final_feature,
                ordinal: 1,
                bodies: &bodies,
                placement: Some(PlacedState {
                    history: 0,
                    state_id: 139,
                }),
            },
        ],
        histories,
        None,
    );
    assert!(found.tails.is_empty());
    assert!(found.unread.is_empty());
}

#[test]
fn cached_touches_preserve_insertions_deletions_and_untouched_bodies() {
    let history = three_state_history(true);
    let histories = std::slice::from_ref(&history);
    let states = super::super::history_states::history_state_index(&history);
    let mut cache = TouchCache::new();
    for _ in 0..2 {
        for (body, expected) in [(1, true), (2, false)] {
            let work = WorkBudget::new(MAX_HISTORY_TAIL_WORK);
            assert_eq!(
                changed_after_with_cache(
                    &history,
                    histories,
                    &states,
                    (59, 64),
                    body,
                    &work,
                    &mut cache,
                ),
                expected
            );
            assert!(!work.exhausted());
        }
    }
    let mut deletion = history.clone();
    let transition = deletion.states_mut()[0].transition.as_mut().unwrap();
    transition.geometry_unchanged = false;
    transition.topology.faces.deleted = vec![11];
    assert!(changed_after(
        &deletion,
        std::slice::from_ref(&deletion),
        61,
        64,
        1,
        &WorkBudget::new(MAX_HISTORY_TAIL_WORK),
    ));
}

#[test]
fn the_shared_ceiling_bounds_remaining_body_proofs() {
    assert_eq!(
        tail_work_limit(usize::MAX, MAX_HISTORY_TAIL_TOTAL_WORK),
        MAX_HISTORY_TAIL_TOTAL_WORK
    );
    let history = history();
    let histories = std::slice::from_ref(&history);
    let feature = FeatureId::mint("test:model:feature#base").unwrap();
    let bodies = [body(1), body(2)];
    let work = WorkBudget::new(tail_work_limit(usize::MAX, 3));
    let found = collect_changes_with_work(
        &[Change {
            feature: &feature,
            ordinal: 0,
            bodies: &bodies,
            placement: Some(PlacedState {
                history: 0,
                state_id: 59,
            }),
        }],
        histories,
        None,
        &work,
    );
    assert!(work.exhausted());
    assert_eq!(found.tails.len(), 2);
    assert!(found.tails.iter().all(|tail| tail.bounded));
    assert_eq!(
        tail_losses(&found)
            .iter()
            .filter(|loss| {
                loss.code == F3dLossCode::FeatureBodyHistoryIncomplete.kind()
                    && loss.message.contains("MAX_HISTORY_TAIL_WORK bounds")
            })
            .count(),
        2
    );
}

#[test]
fn a_touch_cache_miss_pays_for_topology_and_a_hit_pays_one_unit() {
    let history = history();
    let histories = std::slice::from_ref(&history);
    let states = super::super::history_states::history_state_index(&history);
    let mut cache = TouchCache::new();
    let work = tail_work(histories);
    let initial = work.remaining();
    assert!(!changed_after_with_cache(
        &history,
        histories,
        &states,
        (59, 64),
        2,
        &work,
        &mut cache,
    ));
    let miss = initial - work.remaining();
    let cached = work.remaining();
    assert!(!changed_after_with_cache(
        &history,
        histories,
        &states,
        (59, 64),
        2,
        &work,
        &mut cache,
    ));
    let hit = cached - work.remaining();
    assert_eq!(hit, history.states().len() + 2);
    assert_eq!(
        miss - hit,
        topology_slots(history.topology(&history.states()[0]).unwrap()).unwrap()
    );
}

#[test]
fn delta_slot_counts_size_the_shared_allowance() {
    let history = three_state_history(false);
    let slots = history
        .states()
        .iter()
        .map(|state| topology_slots(history.topology(state).unwrap()).unwrap())
        .sum();
    assert_eq!(
        tail_work(std::slice::from_ref(&history)).remaining(),
        tail_work_limit(slots, MAX_HISTORY_TAIL_TOTAL_WORK)
    );
}

struct Change<'a> {
    feature: &'a FeatureId,
    ordinal: u64,
    bodies: &'a [BodyId],
    placement: Option<PlacedState>,
}

fn collect_changes(
    changes: &[Change<'_>],
    histories: &[AsmHistory],
    primary: Option<&str>,
) -> BodyHistoryTails {
    collect_changes_with_work(changes, histories, primary, &tail_work(histories))
}

fn collect_changes_with_work(
    changes: &[Change<'_>],
    histories: &[AsmHistory],
    primary: Option<&str>,
    work: &WorkBudget,
) -> BodyHistoryTails {
    let features = changes
        .iter()
        .map(|change| {
            let mut feature = feature(&scope(0), 1);
            feature.id = change.feature.clone();
            feature.ordinal = change.ordinal;
            feature
                .evaluation
                .set_outputs(DistinctMembers::try_from(change.bodies.to_vec()).unwrap());
            feature
        })
        .collect::<Vec<_>>();
    let placements = changes
        .iter()
        .map(|change| change.placement)
        .collect::<Vec<_>>();
    super::collect_with_work(&features, histories, &[], &placements, primary, work)
}

fn tail_losses(found: &BodyHistoryTails) -> Vec<LossNote> {
    let mut losses = Vec::new();
    append(&mut Model::default(), found, &mut losses).unwrap();
    losses
}
