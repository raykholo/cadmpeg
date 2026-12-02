// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::records::{
    feature::scope::{DesignFeatureKind, DesignParameterScope},
    recipes::DesignComponentNamingSpace,
};
use cadmpeg_core::serde_erase::json;

fn space(record: u64, uuid: &str) -> DesignComponentNamingSpace {
    DesignComponentNamingSpace {
        id: format!("f3d:Design/BulkStream.dat:component-naming-space#{record}"),
        byte_offset: 0,
        component_record_index: record,
        context_uuid: uuid.to_owned().try_into().unwrap(),
        context_uuid_offset: 0,
        name: None,
        name_offset: None,
    }
}

fn native() -> F3dNative {
    F3dNative {
        design_component_naming_spaces: vec![
            space(10, "11111111-1111-1111-1111-111111111111"),
            space(30, "22222222-2222-2222-2222-222222222222"),
        ],
        design_parameter_scopes: [20, 40]
            .into_iter()
            .map(|record| {
                DesignParameterScope::empty(
                    &format!("f3d:Design/BulkStream.dat:design-parameter-scope#{record}"),
                    DesignFeatureKind::Extrude,
                    record,
                )
            })
            .collect(),
        ..F3dNative::default()
    }
}

fn model(native: &F3dNative) -> Model {
    let mut model = Model::default();
    for space in &native.design_component_naming_spaces {
        model.product_definitions.push(
            json::from_value(cadmpeg_core::json!({
                "id": crate::ids::neutral_component_id(&space.context_uuid), "kind": "part",
                "bom_properties": {}, "storage": {"kind": "embedded"}, "occurrences": [], "instance_bodies": [], "bodies": []
            }))
            .unwrap(),
        );
    }
    for scope in &native.design_parameter_scopes {
        model.features.push(cadmpeg_ir::features::Feature {
            product_definition: None,
            id: crate::ids::neutral_feature_id(scope),
            ordinal: u64::from(scope.record_index),
            name: None,
            suppressed: None,
            dependencies: DistinctMembers::default(),
            source_properties: BTreeMap::default(),
            source_tag: None,
            source_text: None,
            source_content: cadmpeg_ir::features::FeatureContent::default(),
            evaluation: cadmpeg_ir::features::evaluation::FeatureEvaluation::from_definition(
                cadmpeg_ir::features::FeatureDefinition::Operation(
                    cadmpeg_ir::features::FeatureOperation::Native {
                        kind: "synthetic".into(),
                        parameters: BTreeMap::default(),
                    },
                ),
            ),
            native_ref: Some(scope.id.clone()),
        });
    }
    model
}

#[test]
fn product_history_owner_uses_distinct_component_namespaces() {
    let native = native();
    let mut model = model(&native);
    for feature in &model.features {
        model
            .parameters
            .push(cadmpeg_ir::features::parameters::DesignParameter {
                id: format!("f3d:test:parameter#{}", feature.ordinal)
                    .try_into()
                    .unwrap(),
                product_definition: None,
                owner: Some(feature.id.clone()),
                ordinal: 0,
                name: "distance".into(),
                expression: "2".into(),
                display: None,
                value: None,
                dependencies: DistinctMembers::default(),
                properties: BTreeMap::default(),
                pmi: None,
                native_ref: None,
            });
    }
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(losses.is_empty());
    for (feature, definition) in model.features.iter().zip(&model.product_definitions) {
        assert_eq!(feature.product_definition.as_ref(), Some(&definition.id));
    }
    for (parameter, definition) in model.parameters.iter().zip(&model.product_definitions) {
        assert_eq!(parameter.product_definition.as_ref(), Some(&definition.id));
    }
}

#[test]
fn product_history_owner_reports_missing_and_multiple_definitions() {
    let mut native = native();
    let mut model = model(&native);
    model.product_definitions.remove(0);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code, F3dLossCode::ScopeOwnerUnresolved.kind());
    assert!(losses[0].message.contains("missing-definition"));
    assert!(model.features[0].product_definition.is_none());
    native
        .design_component_naming_spaces
        .push(space(30, "33333333-3333-3333-3333-333333333333"));
    model.product_definitions.push(json::from_value(cadmpeg_core::json!({
        "id": crate::ids::neutral_component_id(&native.design_component_naming_spaces[2].context_uuid), "kind": "part",
                "bom_properties": {}, "storage": {"kind": "embedded"}, "occurrences": [], "instance_bodies": [], "bodies": []
    })).unwrap());
    losses.clear();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(losses
        .iter()
        .any(|loss| loss.message.contains("multiple-definitions")));
    assert!(model.features[1].product_definition.is_none());
}

#[test]
fn product_history_owner_absent_source_timeline_has_no_loss() {
    let mut losses = Vec::new();
    attach(&F3dNative::default(), &mut Model::default(), &mut losses).unwrap();
    assert!(losses.is_empty());
}

#[test]
fn product_history_owner_attaches_bound_planar_sketch_to_component() {
    use cadmpeg_ir::features::evaluation::FeatureEvaluation;
    use cadmpeg_ir::features::{FeatureDefinition, FeatureOperation, SketchFeatureBinding};

    let native = native();
    let mut model = model(&native);
    let sketch: cadmpeg_ir::sketches::Sketch = json::from_value(cadmpeg_core::json!({
        "id": "test:model:sketch#profile",
        "placement": {"kind": "unresolved"},
        "profiles": []
    }))
    .unwrap();
    model.features[0].evaluation = FeatureEvaluation::from_definition(
        FeatureDefinition::Operation(FeatureOperation::Sketch {
            sketch: SketchFeatureBinding::Planar(Some(sketch.id.clone())),
        }),
    );
    let sketch_id = sketch.id.clone();
    model.sketches.push(sketch);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(losses.is_empty());
    assert_eq!(model.product_definitions[0].sketches, [sketch_id]);
    assert!(model.product_definitions[1].sketches.is_empty());
}

#[test]
fn product_history_owner_without_component_namespace_keeps_document_scope() {
    let mut native = native();
    native.design_parameter_scopes = vec![DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:design-parameter-scope#5",
        DesignFeatureKind::Extrude,
        5,
    )];
    let mut model = model(&native);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(model.features[0].product_definition.is_none());
    assert!(losses.is_empty());
}

#[test]
fn product_history_owner_uses_parameter_scope_before_parameter_record() {
    use crate::records::parameters::{
        DesignParameter, DesignParameterDraft, DesignParameterOwner, DesignParameterOwnerWire,
        DesignParameterSource,
    };

    let mut native = native();
    let mut model = model(&native);
    model.features.clear();
    let parameter = DesignParameter::try_from(DesignParameterDraft {
        id: "f3d:Design/BulkStream.dat:design-parameter#50".into(),
        byte_offset: 0,
        class_tag: "301".to_owned().try_into().unwrap(),
        record_index: 50,
        source_ordinal: 0,
        source: DesignParameterSource::new("AlongDistance".into(), Some(51), None).unwrap(),
        expression: "2".into(),
        expression_offset: 40,
        source_kind_offset: 60,
        unit: None,
        name: "distance".into(),
        name_offset: 80,
        evaluated_value: 2.0,
        evaluated_value_offset: 90,
    })
    .unwrap();
    native.design_parameter_owners.push(
        DesignParameterOwner::try_from(DesignParameterOwnerWire {
            id: "f3d:Design/BulkStream.dat:design-parameter-owner#51".into(),
            byte_offset: 0,
            frame_length: 99,
            class_tag: "302".to_owned().try_into().unwrap(),
            record_index: 51,
            scope_record_index: 20,
            local_ordinal: 0,
            evaluated_value: 2.0,
            evaluated_value_offset: 40,
            parameter_record_index: 50,
            owned_ordinal: 0,
            variant: None,
            companion_record_index: 52,
        })
        .unwrap(),
    );
    model
        .parameters
        .push(cadmpeg_ir::features::parameters::DesignParameter {
            id: crate::ids::neutral_parameter_id(&parameter),
            product_definition: None,
            owner: None,
            ordinal: 0,
            name: "distance".into(),
            expression: "2".into(),
            display: None,
            value: None,
            dependencies: DistinctMembers::default(),
            properties: BTreeMap::default(),
            pmi: None,
            native_ref: Some(parameter.id.clone()),
        });
    native.design_parameters.push(parameter);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(losses.is_empty());
    assert_eq!(
        model.parameters[0].product_definition.as_ref(),
        Some(&model.product_definitions[0].id)
    );
}

#[test]
fn product_history_owner_refuses_outputs_from_another_definition() {
    let native = native();
    let mut model = model(&native);
    let owned: cadmpeg_ir::ids::BodyId = "test:model:body#owned".try_into().unwrap();
    let foreign: cadmpeg_ir::ids::BodyId = "test:model:body#foreign".try_into().unwrap();
    model.product_definitions[0].bodies = vec![owned.clone()];
    model.product_definitions[1].bodies = vec![foreign.clone()];
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![owned.clone(), foreign]).unwrap());
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert_eq!(model.features[0].evaluation.outputs(), &[owned]);
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code, F3dLossCode::ScopeOutputOwnerMismatch.kind());
}

#[test]
fn product_history_owner_follows_the_one_definition_holding_every_output() {
    let native = native();
    let mut model = model(&native);
    let body: cadmpeg_ir::ids::BodyId = "test:model:body#child".try_into().unwrap();
    model.product_definitions[1].bodies = vec![body.clone()];
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![body.clone()]).unwrap());
    let holder = model.product_definitions[1].id.clone();
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert_eq!(model.features[0].product_definition, Some(holder));
    assert_eq!(model.features[0].evaluation.outputs(), &[body]);
    assert!(losses.is_empty(), "{losses:?}");
}

fn sketch_model(native: &F3dNative, sketch_id: &str) -> (Model, cadmpeg_ir::sketches::SketchId) {
    let mut model = model(native);
    let sketch: cadmpeg_ir::sketches::Sketch = json::from_value(cadmpeg_core::json!({
        "id": sketch_id,
        "placement": {"kind": "unresolved"},
        "profiles": []
    }))
    .unwrap();
    let id = sketch.id.clone();
    model.sketches.push(sketch);
    (model, id)
}

fn bind_sketch(model: &mut Model, feature: usize, sketch: &cadmpeg_ir::sketches::SketchId) {
    model.features[feature].evaluation =
        cadmpeg_ir::features::evaluation::FeatureEvaluation::from_definition(
            FeatureDefinition::Operation(FeatureOperation::Sketch {
                sketch: SketchFeatureBinding::Planar(Some(sketch.clone())),
            }),
        );
}

fn is_unbound_sketch(model: &Model, feature: usize) -> bool {
    matches!(
        model.features[feature].evaluation.definition(),
        FeatureDefinition::Operation(FeatureOperation::Sketch {
            sketch: SketchFeatureBinding::Planar(None),
        })
    )
}

#[test]
fn product_history_owner_follows_the_collection_definition_of_a_sketch() {
    let native = native();
    let (mut model, sketch_id) = sketch_model(&native, "test:model:sketch#profile");
    model.product_definitions[1]
        .sketches
        .push(sketch_id.clone());
    bind_sketch(&mut model, 0, &sketch_id);
    let holder = model.product_definitions[1].id.clone();
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(losses.is_empty(), "{losses:?}");
    assert!(model.product_definitions[0].sketches.is_empty());
    assert_eq!(
        model.product_definitions[1].sketches,
        std::slice::from_ref(&sketch_id)
    );
    assert_eq!(model.features[0].product_definition, Some(holder));
    assert!(matches!(
        model.features[0].evaluation.definition(),
        FeatureDefinition::Operation(FeatureOperation::Sketch {
            sketch: SketchFeatureBinding::Planar(Some(bound)),
        }) if *bound == sketch_id
    ));
}

#[test]
fn product_history_owner_keeps_sketch_native_when_two_definitions_list_it() {
    let native = native();
    let (mut model, sketch_id) = sketch_model(&native, "test:model:sketch#profile");
    for definition in &mut model.product_definitions {
        definition.sketches.push(sketch_id.clone());
    }
    bind_sketch(&mut model, 0, &sketch_id);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(is_unbound_sketch(&model, 0));
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code, F3dLossCode::ScopeSketchOwnerMismatch.kind());
}

#[test]
fn product_history_owner_keeps_sketch_native_when_two_clusters_claim_it() {
    let native = native();
    let (mut model, sketch_id) = sketch_model(&native, "test:model:sketch#profile");
    bind_sketch(&mut model, 0, &sketch_id);
    bind_sketch(&mut model, 1, &sketch_id);
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert!(!is_unbound_sketch(&model, 0));
    assert!(is_unbound_sketch(&model, 1));
    assert_eq!(model.product_definitions[0].sketches, [sketch_id]);
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code, F3dLossCode::ScopeSketchOwnerMismatch.kind());
}

#[test]
fn product_history_owner_without_member_definition_is_released() {
    let native = native();
    let mut model = model(&native);
    let member_root = crate::ids::archive_product_definition_id();
    model.features[0].product_definition = Some(member_root);
    let kept = model.product_definitions[1].id.clone();
    model.features[1].product_definition = Some(kept.clone());
    let definitions = model.product_definitions.clone();
    release_unbound(&mut model);
    assert_eq!(model.features[0].product_definition, None);
    assert_eq!(model.features[1].product_definition, Some(kept));
    assert_eq!(model.product_definitions, definitions);
}

fn sketch_feature(native: &F3dNative, name: &str) -> cadmpeg_ir::features::Feature {
    let sketch: cadmpeg_ir::sketches::SketchId =
        format!("test:model:sketch#{name}").try_into().unwrap();
    let mut row = model(native).features.remove(0);
    row.id = format!("test:model:feature#{name}").try_into().unwrap();
    row.evaluation = cadmpeg_ir::features::evaluation::FeatureEvaluation::from_definition(
        FeatureDefinition::Operation(FeatureOperation::Sketch {
            sketch: SketchFeatureBinding::Planar(Some(sketch)),
        }),
    );
    row
}

#[test]
fn product_history_owner_moves_a_consumed_sketch_with_its_feature() {
    let native = native();
    let mut model = model(&native);
    let body: cadmpeg_ir::ids::BodyId = "test:model:body#child".try_into().unwrap();
    model.product_definitions[1].bodies = vec![body.clone()];
    let sketch = sketch_feature(&native, "profile");
    let sketch_id = sketch.id.clone();
    model.features.push(sketch);
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![body]).unwrap());
    model.features[0].dependencies = DistinctMembers::try_from(vec![sketch_id.clone()]).unwrap();
    let holder = model.product_definitions[1].id.clone();
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    let moved = model
        .features
        .iter()
        .find(|row| row.id == sketch_id)
        .unwrap();
    assert_eq!(moved.product_definition, Some(holder));
    assert_eq!(
        model.product_definitions[1].sketches,
        ["test:model:sketch#profile".try_into().unwrap()]
    );
    assert!(model.product_definitions[0].sketches.is_empty());
}

#[test]
fn product_history_owner_keeps_a_collection_listed_sketch_when_its_consumer_moves() {
    let native = native();
    let mut model = model(&native);
    let body: cadmpeg_ir::ids::BodyId = "test:model:body#child".try_into().unwrap();
    model.product_definitions[1].bodies = vec![body.clone()];
    let sketch = sketch_feature(&native, "listed");
    let sketch_id = sketch.id.clone();
    let listed: cadmpeg_ir::sketches::SketchId = "test:model:sketch#listed".try_into().unwrap();
    model.product_definitions[0].sketches = vec![listed.clone()];
    model.features.push(sketch);
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![body]).unwrap());
    model.features[0].dependencies = DistinctMembers::try_from(vec![sketch_id.clone()]).unwrap();
    let listing = model.product_definitions[0].id.clone();
    let consumer = model.product_definitions[1].id.clone();
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert_eq!(model.features[0].product_definition, Some(consumer));
    let kept = model
        .features
        .iter()
        .find(|row| row.id == sketch_id)
        .unwrap();
    assert_eq!(kept.product_definition, Some(listing));
    assert_eq!(model.product_definitions[0].sketches, [listed]);
    assert!(model.product_definitions[1].sketches.is_empty());
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn product_history_owner_keeps_a_sketch_still_consumed_by_its_old_definition() {
    let native = native();
    let mut model = model(&native);
    let body: cadmpeg_ir::ids::BodyId = "test:model:body#child".try_into().unwrap();
    model.product_definitions[1].bodies = vec![body.clone()];
    let sketch = sketch_feature(&native, "shared");
    let sketch_id = sketch.id.clone();
    model.features.push(sketch);
    let mut stay = model.features[0].clone();
    stay.id = "test:model:feature#stay".try_into().unwrap();
    stay.dependencies = DistinctMembers::try_from(vec![sketch_id.clone()]).unwrap();
    model.features.push(stay);
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![body]).unwrap());
    model.features[0].dependencies = DistinctMembers::try_from(vec![sketch_id.clone()]).unwrap();
    let old = model.product_definitions[0].id.clone();
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    let kept = model
        .features
        .iter()
        .find(|row| row.id == sketch_id)
        .unwrap();
    assert_eq!(kept.product_definition, Some(old));
}

fn attach(
    native: &F3dNative,
    model: &mut Model,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    attach_with_implicit_roots(native, model, losses, &BTreeSet::new())
}

fn attach_with_implicit_roots(
    native: &F3dNative,
    model: &mut Model,
    losses: &mut Vec<LossNote>,
    implicit_roots: &BTreeSet<ProductDefinitionId>,
) -> Result<(), CodecError> {
    let mut ir = cadmpeg_ir::CadIr::empty();
    ir.model = std::mem::take(model);
    let attached = super::attach_with_implicit_roots(native, &mut ir, losses, implicit_roots);
    *model = ir.model;
    attached
}

#[test]
fn product_history_implicit_root_uses_archive_owner_until_release() {
    let mut native = native();
    native.design_component_naming_spaces.truncate(1);
    let mut model = model(&native);
    let root = model.product_definitions.remove(0).id;
    let mut losses = Vec::new();
    attach_with_implicit_roots(&native, &mut model, &mut losses, &BTreeSet::from([root])).unwrap();
    assert!(losses.is_empty());
    assert!(model
        .features
        .iter()
        .all(|feature| feature.product_definition
            == Some(crate::ids::archive_product_definition_id())));
    release_unbound(&mut model);
    assert!(model
        .features
        .iter()
        .all(|feature| feature.product_definition.is_none()));
}

#[test]
fn unadmitted_output_membership_retains_every_output_and_releases_the_owner() {
    let mut native = native();
    let mut model = model(&native);
    let owned: cadmpeg_ir::ids::BodyId = "f3d:brep/owned.smbh/brep:entity#1".try_into().unwrap();
    let unadmitted: cadmpeg_ir::ids::BodyId =
        "f3d:brep/unadmitted.smbh/brep:entity#1".try_into().unwrap();
    model.product_definitions[0].bodies = vec![owned.clone()];
    model.product_definitions[1].bodies = vec![unadmitted.clone()];
    native.design_body_bindings.push(
        json::from_value(cadmpeg_core::json!({
            "id": "f3d:Design/BulkStream.dat:design-body-binding#1000",
            "stream": "Design/BulkStream.dat",
            "pair_count": 1, "pair_ordinal": 0,
            "asm_body_key": 11, "asm_body_key_offset": 1000,
            "entity_suffix": 900, "entity_suffix_offset": 1008,
            "blob_name": "BREP.", "blob_name_offset": 1032,
            "body": unadmitted,
        }))
        .unwrap(),
    );
    let outputs = vec![owned, unadmitted];
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::try_from(outputs.clone()).unwrap());
    let mut losses = Vec::new();
    attach(&native, &mut model, &mut losses).unwrap();
    assert_eq!(model.features[0].evaluation.outputs(), outputs.as_slice());
    assert!(model.features[0].product_definition.is_none());
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::ScopeOutputOwnerUnresolved.kind()
    );
}

#[test]
fn a_captured_base_feature_keeps_its_component_when_its_consumer_moves() {
    let native = native();
    let mut model = model(&native);
    let source = model.product_definitions[0].id.clone();
    let target = model.product_definitions[1].id.clone();
    model.features[0].product_definition = Some(source.clone());
    model.features[1].product_definition = Some(target.clone());
    let generator = model.features[0].id.clone();
    model.features[1].dependencies.insert(generator);
    let prefix = crate::ids::feature_input_prefix(&model.features[0].id, 92);
    model.features[0]
        .evaluation
        .set_definition(FeatureDefinition::Operation(
            FeatureOperation::BaseFeature {
                bodies: BodySelection::Historical {
                    state: crate::ids::history_input_state_id(&prefix),
                    bodies: vec![crate::ids::history_input_body_id(&prefix, 1)]
                        .try_into()
                        .unwrap(),
                    native: "f3d:test:scope#derived".to_owned().try_into().unwrap(),
                },
            },
        ));
    let consumer = model.features[1].id.clone();
    follow_consumed_inputs(&mut model, vec![(consumer, target)], &BTreeMap::new()).unwrap();
    assert_eq!(model.features[0].product_definition, Some(source));
}

#[test]
fn extrude_keeps_its_historical_output_and_owner_after_join_consumption() {
    use cadmpeg_ir::history_body::{BodyTopology, HistoryBody, HistoryStateRef};
    let native = native();
    let mut model = model(&native);
    for (feature, op) in model.features.iter_mut().zip(["new_body", "join"]) {
        feature.evaluation.set_definition(json::from_value(cadmpeg_core::json!({
            "kind": "operation", "value": {"kind": "extrude", "value": {
                "profile": {"kind": "planar", "value": {"kind": "native", "value": "test:profile"}},
                "direction": {"kind": "explicit", "vector": {"x": 0.0, "y": 0.0, "z": 1.0}},
                "start": {"kind": "profile_plane"},
                "extent": {"kind": "one_sided", "side": {"termination": {"kind": "blind", "length": 4.0}}},
                "op": op, "solid": true
            }}
        })).unwrap());
    }
    let owner = model.product_definitions[0].id.clone();
    let mut x = cadmpeg_ir::examples::unit_cube()
        .unwrap()
        .geometry
        .bodies
        .remove(0);
    x.id = "test:history:body#x".try_into().unwrap();
    let mut y = x.clone();
    y.id = "test:model:body#y".try_into().unwrap();
    model.product_definitions[0].bodies = vec![y.id.clone()];
    model.product_definitions[1].bodies.clear();
    let a = model.features[0].id.clone();
    model.history_bodies.push(HistoryBody {
        id: "test:history:nest#x".try_into().unwrap(),
        produced_by: Some(a.clone()),
        consumed_by: Some(model.features[1].id.clone()),
        state_of: None,
        state: HistoryStateRef {
            ordinal: 0,
            identifier: 1,
        },
        topology: Box::new(BodyTopology::new(x.clone())),
    });
    model.features[0]
        .evaluation
        .set_outputs(DistinctMembers::default());
    crate::history::feature_outputs::attach_historical_outputs(
        &mut model.features,
        &model.history_bodies,
        &[crate::history::feature_outputs::HistoricalOutput {
            feature: a,
            history: 0,
            state: 1,
            slot: 1,
            selectors: vec![1],
        }],
    )
    .unwrap();
    let mut ir = cadmpeg_ir::CadIr::empty();
    ir.model = model;
    ir.geometry.bodies.push(y.clone());
    let mut losses = Vec::new();
    super::attach_with_implicit_roots(&native, &mut ir, &mut losses, &BTreeSet::new()).unwrap();
    assert_eq!(ir.model.features[0].evaluation.outputs(), &[x.id.clone()]);
    assert_eq!(
        ir.model.features[0].product_definition.as_ref(),
        Some(&owner)
    );
    assert_eq!(ir.geometry.bodies.len(), 1);
    assert_eq!(ir.geometry.bodies[0].id, y.id);
    assert_eq!(ir.model.history_bodies[0].state.identifier, 1);
    let fidelity =
        cadmpeg_ir::SourceFidelity::new(cadmpeg_ir::hash::digest::Sha256Digest::digest(b""));
    for report in [
        cadmpeg_ir::validate_neutral(&ir, Vec::new()).unwrap(),
        cadmpeg_ir::validate_neutral_with_source_fidelity(&ir, &fidelity, Vec::new()).unwrap(),
    ] {
        assert!(
            report
                .findings
                .iter()
                .all(|finding| !finding.message.starts_with("unresolved typed reference")),
            "{:?}",
            report.findings
        );
    }

    assert!(losses.is_empty());
    ir.model.history_bodies.clear();
    let report = cadmpeg_ir::validate_neutral(&ir, Vec::new()).unwrap();
    // This validator reports the feature output as a missing output body before
    // the typed-reference walk; the walk then skips the duplicate.
    assert!(report.findings.iter().any(|finding| {
        finding.message == format!("references missing output body `{}`", x.id)
            || finding.message == format!("unresolved typed reference {}", x.id)
    }));
}

#[test]
fn a_stored_history_interval_keeps_its_body_owner() {
    let native = native();
    let mut model = model(&native);
    let body = cadmpeg_ir::ids::BodyId::mint("test:model:body#1").unwrap();
    let owner = model.product_definitions[0].id.clone();
    model.product_definitions[0].bodies.push(body.clone());
    let mut interval = model.features[0].clone();
    interval.id = crate::ids::body_history_tail_feature_id(&body);
    interval.native_ref = Some("f3d:panel.smbh:asm-delta-state#64".into());
    interval.product_definition = Some(owner.clone());
    interval
        .evaluation
        .set_outputs(DistinctMembers::try_from(vec![body]).unwrap());
    let id = interval.id.clone();
    model.features.push(interval);
    attach(&native, &mut model, &mut Vec::new()).unwrap();
    assert_eq!(
        model
            .features
            .iter()
            .find(|feature| feature.id == id)
            .unwrap()
            .product_definition,
        Some(owner)
    );
}
