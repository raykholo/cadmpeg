// SPDX-License-Identifier: Apache-2.0
//! Edge picks of sketch derivations anchored at stored history states.

use super::*;

#[test]
fn sketch_derivation_edge_picks_use_the_stored_input_state() {
    use crate::records::feature::scope::DesignParameterScope;
    use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
    use cadmpeg_ir::design::ops::sketch::{
        Derivation, DerivationMode, EntityDefinition, EntityForm, SketchEntity,
    };
    use cadmpeg_ir::design::options::NativeOptions;

    for mode in [
        DerivationMode::Project,
        DerivationMode::Include,
        DerivationMode::Intersect,
    ] {
        for stored in [true, false] {
            for intervening in [false, true] {
                let creator = feature(
                    "f3d:design:feature#creator",
                    None,
                    FeatureOperation::unresolved(OperationFamily::Extrude),
                );
                let sketch_id = SketchId::mint("f3d:design:sketch#derived").unwrap();
                let sketch_scope = DesignParameterScope::empty(
                    &format!("{STREAM}:scope#{SCOPE}"),
                    DesignFeatureKind::Sketch,
                    SCOPE,
                );
                let sketch_feature = feature(
                    "f3d:design:feature#sketch",
                    Some(&sketch_scope.id),
                    FeatureOperation::Sketch(sketch_id.clone()),
                );
                let mut topology = Topology::default();
                topology.edges.push(bare_edge("f3d:brep:entity#20"));
                let creator_id = creator.id.clone();
                let mut features = vec![creator];
                let intermediate = feature(
                    "f3d:design:feature#intervening",
                    None,
                    FeatureOperation::unresolved(OperationFamily::Extrude),
                );
                let second = feature(
                    "f3d:design:feature#second-intervening",
                    None,
                    FeatureOperation::unresolved(OperationFamily::Extrude),
                );
                if intervening {
                    features.push(intermediate);
                    features.push(second);
                }
                features.push(sketch_feature);
                let (mut ir, scope_def) =
                    base_ir(features, stored.then_some((&creator_id, topology)));
                ir.design.sketch_entities.push(SketchEntity {
                    id: SketchEntityId::mint("f3d:design:sketch-entity#derived").unwrap(),
                    sketch: sketch_id,
                    definition: EntityDefinition::Defined {
                        form: Box::new(EntityForm::Derived(Box::new(Derivation {
                            mode: mode.clone(),
                            source: crate::design_v11::read::record(201_u32),
                            piece: None,
                            link: None,
                        }))),
                        solved: None,
                    },
                    roles: Vec::new(),
                    construction: None,
                    centerline: None,
                    native: None,
                    native_options: NativeOptions::new(),
                    source_settings: NativeOptions::new(),
                    native_ref: None,
                });
                let mut records = Records::default();
                records.design_parameter_scopes.push(sketch_scope);
                let mut selected = group(0, 200, &[201], DesignOperandRole::ROLE_0X9);
                selected.selected = Some(DesignGroupSelection {
                    entity: DesignGroupEntity::Edge,
                    state_id: 1,
                    slots: vec![20],
                    member_slots: vec![Some(20)],
                    inferred: false,
                    member_evidence: Vec::new(),
                });
                records.design_construction_operand_groups.push(selected);
                let mut losses = Vec::new();
                resolve(
                    &mut ir,
                    &records,
                    &scope_def,
                    &Inputs {
                        scope_histories: &HashMap::new(),
                        body_tails: &[],
                        bound_move_faces: &BTreeSet::new(),
                    },
                    &mut Vec::new(),
                    &mut losses,
                )
                .unwrap();
                let EntityDefinition::Defined { form, .. } =
                    &ir.design.sketch_entities[0].definition
                else {
                    panic!("defined entity");
                };
                let EntityForm::Derived(derivation) = form.as_ref() else {
                    panic!("derived entity");
                };
                assert_eq!(derivation.mode, mode);
                assert_eq!(derivation.source.at, Anchor::Input);
                assert!(
                    !losses
                        .iter()
                        .any(|loss| loss.code
                            == F3dLossCode::DesignSketchDerivationPickAssumed.kind())
                );
                let Picks::Named(picks) = &derivation.source.picks else {
                    panic!("named picks");
                };
                assert_eq!(
                    picks.as_slice()[0].resolved,
                    (stored && !intervening).then(|| vec![EntityRef::Edge(
                        EdgeId::mint("f3d:brep:entity#20").unwrap()
                    )])
                );
                assert!(picks.as_slice()[0].native.is_some());
            }
        }
    }
}

#[derive(Clone, Copy, PartialEq)]
enum OtherState {
    /// Only the state after the later feature holds the edge.
    Later,
    /// The state after an earlier feature also holds it.
    Preceding,
    /// The history state entering the sketch lacks the edge.
    NotEntering,
    /// No stored state holds the edge.
    NotStored,
    /// The source recipe selects no edge.
    NoSlot,
}

#[test]
fn a_derivation_pick_without_an_entering_state_binds_the_nearest_state_that_holds_its_edge() {
    use crate::history_records::{AsmDeltaState, AsmHistoricalTopology};
    use crate::records::feature::scope::DesignParameterScope;
    use crate::records::topology::edge_identity::DesignEdgeOperand;
    use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
    use cadmpeg_ir::design::ops::sketch::{
        Derivation, DerivationMode, EntityDefinition, EntityForm, SketchEntity,
    };
    use cadmpeg_ir::design::options::NativeOptions;
    const HISTORY: &str = "f3d:asset/Breps.BlobParts/BREP.a.smbh:asm-history#1";
    const EDGE: &str = "f3d:brep/a.smbh/brep:entity#20";

    for case in [
        OtherState::Later,
        OtherState::Preceding,
        OtherState::NotEntering,
        OtherState::NotStored,
        OtherState::NoSlot,
    ] {
        let sketch_scope = DesignParameterScope::empty(
            &format!("{STREAM}:scope#{SCOPE}"),
            DesignFeatureKind::Sketch,
            SCOPE,
        );
        let mut later_scope = DesignParameterScope::empty(
            &format!("{STREAM}:scope#{}", SCOPE + 1),
            DesignFeatureKind::Fillet,
            SCOPE + 1,
        );
        later_scope
            .try_edit(|draft| {
                draft.previous_history_state_id = Some(4);
                draft.layout_fixture_tail();
            })
            .unwrap();
        let sketch_id = SketchId::mint("f3d:design:sketch#derived").unwrap();
        let extrude = |id: &str, native_ref: Option<&str>| {
            feature(
                id,
                native_ref,
                FeatureOperation::unresolved(OperationFamily::Extrude),
            )
        };
        let features = vec![
            extrude("f3d:design:feature#creator", None),
            extrude("f3d:design:feature#middle", None),
            feature(
                "f3d:design:feature#sketch",
                Some(&sketch_scope.id),
                FeatureOperation::Sketch(sketch_id.clone()),
            ),
            extrude("f3d:design:feature#later", Some(&later_scope.id)),
        ];
        let creator = features[0].id.clone();
        let later = features[3].id.clone();
        let edges = |name: &str| {
            let mut topology = Topology::default();
            topology.edges.push(bare_edge(name));
            topology
        };
        let stored = if case == OtherState::NotStored {
            "f3d:brep/a.smbh/brep:entity#99"
        } else {
            EDGE
        };
        let (mut ir, scope_def) = base_ir(features, Some((&later, edges(stored))));
        if case == OtherState::Preceding {
            let mut evaluation = ir.design.evaluations[0].clone();
            evaluation.id = EvaluationId::mint("f3d:eval:evaluation#after-0").unwrap();
            evaluation.of = Evaluated::State(Position::After(Member::Feature(creator.clone())));
            ir.design.evaluations.push(evaluation);
        }
        ir.design.sketch_entities.push(SketchEntity {
            id: SketchEntityId::mint("f3d:design:sketch-entity#derived").unwrap(),
            sketch: sketch_id,
            definition: EntityDefinition::Defined {
                form: Box::new(EntityForm::Derived(Box::new(Derivation {
                    mode: DerivationMode::Project,
                    source: crate::design_v11::read::record(201_u32),
                    piece: None,
                    link: None,
                }))),
                solved: None,
            },
            roles: Vec::new(),
            construction: None,
            centerline: None,
            native: None,
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
            native_ref: None,
        });

        let mut operand = cadmpeg_core::json!({
            "id": format!("{STREAM}:design-edge-operand#201"),
            "scope_record_index": SCOPE,
            "scope_reference_ordinal": 0, "record_index": 201, "byte_offset": 10,
            "class_tag": "346", "paired_byte_offset": 20, "paired_class_tag": "262",
            "recipe_record_index": 204, "recipe_record_byte_offset": 30,
            "recipe_id": "recipe", "recipe_prefix_offset": 41, "recipe_prefix_bytes": "",
            "recipe_references": [], "recipe_program_offset": 50, "recipe_program": [],
            "next_record_index": 4, "next_byte_offset": 100
        });
        if case != OtherState::NoSlot {
            operand["resolved_edge_slot"] = cadmpeg_core::json!(20);
        }
        let operand: DesignEdgeOperand = json::from_value(operand).unwrap();
        let mut records = Records::default();
        records.design_edge_operands.push(operand);
        records.design_parameter_scopes.push(sketch_scope);
        records.design_parameter_scopes.push(later_scope.clone());
        let state = AsmDeltaState {
            id: format!("{HISTORY}:state#4"),
            parent: HISTORY.to_owned(),
            byte_offset: 0,
            state_id: 4,
            version_flag: 1,
            state_flag: 0,
            previous_ref: None,
            next_ref: None,
            node_index: 0,
            partner_ref: None,
            owner_ref: 0,
            bulletin_boards: Vec::new(),
            records: Vec::new(),
            transition: None,
        };
        let topology = AsmHistoricalTopology {
            edges: vec![if case == OtherState::NotEntering {
                21
            } else {
                20
            }],
            ..AsmHistoricalTopology::default()
        };
        records
            .histories
            .push(crate::test_support::history::history(
                HISTORY.to_owned(),
                0,
                None,
                false,
                vec![(state, Some(topology), Vec::new())],
            ));

        let mut losses = Vec::new();
        resolve(
            &mut ir,
            &records,
            &scope_def,
            &Inputs {
                scope_histories: &HashMap::from([(later_scope.id.clone(), HISTORY.to_owned())]),
                body_tails: &[],
                bound_move_faces: &BTreeSet::new(),
            },
            &mut Vec::new(),
            &mut losses,
        )
        .unwrap();

        let EntityDefinition::Defined { form, .. } = &ir.design.sketch_entities[0].definition
        else {
            panic!("defined entity");
        };
        let EntityForm::Derived(derivation) = form.as_ref() else {
            panic!("derived entity");
        };
        let Picks::Named(picks) = &derivation.source.picks else {
            panic!("named picks");
        };
        let anchor =
            |feature: &FeatureId| Anchor::Pinned(Position::After(Member::Feature(feature.clone())));
        let (at, resolved) = match case {
            OtherState::Later => (anchor(&later), true),
            OtherState::Preceding => (anchor(&creator), true),
            OtherState::NotEntering | OtherState::NotStored | OtherState::NoSlot => {
                (Anchor::Input, false)
            }
        };
        assert_eq!(derivation.source.at, at);
        assert_eq!(
            picks.as_slice()[0].resolved,
            resolved.then(|| vec![EntityRef::Edge(EdgeId::mint(EDGE).unwrap())])
        );
        assert!(picks.as_slice()[0].native.is_some());
        assert_eq!(
            losses
                .iter()
                .filter(|loss| loss.code == F3dLossCode::DesignSketchDerivationStateAssumed.kind())
                .count(),
            usize::from(resolved)
        );
    }
}
