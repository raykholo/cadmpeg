// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design_v11::body::tests::entity;
use crate::test_support::origin_types::origin_design_types;
use cadmpeg_ir::design::construction::InputReference;
use cadmpeg_ir::design::selection::{PickTarget, PrincipalEntity};

fn operation(
    origin: [f64; 3],
    direction: [f64; 3],
    anchor: &serde_json::Value,
) -> FeatureOperation {
    json::from_value(cadmpeg_core::json!({
        "kind": "revolve", "value": {
            "profile": {"at": {"kind": "input"}, "picks": {"kind": "unread"}},
            "axis": {
                "inputs": [{"reference": {"kind": "picks", "value": {
                    "at": anchor, "picks": {"kind": "named", "value": [{
                        "target": {"kind": "native", "value": {}},
                        "native": {"codec": "f3d", "value": {"kind": "integers", "value": [101]}}
                    }]}
                }}}], "after": [], "resolved_in": {},
                "resolved": {"origin": origin, "direction": direction}
            },
            "output": {}, "native_options": {}, "source_settings": {}
        }
    }))
    .unwrap()
}

#[test]
fn registered_origin_axes_bind_without_current_geometry_and_keep_the_native_selector() {
    for (ordinal, direction, expected) in [
        (0, [1.0, 0.0, 0.0], PrincipalEntity::XAxis),
        (1, [0.0, -1.0, 0.0], PrincipalEntity::YAxis),
        (2, [0.0, 0.0, 1.0], PrincipalEntity::ZAxis),
    ] {
        let (operation, marks, losses) = run(
            operation([0.0; 3], direction, &cadmpeg_core::json!({"kind":"input"})),
            Some(500 + ordinal),
        );
        let pick = pick(&operation);
        assert_eq!(
            pick.target,
            PickTarget::Principal {
                entity: expected,
                container: None
            }
        );
        assert_eq!(super::super::integer_native_record(pick), Some(101));
        assert!(pick.resolved.is_none());
        assert_eq!(marks.len(), 1);
        assert_eq!(marks[0].exactness, Exactness::Inferred);
        assert_eq!(losses.len(), 1);
        assert_eq!(
            losses[0].code,
            F3dLossCode::FeatureRevolveOriginAxisAssumed.kind()
        );
    }
}

#[test]
fn missing_registration_displaced_axis_disagreement_and_current_anchor_keep_native() {
    for (origin, direction, anchor, identity) in [
        ([0.0; 3], [1.0, 0.0, 0.0], "input", None),
        ([1.0, 0.0, 0.0], [1.0, 0.0, 0.0], "input", Some(500)),
        ([0.0; 3], [0.0, 1.0, 0.0], "input", Some(500)),
        ([0.0; 3], [1.0, 0.0, 0.0], "current", Some(500)),
    ] {
        let (operation, marks, losses) = run(
            operation(origin, direction, &cadmpeg_core::json!({"kind":anchor})),
            identity,
        );
        assert_eq!(pick(&operation).target, PickTarget::Native { within: None });
        assert!(marks.is_empty());
        assert_eq!(losses.len(), 1);
        assert_eq!(
            losses[0].code,
            F3dLossCode::FeatureDesignOperandNative.kind()
        );
    }
}

fn pick(operation: &FeatureOperation) -> &cadmpeg_ir::design::selection::Picked {
    let FeatureOperation::Revolve(revolve) = operation else {
        panic!("Revolve")
    };
    let Some(InputReference::Picks(selection)) =
        &revolve.axis.as_ref().unwrap().inputs[0].reference
    else {
        panic!("selection")
    };
    let Picks::Named(members) = &selection.picks else {
        panic!("named")
    };
    &members.as_slice()[0]
}

fn run(
    operation: FeatureOperation,
    identity: Option<u64>,
) -> (
    FeatureOperation,
    Vec<Mark>,
    Vec<cadmpeg_ir::report::loss::LossNote>,
) {
    let scope = scope_at(DesignFeatureKind::Revolve, SCOPE);
    let feat = feature("f3d:model:feature#revolve-1", Some(&scope.id), operation);
    let id = feat.id.clone();
    let previous = feature(
        "f3d:model:feature#before-revolve",
        None,
        FeatureOperation::unresolved(OperationFamily::Extrude),
    );
    let previous_id = previous.id.clone();
    let (mut ir, definition) = base_ir(
        vec![previous, feat],
        Some((&previous_id, Topology::default())),
    );
    let mut records = Records::default();
    records.design_parameter_scopes.push(scope);
    records.design_types = origin_design_types("f3d:Design/MetaStream.dat", 500);
    if let Some(identity) = identity {
        records
            .design_entity_selection_operands
            .push(entity(101, identity, None));
    }
    let mut marks = Vec::new();
    let mut losses = vec![F3dLossCode::FeatureDesignOperandNative.note(format!(
        "feature {id}: the design operation states all or part of axis in the terms of the source alone."
    ))];
    resolve(
        &mut ir,
        &records,
        &definition,
        &Inputs {
            scope_histories: &HashMap::new(),
            body_tails: &[],
            bound_move_faces: &BTreeSet::new(),
        },
        &mut marks,
        &mut losses,
    )
    .unwrap();
    (
        ir.design.features.remove(1).definition.operation,
        marks,
        losses,
    )
}
