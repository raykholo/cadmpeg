// SPDX-License-Identifier: Apache-2.0

use super::*;

#[test]
fn later_join_consumption_requests_the_earlier_output_state() {
    let (mut feature, mut scope, _, _) = native_base_feature();
    scope.id = "f3d:Design/BulkStream.dat:design-parameter-scope#1".into();
    feature.native_ref = Some(scope.id.clone());
    let mut consumer = scope_between(2, 1);
    consumer.id = "f3d:Design/BulkStream.dat:design-parameter-scope#2".into();
    let mut history = history_in_source("join.smbh", &[1]);
    let id = history.id.clone();
    let mut states = vec![
        state(2, 2, Some(1), bodies_topology(&[2])),
        state(1, 1, Some(0), bodies_topology(&[1])),
        state(0, 0, None, bodies_topology(&[])),
    ];
    for (state, _, _) in &mut states {
        state.parent = id.clone();
    }
    history = crate::test_support::history::history(id.clone(), 0, None, false, states);
    let pair: crate::records::bodies::DesignBodyBinding = json::from_value(cadmpeg_core::json!({
        "id": "f3d:Design/BulkStream.dat:design-body-binding#0", "stream": "Design/BulkStream.dat",
        "pair_count": 1, "pair_ordinal": 0, "asm_body_key": 99, "asm_body_key_offset": 0,
        "entity_suffix": 80, "entity_suffix_offset": 8, "blob_name": "BREP.join.smbh", "blob_name_offset": 16,
        "history_only": true, "consumers": [1]
    })).unwrap();
    let scope_id = scope.id.clone();
    let bound = crate::history::feature_outputs::bind_feature_outputs_with_history(
        std::slice::from_mut(&mut feature),
        &[scope, consumer],
        &mut [history],
        &[],
        &std::collections::HashMap::from([(scope_id, id)]),
        None,
        &[pair],
    )
    .unwrap();
    assert_eq!(bound.historical.len(), 1);
    assert_eq!(bound.historical[0].state, 1);
    assert_eq!(bound.historical[0].slot, 1);
    assert_eq!(bound.historical[0].selectors, [99]);
    assert!(!bound
        .losses
        .iter()
        .any(|loss| loss.code == crate::loss::F3dLossCode::FeatureOutputBodyUnbound.kind()));
}
