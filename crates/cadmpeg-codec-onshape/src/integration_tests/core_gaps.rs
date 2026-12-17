// SPDX-License-Identifier: Apache-2.0
use crate::test_support::{core_gaps, review::decode};
use cadmpeg_ir::design::feature::FeatureOperation;

#[test]
fn identical_repeated_feature_records_collapse() {
    let decoded = decode(&core_gaps::repeated_identical());
    assert_eq!(decoded.ir().design.features.len(), 3);
    assert!(!decoded
        .report()
        .losses
        .iter()
        .any(|loss| crate::loss::OnshapeLossCode::FeatureReferenceAmbiguous.matches(loss)));
}

#[test]
fn repeated_feature_records_keep_distinct_identities() {
    let decoded = decode(&core_gaps::repeated());
    let features = &decoded.ir().design.features;
    assert_eq!(features.len(), 4);
    assert_ne!(features[1].id, features[2].id);
}

#[test]
fn malformed_scope_keeps_the_extrude_native() {
    let decoded = decode(&core_gaps::malformed_scope());
    assert!(matches!(
        decoded.ir().design.features[1].definition.operation,
        FeatureOperation::Native { .. }
    ));
}

#[test]
fn unreadable_sole_step_keeps_independent_history() {
    let decoded = decode(&core_gaps::unreadable_step());
    assert_eq!(decoded.ir().design.features.len(), 3);
    assert!(decoded
        .report()
        .losses
        .iter()
        .any(|loss| crate::loss::OnshapeLossCode::StepUnreadable.matches(loss)));
}

#[test]
fn repeated_feature_references_charge_an_ambiguity_loss() {
    let decoded = decode(&core_gaps::repeated());
    assert!(decoded
        .report()
        .losses
        .iter()
        .any(|loss| { crate::loss::OnshapeLossCode::FeatureReferenceAmbiguous.matches(loss) }));
}

#[test]
fn created_body_scope_keeps_the_named_creator_after_modification() {
    let decoded = decode(&core_gaps::created_body_after_modification());
    let operation = &decoded.ir().design.features[3].definition.operation;
    let wire = cadmpeg_core::serde_erase::json::to_value(operation).unwrap();
    let target = &wire["value"]["output"]["boolean"]["targets"];
    let serialized = target.to_string();
    assert!(
        serialized.contains(&crate::reader::id("feature", "Plate")),
        "{wire}"
    );
    assert!(
        !serialized.contains(&crate::reader::id("feature", "modifier")),
        "{wire}"
    );
}
