// SPDX-License-Identifier: Apache-2.0
//! Multi-part features of an assembly (`docs/formats/solidedge.md` §9.19).
#![allow(clippy::unwrap_used, clippy::panic)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ops::assembly::ContextEffect;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{PickContext, PickTarget, Picks, StepRef};
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::topology::Unstated;

use super::decode;
use crate::assembly::occurrence_id;
use crate::features::feature_id;
use crate::test_support::multi_part::{
    multi_part_document, MultiPartSpec, EMBEDDED_FEATURE, FEATURE, PAIRS,
};

const UNREAD: &str = "assembly.feature-unread";

fn decoded(spec: &MultiPartSpec) -> DecodeResult {
    let result = decode(multi_part_document(spec));
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
    result
}

fn feature(result: &DecodeResult) -> &Feature {
    let features = &result.ir().design.features;
    assert_eq!(features.len(), 1);
    assert_eq!(features[0].id, feature_id(FEATURE));
    &features[0]
}

fn count(result: &DecodeResult, code: &str) -> usize {
    let losses = result.report().losses.iter();
    losses.filter(|loss| loss.code.local_code() == code).count()
}

/// The native options of a feature that stays native.
fn native(result: &DecodeResult) -> &NativeOptions {
    let feature = feature(result);
    assert_eq!(feature.unstated, Some(Unstated::Members));
    let FeatureOperation::Native { native_options, .. } = &feature.definition.operation else {
        panic!("a native operation")
    };
    native_options
}

fn integers(options: &NativeOptions, name: &str) -> Vec<i64> {
    let named = options
        .iter()
        .find(|(key, _)| key.as_str() == format!("solidedge:{name}"));
    let Some((_, NativeOption::List(values))) = named else {
        panic!("a list {name}")
    };
    values
        .iter()
        .map(|value| match value {
            NativeOption::Integer(Dimension::Literal(value)) => *value,
            _ => panic!("an integer"),
        })
        .collect()
}

/// The occurrences whose instances the feature changes.
fn participants(feature: &Feature) -> Vec<OccurrenceId> {
    let context = feature.definition.assembly.as_ref().unwrap();
    assert_eq!(context.participants.len(), 1);
    let selection = &context.participants[&Some(ContextEffect::Instances)];
    let Picks::Named(picks) = &selection.picks else {
        return Vec::new();
    };
    let picks = picks.as_slice().iter();
    picks
        .map(|pick| {
            assert_eq!(pick.target, PickTarget::Component);
            let Some(PickContext::Occurrence(path)) = &pick.context else {
                panic!("an occurrence context")
            };
            let [step] = path.0.as_slice() else {
                panic!("one step")
            };
            let StepRef::Occurrence(id) = &step.occurrence else {
                panic!("an occurrence")
            };
            id.clone()
        })
        .collect()
}

#[test]
fn a_multi_part_feature_names_its_occurrences_and_operand_objects() {
    let result = decoded(&MultiPartSpec::default());
    let feature = feature(&result);
    assert_eq!(feature.name.as_deref(), Some("Cut 1"));
    assert_eq!(
        participants(feature),
        [occurrence_id(20), occurrence_id(21)]
    );
    let options = native(&result);
    assert_eq!(integers(options, "multi-part-occurrence-objects"), [20, 21]);
    assert_eq!(
        integers(options, "multi-part-embedded-features"),
        [i64::from(EMBEDDED_FEATURE)]
    );
    assert!(integers(options, "multi-part-other-objects").is_empty());
    assert_eq!(
        integers(options, "multi-part-operand-keys"),
        PAIRS.map(|(key, _)| i64::from(key))
    );
    assert_eq!(
        integers(options, "multi-part-operand-objects"),
        PAIRS.map(|(_, object)| i64::from(object))
    );
    assert_eq!(count(&result, UNREAD), 1);
    assert_eq!(count(&result, "feature.suppression-unread"), 1);
}

#[test]
fn a_multi_part_feature_does_not_change_an_occurrence_or_a_body() {
    let stated = decoded(&MultiPartSpec::default());
    let unread = decoded(&MultiPartSpec {
        keep: Some(4),
        ..MultiPartSpec::default()
    });
    let model = &stated.ir().model;
    assert_eq!(model.occurrences.len(), 2);
    assert_eq!(model.occurrences, unread.ir().model.occurrences);
    assert_eq!(
        model.product_definitions,
        unread.ir().model.product_definitions
    );
    assert!(stated.ir().geometry.bodies.is_empty());
}

#[test]
fn an_occurrence_that_is_not_stated_leaves_the_participants_incomplete() {
    let result = decoded(&MultiPartSpec {
        occurrences: vec![20, 77],
        ..MultiPartSpec::default()
    });
    let feature = feature(&result);
    assert_eq!(participants(feature), [occurrence_id(20)]);
    // One loss for the absent occurrence and one for the operands.
    assert_eq!(count(&result, UNREAD), 2);
}

#[test]
fn an_object_that_does_not_read_states_no_participant() {
    let result = decoded(&MultiPartSpec {
        keep: Some(40),
        ..MultiPartSpec::default()
    });
    assert!(native(&result).is_empty());
    assert!(participants(feature(&result)).is_empty());
    assert_eq!(count(&result, UNREAD), 1);
}
