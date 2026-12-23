// SPDX-License-Identifier: Apache-2.0
//! Multi-part features of an assembly (`docs/formats/solidedge.md` §9.19).
#![allow(clippy::unwrap_used, clippy::panic)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ops::assembly::ContextEffect;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection};
use cadmpeg_ir::design::options::{Boolean, BooleanOp, NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{Anchor, PickContext, PickTarget, Picks, StepRef};
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::topology::Unstated;

use super::decode;
use crate::assembly::occurrence_id;
use crate::features::feature_id;
use crate::test_support::multi_part::{
    multi_part_document, MultiPartSpec, EMBEDDED_FEATURE, FEATURE, PROFILE,
};

const ASSUMED: &str = "assembly.feature-operands-assumed";
const UNREAD: &str = "assembly.feature-unread";
const STATE_ASSUMED: &str = "assembly.feature-state-assumed";
const STATE_UNREAD: &str = "feature.suppression-unread";
/// Agreement of a length with the stored one, in millimetres.
const EPS_LENGTH_MM: f64 = 1e-9;

fn decoded(spec: &MultiPartSpec) -> DecodeResult {
    let result = decode(multi_part_document(spec));
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
    result
}

fn literal<T>(value: &Dimension<T>) -> &T {
    let Dimension::Literal(value) = value else {
        panic!("a literal")
    };
    value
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

fn cut(feature: &Feature) -> &Extrude {
    let FeatureOperation::Extrude(extrude) = &feature.definition.operation else {
        panic!("a cut")
    };
    extrude
}

/// The native options of a feature that stays native.
fn native(result: &DecodeResult) -> &NativeOptions {
    let feature = feature(result);
    assert_eq!(feature.unstated, Some(Unstated::Members));
    assert_eq!(count(result, UNREAD), 1);
    assert_eq!(count(result, ASSUMED), 0);
    let FeatureOperation::Native { native_options, .. } = &feature.definition.operation else {
        panic!("a native operation")
    };
    native_options
}

fn option<'a>(options: &'a NativeOptions, name: &str) -> Option<&'a NativeOption> {
    options
        .iter()
        .find(|(key, _)| key.as_str() == format!("solidedge:{name}"))
        .map(|(_, value)| value)
}

fn integers(options: &NativeOptions, name: &str) -> Vec<i64> {
    let Some(NativeOption::List(values)) = option(options, name) else {
        panic!("a list {name}")
    };
    values
        .iter()
        .map(|value| match value {
            NativeOption::Integer(value) => *literal(value),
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
fn a_cutout_through_all_cuts_the_occurrences_that_it_names() {
    let result = decoded(&MultiPartSpec::default());
    let feature = feature(&result);
    assert_eq!(feature.name.as_deref(), Some("Cut 1"));
    assert_eq!(feature.unstated, None);
    assert_eq!(
        participants(feature),
        [occurrence_id(20), occurrence_id(21)]
    );
    let cut = cut(feature);
    assert_eq!(cut.profile.at, Anchor::Current);
    assert_eq!(
        cut.output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets: None
        })
    );
    let Some(Span::Between { start, end }) = &cut.span else {
        panic!("a span between two limits")
    };
    assert!(matches!(
        (start.as_ref(), end.as_ref()),
        (Limit::ThroughAll, Limit::ThroughAll)
    ));
    // Profile side 1 is the left side of the open line.
    let Some(NativeOption::Text(side)) = option(&cut.native_options, "open-profile-side") else {
        panic!("a side of the open profile")
    };
    assert_eq!(literal(side).as_str(), "left");
    let design = &result.ir().design;
    assert_eq!(design.sketches.len(), 1);
    assert_eq!(design.sketches[0].id, crate::sketches::sketch_id(PROFILE));
    assert_eq!(design.sketches[0].owner, feature.id);
    assert_eq!(count(&result, ASSUMED), 1);
    assert_eq!(count(&result, UNREAD), 0);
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
fn a_finite_cutout_takes_its_depth_from_the_embedded_cutout() {
    let finite = [Some(13.0), Some(1.0), Some(2.0)];
    let result = decoded(&MultiPartSpec {
        values: finite,
        slots: finite,
        depth: Some(0.025),
        other_key: Some(9),
        ..MultiPartSpec::default()
    });
    let feature = feature(&result);
    let cut = cut(feature);
    let Some(ExtrudeDirection::ProfileNormal {
        reversed: Some(reversed),
    }) = &cut.direction
    else {
        panic!("a direction along the profile normal")
    };
    assert!(*literal(reversed));
    let Some(Span::Between { start, end }) = &cut.span else {
        panic!("a span between two limits")
    };
    assert!(matches!(start.as_ref(), Limit::AtOrigin));
    let Limit::Amount(depth) = end.as_ref() else {
        panic!("a depth")
    };
    assert!((literal(depth).get() - 25.0).abs() < EPS_LENGTH_MM);
    // The key of the other pair has no known operand.
    assert_eq!(feature.unstated, Some(Unstated::Members));
    assert_eq!(count(&result, UNREAD), 1);
    assert_eq!(count(&result, ASSUMED), 1);
}

#[test]
fn a_pair_that_disagrees_with_its_slot_leaves_the_feature_native() {
    let through = [Some(16.0), Some(6.0), Some(1.0)];
    for changed in 0..3 {
        for value in [Some(2.0), None] {
            let mut values = through;
            values[changed] = value;
            let result = decoded(&MultiPartSpec {
                values,
                ..MultiPartSpec::default()
            });
            let options = native(&result);
            assert_eq!(integers(options, "multi-part-occurrence-objects"), [20, 21]);
            assert_eq!(
                integers(options, "multi-part-embedded-features"),
                [i64::from(EMBEDDED_FEATURE)]
            );
            let keys = integers(options, "multi-part-operand-keys");
            let objects = integers(options, "multi-part-operand-objects");
            assert_eq!(keys.len(), objects.len());
            assert_eq!(keys.last(), Some(&2));
            assert_eq!(objects.last(), Some(&i64::from(PROFILE)));
            assert!(option(options, "profile").is_some());
            assert_eq!(participants(feature(&result)).len(), 2);
        }
    }
}

#[test]
fn a_function_with_unknown_operands_is_named_and_stays_native() {
    let result = decoded(&MultiPartSpec {
        function: "JMSyntheticFunction",
        ..MultiPartSpec::default()
    });
    let Some(NativeOption::Text(name)) = option(native(&result), "multi-part-function") else {
        panic!("a function name")
    };
    assert_eq!(literal(name).as_str(), "JMSyntheticFunction");
    assert_eq!(participants(feature(&result)).len(), 2);
}

#[test]
fn a_feature_without_a_matching_embedded_cutout_stays_native() {
    let moved = MultiPartSpec {
        embedded_origin: [0.0, 0.0, 0.01],
        ..MultiPartSpec::default()
    };
    let absent = MultiPartSpec {
        embedded: false,
        ..MultiPartSpec::default()
    };
    let limits = [Some(15.0), Some(1.0), Some(1.0)];
    let limited = MultiPartSpec {
        values: limits,
        slots: limits,
        ..MultiPartSpec::default()
    };
    for spec in [moved, absent, limited] {
        let result = decoded(&spec);
        assert!(option(native(&result), "profile").is_some());
        assert_eq!(participants(feature(&result)).len(), 2);
    }
}

#[test]
fn an_occurrence_that_is_not_stated_leaves_the_participants_incomplete() {
    let result = decoded(&MultiPartSpec {
        occurrences: vec![20, 77],
        ..MultiPartSpec::default()
    });
    let feature = feature(&result);
    assert_eq!(participants(feature), [occurrence_id(20)]);
    assert_eq!(feature.unstated, Some(Unstated::Members));
    assert_eq!(count(&result, UNREAD), 1);
    cut(feature);
}

#[test]
fn an_object_that_does_not_read_states_no_participant() {
    let result = decoded(&MultiPartSpec {
        keep: Some(40),
        ..MultiPartSpec::default()
    });
    assert!(native(&result).is_empty());
    assert!(participants(feature(&result)).is_empty());
}

#[test]
fn the_parts_of_the_embedded_cutout_state_whether_the_feature_is_suppressed() {
    // Bit 0x10 of the state word states a suppressed part.
    for (parts, suppressed) in [
        (vec![], None),
        (vec![0, 0], Some(false)),
        (vec![0x48, 0x48], Some(false)),
        (vec![0x10, 0x58], Some(true)),
        (vec![0x10, 0], None),
    ] {
        let result = decoded(&MultiPartSpec {
            parts,
            ..MultiPartSpec::default()
        });
        let feature = feature(&result);
        assert_eq!(
            feature.suppressed.as_ref().map(literal).copied(),
            suppressed
        );
        assert_eq!(count(&result, STATE_ASSUMED), 0);
        assert_eq!(
            count(&result, STATE_UNREAD),
            usize::from(suppressed.is_none())
        );
        // The state does not change the operation or the participants.
        cut(feature);
        assert_eq!(participants(feature).len(), 2);
    }
}

#[test]
fn a_suppressed_feature_of_another_form_charges_the_assumed_state() {
    let function = MultiPartSpec {
        function: "JMSyntheticFunction",
        parts: vec![0x10, 0x10],
        ..MultiPartSpec::default()
    };
    let part_function = MultiPartSpec {
        part_function: "JMHoleFunction",
        parts: vec![0x10, 0x10],
        ..MultiPartSpec::default()
    };
    for spec in [function, part_function] {
        let result = decoded(&spec);
        assert_eq!(
            literal(feature(&result).suppressed.as_ref().unwrap()),
            &true
        );
        assert_eq!(count(&result, STATE_ASSUMED), 1);
        assert_eq!(count(&result, STATE_UNREAD), 0);
    }
}

#[test]
fn a_cutout_with_one_selected_part_names_one_occurrence() {
    for selected in [20, 21] {
        let result = decoded(&MultiPartSpec {
            occurrences: vec![selected],
            parts: vec![0],
            ..MultiPartSpec::default()
        });
        let feature = feature(&result);
        assert_eq!(participants(feature), [occurrence_id(selected)]);
        assert_eq!(literal(feature.suppressed.as_ref().unwrap()), &false);
        assert_eq!(feature.unstated, None);
    }
}
