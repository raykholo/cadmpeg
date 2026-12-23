// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::collections::BTreeSet;
use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::configuration::DesignConfiguration;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::parameter::ParameterValue;
use cadmpeg_ir::topology::Unstated;

use super::{members, state};
use crate::test_support::part_family::{
    document, member_body, member_list, Member, DEPTH, FEATURE, FREE, FREE_VALUE,
};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_MM: f64 = 1e-9;
/// The depth of the document in metres.
const STORED: f64 = 0.02;

fn member<'a>(
    object: u32,
    name: &'a str,
    suppressed: &'a [u32],
    values: &'a [(u32, f64)],
) -> Member<'a> {
    Member {
        object,
        name,
        suppressed,
        values,
    }
}

fn decode(bytes: Vec<u8>) -> DecodeResult {
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(
        report
            .findings
            .iter()
            .all(|finding| finding.severity < cadmpeg_ir::report::Severity::Error),
        "{:?}",
        report.findings
    );
    result
}

fn family(members: &[Member<'_>]) -> DecodeResult {
    decode(document(STORED, members, member_list(members)))
}

fn charged(result: &DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn depth(result: &DecodeResult) -> Dimension<cadmpeg_ir::scalar::Length> {
    let FeatureOperation::Extrude(extrude) = &result.ir().design.features[0].definition.operation
    else {
        panic!("the feature is an extrusion");
    };
    let Some(Span::Between { end, .. }) = &extrude.span else {
        panic!("the extrusion has one side");
    };
    let Limit::Amount(amount) = end.as_ref() else {
        panic!("the extrusion has a finite depth");
    };
    amount.clone()
}

fn states_nothing(configuration: &DesignConfiguration) -> bool {
    configuration.overrides.features.is_empty() && configuration.overrides.parameters.is_empty()
}

/// The document keeps its stored state and charges one unread family.
fn assert_unread(result: &DecodeResult) {
    let design = &result.ir().design;
    assert!(design.configurations.is_empty());
    assert!(design.parameters.is_empty());
    assert!(design.scopes[0].active_configuration.is_none());
    assert_eq!(design.features.len(), 1);
    assert!(matches!(depth(result), Dimension::Literal(_)));
    assert_eq!(charged(result, "family.member-unread"), 1);
    assert_eq!(charged(result, "family.active-assumed"), 0);
}

#[test]
fn the_member_with_the_stored_state_is_active_and_another_suppresses_its_feature() {
    let values = [(DEPTH, STORED), (FREE, FREE_VALUE)];
    let result = family(&[
        member(500, "plain", &[FEATURE], &values),
        member(501, "full", &[], &values),
    ]);
    let design = &result.ir().design;
    let [plain, full] = design.configurations.as_slice() else {
        panic!("the family has two members");
    };
    assert_eq!(plain.name.as_ref().unwrap().as_str(), "plain");
    assert_eq!(full.name.as_ref().unwrap().as_str(), "full");
    assert_eq!((plain.position, full.position), (Some(0), Some(1)));
    assert_eq!(
        design.scopes[0].active_configuration.as_ref(),
        Some(&full.id)
    );
    assert!(states_nothing(full));
    assert!(plain.overrides.parameters.is_empty());
    let (feature, state) = plain.overrides.features.iter().next().unwrap();
    assert_eq!(*feature, design.features[0].id);
    assert_eq!(state.suppressed, Some(true));
    assert_eq!(plain.overrides.features.len(), 1);
    assert!(design.parameters.is_empty());
    assert!(matches!(depth(&result), Dimension::Literal(_)));
    assert_eq!(charged(&result, "family.active-assumed"), 1);
    assert_eq!(charged(&result, "family.member-unread"), 0);
}

#[test]
fn a_member_with_its_own_depth_overrides_the_parameter_of_the_extrusion() {
    let result = family(&[
        member(500, "short", &[], &[(DEPTH, STORED)]),
        member(501, "tall", &[], &[(DEPTH, 0.03)]),
    ]);
    let design = &result.ir().design;
    let [parameter] = design.parameters.as_slice() else {
        panic!("the depth is one parameter");
    };
    assert_eq!(parameter.name.as_ref().unwrap().as_str(), "FiniteDepth");
    let millimetres = |value: &Option<ParameterValue>| match value {
        Some(ParameterValue::Number(value)) => value.get(),
        other => panic!("the depth is a number: {other:?}"),
    };
    assert!((millimetres(&parameter.value) - 20.0).abs() < EPS_MM);
    assert_eq!(depth(&result), Dimension::Parameter(parameter.id.clone()));
    let [short, tall] = design.configurations.as_slice() else {
        panic!("the family has two members");
    };
    assert_eq!(
        design.scopes[0].active_configuration.as_ref(),
        Some(&short.id)
    );
    assert!(states_nothing(short));
    let own = &tall.overrides.parameters[&parameter.id];
    assert!((millimetres(&own.value) - 30.0).abs() < EPS_MM);
    assert!(own.expression.is_some());
    assert!(tall.unstated.is_none());
    assert_eq!(charged(&result, "family.variable-unread"), 0);
}

#[test]
fn a_value_of_a_variable_that_no_depth_names_leaves_the_configuration_unstated() {
    let result = family(&[
        member(500, "first", &[], &[(FREE, FREE_VALUE)]),
        member(501, "second", &[], &[(FREE, 0.005)]),
    ]);
    let design = &result.ir().design;
    assert!(design.parameters.is_empty());
    assert!(design.configurations[0].unstated.is_none());
    assert_eq!(design.configurations[1].unstated, Some(Unstated::Members));
    assert!(states_nothing(&design.configurations[1]));
    assert_eq!(charged(&result, "family.variable-unread"), 1);
}

#[test]
fn a_family_without_a_member_in_the_stored_state_keeps_the_document() {
    assert_unread(&family(&[
        member(500, "first", &[], &[(DEPTH, 0.03)]),
        member(501, "second", &[FEATURE], &[(DEPTH, STORED)]),
    ]));
}

#[test]
fn a_family_with_an_unread_part_keeps_the_document() {
    let good = member(500, "first", &[], &[(DEPTH, STORED)]);
    // A list that ends early.
    let mut list = member_list(&[good]);
    list.pop();
    assert_unread(&decode(document(STORED, &[good], list)));
    // A listed object of another class.
    let other = member(DEPTH, "second", &[], &[]);
    assert_unread(&decode(document(
        STORED,
        &[good],
        member_list(&[good, other]),
    )));
    // A suppressed object that is not a feature.
    assert_unread(&family(&[good, member(501, "second", &[FREE], &[])]));
    // A variable that the document does not hold.
    assert_unread(&family(&[good, member(501, "second", &[], &[(999, 1.0)])]));
}

#[test]
fn a_document_without_members_states_no_family() {
    let result = decode(document(STORED, &[], member_list(&[])));
    assert!(result.ir().design.configurations.is_empty());
    assert_eq!(charged(&result, "family.member-unread"), 0);
    assert_eq!(charged(&result, "family.active-assumed"), 0);
}

#[test]
fn a_member_object_reads_to_its_closing_guid_only() {
    let spec = member(500, "first", &[FEATURE], &[(DEPTH, STORED), (FREE, 0.5)]);
    let mut bytes = vec![0x51, 0x51, 0, 0, 0xF4, 1, 0, 0];
    bytes.extend_from_slice(&member_body(&spec));
    let read = state(&bytes).unwrap();
    assert_eq!(read.suppressed, BTreeSet::from([FEATURE]));
    assert_eq!(read.values.len(), 2);
    assert!((read.values[&DEPTH] - STORED).abs() < f64::EPSILON);
    // The 24 bytes after the GUID are not read.
    let end = bytes.len() - 24;
    assert!(state(&bytes[..end]).is_some());
    for length in 0..end {
        assert!(state(&bytes[..length]).is_none(), "{length}");
    }
    bytes[end - 1] ^= 1;
    assert!(state(&bytes).is_none());
}

#[test]
fn a_member_list_fills_its_stream() {
    let list = member_list(&[
        member(500, "first", &[], &[]),
        member(501, "second", &[], &[]),
    ]);
    let read = members(&list).unwrap();
    assert_eq!(
        read.iter()
            .map(|member| (member.object, member.name.as_str()))
            .collect::<Vec<_>>(),
        [(500, "first"), (501, "second")]
    );
    let mut longer = list.clone();
    longer.push(0);
    assert!(members(&longer).is_none());
    let mut version = list;
    version[0] = 2;
    assert!(members(&version).is_none());
}
