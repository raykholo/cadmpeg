// SPDX-License-Identifier: Apache-2.0

use std::collections::{BTreeMap, BTreeSet};

use super::{creations, relation_at, verdict, Creation, Relation};
use crate::metastream::IndexedRecordOffsets;
use crate::records::feature::scope::{
    DesignFeatureKind, DesignParameterScope, DesignScopeTailFlags,
};
use crate::records::identity::ReferenceRun;
use crate::test_support::{indexed_header, push_marked_reference};

const STEP: u32 = 900;
const COMPANION: u32 = 800;
const CURRENT: [u8; 2] = [0, 0];
const ROLLED_BACK: [u8; 2] = [1, 1];

/// Append relation `index` of `step` over `carrier`, then its paired header.
fn push_relation(bytes: &mut Vec<u8>, index: u32, carrier: u32, state: [u8; 2], step: u32) {
    indexed_header(bytes, *b"395", index);
    bytes.extend_from_slice(&[0; 10]);
    push_marked_reference(bytes, carrier);
    bytes.push(1);
    bytes.extend_from_slice(&state);
    push_marked_reference(bytes, COMPANION);
    bytes.push(0);
    push_marked_reference(bytes, step);
    indexed_header(bytes, *b"258", index);
    bytes.extend_from_slice(&[0; 20]);
}

/// Append new-component group `index`, which names `step`.
fn push_group(bytes: &mut Vec<u8>, index: u32, step: u32) {
    indexed_header(bytes, *b"346", index);
    bytes.extend_from_slice(&[0; 14]);
    push_marked_reference(bytes, step);
    indexed_header(bytes, *b"258", index);
    bytes.extend_from_slice(&[0; 20]);
}

fn step(
    kind: DesignFeatureKind,
    members: &[u32],
    rolled_back: Option<bool>,
) -> DesignParameterScope {
    let mut scope = DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:design-parameter-scope#100",
        kind,
        STEP,
    );
    scope
        .try_edit(|draft| {
            draft.byte_offset = 0;
            draft.frame_length = 600;
            draft.reference_count_offset = 9;
            draft.reference_members = ReferenceRun::unlocated(members.to_vec());
            draft.paired_byte_offset = 600;
            draft.layout_fixture_references();
            draft.layout_fixture_tail();
        })
        .unwrap();
    scope.tail_flags = rolled_back.map(|rolled_back| DesignScopeTailFlags {
        suppression: [false; 2],
        unevaluated: false,
        wide_state: None,
        state_offset: scope.feature_ordinal_offset() + 1,
        no_result: rolled_back,
        rolled_back,
        no_result_offset: scope.feature_ordinal_offset() + 4,
        envelope_offset: None,
    });
    scope
}

fn created(
    bytes: &[u8],
    relations: &[u32],
    scopes: &[DesignParameterScope],
) -> BTreeMap<u32, BTreeSet<Creation>> {
    creations(
        bytes,
        &IndexedRecordOffsets::build(bytes),
        &relations.iter().copied().collect(),
        scopes.iter(),
    )
}

fn states(created: &BTreeMap<u32, BTreeSet<Creation>>, carriers: &[u32]) -> Vec<Creation> {
    carriers
        .iter()
        .map(|carrier| verdict(created.get(carrier), true))
        .collect()
}

#[test]
fn a_relation_stores_its_carrier_its_state_and_its_step() {
    let mut bytes = Vec::new();
    push_relation(&mut bytes, 20, 10, ROLLED_BACK, STEP);
    assert_eq!(
        relation_at(&bytes, 0),
        Some(Relation {
            carrier: 10,
            state: [true; 2],
            stores_state: true,
            step: STEP
        })
    );
    // Neither a state byte above one nor a missing paired header is a relation.
    let mut wide = bytes.clone();
    wide[33] = 2;
    assert_eq!(relation_at(&wide, 0), None);
    assert_eq!(relation_at(&bytes[..58], 0), None);
}

/// A pattern creates several occurrences, each with its own relation.
#[test]
fn a_rolled_back_pattern_creates_none_of_its_occurrences() {
    let pattern = |state, rolled_back| {
        let mut bytes = Vec::new();
        push_relation(&mut bytes, 20, 10, state, STEP);
        push_relation(&mut bytes, 21, 11, state, STEP);
        let scope = step(DesignFeatureKind::CPattern, &[20, 21], Some(rolled_back));
        states(&created(&bytes, &[20, 21], &[scope]), &[10, 11])
    };
    assert_eq!(pattern(ROLLED_BACK, true), [Creation::RolledBack; 2]);
    assert_eq!(pattern(CURRENT, false), [Creation::Current; 2]);
}

/// The step must be read as rolled back and must name the relation back.
#[test]
fn a_relation_without_a_proven_rolled_back_step_is_unproven() {
    let mut bytes = Vec::new();
    push_relation(&mut bytes, 20, 10, ROLLED_BACK, STEP);
    let verdict_with =
        |scopes: &[DesignParameterScope]| states(&created(&bytes, &[20], scopes), &[10])[0];
    let kind = || DesignFeatureKind::CopyPaste;
    assert_eq!(
        verdict_with(&[step(kind(), &[20], Some(true))]),
        Creation::RolledBack
    );
    assert_eq!(
        verdict_with(&[step(kind(), &[21], Some(true))]),
        Creation::Unproven
    );
    assert_eq!(
        verdict_with(&[step(kind(), &[20], None)]),
        Creation::Unproven
    );
    assert_eq!(verdict_with(&[]), Creation::Unproven);
}

/// One current creation relation keeps the occurrence.
#[test]
fn a_current_creation_keeps_an_occurrence() {
    let mut bytes = Vec::new();
    push_relation(&mut bytes, 20, 10, ROLLED_BACK, STEP);
    push_relation(&mut bytes, 21, 10, CURRENT, STEP + 1);
    let scopes = [step(DesignFeatureKind::CopyPaste, &[20], Some(true))];
    assert_eq!(
        states(&created(&bytes, &[20, 21], &scopes), &[10]),
        [Creation::Current]
    );
}

#[test]
fn a_rolled_back_new_component_group_names_its_creation_relation() {
    let group = |state, named| {
        let mut bytes = Vec::new();
        push_relation(&mut bytes, 20, 10, state, STEP);
        push_group(&mut bytes, STEP, named);
        states(&created(&bytes, &[20], &[]), &[10])[0]
    };
    // The no-result byte states nothing for a step without a shape result.
    for state in [ROLLED_BACK, [0, 1]] {
        assert_eq!(group(state, 20), Creation::RolledBack);
        assert_eq!(group(state, 21), Creation::Unproven);
    }
    assert_eq!(group([1, 0], 20), Creation::Current);
}

/// An occurrence with no creation relation is unproven only where a step
/// stands after the marker.
#[test]
fn an_occurrence_without_a_relation_depends_on_the_marker() {
    assert_eq!(verdict(None, true), Creation::Unrelated);
    assert_eq!(verdict(None, false), Creation::Current);
}
