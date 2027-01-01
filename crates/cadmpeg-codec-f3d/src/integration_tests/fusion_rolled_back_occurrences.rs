// SPDX-License-Identifier: Apache-2.0
//! CC0 Fusion saves of component copies and mirrors, with the state bytes of
//! the creating steps set as a rollback marker before those steps sets them,
//! and saves with the marker before the item that creates a component.

use std::collections::BTreeSet;

use super::decode;
use crate::loss::F3dLossCode;
use crate::records::feature::scope::DesignFeatureKind;
use crate::test_support::native_fixture::f3d_native;
use crate::test_support::zip_fixture::with_member;

const COPY: &[u8] = include_bytes!("../../../../corpus/f3d/occurrence_moved_second_instance.f3d");
const MIRROR: &[u8] =
    include_bytes!("../../../../corpus/f3d/mirror_component_with_removed_child.f3d");
const DESIGN: &str = "FusionAssetName[Active]/FusionDesignSegmentType1/BulkStream.dat";
/// Offset of the no-result byte in a 58-byte creation relation; the
/// rolled-back byte follows it.
const RELATION_STATE: usize = 33;

/// The offsets of the state byte pairs of the steps of `kinds`, and of the
/// relations that those steps name.
fn state_bytes(archive: &[u8], kinds: &[DesignFeatureKind]) -> (Vec<usize>, Vec<usize>) {
    let result = decode(archive.to_vec());
    let native = f3d_native(result.ir());
    let scopes = native
        .design_parameter_scopes
        .iter()
        .filter(|scope| kinds.contains(&scope.kind()))
        .collect::<Vec<_>>();
    let steps = scopes
        .iter()
        .map(|scope| {
            let flags = scope.tail_flags.expect("a step state");
            usize::try_from(flags.no_result_offset).unwrap()
        })
        .collect::<Vec<_>>();
    let members = scopes
        .iter()
        .flat_map(|scope| scope.reference_members().values().copied())
        .collect::<BTreeSet<_>>();
    let relations = std::cell::RefCell::new(Vec::new());
    with_member(archive, DESIGN, |payload| {
        let records = crate::metastream::IndexedRecordOffsets::build(payload);
        relations.borrow_mut().extend(
            members
                .iter()
                .filter_map(|member| records.offsets(*member).first())
                .map(|at| at + RELATION_STATE),
        );
        payload.to_vec()
    });
    (steps, relations.into_inner())
}

/// `archive` with each byte pair at `offsets` set, as a rollback marker sets
/// it.
fn rolled_back(archive: &[u8], offsets: &[usize]) -> Vec<u8> {
    with_member(archive, DESIGN, |payload| {
        let mut payload = payload.to_vec();
        for &at in offsets {
            assert_eq!(payload[at..at + 2], [0, 0]);
            payload[at..at + 2].copy_from_slice(&[1, 1]);
        }
        payload
    })
}

/// The record index of each placed local occurrence, and the count of losses
/// that name an unproven rollback state.
fn placed(archive: &[u8]) -> (BTreeSet<u32>, usize) {
    placed_with(archive, F3dLossCode::OccurrenceRollbackUnproven)
}

/// The record index of each placed local occurrence, and the count of losses
/// with `code`.
fn placed_with(archive: &[u8], code: F3dLossCode) -> (BTreeSet<u32>, usize) {
    let result = decode(archive.to_vec());
    let validation = cadmpeg_ir::validate_neutral(result.ir()).unwrap();
    assert!(validation.is_ok(), "{validation:#?}");
    let placed = f3d_native(result.ir())
        .design_component_occurrences
        .iter()
        .filter(|carrier| {
            result.ir().model.occurrences.iter().any(|occurrence| {
                occurrence
                    .native_ref
                    .as_ref()
                    .is_some_and(|native| native.as_str() == carrier.id)
            })
        })
        .map(|carrier| carrier.record_index)
        .collect();
    let charged = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == code.kind())
        .count();
    (placed, charged)
}

#[test]
fn a_component_copy_after_the_marker_is_not_placed() {
    let (steps, relations) = state_bytes(COPY, &[DesignFeatureKind::CopyPaste]);
    assert_eq!((steps.len(), relations.len()), (1, 1));
    assert_eq!(placed(COPY), (BTreeSet::from([253, 413, 521]), 0));
    let marked = rolled_back(COPY, &[steps, relations].concat());
    assert_eq!(placed(&marked), (BTreeSet::from([253, 413]), 0));
}

/// The relation stores the rolled-back state and the step does not, so the
/// copy stays and a loss names it.
#[test]
fn a_component_copy_whose_step_state_disagrees_stays_with_a_loss() {
    let (_, relations) = state_bytes(COPY, &[DesignFeatureKind::CopyPaste]);
    let marked = rolled_back(COPY, &relations);
    assert_eq!(placed(&marked), (BTreeSet::from([253, 413, 521]), 1));
}

/// The copy step stands after the marker and its relation is not read, so no
/// record states the creation of the copy. The copy stays, with a loss of its
/// own.
#[test]
fn a_component_copy_without_a_relation_that_is_read_stays_with_its_own_loss() {
    let (steps, relations) = state_bytes(COPY, &[DesignFeatureKind::CopyPaste]);
    let marked = with_member(&rolled_back(COPY, &steps), DESIGN, |payload| {
        let mut payload = payload.to_vec();
        for &at in &relations {
            let zero_run = at - RELATION_STATE + crate::layout::indexed_design_record_header::LEN;
            assert_eq!(payload[zero_run], 0);
            payload[zero_run] = 1;
        }
        payload
    });
    let all = BTreeSet::from([253, 413, 521]);
    assert_eq!(placed(&marked), (all.clone(), 0));
    let own = placed_with(&marked, F3dLossCode::OccurrenceCreationUnread);
    assert_eq!(own, (all, 1));
}

#[test]
fn copied_and_mirrored_components_after_the_marker_are_not_placed() {
    let (steps, relations) = state_bytes(
        MIRROR,
        &[
            DesignFeatureKind::CopyPaste,
            DesignFeatureKind::DerivedInstance,
        ],
    );
    let (all, unproven) = placed(MIRROR);
    assert_eq!(unproven, 0);
    let marked = rolled_back(MIRROR, &[steps, relations].concat());
    let (kept, unproven) = placed(&marked);
    assert_eq!(unproven, 0);
    let created = BTreeSet::from([627, 867, 874, 881]);
    assert_eq!(kept, all.difference(&created).copied().collect());
    assert!(kept.len() < all.len());
}

/// Checks that the root holds the occurrence `current` alone, with the one
/// body of the design, and that no loss names an unproven rollback state.
fn holds_one_component(archive: &[u8], current: &str) {
    let (local, unproven) = placed(archive);
    assert_eq!((local.len(), unproven), (1, 0));
    let result = decode(archive.to_vec());
    let model = &result.ir().model;
    let [occurrence] = model.occurrences.as_slice() else {
        panic!("one placed occurrence, not {}", model.occurrences.len())
    };
    assert!(occurrence.id.as_str().ends_with(current));
    let chain = cadmpeg_test_support::assembly::chain(result.ir(), &occurrence.id);
    assert_eq!(chain.expect("an owner"), [&occurrence.id]);
    assert_eq!(result.ir().geometry.bodies.len(), 1);
}

/// The component after the marker holds a cube of its own.
#[test]
fn a_new_component_after_the_marker_is_not_placed() {
    holds_one_component(
        include_bytes!("../../../../corpus/f3d/component_step_rolled_back.f3d"),
        "bfbd1c12-499a-4536-a6fb-4d219a0b30ec",
    );
}

/// A later item moves the current component into the one after the marker.
#[test]
fn a_component_stays_in_the_root_when_the_one_it_moves_into_is_after_the_marker() {
    holds_one_component(
        include_bytes!("../../../../corpus/f3d/component_and_cut_paste_rolled_back.f3d"),
        "c30f00c0-1ec9-4a9d-b4e8-da1bb25e54c8",
    );
}
