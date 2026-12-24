// SPDX-License-Identifier: Apache-2.0
//! Smart pattern groups, and the tables that they share with fast patterns
//! (§8.1, §8.3).

use std::f64::consts::TAU;

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::ops::body::{InstanceChange, Pattern, PatternInstances};
use cadmpeg_ir::design::ops::shared::{CircularLayout, LinearLayout, PatternLayout};

use super::mirrored_patterns::{has, seeds, targets, OCCURRENCES_UNREAD, UNREAD};
use super::{
    assert_angle_pitch, decode, direction, length_run, near, near3, pattern, unresolved, XY,
};
use crate::test_support::{
    fast_pattern_document, occurrences, smart_pattern_document, FastPatternSpec, Member2d,
    PatternSpec, SmartSpec,
};

/// Two lines along +x and +y from the point (5, 5) in millimetres.
const LINES: [Member2d; 2] = [
    Member2d::Line([0.005, 0.005, 0.025, 0.005]),
    Member2d::Line([0.025, 0.005, 0.025, 0.013]),
];

/// A rectangular pattern of `counts` with the steps 10 mm and 8 mm. A pattern
/// of one row has no second step.
fn rectangular(counts: [u32; 2]) -> PatternSpec<'static> {
    PatternSpec {
        frame: &XY,
        seed: 13,
        kind: 1,
        counts,
        steps: [0.010, if counts[1] == 1 { 0.0 } else { 0.008 }],
        geometry: &LINES,
        guid: true,
    }
}

/// The smart pattern of `spec` and `seeds` whose table suppresses `indices` and
/// whose group suppresses the same occurrences by their positions.
fn smart<'a>(
    spec: &'a PatternSpec<'a>,
    indices: &[[u16; 2]],
    positions: &'a [u32],
    seeds: &'a [u32],
) -> SmartSpec<'a> {
    SmartSpec {
        pattern: spec,
        occurrences: Some(occurrences(spec, indices)),
        counts: spec.counts,
        suppressed: positions,
        seeds,
        listed_seeds: seeds,
    }
}

fn skipped(pattern: &Pattern) -> Vec<Vec<i32>> {
    let PatternInstances::Implicit(changes) = &pattern.instances else {
        panic!("expected implicit instances");
    };
    changes
        .iter()
        .map(|change| {
            assert_eq!(change.change, InstanceChange::Skipped);
            change.index.0.clone()
        })
        .collect()
}

fn assert_valid(result: &DecodeResult) {
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn a_smart_pattern_states_its_seeds_layout_and_suppressed_occurrence() {
    let spec = rectangular([3, 2]);
    let cases = [
        (&[10_u32][..], targets([10]).to_vec()),
        (&[10, 13], targets([10, 13]).to_vec()),
    ];
    for (ids, expected) in cases {
        // Position 4 of a 3 by 2 pattern is the index 2 along x and 0 along y.
        let result = decode(smart_pattern_document(&smart(&spec, &[[2, 0]], &[4], ids)));
        let pattern = pattern(&result);
        assert_eq!(seeds(pattern), expected);
        let PatternLayout::Linear(LinearLayout {
            first,
            second: Some(second),
            ..
        }) = &pattern.layout
        else {
            panic!("expected two linear runs, found {:?}", pattern.layout);
        };
        assert!(near3(direction(&first.direction), [1.0, 0.0, 0.0]));
        assert!(near3(direction(&second.direction), [0.0, 1.0, 0.0]));
        let (count, pitch) = length_run(&first.run);
        assert!(count == 3 && near(pitch, 10.0));
        let (count, pitch) = length_run(&second.run);
        assert!(count == 2 && near(pitch, 8.0));
        assert_eq!(skipped(pattern), [[2, 0]]);
        assert!(!has(&result, UNREAD));
        assert!(!has(&result, OCCURRENCES_UNREAD));
        assert_valid(&result);
    }
}

#[test]
fn a_smart_pattern_of_one_row_has_one_index() {
    let spec = rectangular([5, 1]);
    let result = decode(smart_pattern_document(&smart(
        &spec,
        &[[3, 0]],
        &[3],
        &[13],
    )));
    let pattern = pattern(&result);
    let PatternLayout::Linear(LinearLayout {
        first,
        second: None,
        ..
    }) = &pattern.layout
    else {
        panic!("expected one linear run, found {:?}", pattern.layout);
    };
    let (count, pitch) = length_run(&first.run);
    assert!(count == 5 && near(pitch, 10.0));
    assert_eq!(skipped(pattern), [[3]]);
    assert_valid(&result);
}

#[test]
fn a_smart_circular_pattern_reads() {
    let spec = PatternSpec {
        frame: &XY,
        seed: 13,
        kind: 2,
        counts: [5, 1],
        steps: [TAU / 5.0, 0.0],
        geometry: &[Member2d::Arc([0.0, 0.0, 0.01, 0.0, TAU])],
        guid: true,
    };
    let result = decode(smart_pattern_document(&smart(
        &spec,
        &[[2, 0]],
        &[2],
        &[13],
    )));
    let pattern = pattern(&result);
    let PatternLayout::Circular(CircularLayout { angular, .. }) = &pattern.layout else {
        panic!("expected a circular layout, found {:?}", pattern.layout);
    };
    assert_angle_pitch(angular, 5, TAU / 5.0);
    assert_eq!(skipped(pattern), [[2]]);
    assert!(!has(&result, OCCURRENCES_UNREAD));
    assert_valid(&result);
}

#[test]
fn the_occurrence_table_prevails_and_the_group_stands_in_for_it() {
    let spec = rectangular([3, 2]);
    // The two lists differ: the table suppresses the index 1, 1, and the group
    // suppresses position 4.
    let differs = decode(smart_pattern_document(&smart(
        &spec,
        &[[1, 1]],
        &[4],
        &[10],
    )));
    assert_eq!(skipped(pattern(&differs)), [[1, 1]]);
    assert!(has(&differs, OCCURRENCES_UNREAD));
    assert!(!has(&differs, UNREAD));
    // No table: the entries of the group state position 4.
    let without_table = |counts| {
        decode(smart_pattern_document(&SmartSpec {
            occurrences: None,
            counts,
            ..smart(&spec, &[], &[4], &[10])
        }))
    };
    let group_only = without_table([3, 2]);
    assert_eq!(skipped(pattern(&group_only)), [[2, 0]]);
    assert!(!has(&group_only, OCCURRENCES_UNREAD));
    // No table, and the group has other counts than the parameters.
    let neither = without_table([2, 3]);
    assert!(skipped(pattern(&neither)).is_empty());
    assert!(has(&neither, OCCURRENCES_UNREAD));
    assert!(!has(&neither, UNREAD));
}

#[test]
fn a_smart_pattern_with_an_unread_operand_stays_unresolved() {
    let spec = rectangular([3, 2]);
    // No seed, no object, and the group itself.
    for ids in [&[][..], &[999], &[10, 11]] {
        let result = decode(smart_pattern_document(&smart(&spec, &[], &[], ids)));
        assert!(unresolved(&result), "{ids:?}");
        assert!(has(&result, UNREAD));
    }
    let result = decode(smart_pattern_document(&SmartSpec {
        listed_seeds: &[13],
        ..smart(&spec, &[], &[], &[10])
    }));
    assert!(unresolved(&result));
    assert!(has(&result, UNREAD));
}

#[test]
fn a_fast_pattern_states_each_seed_and_each_suppressed_occurrence() {
    // The group names only the last seed.
    let spec = rectangular([3, 2]);
    let result = decode(fast_pattern_document(&FastPatternSpec {
        pattern: &spec,
        part_seeds: &[10, 13],
        occurrences: Some(occurrences(&spec, &[[0, 1], [2, 0]])),
        mirror: None,
    }));
    let pattern = pattern(&result);
    assert_eq!(seeds(pattern), targets([10, 13]));
    assert_eq!(skipped(pattern), [[0, 1], [2, 0]]);
    assert!(!has(&result, UNREAD));
    assert!(!has(&result, OCCURRENCES_UNREAD));
    assert_valid(&result);
}
