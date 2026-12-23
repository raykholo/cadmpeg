// SPDX-License-Identifier: Apache-2.0
//! Smart pattern groups, seed lists and suppressed occurrences (§8.1, §8.3).

use super::{assert_angle_pitch, codes, decode, direction, length_run, near, near3, pattern};
use super::{unresolved, Member2d, PatternLayout, PatternSpec, PickTarget, Picks, TAU, XY};
use crate::features::feature_id;
use crate::test_support::{
    listed_seeds_pattern_document, pattern_document, smart_pattern_document, SmartSpec,
};
use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::ops::body::{InstanceChange, Pattern, PatternInstances, PatternSeeds};
use cadmpeg_ir::design::ops::shared::{CircularLayout, LinearLayout};

const UNREAD: &str = "feature.pattern-unread";
/// Two lines along +x and +y from the point (5, 5) in millimetres.
const LINES: [Member2d; 2] = [
    Member2d::Line([0.005, 0.005, 0.025, 0.005]),
    Member2d::Line([0.025, 0.005, 0.025, 0.013]),
];

/// A rectangular pattern of `counts` with the steps 10 mm and 8 mm. A pattern
/// of one row has no second step.
fn rectangular(counts: [u32; 2], suppressed: Option<&[u32]>) -> PatternSpec<'_> {
    PatternSpec {
        frame: &XY,
        seed: 13,
        kind: 1,
        counts,
        steps: [0.010, if counts[1] == 1 { 0.0 } else { 0.008 }],
        geometry: &LINES,
        guid: true,
        suppressed,
    }
}

fn seeds(pattern: &Pattern) -> Vec<PickTarget> {
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    members
        .as_slice()
        .iter()
        .map(|pick| pick.target.clone())
        .collect()
}

fn features(ids: &[u32]) -> Vec<PickTarget> {
    ids.iter()
        .map(|&id| PickTarget::FeatureResult(feature_id(id)))
        .collect()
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
    for ids in [&[10_u32][..], &[10, 13]] {
        // Position 4 of a 3 by 2 pattern is the index 2 along x and 0 along y.
        let result = decode(smart_pattern_document(
            &rectangular([3, 2], Some(&[4])),
            &SmartSpec {
                counts: [3, 2],
                suppressed: &[4],
                seeds: ids,
            },
        ));
        let pattern = pattern(&result);
        assert_eq!(seeds(pattern), features(ids));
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
        assert!(!codes(&result).contains(&UNREAD.to_owned()));
        assert_valid(&result);
    }
}

#[test]
fn a_smart_pattern_of_one_row_has_one_index() {
    let result = decode(smart_pattern_document(
        &rectangular([5, 1], Some(&[3])),
        &SmartSpec {
            counts: [5, 1],
            suppressed: &[3],
            seeds: &[13],
        },
    ));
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
        suppressed: Some(&[2]),
    };
    let result = decode(smart_pattern_document(
        &spec,
        &SmartSpec {
            counts: [5, 1],
            suppressed: &[2],
            seeds: &[13],
        },
    ));
    let pattern = pattern(&result);
    let PatternLayout::Circular(CircularLayout { angular, .. }) = &pattern.layout else {
        panic!("expected a circular layout, found {:?}", pattern.layout);
    };
    assert_angle_pitch(angular, 5, TAU / 5.0);
    assert_eq!(skipped(pattern), [[2]]);
    assert_valid(&result);
}

#[test]
fn the_occurrence_table_prevails_and_the_group_stands_in_for_it() {
    let smart = |counts| SmartSpec {
        counts,
        suppressed: &[4],
        seeds: &[10],
    };
    // The two lists differ: the table suppresses position 3, the index 1, 1.
    let differs = decode(smart_pattern_document(
        &rectangular([3, 2], Some(&[3])),
        &smart([3, 2]),
    ));
    assert_eq!(skipped(pattern(&differs)), [[1, 1]]);
    assert!(codes(&differs).contains(&UNREAD.to_owned()));
    // No table: the entries of the group state position 4.
    let group_only = decode(smart_pattern_document(
        &rectangular([3, 2], None),
        &smart([3, 2]),
    ));
    assert_eq!(skipped(pattern(&group_only)), [[2, 0]]);
    assert!(!codes(&group_only).contains(&UNREAD.to_owned()));
    // No table, and the group has other counts than the parameters.
    let neither = decode(smart_pattern_document(
        &rectangular([3, 2], None),
        &smart([2, 3]),
    ));
    assert!(skipped(pattern(&neither)).is_empty());
    assert!(codes(&neither).contains(&UNREAD.to_owned()));
}

#[test]
fn a_smart_pattern_with_an_unread_operand_stays_unresolved() {
    for ids in [&[][..], &[999], &[10, 11]] {
        let result = decode(smart_pattern_document(
            &rectangular([3, 2], Some(&[])),
            &SmartSpec {
                counts: [3, 2],
                suppressed: &[],
                seeds: ids,
            },
        ));
        assert!(unresolved(&result), "{ids:?}");
        assert!(codes(&result).contains(&UNREAD.to_owned()));
    }
}

#[test]
fn a_fast_pattern_states_each_seed_and_each_suppressed_occurrence() {
    // The group names only the last seed. Positions 1 and 4 are 0, 1 and 2, 0.
    let result = decode(listed_seeds_pattern_document(
        &rectangular([3, 2], Some(&[1, 4])),
        &[10, 13],
    ));
    let pattern = pattern(&result);
    assert_eq!(seeds(pattern), features(&[10, 13]));
    assert_eq!(skipped(pattern), [[0, 1], [2, 0]]);
    assert!(!codes(&result).contains(&UNREAD.to_owned()));
    assert_valid(&result);
}

#[test]
fn a_table_that_does_not_read_states_no_suppressed_occurrence() {
    // The second table marks the seed, which a pattern can't leave out.
    for suppressed in [None, Some(&[0_u32][..])] {
        let mut spec = rectangular([3, 2], suppressed);
        spec.seed = 10;
        let result = decode(pattern_document(&spec));
        assert!(skipped(pattern(&result)).is_empty());
        assert!(codes(&result).contains(&UNREAD.to_owned()));
    }
}
