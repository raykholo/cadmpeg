// SPDX-License-Identifier: Apache-2.0
//! Suppressed occurrences, pattern seed lists and mirrors of fast patterns.

use std::f64::consts::PI;

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::names::InstanceIndex;
use cadmpeg_ir::design::ops::body::{
    InstanceChange, InstanceOverride, Pattern, PatternInstances, PatternSeeds,
};
use cadmpeg_ir::design::ops::shared::{CircularLayout, LinearLayout, PatternLayout, Spacing};
use cadmpeg_ir::design::selection::{PickTarget, Picks};

use super::{codes, decode, direction, length_run, near, near3, XY};
use crate::features::feature_id;
use crate::test_support::{
    fast_pattern_document, occurrences, FastPatternSpec, Member2d, PatternMirror, PatternSpec,
    FIRST_COPY, SECOND_MIRROR,
};

/// The pattern group and its fast-pattern part.
const GROUP: u32 = 11;
const PART: u32 = 12;
/// The plane x = 0.
const YZ: ([f64; 3], [f64; 3]) = ([0.0, 0.0, 0.0], [1.0, 0.0, 0.0]);
pub(super) const UNREAD: &str = "feature.pattern-unread";
pub(super) const OCCURRENCES_UNREAD: &str = "feature.pattern-occurrences-unread";
const ASSUMED: &str = "feature.mirror-layout-assumed";

/// Five instances 36 degrees apart about the profile point `(x, 10)` mm.
fn circle(x: f64) -> [Member2d; 1] {
    [Member2d::Arc([x, 0.010, 0.022, 0.0, 2.0 * PI])]
}

fn circular(geometry: &[Member2d]) -> PatternSpec<'_> {
    PatternSpec {
        frame: &XY,
        seed: 10,
        kind: 2,
        counts: [5, 1],
        steps: [PI / 5.0, 0.0],
        geometry,
        guid: true,
    }
}

/// The lines of a 3 by 2 pattern along (0.6, 0.8) and (-0.8, 0.6).
const LINES: [Member2d; 2] = [
    Member2d::Line([-0.005, -0.001, 0.013, 0.023]),
    Member2d::Line([-0.005, -0.001, -0.017, 0.008]),
];

/// The 3 by 2 pattern of [`LINES`] with the spacings 15 mm and 10 mm.
const RECTANGULAR: PatternSpec<'static> = PatternSpec {
    frame: &XY,
    seed: 10,
    kind: 1,
    counts: [3, 2],
    steps: [0.015, 0.010],
    geometry: &LINES,
    guid: true,
};

/// A mirror of only the pattern part, whose copy starts at the original seed.
const ONLY_PATTERN: PatternMirror<'static> = PatternMirror {
    seeds: &[PART],
    copy_seeds: &[10],
    list_form: 2,
    plane: YZ,
};

/// The document of `spec` with the suppressed occurrences and the mirror.
fn mirrored(
    spec: &PatternSpec<'_>,
    suppressed: &[[u16; 2]],
    mirror: PatternMirror<'_>,
) -> DecodeResult {
    let result = decode(fast_pattern_document(&FastPatternSpec {
        pattern: spec,
        part_seeds: &[10],
        occurrences: Some(occurrences(spec, suppressed)),
        mirror: Some(mirror),
    }));
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
    result
}

fn operation(result: &DecodeResult, object: u32) -> &FeatureOperation {
    let id = feature_id(object);
    let features = &result.ir().design.features;
    &features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap()
        .definition
        .operation
}

pub(super) fn pattern(result: &DecodeResult, object: u32) -> &Pattern {
    match operation(result, object) {
        FeatureOperation::Pattern(pattern) => pattern,
        other => panic!("expected a pattern, found {other:?}"),
    }
}

pub(super) fn seeds(pattern: &Pattern) -> Vec<PickTarget> {
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    let picks = members.as_slice().iter();
    picks.map(|pick| pick.target.clone()).collect()
}

pub(super) fn targets<const N: usize>(objects: [u32; N]) -> [PickTarget; N] {
    objects.map(|id| PickTarget::FeatureResult(feature_id(id)))
}

fn skipped(index: &[i32]) -> PatternInstances {
    PatternInstances::Implicit(vec![InstanceOverride {
        index: InstanceIndex(index.to_vec()),
        change: InstanceChange::Skipped,
    }])
}

pub(super) fn has(result: &DecodeResult, code: &str) -> bool {
    codes(result).iter().any(|found| found == code)
}

/// The mirror stays unresolved with its loss and the pattern reads.
fn assert_unread_mirror(result: &DecodeResult) {
    assert_eq!(
        operation(result, SECOND_MIRROR),
        &FeatureOperation::unresolved(OperationFamily::Pattern)
    );
    assert!(has(result, UNREAD));
    assert_eq!(seeds(pattern(result, GROUP)), targets([10]));
}

/// The axis point, the axis direction, the count and the angle.
fn turn(pattern: &Pattern) -> ([f64; 3], [f64; 3], u32, f64) {
    let PatternLayout::Circular(CircularLayout { axis, angular, .. }) = &pattern.layout else {
        panic!("expected a circular layout, found {:?}", pattern.layout);
    };
    let axis = axis.resolved.as_ref().unwrap();
    let (origin, along) = (axis.origin.get(), axis.direction.as_raw());
    let Spacing::Pitch {
        count: Some(Dimension::Literal(count)),
        pitch: Some(Dimension::Literal(step)),
    } = &angular.spacing
    else {
        panic!("expected a literal pitch");
    };
    (
        [origin.x, origin.y, origin.z],
        [along.x, along.y, along.z],
        *count,
        step.get(),
    )
}

#[test]
fn a_mirrored_fast_circular_pattern_turns_the_other_way_from_its_seed() {
    let geometry = circle(0.0);
    let result = mirrored(&circular(&geometry), &[[3, 0]], ONLY_PATTERN);
    for (object, angle) in [(GROUP, PI / 5.0), (SECOND_MIRROR, -PI / 5.0)] {
        let pattern = pattern(&result, object);
        assert_eq!(seeds(pattern), targets([10]));
        assert_eq!(pattern.instances, skipped(&[3]));
        let (origin, along, count, step) = turn(pattern);
        assert!(near3(origin, [0.0, 10.0, 0.0]));
        assert!(near3(along, [0.0, 0.0, 1.0]));
        assert_eq!(count, 5);
        assert!(near(step, angle), "{step}");
    }
    assert!(!has(&result, UNREAD));
    assert!(!has(&result, ASSUMED));
    assert!(!has(&result, OCCURRENCES_UNREAD));
}

#[test]
fn a_mirrored_fast_rectangular_pattern_has_mirrored_directions() {
    let result = mirrored(&RECTANGULAR, &[[1, 1]], ONLY_PATTERN);
    let cases = [
        (GROUP, [0.6, 0.8, 0.0], [-0.8, 0.6, 0.0]),
        (SECOND_MIRROR, [-0.6, 0.8, 0.0], [0.8, 0.6, 0.0]),
    ];
    for (object, along, across) in cases {
        let pattern = pattern(&result, object);
        assert_eq!(seeds(pattern), targets([10]));
        assert_eq!(pattern.instances, skipped(&[1, 1]));
        let PatternLayout::Linear(LinearLayout {
            first,
            second: Some(second),
            ..
        }) = &pattern.layout
        else {
            panic!("expected two linear runs, found {:?}", pattern.layout);
        };
        assert!(near3(direction(&first.direction), along));
        assert!(near3(direction(&second.direction), across));
        let (count, pitch) = length_run(&first.run);
        assert_eq!(count, 3);
        assert!(near(pitch, 15.0));
        let (count, pitch) = length_run(&second.run);
        assert_eq!(count, 2);
        assert!(near(pitch, 10.0));
    }
    assert!(!has(&result, UNREAD));
    assert!(!has(&result, ASSUMED));
}

#[test]
fn a_fast_pattern_mirrored_with_its_seed_is_a_mirror_image() {
    let geometry = circle(0.0);
    let mirror = PatternMirror {
        seeds: &[10, PART],
        copy_seeds: &[FIRST_COPY],
        ..ONLY_PATTERN
    };
    for (spec, assumed) in [(&RECTANGULAR, false), (&circular(&geometry), true)] {
        let result = mirrored(spec, &[], mirror);
        let pattern = pattern(&result, SECOND_MIRROR);
        assert!(matches!(pattern.layout, PatternLayout::Mirror(_)));
        assert_eq!(seeds(pattern), targets([10, GROUP]));
        assert_eq!(pattern.instances, PatternInstances::Implicit(Vec::new()));
        assert_eq!(has(&result, ASSUMED), assumed);
        assert!(!has(&result, UNREAD));
    }
}

#[test]
fn a_mirror_plane_outside_the_stated_cases_leaves_the_mirror_unread() {
    // The axis is 5 mm from the plane x = 0.
    let geometry = circle(0.005);
    assert_unread_mirror(&mirrored(&circular(&geometry), &[], ONLY_PATTERN));
    // The plane normal is not normal to the profile normal +Z.
    let tilted = PatternMirror {
        plane: ([0.0, 0.0, 0.0], [0.6, 0.0, 0.8]),
        ..ONLY_PATTERN
    };
    assert_unread_mirror(&mirrored(&RECTANGULAR, &[], tilted));
}

#[test]
fn a_pattern_copy_with_an_unproved_start_leaves_the_mirror_unread() {
    let unread = [
        // The copy starts at the original seed, and the mirror has another seed.
        PatternMirror {
            seeds: &[13, PART],
            ..ONLY_PATTERN
        },
        // The copy starts at a feature that the pattern does not repeat.
        PatternMirror {
            copy_seeds: &[13],
            ..ONLY_PATTERN
        },
        // The copy list is not a group.
        PatternMirror {
            list_form: 1,
            ..ONLY_PATTERN
        },
    ];
    for mirror in unread {
        assert_unread_mirror(&mirrored(&RECTANGULAR, &[], mirror));
    }
}

#[test]
fn the_part_of_a_fast_pattern_lists_every_seed() {
    let spec = PatternSpec {
        seed: 13,
        ..RECTANGULAR
    };
    let document = |part_seeds: &[u32]| {
        decode(fast_pattern_document(&FastPatternSpec {
            pattern: &spec,
            part_seeds,
            occurrences: Some(occurrences(&spec, &[])),
            mirror: None,
        }))
    };
    let result = document(&[10, 13]);
    assert_eq!(seeds(pattern(&result, GROUP)), targets([10, 13]));
    // A list without the seed of the group, and a list of no seeds.
    for part_seeds in [&[10][..], &[]] {
        let result = document(part_seeds);
        assert_eq!(
            operation(&result, GROUP),
            &FeatureOperation::unresolved(OperationFamily::Pattern)
        );
        assert!(has(&result, UNREAD));
    }
}

#[test]
fn an_occurrence_table_that_does_not_read_states_every_occurrence() {
    let active = occurrences(&RECTANGULAR, &[]);
    let mut short = active.clone();
    short.pop();
    let mut repeated = active.clone();
    repeated[5].0 = [0, 1];
    let mut outside = active.clone();
    outside[5].0 = [2, 2];
    let mut one_word = active.clone();
    one_word[3].1 = [1, 0];
    let mut seed = active.clone();
    seed[0].1 = [1, 1];
    let unread = [short, repeated, outside, one_word, seed].map(Some);
    for table in unread.into_iter().chain([None]) {
        let result = decode(fast_pattern_document(&FastPatternSpec {
            pattern: &RECTANGULAR,
            part_seeds: &[10],
            occurrences: table,
            mirror: None,
        }));
        let pattern = pattern(&result, GROUP);
        assert!(matches!(pattern.layout, PatternLayout::Linear(_)));
        assert_eq!(pattern.instances, PatternInstances::Implicit(Vec::new()));
        assert!(has(&result, OCCURRENCES_UNREAD));
        assert!(!has(&result, UNREAD));
    }
}
