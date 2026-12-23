// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::f64::consts::{FRAC_PI_3, FRAC_PI_6, PI, TAU};
use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::names::InstanceIndex;
use cadmpeg_ir::design::ops::body::{
    InstanceChange, InstanceOverride, Pattern, PatternInstances, PatternSeeds,
};
use cadmpeg_ir::design::ops::shared::{
    CircularLayout, LinearLayout, MirrorLayout, PatternLayout, PatternRun, Spacing,
};
use cadmpeg_ir::design::selection::{PickTarget, Picks};

use crate::features::feature_id;
use crate::test_support::{
    copied_seed_document, mirror_document, mirror_document_listing, mirror_of_mirror_document,
    older_pattern_document, pattern_document, CopiedSeedSpec, CopySource, Member2d, MirrorSpec,
    PatternSpec, ProfileFrame, FIRST_COPY, SECOND_MIRROR, SOURCES,
};
use crate::SolidEdgeCodec;

/// Agreement of a computed millimetre or radian value with the hand-computed
/// one.
const EPS_VALUE: f64 = 1e-9;

/// A profile on the XY plane with normal +Z.
const XY: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};

/// A profile on the XY plane whose local x axis is +Y, so that its local y
/// axis is -X.
const TURNED: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [0.0, 1.0, 0.0],
};

fn decode(bytes: Vec<u8>) -> DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn codes(result: &DecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .map(|loss| loss.code.local_code().to_owned())
        .collect()
}

/// The operation of the group, which is object 11.
fn operation(result: &DecodeResult) -> &FeatureOperation {
    let id = feature_id(11);
    &result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap()
        .definition
        .operation
}

fn pattern(result: &DecodeResult) -> &Pattern {
    match operation(result) {
        FeatureOperation::Pattern(pattern) => pattern,
        other => panic!("expected a pattern, found {other:?}"),
    }
}

fn unresolved(result: &DecodeResult) -> bool {
    operation(result) == &FeatureOperation::unresolved(OperationFamily::Pattern)
}

fn near(a: f64, b: f64) -> bool {
    (a - b).abs() <= EPS_VALUE
}

fn rectangular(
    frame: &ProfileFrame,
    counts: [u32; 2],
    steps: [f64; 2],
    lines: [[f64; 4]; 2],
) -> DecodeResult {
    decode(pattern_document(&PatternSpec {
        frame,
        seed: 10,
        kind: 1,
        counts,
        steps,
        geometry: &[Member2d::Line(lines[0]), Member2d::Line(lines[1])],
        guid: true,
    }))
}

fn circular(counts: u32, step: f64, centre: [f64; 2]) -> DecodeResult {
    decode(pattern_document(&PatternSpec {
        frame: &XY,
        seed: 10,
        kind: 2,
        counts: [counts, 1],
        steps: [step, 0.0],
        geometry: &[Member2d::Arc([centre[0], centre[1], 0.01, 0.0, TAU])],
        guid: true,
    }))
}

/// The count and the pitch of a length run.
fn length_run(run: &PatternRun<cadmpeg_ir::scalar::Length>) -> (u32, f64) {
    match &run.spacing {
        Spacing::Pitch {
            count: Some(Dimension::Literal(count)),
            pitch: Some(Dimension::Literal(pitch)),
        } => (*count, pitch.get()),
        other => panic!("expected a literal pitch, found {other:?}"),
    }
}

fn direction(
    construction: &cadmpeg_ir::design::construction::Construction<
        cadmpeg_ir::design::construction::kinds::Direction,
    >,
) -> [f64; 3] {
    let value = construction.resolved.as_ref().unwrap().as_raw();
    [value.x, value.y, value.z]
}

fn near3(a: [f64; 3], b: [f64; 3]) -> bool {
    a.iter().zip(b).all(|(a, b)| near(*a, b))
}

fn assert_seed(pattern: &Pattern) {
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    let picks = members.as_slice();
    assert_eq!(picks.len(), 1);
    assert_eq!(picks[0].target, PickTarget::FeatureResult(feature_id(10)));
    assert_eq!(pattern.instances, PatternInstances::Implicit(Vec::new()));
}

#[test]
fn rectangular_three_by_two_along_x_and_y() {
    let result = rectangular(
        &XY,
        [3, 2],
        [0.010, 0.008],
        [[0.005, 0.005, 0.035, 0.005], [0.005, 0.005, 0.005, 0.021]],
    );
    let pattern = pattern(&result);
    assert_seed(pattern);
    let PatternLayout::Linear(LinearLayout {
        first,
        second: Some(second),
        seed_only,
    }) = &pattern.layout
    else {
        panic!("expected two linear runs, found {:?}", pattern.layout);
    };
    assert_eq!(seed_only, &Some(Dimension::Literal(false)));
    assert!(near3(direction(&first.direction), [1.0, 0.0, 0.0]));
    assert!(near3(direction(&second.direction), [0.0, 1.0, 0.0]));
    let (count, pitch) = length_run(&first.run);
    assert_eq!(count, 3);
    assert!(near(pitch, 10.0));
    let (count, pitch) = length_run(&second.run);
    assert_eq!(count, 2);
    assert!(near(pitch, 8.0));
    assert!(!codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn a_rectangular_pattern_of_one_row_has_no_second_run() {
    let result = rectangular(
        &XY,
        [3, 1],
        [0.010, 0.0],
        [[0.005, 0.005, 0.025, 0.005], [0.005, 0.005, 0.005, 0.005]],
    );
    let pattern = pattern(&result);
    assert_seed(pattern);
    let PatternLayout::Linear(LinearLayout {
        first,
        second: None,
        seed_only: None,
    }) = &pattern.layout
    else {
        panic!("expected one linear run, found {:?}", pattern.layout);
    };
    assert!(near3(direction(&first.direction), [1.0, 0.0, 0.0]));
    let (count, pitch) = length_run(&first.run);
    assert_eq!(count, 3);
    assert!(near(pitch, 10.0));
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn rectangular_four_by_two_through_a_turned_frame() {
    let result = rectangular(
        &TURNED,
        [4, 2],
        [0.012, 0.006],
        [[0.0, 0.0, 0.036, 0.0], [0.0, 0.0, 0.0, 0.006]],
    );
    let pattern = pattern(&result);
    let PatternLayout::Linear(LinearLayout {
        first,
        second: Some(second),
        ..
    }) = &pattern.layout
    else {
        panic!("expected two linear runs");
    };
    // Local x is +Y; local y is A x B = Z x Y = -X.
    assert!(near3(direction(&first.direction), [0.0, 1.0, 0.0]));
    assert!(near3(direction(&second.direction), [-1.0, 0.0, 0.0]));
    let (count, pitch) = length_run(&first.run);
    assert_eq!(count, 4);
    assert!(near(pitch, 12.0));
    let (count, pitch) = length_run(&second.run);
    assert_eq!(count, 2);
    assert!(near(pitch, 6.0));
}

#[test]
fn circular_full_turn_has_no_sense_note() {
    let result = circular(6, FRAC_PI_3, [0.020, 0.015]);
    let pattern = pattern(&result);
    assert_seed(pattern);
    let PatternLayout::Circular(CircularLayout { axis, angular, .. }) = &pattern.layout else {
        panic!("expected a circular layout, found {:?}", pattern.layout);
    };
    let axis = axis.resolved.as_ref().unwrap();
    let origin = axis.origin.get();
    assert!(near(origin.x, 20.0) && near(origin.y, 15.0) && near(origin.z, 0.0));
    let direction = axis.direction.as_raw();
    assert!(near3(
        [direction.x, direction.y, direction.z],
        [0.0, 0.0, 1.0]
    ));
    match &angular.spacing {
        Spacing::Pitch {
            count: Some(Dimension::Literal(count)),
            pitch: Some(Dimension::Literal(step)),
        } => {
            assert_eq!(*count, 6);
            assert!(near(step.get(), FRAC_PI_3));
        }
        other => panic!("expected a literal pitch, found {other:?}"),
    }
    assert!(!codes(&result).contains(&"feature.pattern-sense-unread".to_owned()));
}

#[test]
fn circular_partial_turn_has_no_sense_note() {
    let result = circular(3, FRAC_PI_6, [0.020, 0.015]);
    let PatternLayout::Circular(CircularLayout { axis, angular, .. }) = &pattern(&result).layout
    else {
        panic!("expected a circular layout");
    };
    // Instances turn counter-clockwise about the profile normal, which is a
    // positive step about the axis direction +Z.
    let direction = axis.resolved.as_ref().unwrap().direction.as_raw();
    assert!(near3(
        [direction.x, direction.y, direction.z],
        [0.0, 0.0, 1.0]
    ));
    match &angular.spacing {
        Spacing::Pitch {
            count: Some(Dimension::Literal(count)),
            pitch: Some(Dimension::Literal(step)),
        } => {
            assert_eq!(*count, 3);
            assert!(near(step.get(), FRAC_PI_6));
        }
        other => panic!("expected a literal pitch, found {other:?}"),
    }
    assert!(!codes(&result).contains(&"feature.pattern-sense-unread".to_owned()));
}

fn plane_of(result: &DecodeResult) -> ([f64; 3], [f64; 3]) {
    let PatternLayout::Mirror(MirrorLayout { plane, .. }) = &pattern(result).layout else {
        panic!("expected a mirror layout");
    };
    let plane = plane.resolved.as_ref().unwrap();
    let origin = plane.origin.get();
    let normal = plane.normal.as_raw();
    // The in-plane axis is a unit vector perpendicular to the normal.
    let x = plane.x_axis.as_raw();
    assert!(near(x.dot(*normal), 0.0));
    (
        [origin.x, origin.y, origin.z],
        [normal.x, normal.y, normal.z],
    )
}

#[test]
fn mirror_about_x_20() {
    let result = decode(mirror_document(&MirrorSpec {
        count: 1,
        seeds: &[10],
        plane: Some(([0.020, 0.0, 0.0], [1.0, 0.0, 0.0])),
    }));
    assert_seed(pattern(&result));
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|f| f.id == feature_id(20))
        .unwrap();
    let FeatureOperation::Datum(datum) = &feature.definition.operation else {
        panic!("expected datum plane")
    };
    let cadmpeg_ir::design::ops::datum::DatumElement::Plane(plane) = &datum.element else {
        panic!("expected plane")
    };
    assert_eq!(plane.resolved.as_ref().unwrap().origin.get().x, 20.0);
    let (origin, normal) = plane_of(&result);
    assert!(near3(origin, [20.0, 0.0, 0.0]));
    assert!(near3(normal, [1.0, 0.0, 0.0]));
}

#[test]
fn mirror_about_y_15_with_negative_normal() {
    let result = decode(mirror_document(&MirrorSpec {
        count: 1,
        seeds: &[10],
        plane: Some(([0.0, 0.015, 0.0], [0.0, -1.0, 0.0])),
    }));
    let (origin, normal) = plane_of(&result);
    assert!(near3(origin, [0.0, 15.0, 0.0]));
    assert!(near3(normal, [0.0, -1.0, 0.0]));
}

#[test]
fn mirror_of_two_seeds_reads_the_plane_at_333() {
    let result = decode(mirror_document(&MirrorSpec {
        count: 2,
        seeds: &[10, 13],
        plane: Some(([0.0, 0.0, 0.025], [0.0, 0.0, 1.0])),
    }));
    let PatternSeeds::Features { features, .. } = &pattern(&result).seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    let targets: Vec<_> = members.as_slice().iter().map(|pick| &pick.target).collect();
    assert_eq!(
        targets,
        [
            &PickTarget::FeatureResult(feature_id(10)),
            &PickTarget::FeatureResult(feature_id(13))
        ]
    );
    let (origin, normal) = plane_of(&result);
    assert!(near3(origin, [0.0, 0.0, 25.0]));
    assert!(near3(normal, [0.0, 0.0, 1.0]));
}

#[test]
fn mirror_without_a_seed_is_unread() {
    let result = decode(mirror_document(&MirrorSpec {
        count: 0,
        seeds: &[],
        plane: Some(([0.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
    }));
    assert!(unresolved(&result));
    assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn fast_mirror_reads_the_group_seed_and_function_plane() {
    use crate::features::{Kind, Listed};
    use crate::layout::{pattern_group, reference_plane};
    use crate::psm::{Cluster, SpaceMap, TypeTable};
    use crate::test_support::{cluster_and_map, part_body_with_profile, type_table, Object};
    let mut group = vec![0; pattern_group::SEED + 4 - 8];
    group[pattern_group::SEED - 8..pattern_group::SEED - 4].copy_from_slice(&10_u32.to_le_bytes());
    let mut plane = vec![0; reference_plane::NORMAL + 24 - 8];
    plane[reference_plane::POINT - 8..reference_plane::POINT]
        .copy_from_slice(&0.02_f64.to_le_bytes());
    plane[reference_plane::NORMAL - 8..reference_plane::NORMAL]
        .copy_from_slice(&1.0_f64.to_le_bytes());
    let objects = [
        Object {
            id: 1,
            form: 0,
            flags: 0,
            body: group,
        },
        Object {
            id: 2,
            form: 1,
            flags: 0,
            body: part_body_with_profile("JMFastMirrorFunction", 68, 3),
        },
        Object {
            id: 3,
            form: 2,
            flags: 0,
            body: plane,
        },
    ];
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(
        &["CLSID_JMGroup", "CLSID_JMPart", "ReferencePlaneObject"],
        &[],
    ))
    .unwrap();
    let listed = [Listed {
        object: 10,
        kind: Kind::Function(Some("JMProtrusionFunction".to_owned())),
        suppressed: Some(false),
    }];
    let part = cluster.object(2).unwrap();
    let (_, end) = crate::features::function_span(&part).unwrap();
    let operation = super::read_fast_mirror(
        &cluster,
        &types,
        &listed,
        &cluster.object(1).unwrap(),
        &part,
        end,
        &mut Vec::new(),
    )
    .unwrap();
    let FeatureOperation::Pattern(pattern) = operation else {
        panic!("expected a pattern")
    };
    assert_seed(&pattern);
    let PatternLayout::Mirror(layout) = pattern.layout else {
        panic!("expected a mirror")
    };
    let plane = layout.plane.resolved.unwrap();
    assert!(near3(
        [
            plane.origin.get().x,
            plane.origin.get().y,
            plane.origin.get().z
        ],
        [20.0, 0.0, 0.0]
    ));
}

#[test]
fn mirror_with_an_unlisted_seed_is_unread() {
    let result = decode(mirror_document(&MirrorSpec {
        count: 1,
        seeds: &[999],
        plane: Some(([0.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
    }));
    assert!(unresolved(&result));
    assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn mirror_whose_seed_is_not_an_earlier_readable_feature_is_unread() {
    // An unreadable entry, the group itself, and a feature listed after it.
    for (seed, listed) in [
        (999, [999, 10, 11]),
        (11, [10, 11, 999]),
        (10, [999, 11, 10]),
    ] {
        let result = decode(mirror_document_listing(
            &MirrorSpec {
                count: 1,
                seeds: &[seed],
                plane: Some(([0.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
            },
            &listed,
        ));
        assert!(unresolved(&result), "seed {seed}");
        assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
    }
}

#[test]
fn pattern_without_the_parameter_guid_is_unread() {
    let result = decode(pattern_document(&PatternSpec {
        frame: &XY,
        seed: 10,
        kind: 2,
        counts: [6, 0],
        steps: [PI / 3.0, 0.0],
        geometry: &[Member2d::Arc([0.0, 0.0, 0.01, 0.0, TAU])],
        guid: false,
    }));
    assert!(unresolved(&result));
    assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn circular_over_one_turn_has_no_sense_note() {
    let result = circular(3, 5.0 * FRAC_PI_6, [0.020, 0.015]);
    assert!(matches!(
        pattern(&result).layout,
        PatternLayout::Circular(_)
    ));
    assert!(!codes(&result).contains(&"feature.pattern-sense-unread".to_owned()));
}

#[test]
fn fast_mirror_decodes_with_an_assumption() {
    let result = decode(crate::test_support::fast_mirror_document(10, 1, 0));
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
    assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
    assert!(codes(&result).contains(&"feature.mirror-layout-assumed".to_owned()));
    assert!(!codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn fast_mirror_wrong_slot_classes_stay_unresolved() {
    for (part_form, plane_form) in [(0, 0), (1, 1)] {
        let result = decode(crate::test_support::fast_mirror_document(
            10, part_form, plane_form,
        ));
        assert!(unresolved(&result));
        assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
    }
}

#[test]
fn fast_mirror_unlisted_seed_stays_unresolved() {
    let result = decode(crate::test_support::fast_mirror_document(999, 1, 0));
    assert!(unresolved(&result));
    assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
}

#[test]
fn an_unlisted_seed_is_refused_with_its_class() {
    use crate::features::{Kind, Listed};
    use crate::psm::{Cluster, SpaceMap, TypeTable};
    use crate::test_support::{cluster_and_map, type_table, Object};
    let objects = [
        Object {
            id: 1,
            form: 0,
            flags: 0,
            body: vec![],
        },
        Object {
            id: 2,
            form: 1,
            flags: 0,
            body: vec![],
        },
    ];
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types =
        TypeTable::parse(&type_table(&["CLSID_JMPart", "ReferencePlaneObject"], &[])).unwrap();
    let listed = [Listed {
        object: 1,
        kind: Kind::Function(Some("JMProtrusionFunction".to_owned())),
        suppressed: Some(false),
    }];
    assert_eq!(super::seed_of(&cluster, &types, &listed, 9, 1).unwrap(), 1);
    assert!(super::seed_of(&cluster, &types, &[], 9, 1)
        .unwrap_err()
        .contains("CLSID_JMPart"));
    assert!(super::seed_of(&cluster, &types, &listed, 9, 2)
        .unwrap_err()
        .contains("ReferencePlaneObject"));
    assert!(super::seed_of(&cluster, &types, &listed, 9, 3).is_err());
}

/// The features that the seeds of the group name, in stored order.
fn seed_features(result: &DecodeResult) -> Vec<cadmpeg_ir::design::ids::FeatureId> {
    let PatternSeeds::Features { features, .. } = &pattern(result).seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(picks) = &features.picks else {
        panic!("expected named seeds");
    };
    picks
        .as_slice()
        .iter()
        .map(|pick| match &pick.target {
            PickTarget::FeatureResult(id) => id.clone(),
            other => panic!("expected a feature result, found {other:?}"),
        })
        .collect()
}

/// The code of a user-defined pattern group that is read as a seed.
const SEED_GROUP: &str = "feature.pattern-seed-group-assumed";

fn count_of(result: &DecodeResult, code: &str) -> usize {
    codes(result).iter().filter(|found| *found == code).count()
}

fn smart_circular(seeds: &[u32]) -> DecodeResult {
    decode(crate::test_support::smart_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 0,
            kind: 2,
            counts: [3, 1],
            steps: [FRAC_PI_3, 0.0],
            geometry: &[Member2d::Arc([0.01, 0.02, 0.01, 0.0, TAU])],
            guid: true,
        },
        seeds,
    ))
}

#[test]
fn a_smart_pattern_reads_its_seed_list_and_its_profile() {
    for seeds in [&[10][..], &[10, 13][..]] {
        let result = smart_circular(seeds);
        let expected: Vec<_> = seeds.iter().map(|id| feature_id(*id)).collect();
        assert_eq!(seed_features(&result), expected);
        let PatternLayout::Circular(layout) = &pattern(&result).layout else {
            panic!("expected a circular pattern");
        };
        let Spacing::Pitch {
            count: Some(Dimension::Literal(count)),
            pitch: Some(Dimension::Literal(step)),
        } = &layout.angular.spacing
        else {
            panic!("expected a literal pitch");
        };
        assert_eq!(*count, 3);
        assert!(near(step.get(), FRAC_PI_3));
        let axis = layout.axis.resolved.as_ref().unwrap();
        assert!(near(axis.origin.get().x, 10.0) && near(axis.origin.get().y, 20.0));
        assert!(!codes(&result).contains(&"feature.pattern-unread".to_owned()));
        assert_eq!(count_of(&result, "feature.pattern-occurrences-assumed"), 1);
        assert_eq!(count_of(&result, SEED_GROUP), 0);
        let mut ir = result.ir().clone();
        ir.source = None;
        assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
    }
}

#[test]
fn a_smart_rectangular_pattern_of_one_row_has_no_second_run() {
    let result = decode(crate::test_support::smart_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 0,
            kind: 1,
            counts: [5, 1],
            steps: [0.012, 0.0],
            geometry: &[
                Member2d::Line([0.005, 0.005, 0.053, 0.005]),
                Member2d::Line([0.005, 0.005, 0.005, 0.005]),
            ],
            guid: true,
        },
        &[10],
    ));
    let pattern = pattern(&result);
    assert_seed(pattern);
    let PatternLayout::Linear(LinearLayout {
        first,
        second: None,
        seed_only: None,
    }) = &pattern.layout
    else {
        panic!("expected one linear run, found {:?}", pattern.layout);
    };
    assert!(near3(direction(&first.direction), [1.0, 0.0, 0.0]));
    let (count, pitch) = length_run(&first.run);
    assert_eq!(count, 5);
    assert!(near(pitch, 12.0));
    assert_eq!(count_of(&result, "feature.pattern-occurrences-assumed"), 1);
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn a_smart_pattern_without_readable_seeds_stays_unresolved() {
    for seeds in [&[][..], &[999][..], &[10, 10][..], &[10, 999][..]] {
        let result = smart_circular(seeds);
        assert!(unresolved(&result), "{seeds:?}");
        assert_eq!(count_of(&result, "feature.pattern-occurrences-assumed"), 0);
        assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
    }
}

#[test]
fn a_fast_mirror_reads_the_members_of_a_listed_user_defined_pattern() {
    let result = decode(crate::test_support::listed_fast_mirror_document(&[10, 13]));
    assert_eq!(seed_features(&result), [feature_id(10), feature_id(13)]);
    assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
    assert!(codes(&result).contains(&"feature.mirror-layout-assumed".to_owned()));
    assert_eq!(count_of(&result, SEED_GROUP), 1);
}

#[test]
fn a_fast_mirror_with_an_unlisted_member_stays_unresolved() {
    let result = decode(crate::test_support::listed_fast_mirror_document(&[10, 999]));
    assert!(unresolved(&result));
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains("function seed list")));
    assert_eq!(count_of(&result, SEED_GROUP), 0);
}

#[test]
fn a_listed_user_defined_pattern_with_an_unlisted_member_is_the_seed_itself() {
    use crate::test_support::{mirror_of_user_pattern_document, USER_GROUP};

    let result = decode(mirror_of_user_pattern_document(&[USER_GROUP], &[10, 999]));
    assert_eq!(seed_features(&result), [feature_id(USER_GROUP)]);
    assert_eq!(count_of(&result, SEED_GROUP), 1);
    assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
}

#[test]
fn a_seed_that_is_also_a_member_of_a_seed_group_is_one_seed() {
    use crate::test_support::{mirror_of_user_pattern_document, USER_GROUP};

    for seeds in [[10, USER_GROUP], [USER_GROUP, 10]] {
        let result = decode(mirror_of_user_pattern_document(&seeds, &[10, 13]));
        assert_eq!(seed_features(&result), [feature_id(10), feature_id(13)]);
        assert_eq!(count_of(&result, SEED_GROUP), 1);
    }
}

/// The older form of a pattern of `kind` with four instances at 30 degrees.
fn older(kind: u32, class: &str, suppressed: &[usize]) -> DecodeResult {
    decode(older_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 10,
            kind,
            counts: [4, 1],
            steps: [FRAC_PI_6, 0.0],
            geometry: &[Member2d::Arc([0.020, 0.015, 0.01, 0.0, TAU])],
            guid: true,
        },
        class,
        suppressed,
    ))
}

#[test]
fn an_older_group_and_pattern_object_store_a_circular_pattern() {
    let result = older(2, "Rectangular Pattern Object", &[]);
    let pattern = pattern(&result);
    assert_seed(pattern);
    let PatternLayout::Circular(CircularLayout { axis, angular, .. }) = &pattern.layout else {
        panic!("expected a circular layout, found {:?}", pattern.layout);
    };
    let origin = axis.resolved.as_ref().unwrap().origin.get();
    assert!(near(origin.x, 20.0) && near(origin.y, 15.0) && near(origin.z, 0.0));
    let Spacing::Pitch {
        count: Some(Dimension::Literal(count)),
        pitch: Some(Dimension::Literal(step)),
    } = &angular.spacing
    else {
        panic!("expected a literal pitch");
    };
    assert_eq!(*count, 4);
    assert!(near(step.get(), FRAC_PI_6));
    assert!(codes(&result).contains(&"feature.legacy-operands-assumed".to_owned()));
    assert_eq!(pattern.instances, skipped(&[]));
    assert_eq!(count_of(&result, "feature.pattern-occurrences-assumed"), 1);
}

#[test]
fn an_older_occurrence_table_states_its_suppressed_occurrences() {
    let result = older(2, "Rectangular Pattern Object", &[1, 3]);
    assert_eq!(pattern(&result).instances, skipped(&[&[1], &[3]]));
    let reason = group_loss(&result, "feature.pattern-occurrences-assumed").unwrap();
    assert!(
        reason.contains("assumed to state its suppression"),
        "{reason}"
    );
    assert!(valid(&result));
}

#[test]
fn an_older_table_that_suppresses_the_seed_does_not_read() {
    let result = older(2, "Rectangular Pattern Object", &[0, 1]);
    assert_eq!(pattern(&result).instances, skipped(&[]));
    let reason = group_loss(&result, "feature.pattern-occurrences-assumed").unwrap();
    assert!(reason.contains("holds no occurrence table"), "{reason}");
}

#[test]
fn earlier_pattern_parameters_need_the_older_class_and_the_circular_kind() {
    for (kind, class) in [
        (2, "CLSID_JPattern2d"),
        (1, "Rectangular Pattern Object"),
        (3, "Rectangular Pattern Object"),
    ] {
        let result = older(kind, class, &[]);
        assert!(unresolved(&result), "{class} {kind}");
        assert!(codes(&result).contains(&"feature.pattern-unread".to_owned()));
    }
}

/// The features that the second mirror of a two-mirror document repeats, or
/// `None` when that mirror stays unresolved.
fn second_mirror_seeds(result: &DecodeResult) -> Option<Vec<PickTarget>> {
    let id = feature_id(SECOND_MIRROR);
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap();
    let FeatureOperation::Pattern(pattern) = &feature.definition.operation else {
        assert_eq!(
            feature.definition.operation,
            FeatureOperation::unresolved(OperationFamily::Pattern)
        );
        assert!(codes(result).contains(&"feature.pattern-unread".to_owned()));
        return None;
    };
    assert!(matches!(pattern.layout, PatternLayout::Mirror(_)));
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    Some(
        members
            .as_slice()
            .iter()
            .map(|pick| pick.target.clone())
            .collect(),
    )
}

#[test]
fn a_seed_that_is_the_copy_of_an_earlier_mirror_is_that_mirror() {
    let result = decode(mirror_of_mirror_document(
        &[10],
        &[10, FIRST_COPY],
        2,
        &[10, 11, SECOND_MIRROR],
    ));
    assert_eq!(
        second_mirror_seeds(&result).unwrap(),
        [10, 11].map(|id| PickTarget::FeatureResult(feature_id(id)))
    );
    assert!(!codes(&result).contains(&"feature.pattern-unread".to_owned()));
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn all_copies_of_a_mirror_of_two_seeds_are_that_mirror_once() {
    let result = decode(mirror_of_mirror_document(
        &[10, 13],
        &[FIRST_COPY + 1, FIRST_COPY],
        2,
        &[10, 13, 11, SECOND_MIRROR],
    ));
    assert_eq!(
        second_mirror_seeds(&result).unwrap(),
        [PickTarget::FeatureResult(feature_id(11))]
    );
}

#[test]
fn one_of_two_copies_of_a_mirror_leaves_the_seed_unread() {
    let result = decode(mirror_of_mirror_document(
        &[10, 13],
        &[FIRST_COPY],
        2,
        &[10, 13, 11, SECOND_MIRROR],
    ));
    assert_eq!(second_mirror_seeds(&result), None);
}

#[test]
fn a_copy_of_a_later_mirror_or_of_another_list_class_is_unread() {
    for (list_form, listed) in [(2, [10, SECOND_MIRROR, 11]), (1, [10, 11, SECOND_MIRROR])] {
        let result = decode(mirror_of_mirror_document(
            &[10],
            &[10, FIRST_COPY],
            list_form,
            &listed,
        ));
        assert_eq!(second_mirror_seeds(&result), None);
    }
}

/// The message of the loss `code` that names the mirror group, object 11.
fn group_loss(result: &DecodeResult, code: &str) -> Option<String> {
    result
        .report()
        .losses
        .iter()
        .find(|loss| loss.code.local_code() == code && loss.message.contains("object 0xb"))
        .map(|loss| loss.message.clone())
}

const SEED_ASSUMED: &str = "feature.pattern-seed-assumed";

fn copied_seed(seeds: &[u32], picks: &[u32], sources: &[CopySource<'_>]) -> DecodeResult {
    decode(copied_seed_document(&CopiedSeedSpec {
        seeds,
        picks,
        sources,
        copy_function: "JMProtrusionFunction",
    }))
}

/// The copy lists of a smart pattern of one seed with `added` occurrences: the
/// copy of occurrence `k` is the part `FIRST_COPY` + `k`.
fn one_seed_copies(added: u32) -> Vec<Vec<u32>> {
    (0..added).map(|index| vec![FIRST_COPY + index]).collect()
}

#[test]
fn a_mirror_of_every_copy_of_a_smart_pattern_repeats_the_pattern() {
    let [source, _] = SOURCES;
    for grid in [[2, 1], [3, 1], [3, 4]] {
        let copies = one_seed_copies(grid[0] * grid[1] - 1);
        let lists: Vec<_> = copies.iter().map(Vec::as_slice).collect();
        let mut seeds: Vec<_> = copies.concat();
        seeds.push(10);
        let result = copied_seed(
            &seeds,
            &[source, 10],
            &[CopySource {
                grid,
                seeds: 1,
                copies: &lists,
            }],
        );
        assert_eq!(
            seed_features(&result),
            [feature_id(source), feature_id(10)],
            "{grid:?}"
        );
        assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
        assert_eq!(group_loss(&result, SEED_ASSUMED), None);
    }
}

#[test]
fn the_class_identifier_of_a_copy_list_names_no_part() {
    // Each copy list ends in its class identifier, whose last byte and three
    // zero bytes are 235, the identifier of the second copy.
    let [source, _] = SOURCES;
    let copies: [&[u32]; 2] = [&[FIRST_COPY], &[0xeb]];
    let result = copied_seed(
        &[FIRST_COPY, 0xeb, 10],
        &[source, 10],
        &[CopySource {
            grid: [3, 1],
            seeds: 1,
            copies: &copies,
        }],
    );
    assert_eq!(seed_features(&result), [feature_id(source), feature_id(10)]);
    assert_eq!(group_loss(&result, SEED_ASSUMED), None);
}

#[test]
fn a_mirror_of_one_copy_of_a_smart_pattern_repeats_its_picked_features() {
    let [source, _] = SOURCES;
    for (grid, position) in [([3, 1], 2), ([3, 4], 11)] {
        let copies = one_seed_copies(grid[0] * grid[1] - 1);
        let lists: Vec<_> = copies.iter().map(Vec::as_slice).collect();
        let result = copied_seed(
            &[FIRST_COPY + position - 1],
            &[source],
            &[CopySource {
                grid,
                seeds: 1,
                copies: &lists,
            }],
        );
        assert_eq!(seed_features(&result), [feature_id(source)]);
        let note = group_loss(&result, SEED_ASSUMED).unwrap();
        assert!(
            note.contains(&format!("copy {position} of the group 0xe")),
            "{note}"
        );
    }
}

#[test]
fn a_mirror_of_one_part_of_a_copy_list_repeats_its_picked_features() {
    let [source, _] = SOURCES;
    let parts = [FIRST_COPY, FIRST_COPY + 1];
    // A source of one seed does not read a list of two parts.
    for (stored, expected) in [(2, "copy 1 of the group 0xe"), (1, "does not read")] {
        let result = copied_seed(
            &[FIRST_COPY],
            &[source],
            &[CopySource {
                grid: [2, 1],
                seeds: stored,
                copies: &[&parts],
            }],
        );
        assert_eq!(seed_features(&result), [feature_id(source)]);
        let note = group_loss(&result, SEED_ASSUMED).unwrap();
        assert!(note.contains(expected), "{note}");
    }
}

/// A smart pattern of one seed and three occurrences with the copy lists
/// `copies`.
fn made<'a>(copies: &'a [&'a [u32]]) -> CopySource<'a> {
    CopySource {
        grid: [3, 1],
        seeds: 1,
        copies,
    }
}

#[test]
fn a_mirror_of_a_copy_without_one_source_stays_unresolved() {
    let [source, other] = SOURCES;
    // Only the first of the two copies is a seed, so the group is not.
    let copy: &[&[u32]] = &[&[FIRST_COPY], &[FIRST_COPY + 1]];
    let none: &[&[u32]] = &[];
    for (seeds, picks, sources) in [
        // Two picked groups for one copy.
        (
            &[FIRST_COPY][..],
            &[source, other][..],
            [made(copy), made(none)],
        ),
        // The picks name no group.
        (&[FIRST_COPY], &[10], [made(copy), made(none)]),
        (&[10, FIRST_COPY], &[10], [made(copy), made(none)]),
        (&[FIRST_COPY], &[], [made(copy), made(none)]),
        // The picks leave out a listed seed.
        (&[10, FIRST_COPY], &[other], [made(none), made(none)]),
        // The copy lists and the picks name different groups.
        (&[FIRST_COPY], &[source], [made(none), made(copy)]),
        // Two groups made the copy.
        (&[FIRST_COPY], &[source], [made(copy), made(copy)]),
    ] {
        let result = copied_seed(seeds, picks, &sources);
        assert!(
            group_loss(&result, "feature.pattern-unread").is_some(),
            "{seeds:?} {picks:?}"
        );
        assert_eq!(group_loss(&result, SEED_ASSUMED), None);
    }
}

#[test]
fn a_mirror_of_a_fast_pattern_function_part_stays_unresolved() {
    let result = decode(copied_seed_document(&CopiedSeedSpec {
        seeds: &[FIRST_COPY],
        picks: &[SOURCES[0]],
        sources: &[made(&[])],
        copy_function: "JMFastPatternFunction",
    }));
    let reason = group_loss(&result, "feature.pattern-unread").unwrap();
    assert!(reason.contains("fast pattern"), "{reason}");
}

/// A pattern of three occurrences with a pitch of 12 mm along +x, over
/// `pattern_seeds`, and a mirror of `mirror_seeds` about x = 20 mm.
fn mirrored_pattern(
    pattern_seeds: &[u32],
    mirror_seeds: &[u32],
    suppressed: &[usize],
) -> DecodeResult {
    decode(crate::test_support::mirrored_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 10,
            kind: 1,
            counts: [3, 1],
            steps: [0.012, 0.012],
            geometry: &[
                Member2d::Line([0.0, 0.0, 0.024, 0.0]),
                Member2d::Line([0.024, 0.0, 0.024, 0.01]),
            ],
            guid: true,
        },
        pattern_seeds,
        mirror_seeds,
        suppressed,
        false,
    ))
}

/// The pattern part of [`mirrored_pattern`].
const PATTERN_PART: u32 = 12;

#[test]
fn a_mirror_of_only_a_pattern_turns_its_steps_over() {
    let result = mirrored_pattern(&[10], &[PATTERN_PART], &[]);
    assert_eq!(seed_features(&result), [feature_id(10)]);
    let PatternLayout::Linear(LinearLayout { first, .. }) = &pattern(&result).layout else {
        panic!(
            "expected a linear pattern, found {:?}",
            pattern(&result).layout
        );
    };
    assert!(near3(direction(&first.direction), [-1.0, 0.0, 0.0]));
    let (count, pitch) = length_run(&first.run);
    assert_eq!(count, 3);
    assert!(near(pitch, 12.0));
    assert_eq!(count_of(&result, "feature.mirror-layout-assumed"), 0);
    let mut ir = result.ir().clone();
    ir.source = None;
    assert!(cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok());
}

#[test]
fn a_mirror_of_a_pattern_and_its_seed_is_a_true_mirror() {
    let result = mirrored_pattern(&[10], &[10, PATTERN_PART], &[]);
    assert_eq!(
        seed_features(&result),
        [10, crate::test_support::FAST_GROUP].map(feature_id)
    );
    assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
}

#[test]
fn a_fast_pattern_takes_the_seed_list_of_its_part() {
    let result = mirrored_pattern(&[10, 13], &[10], &[]);
    let id = feature_id(crate::test_support::FAST_GROUP);
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap();
    let FeatureOperation::Pattern(repeated) = &feature.definition.operation else {
        panic!("expected a pattern");
    };
    let PatternSeeds::Features { features, .. } = &repeated.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(picks) = &features.picks else {
        panic!("expected named seeds");
    };
    let targets: Vec<_> = picks.as_slice().iter().map(|pick| &pick.target).collect();
    assert_eq!(
        targets,
        [10, 13]
            .map(|id| PickTarget::FeatureResult(feature_id(id)))
            .each_ref()
    );
}

#[test]
fn a_mirror_of_a_pattern_with_some_of_its_seeds_stays_unresolved() {
    let result = mirrored_pattern(&[10, 13], &[10, PATTERN_PART], &[]);
    assert!(unresolved(&result));
    let reason = group_loss(&result, "feature.pattern-unread").unwrap();
    assert!(reason.contains("1 of its 2 seeds"), "{reason}");
}

#[test]
fn a_turned_fast_pattern_keeps_its_suppressed_occurrence() {
    let result = mirrored_pattern(&[10], &[PATTERN_PART], &[2]);
    let PatternLayout::Linear(LinearLayout { first, .. }) = &pattern(&result).layout else {
        panic!("expected a linear pattern");
    };
    assert!(near3(direction(&first.direction), [-1.0, 0.0, 0.0]));
    assert_eq!(pattern(&result).instances, skipped(&[&[2, 0]]));
    assert!(valid(&result));
}

/// A mirror about x = 20 mm that selects only the pattern of
/// [`mirrored_pattern`], stored as the pattern part or, for a smart pattern, as
/// its group.
fn mirror_of_only(kind: u32, smart: bool) -> DecodeResult {
    let geometry: &[Member2d] = if kind == 1 {
        &[
            Member2d::Line([0.0, 0.0, 0.024, 0.0]),
            Member2d::Line([0.024, 0.0, 0.024, 0.01]),
        ]
    } else {
        &[Member2d::Arc([0.01, 0.02, 0.01, 0.0, TAU])]
    };
    let seed = if smart {
        crate::test_support::FAST_GROUP
    } else {
        PATTERN_PART
    };
    decode(crate::test_support::mirrored_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 10,
            kind,
            counts: [3, 1],
            steps: [if kind == 1 { 0.012 } else { FRAC_PI_3 }, 0.012],
            geometry,
            guid: true,
        },
        &[10],
        &[seed],
        &[],
        smart,
    ))
}

#[test]
fn a_mirror_of_only_a_smart_pattern_is_a_true_mirror_of_its_copies() {
    for kind in [1, 2] {
        let result = mirror_of_only(kind, true);
        assert_eq!(
            seed_features(&result),
            [feature_id(crate::test_support::FAST_GROUP)],
            "{kind}"
        );
        assert!(matches!(pattern(&result).layout, PatternLayout::Mirror(_)));
        assert_eq!(count_of(&result, "feature.mirror-layout-assumed"), 0);
        assert!(valid(&result));
    }
}

#[test]
fn a_turned_circular_fast_pattern_charges_an_assumption() {
    let result = mirror_of_only(2, false);
    assert_eq!(seed_features(&result), [feature_id(10)]);
    let PatternLayout::Circular(CircularLayout { axis, .. }) = &pattern(&result).layout else {
        panic!("expected a circular layout");
    };
    // The centre (10, 20) mm reflects in x = 20 mm, and the reflected +Z axis
    // turns the other way.
    let axis = axis.resolved.as_ref().unwrap();
    let origin = axis.origin.get();
    assert!(near3([origin.x, origin.y, origin.z], [30.0, 20.0, 0.0]));
    let turned = axis.direction.as_raw();
    assert!(near3([turned.x, turned.y, turned.z], [0.0, 0.0, -1.0]));
    assert_eq!(count_of(&result, "feature.mirror-layout-assumed"), 1);
}

fn skipped(indices: &[&[i32]]) -> PatternInstances {
    PatternInstances::Implicit(
        indices
            .iter()
            .map(|index| InstanceOverride {
                index: InstanceIndex(index.to_vec()),
                change: InstanceChange::Skipped,
            })
            .collect(),
    )
}

fn valid(result: &DecodeResult) -> bool {
    let mut ir = result.ir().clone();
    ir.source = None;
    cadmpeg_ir::validate::validate_neutral(&ir).unwrap().is_ok()
}

/// A smart pattern of 3 by 2 occurrences with the record flags `made` and the
/// suppressed table entries `suppressed`.
fn recorded_grid(made: &[u32], suppressed: &[usize]) -> DecodeResult {
    decode(crate::test_support::recorded_smart_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 0,
            kind: 1,
            counts: [3, 2],
            steps: [0.025, 0.022],
            geometry: &[
                Member2d::Line([0.0, 0.0, 0.05, 0.0]),
                Member2d::Line([0.05, 0.0, 0.05, 0.022]),
            ],
            guid: true,
        },
        &[10],
        made,
        suppressed,
    ))
}

#[test]
fn a_suppressed_occurrence_is_a_skipped_instance_at_its_grid_position() {
    // The second index runs first, so entry 4 is (2, 0) and entry 1 is (0, 1).
    let result = recorded_grid(&[0, 0, 1, 1, 0, 1], &[1, 4]);
    assert_eq!(pattern(&result).instances, skipped(&[&[0, 1], &[2, 0]]));
    assert_eq!(count_of(&result, "feature.pattern-occurrences-assumed"), 0);
    assert!(valid(&result));
}

#[test]
fn a_suppressed_circular_occurrence_is_named_by_its_angle_step() {
    let result = decode(crate::test_support::recorded_smart_pattern_document(
        &PatternSpec {
            frame: &XY,
            seed: 0,
            kind: 2,
            counts: [3, 1],
            steps: [FRAC_PI_3, 0.0],
            geometry: &[Member2d::Arc([0.01, 0.02, 0.01, 0.0, TAU])],
            guid: true,
        },
        &[10],
        &[0, 1, 0],
        &[2],
    ));
    assert_eq!(pattern(&result).instances, skipped(&[&[2]]));
    assert!(valid(&result));
}

#[test]
fn records_that_disagree_with_the_table_leave_the_pattern_unresolved() {
    for (made, suppressed) in [
        (&[0, 1, 1, 1, 1, 1][..], &[4][..]),
        (&[0, 1, 1, 1, 0, 1][..], &[][..]),
    ] {
        let result = recorded_grid(made, suppressed);
        assert!(unresolved(&result), "{made:?}");
        let reason = group_loss(&result, "feature.pattern-unread").unwrap();
        assert!(reason.contains("disagree"), "{reason}");
    }
}

#[test]
fn a_suppressed_seed_entry_leaves_the_pattern_unresolved() {
    let result = recorded_grid(&[0, 1, 1, 1, 1, 1], &[0]);
    assert!(unresolved(&result));
    let reason = group_loss(&result, "feature.pattern-unread").unwrap();
    assert!(reason.contains("occurrence table"), "{reason}");
}

#[test]
fn a_fast_pattern_states_its_suppressed_occurrence_under_a_true_mirror() {
    let result = mirrored_pattern(&[10], &[10, PATTERN_PART], &[2]);
    let id = feature_id(crate::test_support::FAST_GROUP);
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap();
    let FeatureOperation::Pattern(repeated) = &feature.definition.operation else {
        panic!("expected a pattern");
    };
    assert_eq!(repeated.instances, skipped(&[&[2, 0]]));
}
