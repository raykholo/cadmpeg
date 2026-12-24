// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation, OperationFamily};
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::assembly::{
    MirrorComponents, MirrorOrientation, MirrorPivot, MirrorReversal,
};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{PickContext, Picks, StepRef};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::topology::Unstated;

use super::super::occurrence_id;
use crate::features::feature_id;
use crate::test_support::{
    assembly_copy_body, assembly_copy_items_body, assembly_document_with_copy, assembly_plane_body,
    decode, ExternalSpec, OccurrenceSpec, SiteSpec, COPY_OBJECT,
};

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;
const IDENTITY: [f64; 9] = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0];
/// A half turn about Z.
const HALF_TURN: [f64; 9] = [-1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0];
/// A quarter turn about Z.
const QUARTER_TURN: [f64; 9] = [0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0];

fn at(id: u32, site: u32, rotation: [f64; 9], translation: [f64; 3]) -> OccurrenceSpec {
    OccurrenceSpec {
        rotation,
        translation,
        ..OccurrenceSpec::at_identity(id, site)
    }
}

/// The plane y = 5 mm.
fn plane() -> Vec<u8> {
    assembly_plane_body([0.0, 0.005, 0.0], [0.0, 1.0, 0.0], [1.0, 0.0, 0.0])
}

/// The flags of a mirrored part, and those of a rotated part (§9.16).
const MIRRORED: u32 = 0x1;
const ROTATED: u32 = 0x5;
const NORMAL_X: [f64; 3] = [1.0, 0.0, 0.0];
const NORMAL_Y: [f64; 3] = [0.0, 1.0, 0.0];
const NORMAL_Z: [f64; 3] = [0.0, 0.0, 1.0];

/// An external reference with a part plane through the part origin and a seed
/// at the origin of its assembly.
fn external(id: u32, flags: u32, normal: [f64; 3]) -> ExternalSpec {
    ExternalSpec {
        id,
        flags,
        rotation: IDENTITY,
        translation: [0.0; 3],
        point: [0.0; 3],
        normal,
    }
}

fn decode_copy(occurrences: &[OccurrenceSpec], copy: Vec<u8>, plane: Vec<u8>) -> DecodeResult {
    decode_copy_with(occurrences, copy, plane, &[])
}

fn decode_copy_with(
    occurrences: &[OccurrenceSpec],
    copy: Vec<u8>,
    plane: Vec<u8>,
    externals: &[ExternalSpec],
) -> DecodeResult {
    let site = |id, path| SiteSpec {
        id,
        links: Some([path, path]),
        long: [None, None],
    };
    let sites = [site(700, "C:\\a.par"), site(701, "C:\\b.par")];
    decode(assembly_document_with_copy(
        occurrences,
        &sites,
        copy,
        plane,
        externals,
    ))
}

fn feature(result: &DecodeResult) -> &Feature {
    result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == feature_id(COPY_OBJECT))
        .unwrap()
}

fn mirror(result: &DecodeResult) -> &MirrorComponents {
    let FeatureOperation::MirrorComponents(mirror) = &feature(result).definition.operation else {
        panic!("the copy definition is a component mirror");
    };
    mirror
}

fn seeds(mirror: &MirrorComponents) -> Vec<StepRef> {
    let Picks::Named(picks) = &mirror.seeds.picks else {
        panic!("the seeds are named");
    };
    picks
        .as_slice()
        .iter()
        .map(|pick| match &pick.context {
            Some(PickContext::Occurrence(path)) => path.0[0].occurrence.clone(),
            _ => panic!("a seed names an occurrence"),
        })
        .collect()
}

fn count(result: &DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn axis(reversed: MirrorReversal) -> Option<MirrorOrientation> {
    Some(MirrorOrientation::SeedAxes {
        reversed,
        about: None,
    })
}

fn axis_about_origin(reversed: MirrorReversal) -> Option<MirrorOrientation> {
    Some(MirrorOrientation::SeedAxes {
        reversed,
        about: Some(MirrorPivot::Origin),
    })
}

fn orientations(result: &DecodeResult) -> Vec<Option<MirrorOrientation>> {
    let results = mirror(result).results.iter();
    results.map(|result| result.orientation.clone()).collect()
}

#[test]
fn a_linked_copy_states_mirrored_rotated_and_excluded_parts() {
    // The mirror plane is x = 0. Seed 10 at (3, 4, 5) mm is mirrored in its XZ
    // plane: x and y change sign, and its origin goes to (-3, 4, 5). Seed 11
    // at (1, 2, 0) is rotated in its YZ plane: the two reflections cancel, and
    // its origin goes to (-1, 2, 0). Seed 12 is excluded.
    let occurrences = [
        at(20, 701, HALF_TURN, [-0.003, 0.004, 0.005]),
        at(21, 700, IDENTITY, [-0.001, 0.002, 0.0]),
    ];
    let externals = [
        ExternalSpec {
            translation: [0.003, 0.004, 0.005],
            ..external(30, MIRRORED, NORMAL_Y)
        },
        ExternalSpec {
            translation: [0.001, 0.002, 0.0],
            ..external(31, 0xd, NORMAL_X)
        },
    ];
    let copy = assembly_copy_body(2, &[12], &[(10, 20, 30), (11, 21, 31)]);
    let plane = assembly_plane_body([0.0; 3], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]);
    let result = decode_copy_with(&occurrences, copy, plane, &externals);
    assert_eq!(
        orientations(&result),
        [None, axis_about_origin(MirrorReversal::X)]
    );
    let mirror = mirror(&result);
    assert_eq!(seeds(mirror).len(), 2);
    let excluded: Vec<_> = mirror
        .native_options
        .values()
        .filter_map(|option| match option {
            NativeOption::List(seeds) => Some(seeds.clone()),
            _ => None,
        })
        .collect();
    assert_eq!(
        excluded,
        [vec![NativeOption::Integer(Dimension::Literal(12))]]
    );
    // The seeds of a linked document keep their native identifiers.
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 1);
    assert_eq!(count(&result, "assembly.copy-assumed"), 0);
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{report:?}");
}

#[test]
fn a_local_copy_reads_its_part_planes() {
    // The mirror plane is y = 5 mm. The part plane of seed 10 is y = 3: the
    // part origin goes to (0, 6, 0), with the seed at (10, 20, 0) to
    // (10, 26, 0), and to (10, -16, 0) in the mirror plane.
    // Seed 11 has a quarter turn, which takes x to y and y to -x. Its part
    // plane is XY. Its x goes to y and then -y, its y to -x, its z to -z.
    let turned = [0.0, -1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, -1.0];
    let occurrences = [
        at(10, 700, IDENTITY, [0.010, 0.020, 0.0]),
        at(11, 700, QUARTER_TURN, [0.0; 3]),
        at(20, 700, IDENTITY, [0.010, -0.016, 0.0]),
        at(21, 700, turned, [0.0, 0.010, 0.0]),
    ];
    let externals = [
        ExternalSpec {
            translation: [0.010, 0.020, 0.0],
            point: [0.0, 0.003, 0.0],
            ..external(30, ROTATED, NORMAL_Y)
        },
        ExternalSpec {
            rotation: QUARTER_TURN,
            ..external(31, ROTATED, NORMAL_Z)
        },
    ];
    let copy = assembly_copy_body(3, &[], &[(10, 20, 30), (11, 21, 31)]);
    let result = decode_copy_with(&occurrences, copy, plane(), &externals);
    assert_eq!(
        orientations(&result),
        [
            axis(MirrorReversal::Y),
            axis_about_origin(MirrorReversal::Z)
        ]
    );
    // The point of the reversal of result 20 is not the part origin.
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 1);
    assert_eq!(count(&result, "assembly.copy-assumed"), 0);
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{report:?}");
}

#[test]
fn a_result_that_does_not_agree_keeps_its_stored_placement() {
    // Each seed is at the origin, and its origin goes to (0, 10, 0) mm.
    // Result 20 is 1 mm off, and result 21 has another turn. Result 22 is a
    // mirrored part in the document of its seed. The part plane of result 23
    // has the normal (0.6, 0.8, 0): x goes to (0.28, -0.96, 0) and then to
    // (0.28, 0.96, 0), and y to (-0.96, -0.28, 0) and then to (-0.96, 0.28, 0).
    let oblique = [0.28, 0.96, 0.0, -0.96, 0.28, 0.0, 0.0, 0.0, 1.0];
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(11, 700, IDENTITY, [0.0; 3]),
        at(12, 700, IDENTITY, [0.0; 3]),
        at(13, 700, IDENTITY, [0.0; 3]),
        at(20, 700, IDENTITY, [0.001, 0.010, 0.0]),
        at(21, 700, HALF_TURN, [0.0, 0.010, 0.0]),
        at(22, 700, IDENTITY, [0.0, 0.010, 0.0]),
        at(23, 700, oblique, [0.0, 0.010, 0.0]),
    ];
    let externals = [
        external(30, ROTATED, NORMAL_Y),
        external(31, ROTATED, NORMAL_Y),
        external(32, MIRRORED, NORMAL_Y),
        external(33, ROTATED, [0.6, 0.8, 0.0]),
    ];
    let items = [(10, 20, 30), (11, 21, 31), (12, 22, 32), (13, 23, 33)];
    let copy = assembly_copy_body(3, &[], &items);
    let result = decode_copy_with(&occurrences, copy, plane(), &externals);
    let orientations = orientations(&result);
    assert_eq!(orientations.len(), 4);
    assert!(orientations
        .iter()
        .all(|orientation| matches!(orientation, Some(MirrorOrientation::Native(_)))));
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 4);
    let stored = result
        .ir()
        .model
        .occurrences
        .iter()
        .find(|occurrence| occurrence.id == occurrence_id(20))
        .and_then(|occurrence| occurrence.transform)
        .unwrap();
    assert!((stored.affine_rows()[0][3] - 1.0).abs() < EPS_VALUE);
}

#[test]
fn a_local_copy_without_external_references_is_read_from_its_placements() {
    // Seed 10 is at (10, 20, 0) mm. Its reflection in y = 5 is at y = -10. A
    // reversal along y through y = 3 of the seed moves the result by -6.
    // Seed 11 is at the origin, and its reflection at y = 10. A reversal
    // along x through x = 2 of the seed moves the result by 4, and the two
    // reflections are a half turn about z.
    // Result 22 is of another document: the opposite hand of seed 12.
    let occurrences = [
        at(10, 700, IDENTITY, [0.010, 0.020, 0.0]),
        at(11, 700, IDENTITY, [0.0; 3]),
        at(12, 700, IDENTITY, [0.030, 0.0, 0.0]),
        at(20, 700, IDENTITY, [0.010, -0.016, 0.0]),
        at(21, 700, HALF_TURN, [0.004, 0.010, 0.0]),
        at(22, 701, IDENTITY, [0.030, 0.010, 0.0]),
    ];
    let copy = assembly_copy_items_body(3, &[(10, 20), (11, 21), (12, 22)]);
    let result = decode_copy(&occurrences, copy, plane());
    let mirror = mirror(&result);
    let local = |id| StepRef::Occurrence(occurrence_id(id));
    assert_eq!(seeds(mirror), [local(10), local(11), local(12)]);
    let results: Vec<_> = mirror
        .results
        .iter()
        .map(|result| (result.occurrence.clone(), result.orientation.clone()))
        .collect();
    assert_eq!(
        results,
        [
            (occurrence_id(20), axis(MirrorReversal::Y)),
            (occurrence_id(21), axis(MirrorReversal::X)),
            (occurrence_id(22), None),
        ]
    );
    let plane = mirror.plane.resolved.as_ref().unwrap();
    let origin = plane.origin.get();
    assert!(origin.x.abs() < EPS_VALUE && origin.z.abs() < EPS_VALUE);
    assert!((origin.y - 5.0).abs() < EPS_VALUE);
    assert!((Vector3::from(plane.normal).y - 1.0).abs() < EPS_VALUE);
    assert!((Vector3::from(plane.x_axis).x - 1.0).abs() < EPS_VALUE);
    assert_eq!(mirror.native_options.len(), 2);
    assert_eq!(feature(&result).name.as_deref(), Some("Copy"));
    assert_eq!(feature(&result).unstated, Some(Unstated::Members));
    assert_eq!(count(&result, "assembly.copy-assumed"), 1);
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 0);
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{report:?}");
}

#[test]
fn a_placement_off_the_mirror_keeps_a_native_orientation() {
    // Result 20 has a quarter turn that no reversal gives. Result 21 is 1 mm
    // off along x, across the reversed axis y.
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(11, 700, IDENTITY, [0.0; 3]),
        at(20, 700, QUARTER_TURN, [0.0, 0.010, 0.0]),
        at(21, 700, IDENTITY, [0.001, 0.010, 0.0]),
    ];
    let copy = assembly_copy_items_body(3, &[(10, 20), (11, 21)]);
    let result = decode_copy(&occurrences, copy, plane());
    assert!(mirror(&result)
        .results
        .iter()
        .all(|result| matches!(result.orientation, Some(MirrorOrientation::Native(_)))));
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 2);
}

#[test]
fn a_linked_copy_keeps_the_native_identifiers_of_its_seeds() {
    // Seed 10 is an object of the linked document, not occurrence 10 here.
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(20, 700, IDENTITY, [0.0, 0.010, 0.0]),
    ];
    let copy = assembly_copy_items_body(2, &[(10, 20)]);
    let result = decode_copy(&occurrences, copy, plane());
    let mirror = mirror(&result);
    let seeds = seeds(mirror);
    let [StepRef::Native(seed)] = seeds.as_slice() else {
        panic!("a seed of a linked document is native");
    };
    assert_eq!(seed.value, NativeNameValue::Integers(vec![10]));
    assert_eq!(mirror.results[0].occurrence, occurrence_id(20));
    assert!(matches!(
        mirror.results[0].orientation,
        Some(MirrorOrientation::Native(_))
    ));
    // The native seed, and the external reference that does not read.
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 2);
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{report:?}");
}

#[test]
fn an_item_without_a_free_result_is_left_out() {
    // Occurrence 99 is not stated, and the third item creates 20 again.
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(11, 700, IDENTITY, [0.0; 3]),
        at(12, 700, IDENTITY, [0.0; 3]),
        at(20, 700, IDENTITY, [0.0, 0.010, 0.0]),
    ];
    let copy = assembly_copy_items_body(3, &[(10, 20), (11, 99), (12, 20)]);
    let result = decode_copy(&occurrences, copy, plane());
    assert_eq!(mirror(&result).results.len(), 1);
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 2);
}

#[test]
fn a_mirror_whose_operands_do_not_read_states_its_family() {
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(20, 700, IDENTITY, [0.0, 0.010, 0.0]),
    ];
    let copy = || assembly_copy_items_body(3, &[(10, 20)]);
    // The result identifier of the item is 36 bytes after the item list, which
    // starts at object offset 24 + 36. The object frame has 8 bytes.
    let mut two_results = copy();
    two_results[24 + 36 + 36 - 8] ^= 1;
    let long_normal = assembly_plane_body([0.0; 3], [0.0, 2.0, 0.0], [1.0, 0.0, 0.0]);
    // The value of the excluded seed starts at object offset 24 + 32.
    let mut bad_excluded = assembly_copy_body(3, &[11], &[(10, 20, 30)]);
    bad_excluded[24 + 32 - 8] ^= 1;
    for (copy, plane) in [
        (two_results, plane()),
        (bad_excluded, plane()),
        (copy(), long_normal),
    ] {
        let result = decode_copy(&occurrences, copy, plane);
        assert!(matches!(
            feature(&result).definition.operation,
            FeatureOperation::Unresolved {
                family: OperationFamily::MirrorComponents,
                ..
            }
        ));
        assert_eq!(count(&result, "assembly.copy-operands-pending"), 1);
        assert_eq!(count(&result, "assembly.copy-assumed"), 0);
    }
}

#[test]
fn a_copy_of_another_form_stays_native() {
    let occurrences = [
        at(10, 700, IDENTITY, [0.0; 3]),
        at(20, 700, IDENTITY, [0.0, 0.010, 0.0]),
    ];
    let result = decode_copy(
        &occurrences,
        assembly_copy_items_body(1, &[(10, 20)]),
        plane(),
    );
    assert!(matches!(
        feature(&result).definition.operation,
        FeatureOperation::Native { .. }
    ));
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 1);
}
