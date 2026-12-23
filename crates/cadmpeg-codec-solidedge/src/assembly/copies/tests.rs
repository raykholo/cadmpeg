// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation, OperationFamily};
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::assembly::{MirrorComponents, MirrorOrientation, MirrorReversal};
use cadmpeg_ir::design::selection::{PickContext, Picks, StepRef};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::topology::Unstated;

use super::super::occurrence_id;
use crate::features::feature_id;
use crate::test_support::{
    assembly_copy_items_body, assembly_document_with_copy, assembly_plane_body, decode,
    OccurrenceSpec, SiteSpec, COPY_OBJECT,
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

fn decode_copy(occurrences: &[OccurrenceSpec], copy: Vec<u8>, plane: Vec<u8>) -> DecodeResult {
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

#[test]
fn a_local_copy_is_a_mirror_of_its_seed_occurrences() {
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
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 1);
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
    for (copy, plane) in [(two_results, plane()), (copy(), long_normal)] {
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
