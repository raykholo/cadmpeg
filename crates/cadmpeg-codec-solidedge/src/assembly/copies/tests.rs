// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::names::{CodecName, NativeNameValue};
use cadmpeg_ir::design::ops::assembly::{MirrorComponents, MirrorOrientation, MirrorReversal};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{PickContext, PickTarget, Picked, Picks, StepRef};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::products::Storage;
use cadmpeg_ir::topology::Unstated;

use super::super::{occurrence_id, site_definition};
use crate::features::feature_id;
use crate::test_support::{
    assembly_copy_document, AssemblyCopySpec, CopyRow, OccurrenceSpec, SiteSpec, COPY_OBJECT,
    COPY_SYSTEM_OBJECT,
};
use crate::SolidEdgeCodec;

/// Agreement of a millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const IDENTITY: [f64; 9] = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0];
const SEED: u32 = 20;
const RESULT: u32 = 21;
const PART: u32 = 6;
const OTHER_PART: u32 = 7;
const SOURCE: u32 = 8;
/// The seed in metres. The mirror plane is `y` = 0.01, so the reflected point
/// is at `y` = -0.01.
const SEED_AT: [f64; 3] = [0.02, 0.03, 0.0];
const REFLECTED_AT: [f64; 3] = [0.02, -0.01, 0.0];

fn occurrence(id: u32, site: u32, rotation: [f64; 9], translation: [f64; 3]) -> OccurrenceSpec {
    OccurrenceSpec {
        rotation,
        translation,
        ..OccurrenceSpec::at_identity(id, site)
    }
}

fn site(id: u32, path: &'static str) -> SiteSpec<'static> {
    SiteSpec {
        id,
        links: Some([path, path]),
        long: [None, None],
    }
}

fn sites() -> [SiteSpec<'static>; 3] {
    [
        site(PART, "C:\\part.par"),
        site(OTHER_PART, "C:\\other.par"),
        site(SOURCE, "C:\\source.asm"),
    ]
}

fn row(form: u32) -> CopyRow {
    CopyRow {
        seed: SEED,
        result: RESULT,
        repeat: RESULT,
        form,
        rotation: IDENTITY,
        translation: SEED_AT,
    }
}

fn spec(rows: &[CopyRow]) -> AssemblyCopySpec<'_> {
    AssemblyCopySpec {
        rows,
        point: [0.0, 0.01, 0.0],
        normal: [0.0, -1.0, 0.0],
        x_axis: [1.0, 0.0, 0.0],
        source: None,
        closing: [0.0; 3],
    }
}

fn decode(occurrences: &[OccurrenceSpec], spec: &AssemblyCopySpec<'_>) -> DecodeResult {
    let bytes = assembly_copy_document(occurrences, &sites(), spec);
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// The decode of one row whose seed has `seed_rotation` and whose result has
/// the document `part`, `rotation` and `translation`.
fn decode_row(row: CopyRow, part: u32, rotation: [f64; 9], translation: [f64; 3]) -> DecodeResult {
    let seed = occurrence(SEED, PART, row.rotation, row.translation);
    let result = occurrence(RESULT, part, rotation, translation);
    decode(&[seed, result], &spec(&[row]))
}

fn count(result: &DecodeResult, code: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn feature(result: &DecodeResult) -> &Feature {
    let id = feature_id(COPY_OBJECT);
    result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == id)
        .unwrap()
}

fn mirror(result: &DecodeResult) -> &MirrorComponents {
    match &feature(result).definition.operation {
        FeatureOperation::MirrorComponents(mirror) => mirror,
        other => panic!("expected a component mirror, found {other:?}"),
    }
}

fn seeds(mirror: &MirrorComponents) -> &[Picked] {
    match &mirror.seeds.picks {
        Picks::Named(members) => members.as_slice(),
        other => panic!("expected named seeds, found {other:?}"),
    }
}

fn assert_native(result: &DecodeResult) {
    assert!(matches!(
        feature(result).definition.operation,
        FeatureOperation::Native { .. }
    ));
    assert_eq!(count(result, "assembly.copy-operands-pending"), 1);
    assert_eq!(count(result, "assembly.copy-mirror-assumed"), 0);
}

#[test]
fn a_copy_definition_states_its_plane_seed_and_result() {
    let result = decode_row(row(5), PART, IDENTITY, REFLECTED_AT);
    let mirror = mirror(&result);
    let plane = mirror.plane.resolved.as_ref().unwrap();
    assert!((plane.origin.get().y - 10.0).abs() < EPS_VALUE);
    assert!((Vector3::from(plane.normal).y + 1.0).abs() < EPS_VALUE);
    assert!((Vector3::from(plane.x_axis).x - 1.0).abs() < EPS_VALUE);
    let [seed] = seeds(mirror) else {
        panic!("one seed")
    };
    assert_eq!(seed.target, PickTarget::Component);
    let Some(PickContext::Occurrence(path)) = &seed.context else {
        panic!("a seed of this assembly")
    };
    assert_eq!(
        path.0[0].occurrence,
        StepRef::Occurrence(occurrence_id(SEED))
    );
    assert_eq!(mirror.results.len(), 1);
    assert_eq!(mirror.results[0].occurrence, occurrence_id(RESULT));
    assert_eq!(feature(&result).unstated, None);
    assert_eq!(count(&result, "assembly.copy-mirror-assumed"), 1);
    assert_eq!(count(&result, "assembly.copy-operands-pending"), 0);
    assert_eq!(count(&result, "assembly.copy-orientation-unread"), 0);
}

#[test]
fn the_reversed_axis_comes_from_the_stored_placements() {
    let cases = [
        (
            [-1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0],
            MirrorReversal::X,
        ),
        (IDENTITY, MirrorReversal::Y),
        (
            [1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0],
            MirrorReversal::Z,
        ),
        (
            [-1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0],
            MirrorReversal::All,
        ),
    ];
    for (rotation, reversed) in cases {
        for form in [5, 7] {
            let result = decode_row(row(form), PART, rotation, REFLECTED_AT);
            assert_eq!(
                mirror(&result).results[0].orientation,
                Some(MirrorOrientation::SeedAxes {
                    reversed,
                    about: None
                })
            );
        }
    }
}

#[test]
fn a_turned_seed_reverses_its_own_axis() {
    // The seed axes are (0.6, 0.8, 0) and (-0.8, 0.6, 0). Their reflections
    // are (0.6, -0.8, 0) and (-0.8, -0.6, 0); the second one is reversed.
    let seed = CopyRow {
        rotation: [0.6, 0.8, 0.0, -0.8, 0.6, 0.0, 0.0, 0.0, 1.0],
        ..row(5)
    };
    let turned = [0.6, -0.8, 0.0, 0.8, 0.6, 0.0, 0.0, 0.0, 1.0];
    let result = decode_row(seed, PART, turned, REFLECTED_AT);
    assert_eq!(
        mirror(&result).results[0].orientation,
        Some(MirrorOrientation::SeedAxes {
            reversed: MirrorReversal::Y,
            about: None
        })
    );
}

#[test]
fn a_reversal_away_from_the_seed_origin_moves_along_the_reversed_axis() {
    let half_turn = [-1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0];
    let along = decode_row(row(5), PART, half_turn, [0.05, -0.01, 0.0]);
    assert!(matches!(
        mirror(&along).results[0].orientation,
        Some(MirrorOrientation::SeedAxes {
            reversed: MirrorReversal::X,
            ..
        })
    ));
    let across = decode_row(row(5), PART, half_turn, [0.02, -0.01, 0.01]);
    assert!(matches!(
        mirror(&across).results[0].orientation,
        Some(MirrorOrientation::Native(_))
    ));
    assert_eq!(feature(&across).unstated, Some(Unstated::Members));
    assert_eq!(count(&across, "assembly.copy-orientation-unread"), 1);
}

#[test]
fn a_result_of_another_document_is_the_opposite_hand_component() {
    let result = decode_row(row(1), OTHER_PART, IDENTITY, REFLECTED_AT);
    assert_eq!(mirror(&result).results[0].orientation, None);
    assert_eq!(count(&result, "assembly.copy-orientation-unread"), 0);
}

#[test]
fn a_reference_form_that_disagrees_with_the_documents_states_no_orientation() {
    for (form, part) in [(1, PART), (5, OTHER_PART), (3, PART)] {
        let result = decode_row(row(form), part, IDENTITY, REFLECTED_AT);
        assert!(matches!(
            mirror(&result).results[0].orientation,
            Some(MirrorOrientation::Native(_))
        ));
        assert_eq!(count(&result, "assembly.copy-orientation-unread"), 1);
    }
}

#[test]
fn the_seeds_of_another_assembly_are_named_in_that_assembly() {
    let copy = CopyRow {
        seed: 900,
        ..row(5)
    };
    let rows = [copy];
    let result = decode(
        &[occurrence(RESULT, PART, IDENTITY, REFLECTED_AT)],
        &AssemblyCopySpec {
            source: Some(SOURCE),
            ..spec(&rows)
        },
    );
    let mirror = mirror(&result);
    let Some(PickContext::InContext {
        assembly,
        own: None,
        target: Some(path),
    }) = &seeds(mirror)[0].context
    else {
        panic!("a seed of another assembly")
    };
    assert_eq!(assembly.definition, site_definition(SOURCE));
    let StepRef::Native(name) = &path.0[0].occurrence else {
        panic!("a native step")
    };
    assert_eq!(name.value, NativeNameValue::Integers(vec![900]));
    assert!(matches!(
        mirror.results[0].orientation,
        Some(MirrorOrientation::SeedAxes {
            reversed: MirrorReversal::Y,
            ..
        })
    ));
    let source = result
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|definition| definition.id == site_definition(SOURCE))
        .unwrap();
    let Storage::External(external) = &source.storage else {
        panic!("an external document")
    };
    assert_eq!(external.path.as_ref().unwrap().as_str(), "C:\\source.asm");
    let key = CodecName::new(
        &cadmpeg_ir::codec_id!("solidedge"),
        "copy-coordinate-system-object",
    )
    .unwrap();
    assert_eq!(
        mirror.native_options.get(&key),
        Some(&NativeOption::Integer(Dimension::Literal(i64::from(
            COPY_SYSTEM_OBJECT
        ))))
    );
}

#[test]
fn a_definition_that_does_not_read_stays_native() {
    let seed = || occurrence(SEED, PART, IDENTITY, SEED_AT);
    let result = || occurrence(RESULT, PART, IDENTITY, REFLECTED_AT);
    let rows = [row(5)];
    assert_native(&decode(
        &[seed(), result()],
        &AssemblyCopySpec {
            closing: [0.01, 0.0, 0.0],
            ..spec(&rows)
        },
    ));
    assert_native(&decode(
        &[seed(), result()],
        &AssemblyCopySpec {
            normal: [0.0, -0.5, 0.0],
            ..spec(&rows)
        },
    ));
    assert_native(&decode(&[seed(), result()], &spec(&[])));
    let disagrees = [CopyRow {
        repeat: SEED,
        ..row(5)
    }];
    assert_native(&decode(&[seed(), result()], &spec(&disagrees)));
    assert_native(&decode(&[seed()], &spec(&rows)));
    let twice = [row(5), row(5)];
    assert_native(&decode(&[seed(), result()], &spec(&twice)));
}
