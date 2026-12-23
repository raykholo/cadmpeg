// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used, clippy::panic)]

use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::assembly::{MirrorComponents, MirrorOrientation, MirrorReversal};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::UnitVector3;

use crate::assembly::{occurrence_id, site_definition};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{cluster_and_map, type_table, Object};

const PLANE: u32 = 900;
const COPY: u32 = 800;
const PENDING: &str = "assembly.copy-operands-pending";
const ASSUMED: &str = "assembly.copy-orientation-assumed";
const DOCUMENT_ASSUMED: &str = "assembly.copy-document-mirror-assumed";

const IDENTITY: [[f64; 3]; 3] = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]];
/// A quarter turn about Z: the source's X axis is the assembly's Y axis.
const TURNED: [[f64; 3]; 3] = [[0.0, -1.0, 0.0], [1.0, 0.0, 0.0], [0.0, 0.0, 1.0]];

fn words(values: &[u32]) -> Vec<u8> {
    values
        .iter()
        .flat_map(|value| value.to_le_bytes())
        .collect()
}

fn reals(values: &[f64]) -> Vec<u8> {
    values
        .iter()
        .flat_map(|value| value.to_le_bytes())
        .collect()
}

fn text(value: &str) -> Vec<u8> {
    value.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// The body after the frame: four bytes and the counted name.
fn named(name: &str) -> Vec<u8> {
    let mut body = vec![0; 4];
    body.extend(words(
        &[u32::try_from(name.encode_utf16().count()).unwrap()],
    ));
    body.extend(text(name));
    body
}

fn copy_body(kind: u32, plane: u32, pairs: &[[u32; 2]]) -> Vec<u8> {
    let mut body = named("Copy");
    body.extend(words(&[kind, 0, plane, 0, 0, 0, 0, 0]));
    body.extend(words(&[u32::try_from(pairs.len()).unwrap()]));
    for &[source, copy] in pairs {
        body.extend(words(&[2, 20]));
        body.extend(text("References"));
        body.extend(words(&[4, source, copy, 0, 2, 20]));
        body.extend(text("References"));
        body.extend(words(&[4, copy]));
    }
    body.extend(reals(&IDENTITY.concat()));
    body.extend(reals(&[0.0, 0.0, 0.0, 1.0]));
    body.extend([0; 3]);
    body
}

/// A base plane with `origin`, `normal` and `x_axis`.
fn plane_body(origin: [f64; 3], normal: [f64; 3], x_axis: [f64; 3]) -> Vec<u8> {
    let mut body = named("Plane");
    body.extend([0; 8]);
    body.extend(reals(&[origin, normal, x_axis].concat()));
    body
}

fn y_plane() -> Vec<u8> {
    plane_body([0.0; 3], [0.0, -1.0, 0.0], [1.0, 0.0, 0.0])
}

/// An occurrence of `site` with the columns of `rotation` as its axes.
fn occurrence(id: u32, site: u32, rotation: [[f64; 3]; 3], at: [f64; 3]) -> Occurrence {
    let rows = std::array::from_fn(|row| {
        let [x, y, z] = rotation[row];
        [x, y, z, at[row]]
    });
    Occurrence::new(
        occurrence_id(id),
        site_definition(site),
        Transform::affine(rows),
    )
}

fn project(body: Vec<u8>, plane: Vec<u8>, occurrences: Vec<Occurrence>) -> (CadIr, Vec<LossNote>) {
    project_all(vec![(COPY, body)], plane, occurrences)
}

fn project_all(
    copies: Vec<(u32, Vec<u8>)>,
    plane: Vec<u8>,
    occurrences: Vec<Occurrence>,
) -> (CadIr, Vec<LossNote>) {
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0x2000,
        body,
    };
    let mut objects: Vec<_> = copies
        .into_iter()
        .map(|(id, body)| object(id, 0, body))
        .collect();
    objects.push(object(PLANE, 1, plane));
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(
        &["CLSID_JAssemblyCopyFeature", "JAsmRefPlane"],
        &[],
    ))
    .unwrap();
    let mut ir = CadIr::empty();
    ir.model.occurrences = occurrences;
    let mut losses = Vec::new();
    let definition = ProductDefinitionId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "test"),
        7_u32,
    );
    super::super::assembly_copies(&cluster, &types, &definition, &mut ir, &mut losses);
    (ir, losses)
}

fn count(losses: &[LossNote], code: &str) -> usize {
    losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .count()
}

fn mirror(feature: &Feature) -> &MirrorComponents {
    let FeatureOperation::MirrorComponents(mirror) = &feature.definition.operation else {
        panic!("a component mirror")
    };
    mirror
}

fn is_native(feature: &Feature) -> bool {
    matches!(
        feature.definition.operation,
        FeatureOperation::Native { .. }
    )
}

fn seed_axis(reversed: MirrorReversal) -> Option<MirrorOrientation> {
    Some(MirrorOrientation::SeedAxes {
        reversed,
        about: None,
    })
}

#[test]
fn mirror_copy_states_its_sources_plane_and_copies() {
    let placed = vec![
        occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
        occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
    ];
    let before = placed.clone();
    let (ir, losses) = project(copy_body(3, PLANE, &[[20, 21]]), y_plane(), placed);
    let feature = &ir.design.features[0];
    assert_eq!(feature.name.as_deref(), Some("Copy"));
    let mirror = mirror(feature);
    let Picks::Named(seeds) = &mirror.seeds.picks else {
        panic!("named seeds")
    };
    assert_eq!(seeds.as_slice().len(), 1);
    assert_eq!(seeds.as_slice()[0], super::component_pick(&before[0]));
    let plane = mirror.plane.resolved.as_ref().unwrap();
    assert_eq!(
        plane.normal,
        UnitVector3::normalized(cadmpeg_ir::math::Vector3::new(0.0, -1.0, 0.0)).unwrap()
    );
    assert_eq!(mirror.results[0].occurrence, occurrence_id(21));
    assert_eq!(mirror.results[0].orientation, seed_axis(MirrorReversal::Y));
    assert_eq!(ir.model.occurrences, before);
    assert_eq!(count(&losses, PENDING), 0);
    assert_eq!(count(&losses, ASSUMED), 1);
}

#[test]
fn reversal_is_an_axis_of_the_source_frame() {
    // The assembly's Y axis is the source's X axis, so the copy that keeps the
    // source's rotation reverses the source's X axis.
    let (ir, _) = project(
        copy_body(3, PLANE, &[[20, 21]]),
        y_plane(),
        vec![
            occurrence(20, 10, TURNED, [1.0, 2.0, 3.0]),
            occurrence(21, 10, TURNED, [1.0, -2.0, 3.0]),
        ],
    );
    assert_eq!(
        mirror(&ir.design.features[0]).results[0].orientation,
        seed_axis(MirrorReversal::X)
    );
}

#[test]
fn reversal_through_another_point_moves_the_copy_along_its_axis() {
    // The source reversed through its local point y = 4, then reflected: the
    // copy's origin is at -(7 + 2 * 4).
    let (ir, losses) = project(
        copy_body(3, PLANE, &[[20, 21]]),
        y_plane(),
        vec![
            occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
            occurrence(21, 10, IDENTITY, [5.0, -15.0, 9.0]),
        ],
    );
    assert_eq!(
        mirror(&ir.design.features[0]).results[0].orientation,
        seed_axis(MirrorReversal::Y)
    );
    assert_eq!(count(&losses, PENDING), 0);
}

#[test]
fn reversal_of_three_axes_is_through_the_source_origin() {
    let turned_about_y = [[-1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, -1.0]];
    let seed = occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]);
    let normal = UnitVector3::normalized(cadmpeg_ir::math::Vector3::new(0.0, 1.0, 0.0)).unwrap();
    let find = |at| {
        super::reversal(
            normal,
            seed.transform.unwrap(),
            occurrence(21, 10, turned_about_y, at).transform.unwrap(),
            false,
        )
    };
    assert_eq!(find([5.0, -7.0, 9.0]), Some(MirrorReversal::All));
    assert_eq!(find([5.0, -7.5, 9.0]), None);
}

#[test]
fn copy_of_another_document_is_the_opposite_hand() {
    let (ir, losses) = project(
        copy_body(3, PLANE, &[[20, 21]]),
        y_plane(),
        vec![
            occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
            occurrence(21, 11, IDENTITY, [5.0, -7.0, 9.0]),
        ],
    );
    assert_eq!(mirror(&ir.design.features[0]).results[0].orientation, None);
    assert_eq!(count(&losses, PENDING), 0);
    assert_eq!(count(&losses, ASSUMED), 1);
}

#[test]
fn pair_the_plane_does_not_carry_keeps_the_loss() {
    let placed = vec![
        occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
        occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
        occurrence(30, 10, IDENTITY, [1.0, 2.0, 3.0]),
        // Moved off the mirrored position across the reversed axis.
        occurrence(31, 10, IDENTITY, [1.5, -2.0, 3.0]),
    ];
    let before = placed.clone();
    let (ir, losses) = project(
        copy_body(3, PLANE, &[[20, 21], [30, 31]]),
        y_plane(),
        placed,
    );
    let results = &mirror(&ir.design.features[0]).results;
    assert_eq!(results[0].orientation, seed_axis(MirrorReversal::Y));
    assert!(matches!(
        results[1].orientation,
        Some(MirrorOrientation::Native(_))
    ));
    assert_eq!(ir.model.occurrences, before);
    assert_eq!(count(&losses, PENDING), 1);
}

#[test]
fn mirror_with_no_carried_pair_stays_native() {
    let (ir, losses) = project(
        copy_body(3, PLANE, &[[20, 21]]),
        y_plane(),
        vec![
            occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
            occurrence(21, 10, IDENTITY, [6.0, -7.0, 9.0]),
        ],
    );
    assert!(is_native(&ir.design.features[0]));
    assert_eq!(count(&losses, PENDING), 1);
    assert_eq!(count(&losses, ASSUMED), 0);
}

/// The definition offsets of the copy reference and of the coordinate system,
/// after the counted name `Copy`.
const REFERENCE_AT: usize = 16 + 4;
const COORDINATE_SYSTEM_AT: usize = 16 + 12;

/// A copy of the occurrences of another document.
fn document_copy(plane: u32, pairs: &[[u32; 2]]) -> Vec<u8> {
    let mut body = copy_body(2, plane, pairs);
    for (at, id) in [(REFERENCE_AT, 700_u32), (COORDINATE_SYSTEM_AT, 701)] {
        body[at..at + 4].copy_from_slice(&id.to_le_bytes());
    }
    body
}

fn native_option<'a>(options: &'a NativeOptions, name: &str) -> Option<&'a NativeOption> {
    options.get(&CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name).unwrap())
}

fn integer(value: i64) -> NativeOption {
    NativeOption::Integer(cadmpeg_ir::design::dimension::Dimension::Literal(value))
}

/// The identifiers that a copy of another document keeps.
fn assert_identifiers(options: &NativeOptions, plane: u32) {
    let list = |ids: [i64; 2]| NativeOption::List(ids.map(integer).to_vec());
    for (name, value) in [
        ("copy-source-objects", list([20, 21])),
        ("copy-result-objects", list([21, 22])),
        ("copy-reference-object", integer(700)),
        ("copy-coordinate-system-object", integer(701)),
        ("mirror-plane-object", integer(i64::from(plane))),
    ] {
        assert_eq!(native_option(options, name), Some(&value), "{name}");
    }
}

#[test]
fn copy_of_another_documents_occurrences_is_their_mirror() {
    let placed = vec![
        occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
        occurrence(22, 11, TURNED, [1.0, 2.0, 3.0]),
    ];
    // Source 21 is an object of the other document, not the copy 21 here.
    let (ir, losses) = project(
        document_copy(PLANE, &[[20, 21], [21, 22]]),
        y_plane(),
        placed.clone(),
    );
    let feature = &ir.design.features[0];
    let mirror = mirror(feature);
    assert!(matches!(mirror.seeds.picks, Picks::Unread));
    let plane = mirror.plane.resolved.as_ref().unwrap();
    assert_eq!(
        Some(plane.normal),
        UnitVector3::normalized(cadmpeg_ir::math::Vector3::new(0.0, -1.0, 0.0))
    );
    let results: Vec<_> = mirror.results.iter().map(|r| &r.occurrence).collect();
    assert_eq!(results, [&occurrence_id(21), &occurrence_id(22)]);
    assert!(mirror
        .results
        .iter()
        .all(|result| matches!(result.orientation, Some(MirrorOrientation::Native(_)))));
    assert_identifiers(&mirror.native_options, PLANE);
    assert_eq!(
        feature.unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    assert_eq!(ir.model.occurrences, placed);
    assert_eq!(count(&losses, DOCUMENT_ASSUMED), 1);
    assert_eq!(count(&losses, PENDING), 1);
    assert_eq!(count(&losses, ASSUMED), 0);
}

#[test]
fn copy_of_another_document_without_a_base_plane_keeps_its_identifiers_native() {
    for plane in [0, PLANE + 1] {
        let (ir, losses) = project(
            document_copy(plane, &[[20, 21], [21, 22]]),
            y_plane(),
            vec![
                occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
                occurrence(22, 10, IDENTITY, [1.0, 2.0, 3.0]),
            ],
        );
        let FeatureOperation::Native { native_options, .. } =
            &ir.design.features[0].definition.operation
        else {
            panic!("a native copy")
        };
        assert_identifiers(native_options, plane);
        assert_eq!(count(&losses, PENDING), 1);
        assert_eq!(count(&losses, DOCUMENT_ASSUMED), 0);
    }
}

#[test]
fn copy_of_another_document_needs_each_copy_once() {
    let placed = || vec![occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0])];
    for pairs in [[[20, 21], [30, 21]], [[20, 21], [30, 31]]] {
        let (ir, losses) = project(document_copy(PLANE, &pairs), y_plane(), placed());
        assert!(is_native(&ir.design.features[0]));
        assert_eq!(count(&losses, PENDING), 1);
        assert_eq!(count(&losses, DOCUMENT_ASSUMED), 0);
    }
}

#[test]
fn damaged_definition_stays_native() {
    let placed = || {
        vec![
            occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
            occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
        ]
    };
    let whole = copy_body(3, PLANE, &[[20, 21]]);
    let mut short = whole.clone();
    short.pop();
    // The repeated copy identifier ends 107 bytes before the object does.
    let mut repeat = whole.clone();
    let at = repeat.len() - 107 - 4;
    repeat[at] ^= 1;
    let unknown = copy_body(9, PLANE, &[[20, 21]]);
    let absent = copy_body(3, PLANE + 1, &[[20, 21]]);
    let unstated = copy_body(3, PLANE, &[[20, 22]]);
    for body in [short, repeat, unknown, absent, unstated] {
        let (ir, losses) = project(body, y_plane(), placed());
        assert!(is_native(&ir.design.features[0]));
        assert_eq!(count(&losses, PENDING), 1);
    }
    let off_origin = plane_body([0.0, 0.01, 0.0], [0.0, -1.0, 0.0], [1.0, 0.0, 0.0]);
    let (ir, _) = project(whole, off_origin, placed());
    assert!(is_native(&ir.design.features[0]));
}

#[test]
fn a_copy_belongs_to_one_feature() {
    let (ir, losses) = project_all(
        vec![
            (COPY, copy_body(3, PLANE, &[[20, 21]])),
            (COPY + 1, copy_body(3, PLANE, &[[20, 21]])),
        ],
        y_plane(),
        vec![
            occurrence(20, 10, IDENTITY, [5.0, 7.0, 9.0]),
            occurrence(21, 10, IDENTITY, [5.0, -7.0, 9.0]),
        ],
    );
    let native = ir.design.features.iter().filter(|f| is_native(f)).count();
    assert_eq!((ir.design.features.len(), native), (2, 1));
    assert_eq!(count(&losses, PENDING), 1);
}
