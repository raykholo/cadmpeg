// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::geometry::analytic::CylinderSurface;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{Length, NonZeroLength};

use super::{
    drilled_from_plane, hole_depth, offset_references, offsets_place, pattern_copy, placement_face,
    stored_depth,
};
use crate::container::ContainerScan;
use crate::decode::operation::{HoleDepth, HoleOffset, HolePattern};
use crate::feature::definitions::{
    DefinitionIdentity, DimensionValue, FeatureDefinition, FeatureDimension, FeatureDimensionTable,
};
use crate::feature::hole_entries::{
    HoleEntry, HoleFrame, HoleInstruction, HoleTransform, Operand,
};
use crate::feature::rows::{FeatureRow, HoleDepthChoice};
use crate::feature::schema::SchemaClass;
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};

/// The hole feature, its first surface, and the planes it refers to.
const HOLE: u32 = 9;
const OWN: u32 = 21;
const FACE: u32 = 30;
const START: u32 = 35;
const SIDE: u32 = 36;
const DATUM: u32 = 2;

const THROUGH: (u8, [u8; 5]) = (1, [0x00, 0xd0, 0x10, 0x00, 0x00]);
const PROFILE: (u8, [u8; 5]) = (2, [0x00, 0xc4, 0x10, 0x00, 0x00]);

fn row((form, choices): (u8, [u8; 5])) -> FeatureRow {
    let mut body = vec![0xe3, 0xf6, 0x83, 0x8f, 0xe1, form, 0x00];
    body.extend_from_slice(&[0x83, 0xdf, 0xf6, 0xe3]);
    body.extend_from_slice(&choices);
    FeatureRow {
        feature_id: HOLE,
        root_schema_class: Some(SchemaClass::Hole),
        stream_offset: 0,
        body: body.try_into().expect("row body"),
        body_offset: 1,
        offset: 0,
    }
}

fn instruction(kind: u32, value: f64, first: u32) -> HoleInstruction {
    HoleInstruction {
        kind,
        value: Some(value),
        dimension: Operand::Null,
        reference: Operand::Null,
        geometry: [Operand::Id(first), Operand::Id(OWN)],
    }
}

/// A frame whose third axis is `normal`.
fn frame(origin: [f64; 3], normal: [f64; 3]) -> HoleFrame {
    let [x, y, z] = normal;
    HoleFrame {
        axes: [[y, z, x], [z, x, y], normal],
        origin,
    }
}

fn dimension(external_id: u32, dimension_type: u32, value: f64) -> FeatureDimension {
    FeatureDimension {
        dimension_type,
        value: DimensionValue::Resolved(value),
        value_body: Vec::new(),
        direction_byte: 0,
        auxiliary_value: Some(0.0),
        auxiliary_body: Vec::new(),
        external_id,
        references: None,
        offset: 0,
    }
}

/// The section at `offset` of a hole with radius 3, a 120 degree drill point
/// and the depth 12.
fn section(offset: usize) -> FeatureDefinition {
    FeatureDefinition {
        identity: DefinitionIdentity::Parsed {
            schema_id: std::num::NonZeroU32::new(911),
            owner_feature_id: None,
        },
        body: Vec::new(),
        parameter_frames: Vec::new(),
        outlines: Vec::new(),
        variables: None,
        segments: None,
        trim_entities: None,
        trim_vertices: None,
        order_table: None,
        section_3d: None,
        dimensions: Some(FeatureDimensionTable {
            declared_count: 3,
            entity_ref: Some(88),
            rows: vec![
                dimension(0, 2, 3.0),
                dimension(1, 10, 120.0_f64.to_radians()),
                dimension(2, 2, 12.0),
            ],
            offset: 0,
        }),
        relations: None,
        saved_section: None,
        offset,
    }
}

fn scan(row_form: (u8, [u8; 5]), instructions: Vec<HoleInstruction>) -> ContainerScan<'static> {
    let mut scan = crate::test_support::empty_container_scan();
    scan.features.rows.push(row(row_form));
    scan.features.hole_entries.push(HoleEntry {
        feature_id: HOLE,
        range: 100..200,
        frame: frame([0.0; 3], [0.0, 0.0, 1.0]),
        instructions,
        transforms: vec![
            HoleTransform {
                kind: 29,
                entity_id: START,
                frame: frame([7.0, 8.0, 5.0], [0.0, 0.0, 1.0]),
            },
            HoleTransform {
                kind: 29,
                entity_id: SIDE,
                frame: frame([0.0, 4.0, 0.0], [0.0, -1.0, 0.0]),
            },
        ],
    });
    let surface = |id, feature_id| SurfaceRow {
        id,
        kind: SurfaceKind::Plane,
        feature_id,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    };
    scan.surfaces.rows.push(surface(FACE, 4));
    scan.surfaces.nonvisible_rows.push(surface(OWN, HOLE));
    scan
}

/// A drilled blind hole on [`FACE`], 12 deep.
fn blind() -> ContainerScan<'static> {
    let mut scan = scan(
        PROFILE,
        vec![
            instruction(5538, 12.0, 2),
            instruction(5528, 120.0, 1),
            instruction(5, 0.0, FACE),
        ],
    );
    scan.features.definitions.push(section(150));
    // The section of another entry has other values.
    let mut other = section(250);
    other.dimensions = None;
    scan.features.definitions.push(other);
    scan
}

fn length(value: f64) -> NonZeroLength {
    NonZeroLength::new(value).expect("nonzero length")
}

#[test]
fn a_blind_hole_states_the_depth_that_its_own_section_repeats() {
    let scan = blind();
    assert_eq!(stored_depth(&scan, HOLE), Some(length(12.0)));
    assert_eq!(placement_face(&scan, HOLE), Some(FACE));
    assert_eq!(stored_depth(&scan, HOLE + 1), None);
    assert_eq!(placement_face(&scan, HOLE + 1), None);
}

#[test]
fn a_through_hole_and_an_unknown_depth_code_state_no_depth() {
    for form in [
        THROUGH,
        (2, [0x00, 0xc8, 0x10, 0x00, 0x00]),
        (1, PROFILE.1),
    ] {
        let mut scan = blind();
        scan.features.rows = vec![row(form)];
        assert_eq!(stored_depth(&scan, HOLE), None, "{form:?}");
    }
}

#[test]
fn a_depth_without_its_complete_evidence_is_not_read() {
    type Change = fn(&mut ContainerScan<'static>);
    let changes: [(&str, Change); 9] = [
        ("section of another entry", |scan| {
            scan.features.definitions[0].offset = 250;
        }),
        ("two sections", |scan| {
            let section = scan.features.definitions[0].clone();
            scan.features.definitions.push(section);
        }),
        ("another section value", |scan| {
            let table = scan.features.definitions[0].dimensions.as_mut();
            table.expect("table").rows[2].value = DimensionValue::Resolved(13.0);
        }),
        ("another dimension type", |scan| {
            let table = scan.features.definitions[0].dimensions.as_mut();
            table.expect("table").rows[2].dimension_type = 1;
        }),
        ("incomplete table", |scan| {
            let table = scan.features.definitions[0].dimensions.as_mut();
            table.expect("table").declared_count = 4;
        }),
        ("two depth instructions", |scan| {
            let row = scan.features.hole_entries[0].instructions[0];
            scan.features.hole_entries[0].instructions.push(row);
        }),
        ("no drill point", |scan| {
            scan.features.hole_entries[0].instructions.remove(1);
        }),
        ("a surface of another feature", |scan| {
            scan.surfaces.nonvisible_rows[0].feature_id = 4;
        }),
        ("a named reference", |scan| {
            scan.features.hole_entries[0].instructions[0].reference = Operand::Id(3);
        }),
    ];
    for (name, change) in changes {
        let mut scan = blind();
        change(&mut scan);
        assert_eq!(stored_depth(&scan, HOLE), None, "{name}");
    }
}

#[test]
fn a_measured_depth_checks_the_stored_one() {
    let measured = |value| Some(HoleDepth::Computed(length(value)));
    let profile = Some(HoleDepthChoice::Profile);
    let stored = Some(length(12.0));
    assert_eq!(
        hole_depth(profile, measured(12.0), stored),
        HoleDepth::Stored(length(12.0))
    );
    // A contradiction keeps the measured depth and its note.
    assert_eq!(
        hole_depth(profile, measured(11.0), stored),
        HoleDepth::Computed(length(11.0))
    );
    assert_eq!(
        hole_depth(None, measured(12.0), None),
        HoleDepth::Computed(length(12.0))
    );
    assert_eq!(
        hole_depth(profile, None, stored),
        HoleDepth::Stored(length(12.0))
    );
    assert_eq!(hole_depth(None, None, None), HoleDepth::Unread);
    assert_eq!(
        hole_depth(Some(HoleDepthChoice::ThroughAll), measured(12.0), None),
        HoleDepth::ThroughAll
    );
}

/// A bore along z from `z = bottom`.
fn bore(bottom: f64, axis: f64) -> CylinderSurface {
    CylinderSurface::try_new(
        Point3::new(1.0, 2.0, bottom),
        Vector3::new(0.0, 0.0, axis),
        Vector3::new(1.0, 0.0, 0.0),
        3.0,
    )
    .expect("cylinder")
}

#[test]
fn a_through_hole_is_drilled_away_from_its_start_plane() {
    let scan = scan(THROUGH, vec![instruction(26, 0.0, START)]);
    // The start plane is z = 5. The axis runs from it, then toward it.
    for (origin, axis, sense) in [(5.0, 1.0, 1.0), (5.0, -1.0, -1.0), (-5.0, 1.0, -1.0)] {
        let start = drilled_from_plane(&scan, HOLE, &bore(origin, axis), length(10.0))
            .expect("drilling sense");
        assert_eq!(start.plane, START);
        assert_eq!(start.position, Point3::new(1.0, 2.0, 5.0));
        assert_eq!(start.direction, Vector3::new(0.0, 0.0, sense));
    }
}

#[test]
fn a_start_plane_that_holds_no_single_end_of_the_bore_gives_no_sense() {
    let through = |instructions| scan(THROUGH, instructions);
    let start = instruction(26, 0.0, START);
    let good = through(vec![start]);
    // The plane crosses the bore, or misses it.
    for origin in [0.0, 6.0] {
        assert_eq!(
            drilled_from_plane(&good, HOLE, &bore(origin, 1.0), length(10.0)),
            None
        );
    }
    for instructions in [
        Vec::new(),
        vec![start, start],
        vec![instruction(26, 1.0, START)],
        vec![instruction(26, 0.0, SIDE)],
        vec![instruction(26, 0.0, FACE)],
    ] {
        let scan = through(instructions);
        assert_eq!(
            drilled_from_plane(&scan, HOLE, &bore(5.0, 1.0), length(10.0)),
            None
        );
    }
    let blind = scan(PROFILE, vec![start]);
    assert_eq!(
        drilled_from_plane(&blind, HOLE, &bore(5.0, 1.0), length(10.0)),
        None
    );
}

fn offset(plane: u32, distance: f64, dimension: Option<u32>) -> HoleOffset {
    HoleOffset {
        plane,
        distance: Length::new(distance).expect("length"),
        dimension,
    }
}

#[test]
fn two_offset_references_place_the_hole_or_are_stored() {
    let mut first = instruction(6, 10.0, SIDE);
    first.dimension = Operand::Id(51);
    let mut scan = scan(PROFILE, vec![first, instruction(6, -30.0, DATUM)]);
    scan.planes.datums.push(
        crate::datum::DatumPlaneRecord::new(
            DATUM,
            1,
            crate::datum::DatumPlane::new(crate::axis::Axis::X, 0.0).expect("plane"),
            0.0,
            [[None, None], [None, None]],
            0,
        )
        .expect("record"),
    );
    let offsets = offset_references(&scan, HOLE);
    assert_eq!(
        offsets,
        [offset(SIDE, 10.0, Some(51)), offset(DATUM, -30.0, None)]
    );
    let places = |position, direction| offsets_place(&scan, HOLE, &offsets, position, direction);
    let along = [0.0, 0.0, 1.0];
    // Ten along -y from y = 4, and thirty against +x from x = 0.
    assert!(places([-30.0, -6.0, 5.0], along));
    // A copy of the hole, the other side, and a direction in a plane normal.
    assert!(!places([30.0, -6.0, 5.0], along));
    assert!(!places([-30.0, 14.0, 5.0], along));
    assert!(!places([-30.0, -6.0, 5.0], [1.0, 0.0, 0.0]));
    assert!(!offsets_place(
        &scan,
        HOLE,
        &offsets[..1],
        [-30.0, -6.0, 5.0],
        along
    ));
}

#[test]
fn an_offset_reference_with_an_unread_value_reads_none() {
    let mut unread = instruction(6, 0.0, SIDE);
    unread.value = None;
    let scan = scan(PROFILE, vec![instruction(6, 10.0, SIDE), unread]);
    assert_eq!(offset_references(&scan, HOLE), []);
}

/// Hole 9 is a copy of hole 8 in the pattern 60, displaced by (0, -9, 0).
fn patterned() -> ContainerScan<'static> {
    const HEADER: u32 = 60;
    let along = [0.0, 0.0, 1.0];
    let unturned = |origin| HoleFrame {
        axes: [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], along],
        origin,
    };
    let transform = |kind, entity_id, frame| HoleTransform {
        kind,
        entity_id,
        frame,
    };
    let mut scan = scan(THROUGH, vec![instruction(7054, 0.0, HEADER)]);
    let copied = frame([4.0, 5.0, 0.0], along);
    let member = &mut scan.features.hole_entries[0];
    member.frame = frame([4.0, -4.0, 0.0], along);
    member.transforms = vec![
        transform(12, 0, copied),
        transform(20, 0, unturned([0.0, -9.0, 0.0])),
        transform(40, HEADER, unturned([0.0, -9.0, 0.0])),
    ];
    let mut leader = member.clone();
    leader.feature_id = 8;
    leader.frame = copied;
    leader.instructions.clear();
    leader.transforms.truncate(1);
    scan.features.hole_entries.push(leader);
    scan
}

#[test]
fn a_pattern_member_states_its_header_leader_and_displacement() {
    let scan = patterned();
    assert_eq!(
        pattern_copy(&scan, HOLE),
        Some(HolePattern {
            header: 60,
            leader: 8,
            translation: [0.0, -9.0, 0.0].map(|value| Length::new(value).expect("length")),
        })
    );
    assert_eq!(pattern_copy(&scan, 8), None);
}

#[test]
fn a_pattern_member_whose_frames_disagree_states_no_pattern() {
    type Change = fn(&mut ContainerScan<'static>);
    let changes: [(&str, Change); 5] = [
        ("another placement", |scan| {
            scan.features.hole_entries[0].frame.origin[0] = 5.0;
        }),
        ("another header displacement", |scan| {
            scan.features.hole_entries[0].transforms[2].frame.origin[1] = 9.0;
        }),
        ("a turned copy", |scan| {
            for row in &mut scan.features.hole_entries[0].transforms[1..] {
                row.frame.axes = [[0.0, 1.0, 0.0], [-1.0, 0.0, 0.0], [0.0, 0.0, 1.0]];
            }
        }),
        ("no leader", |scan| {
            scan.features.hole_entries.truncate(1);
        }),
        ("two leaders", |scan| {
            let mut second = scan.features.hole_entries[1].clone();
            second.feature_id = 7;
            scan.features.hole_entries.push(second);
        }),
    ];
    for (name, change) in changes {
        let mut scan = patterned();
        change(&mut scan);
        assert_eq!(pattern_copy(&scan, HOLE), None, "{name}");
    }
}
