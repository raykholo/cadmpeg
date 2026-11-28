// SPDX-License-Identifier: Apache-2.0

use super::super::{generated_section_line_geometries, saved_profile_chains};
use crate::feature::definitions::{FeatureSegmentKind, FeatureSegmentTable};
use crate::feature::entity::{EntryPayload, FeatureEntityTable};
use cadmpeg_ir::sketches::{SketchGeometryDefinition, SketchId};

const EPS_TEST_ENDPOINT: f64 = 1.0e-9;

fn fixture() -> (
    crate::container::ContainerScan<'static>,
    crate::feature::definitions::FeatureDefinition,
    crate::placement::FeatureSectionTransform,
) {
    let mut scan = crate::test_support::empty_container_scan();
    let mut definition = super::missing_line::fixture();
    let template = definition
        .segments
        .as_ref()
        .unwrap()
        .rows
        .ordinary()
        .next()
        .unwrap()
        .clone();
    let vertices = [[0.0, 0.0], [5.0, 0.0], [4.0, 3.0], [-1.0, 2.0]];
    let mut rows = Vec::new();
    let mut entries = Vec::new();
    for index in 0..4 {
        let next = (index + 1) % 4;
        let id = u32::try_from(index).unwrap();
        let mut segment = template.clone();
        segment.external_id = 20 + id;
        segment.offset = index;
        segment.kind = FeatureSegmentKind::Line([id, u32::try_from(next).unwrap()]);
        rows.push(crate::feature::segment_rows::SegmentRow::Ordinary(segment));
        let [x, y] = vertices[index];
        let [ex, ey] = vertices[next];
        let normal = crate::vecmath::normalize([ey - y, x - ex, 0.0]).unwrap();
        scan.surfaces.rows.push(crate::surface::SurfaceRow {
            id: 100 + id,
            kind: crate::surface::SurfaceKind::Plane,
            feature_id: 6,
            reversed: false,
            boundary_type: crate::surface::BoundaryType::Code00,
            next_surface: 0,
            offset: index,
        });
        scan.planes.outlines.push(crate::surface::OutlinePlane {
            surface_id: 100 + id,
            origin: [x, y, 0.0],
            normal: cadmpeg_ir::units::UnitVector3::new(normal.into()).unwrap(),
            u_axis: cadmpeg_ir::units::UnitVector3::Z_AXIS,
            offset: index,
        });
        let mut entry = crate::feature::entity::dummy_table_entry(100 + id);
        entry.payload = EntryPayload::Source {
            entity: Some(20 + id),
        };
        entries.push(entry);
    }
    scan.features.entity_tables.push(FeatureEntityTable::new(
        6,
        200,
        entries,
        &(100..104).collect(),
        0,
    ));
    definition.segments = Some(FeatureSegmentTable {
        declared_count: 4,
        has_elided_prototype: false,
        entity_ref: None,
        rows: rows.into_iter().collect(),
        offset: 0,
    });
    let transform = crate::placement::FeatureSectionTransform::new(
        5,
        Some(6),
        [0.0; 3],
        [1.0, 0.0, 0.0],
        [0.0, 1.0, 0.0],
        0,
    )
    .unwrap();
    (scan, definition, transform)
}

#[test]
fn joined_quadrilateral_resolves_and_closes() {
    let (scan, definition, transform) = fixture();
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    let vertices = [[0.0, 0.0], [5.0, 0.0], [4.0, 3.0], [-1.0, 2.0]];
    assert_eq!(lines.len(), 4);
    for (index, geometry) in &lines {
        let SketchGeometryDefinition::Line { start, end } = geometry.definition() else {
            panic!("line");
        };
        for (actual, expected) in [[start.u, start.v], [end.u, end.v]]
            .into_iter()
            .zip([vertices[*index], vertices[(*index + 1) % 4]])
        {
            assert!(actual
                .into_iter()
                .zip(expected)
                .all(|(a, b)| (a - b).abs() < EPS_TEST_ENDPOINT));
        }
    }
    assert_eq!(profiles(&lines), 1);
}

fn profiles(
    lines: &std::collections::BTreeMap<usize, cadmpeg_ir::sketches::SketchGeometry>,
) -> usize {
    let sketch = SketchId::mint("creo:model:sketch#5").unwrap();
    let geometries = lines
        .iter()
        .map(|(id, line)| (20 + u32::try_from(*id).unwrap(), line.clone()))
        .collect::<Vec<_>>();
    crate::decode::with_service_context(|ctx| saved_profile_chains(ctx, &sketch, &geometries))
        .unwrap()
        .len()
}

#[test]
fn unjoined_segment_keeps_profile_open() {
    let (mut scan, definition, transform) = fixture();
    scan.features.entity_tables[0].entries.pop();
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert!(!lines.contains_key(&3));
    assert_eq!(profiles(&lines), 0);
}

#[test]
fn parallel_plane_keeps_incident_segments_unresolved() {
    let (mut scan, definition, transform) = fixture();
    scan.planes.outlines[0].normal = cadmpeg_ir::units::UnitVector3::Z_AXIS;
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert!(!lines.contains_key(&0));
    assert_eq!(lines.len(), 1);
    assert_eq!(profiles(&lines), 0);
}

#[test]
fn disagreeing_source_joins_do_not_select_by_order() {
    let (mut scan, definition, transform) = fixture();
    let mut conflicting = scan.features.entity_tables[0].entries[1].clone();
    conflicting.payload = EntryPayload::Source { entity: Some(20) };
    scan.features.entity_tables[0].entries.push(conflicting);
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert!(!lines.contains_key(&0));
    assert_eq!(profiles(&lines), 0);
}

#[test]
fn later_owner_plane_does_not_replace_generating_owner() {
    let (mut scan, definition, transform) = fixture();
    scan.surfaces.rows[0].feature_id = 9;
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert!(!lines.contains_key(&0));
    assert_eq!(profiles(&lines), 0);
}

#[test]
fn endpoint_with_three_joined_carriers_is_unresolved() {
    let carriers = [
        ([1, 2], [1.0, 0.0, 2.0]),
        ([1, 3], [0.0, 1.0, 3.0]),
        ([1, 4], [1.0, 1.0, 4.0]),
    ];
    assert!(super::super::carrier_endpoint(&carriers, 1).is_none());
}

#[test]
fn opposite_positional_normals_preserve_closed_profile() {
    let (mut scan, definition, transform) = fixture();
    for index in [0, 3] {
        let mut positional = scan.planes.outlines[index].clone();
        let normal = positional.normal().map(|value| -value);
        positional.normal = cadmpeg_ir::units::UnitVector3::new(normal.into()).unwrap();
        scan.planes.positional_frames.push(positional);
    }
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert_eq!(lines.len(), 4);
    assert_eq!(profiles(&lines), 1);
}

#[test]
fn opposite_positional_normal_with_disagreeing_origin_stays_unresolved() {
    let (mut scan, definition, transform) = fixture();
    let mut positional = scan.planes.outlines[0].clone();
    let normal = positional.normal().map(|value| -value);
    positional.normal = cadmpeg_ir::units::UnitVector3::new(normal.into()).unwrap();
    positional.origin[1] += 2.0;
    scan.planes.positional_frames.push(positional);
    let lines = generated_section_line_geometries(&scan, &definition, &transform);
    assert_eq!(lines.len(), 1);
    assert_eq!(profiles(&lines), 0);
}
