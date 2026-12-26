// SPDX-License-Identifier: Apache-2.0

use super::NO_SOURCES;
use crate::feature::definitions::{
    FeatureDefinition, FeatureOrderRow, FeatureOrderTable, FeatureSavedEntity, FeatureSavedLine,
    FeatureSavedSection, FeatureSection3d,
};
use crate::placement::{place_sections_on_start_caps, FeatureSectionTransform, PlacementSources};
use crate::surface::{PlaneLocalSystem, SurfaceKind, SurfaceRow};
use crate::test_support::{
    blank_definition, blank_section, feature_entity_table, surface_row, table_entry,
};
use std::collections::BTreeSet;

const FEATURE: u32 = 42;
const START: u32 = 70;
const END: u32 = 75;
const SKETCH: u32 = 69;

fn plane(surface_id: u32, u: [f64; 3], normal: [f64; 3], origin: [f64; 3]) -> PlaneLocalSystem {
    let [ux, uy, uz] = u;
    let [nx, ny, nz] = normal;
    let [x, y, z] = origin;
    PlaneLocalSystem {
        surface_id,
        body: Vec::new(),
        slots: [ux, uy, uz, 0.0, 0.0, 0.0, nx, ny, nz, x, y, z].map(Some),
        layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
        classification: crate::surface::LocalSystemClassification::Unclassified,
        row_offset: 10,
        offset: 11,
    }
}

/// The plane at this height with its normal along -z.
fn level(surface_id: u32, z: f64) -> PlaneLocalSystem {
    plane(surface_id, [1.0, 0.0, 0.0], [0.0, 0.0, -1.0], [0.0, 0.0, z])
}

fn row(id: u32) -> SurfaceRow {
    surface_row(id, SurfaceKind::Plane, FEATURE, 0)
}

fn definition() -> FeatureDefinition {
    let order_row = |external_id, internal_id| FeatureOrderRow {
        external_id,
        internal_id,
        bitmask: 0,
        offset: 0,
    };
    let line = |entity_id, start: [f64; 2], end: [f64; 2]| {
        FeatureSavedEntity::Line(FeatureSavedLine {
            entity_id,
            references: Vec::new(),
            attributes: Vec::new(),
            endpoints: [start, end].map(|[u, v]| [Some(u), Some(v), Some(0.0)]),
            body: Vec::new(),
            offset: 0,
        })
    };
    FeatureDefinition {
        section_3d: Some(FeatureSection3d {
            sketch_plane_entity_id: Some(SKETCH),
            offset: 100,
            ..blank_section()
        }),
        order_table: Some(FeatureOrderTable {
            declared_count: 4,
            has_prototype: true,
            entity_ref: None,
            rows: vec![order_row(7, 1), order_row(8, 2), order_row(9, 3)],
            offset: 0,
        }),
        saved_section: Some(FeatureSavedSection {
            entities: vec![
                line(1, [2.0, -4.0], [2.0, -9.0]),
                line(2, [2.0, -9.0], [-2.0, -9.0]),
                line(3, [-2.0, -9.0], [-2.0, -4.0]),
            ],
            offset: 0,
        }),
        ..blank_definition(1, Some(FEATURE))
    }
}

struct Fixture {
    definitions: Vec<FeatureDefinition>,
    visible_rows: Vec<SurfaceRow>,
    /// The end cap and the side planes.
    end: PlaneLocalSystem,
    side_planes: Vec<PlaneLocalSystem>,
    start: PlaneLocalSystem,
    start_row: SurfaceRow,
    sketch: Option<PlaneLocalSystem>,
    /// The side surfaces, each with the section entity that it names.
    sides: Vec<(u32, u32)>,
    two_section_features: BTreeSet<u32>,
}

/// A prism from z = -12 to z = -18 with the section on its start cap.
fn fixture() -> Fixture {
    let x = [1.0, 0.0, 0.0];
    let y = [0.0, 1.0, 0.0];
    Fixture {
        definitions: vec![definition()],
        visible_rows: [END, 80, 82, 84].map(row).to_vec(),
        end: level(END, -18.0),
        side_planes: vec![
            plane(80, y, [-1.0, 0.0, 0.0], [-2.0, 4.0, -12.0]),
            plane(82, x, y, [-2.0, 9.0, -12.0]),
            plane(84, y, x, [2.0, 4.0, -12.0]),
        ],
        start: level(START, -12.0),
        start_row: row(START),
        sketch: Some(level(SKETCH, -12.0)),
        sides: vec![(80, 9), (82, 8), (84, 7)],
        two_section_features: BTreeSet::new(),
    }
}

fn place(fixture: &Fixture) -> Vec<FeatureSectionTransform> {
    let mut entries = vec![table_entry(START, 204, None), table_entry(END, 203, None)];
    entries.extend(
        fixture
            .sides
            .iter()
            .map(|&(id, source)| table_entry(id, 200, Some(source))),
    );
    let table = feature_entity_table(FEATURE, 29, entries);
    let visible_planes = std::iter::once(&fixture.end)
        .chain(&fixture.side_planes)
        .cloned()
        .collect::<Vec<_>>();
    let hidden_planes = std::iter::once(&fixture.start)
        .chain(&fixture.sketch)
        .cloned()
        .collect::<Vec<_>>();
    let mut transforms = Vec::new();
    place_sections_on_start_caps(
        &mut transforms,
        &fixture.definitions,
        &fixture.two_section_features,
        std::slice::from_ref(&table),
        &PlacementSources {
            surface_rows: &fixture.visible_rows,
            model_planes: &visible_planes,
            ..NO_SOURCES
        },
        &[fixture.start_row.clone(), row(SKETCH)],
        &hidden_planes,
    );
    transforms
}

#[test]
fn hidden_start_cap_places_the_section_with_its_local_system() {
    let [transform] = place(&fixture()).try_into().expect("one placed section");
    assert_eq!(transform.feature_id, Some(FEATURE));
    assert_eq!(transform.origin(), [0.0, 0.0, -12.0]);
    assert_eq!(transform.u_axis(), [1.0, 0.0, 0.0]);
    assert_eq!(transform.v_axis(), [0.0, -1.0, 0.0]);
    assert!(!transform.plane_inferred);
}

#[test]
fn sketch_plane_outside_the_caps_marks_the_section_plane_as_inferred() {
    let [transform] = place(&Fixture {
        sketch: Some(level(SKETCH, 20.0)),
        ..fixture()
    })
    .try_into()
    .expect("one placed section");
    assert_eq!(transform.origin(), [0.0, 0.0, -12.0]);
    assert!(transform.plane_inferred);
}

#[test]
fn start_cap_section_refuses_each_unproven_input() {
    let refused = |label: &str, change: fn(&mut Fixture)| {
        let mut fixture = fixture();
        change(&mut fixture);
        assert!(place(&fixture).is_empty(), "{label}");
    };
    refused("sketch plane between the caps", |part| {
        part.sketch = Some(level(SKETCH, -15.0));
    });
    // Just past the end cap, within the station tolerance.
    refused("sketch plane on the end cap", |part| {
        part.sketch = Some(level(SKETCH, -18.0 - 1.0e-12));
    });
    refused("unread sketch plane", |part| part.sketch = None);
    refused("oblique sketch plane", |part| {
        part.sketch = Some(plane(
            SKETCH,
            [0.0, 1.0, 0.0],
            [1.0, 0.0, 0.0],
            [0.0, 0.0, -12.0],
        ));
    });
    refused("side off its line", |part| {
        part.side_planes[0] = plane(80, [0.0, 1.0, 0.0], [-1.0, 0.0, 0.0], [-3.0, 4.0, -12.0]);
    });
    refused("parallel sides only", |part| {
        part.sides = vec![(80, 9), (84, 7)];
    });
    refused("coplanar caps", |part| part.end = level(END, -12.0));
    refused("visible start cap", |part| {
        part.visible_rows.push(row(START))
    });
    refused("start cap of another feature", |part| {
        part.start_row = surface_row(START, SurfaceKind::Plane, 43, 0);
    });
    refused("blend or trajectory sweep", |part| {
        part.two_section_features.insert(FEATURE);
    });
    refused("two sections", |part| {
        let mut second = definition();
        second.section_3d.as_mut().expect("section").offset = 200;
        part.definitions.push(second);
    });
}
