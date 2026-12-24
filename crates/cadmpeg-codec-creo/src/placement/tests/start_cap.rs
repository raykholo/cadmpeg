// SPDX-License-Identifier: Apache-2.0

use super::blank_definition;
use crate::feature::definitions::{
    FeatureDefinition, FeatureOrderRow, FeatureOrderTable, FeatureParameterFrame,
    FeatureParameterFrameKind, FeatureParameterFrameOwner, FeatureSavedEntity, FeatureSavedLine,
    FeatureSavedSection, FeatureSection3d, FeatureSectionOrientation, ReferencePlanes,
};
use crate::feature::entity::{entry_payload, FeatureEntityTable, FeatureEntityTableEntry};
use crate::placement::{place_sections_on_start_caps, FeatureSectionTransform, PlacementSources};
use crate::surface::{BoundaryType, PlaneLocalSystem, SurfaceKind, SurfaceRow};
use std::collections::BTreeSet;

const START: u32 = 70;
const END: u32 = 75;
const SKETCH: u32 = 69;

fn plane(surface_id: u32, u: [f64; 3], normal: [f64; 3], origin: [f64; 3]) -> PlaneLocalSystem {
    let slots: [f64; 12] = [u, [0.0; 3], normal, origin].concat().try_into().unwrap();
    PlaneLocalSystem {
        surface_id,
        body: Vec::new(),
        slots: slots.map(Some),
        layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
        classification: crate::surface::LocalSystemClassification::Unclassified,
        row_offset: 10,
        offset: 11,
    }
}

fn row(id: u32) -> SurfaceRow {
    SurfaceRow {
        id,
        kind: SurfaceKind::Plane,
        feature_id: 42,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    }
}

fn definition() -> FeatureDefinition {
    let mut definition = blank_definition();
    definition.section_3d = Some(FeatureSection3d {
        sketch_plane_entity_id: Some(SKETCH),
        sketch_plane_flip: None,
        reference_planes: ReferencePlanes::Named(Vec::new()),
        reference_plane_datum_geometry_id: None,
        orientation: FeatureSectionOrientation::default(),
        dimension_ids: Vec::new(),
        offset: 100,
    });
    let order_row = |external_id, internal_id| FeatureOrderRow {
        external_id,
        internal_id,
        bitmask: 0,
        offset: 0,
    };
    definition.order_table = Some(FeatureOrderTable {
        declared_count: 4,
        has_prototype: true,
        entity_ref: None,
        first_row: None,
        rows: vec![order_row(7, 1), order_row(8, 2), order_row(9, 3)],
        offset: 0,
    });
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
    definition.saved_section = Some(FeatureSavedSection {
        entities: vec![
            line(1, [2.0, -4.0], [2.0, -9.0]),
            line(2, [2.0, -9.0], [-2.0, -9.0]),
            line(3, [-2.0, -9.0], [-2.0, -4.0]),
        ],
        offset: 0,
    });
    definition
}

struct Fixture {
    visible_rows: Vec<SurfaceRow>,
    visible_planes: Vec<PlaneLocalSystem>,
    hidden_planes: Vec<PlaneLocalSystem>,
    sides: Vec<(u32, u32)>,
    two_section_features: BTreeSet<u32>,
}

/// A prism from z = -12 to z = -18 with the section on its start cap.
fn fixture() -> Fixture {
    let x = [1.0, 0.0, 0.0];
    let y = [0.0, 1.0, 0.0];
    let down = [0.0, 0.0, -1.0];
    Fixture {
        visible_rows: [END, 80, 82, 84].map(row).to_vec(),
        visible_planes: vec![
            plane(END, x, down, [0.0, 0.0, -18.0]),
            plane(80, y, [-1.0, 0.0, 0.0], [-2.0, 4.0, -12.0]),
            plane(82, x, y, [-2.0, 9.0, -12.0]),
            plane(84, y, x, [2.0, 4.0, -12.0]),
        ],
        hidden_planes: vec![
            plane(START, x, down, [0.0, 0.0, -12.0]),
            plane(SKETCH, x, down, [0.0, 0.0, -12.0]),
        ],
        sides: vec![(80, 9), (82, 8), (84, 7)],
        two_section_features: BTreeSet::new(),
    }
}

fn place(fixture: &Fixture) -> Vec<FeatureSectionTransform> {
    place_definition(fixture, definition())
}

fn place_definition(
    fixture: &Fixture,
    definition: FeatureDefinition,
) -> Vec<FeatureSectionTransform> {
    let entry = |entity_id, class_id, source_entity_id| FeatureEntityTableEntry {
        payload: entry_payload(class_id, source_entity_id, None, None),
        entity_id,
        prefixed: false,
        offset: 0,
        end_offset: 1,
    };
    let mut entries = vec![entry(START, 204, None), entry(END, 203, None)];
    entries.extend(
        fixture
            .sides
            .iter()
            .map(|&(id, source)| entry(id, 200, Some(source))),
    );
    let table = FeatureEntityTable::new(42, 29, entries, &BTreeSet::new(), 0);
    let mut transforms = Vec::new();
    place_sections_on_start_caps(
        &mut transforms,
        &[definition],
        &fixture.two_section_features,
        std::slice::from_ref(&table),
        &PlacementSources {
            datums: &[],
            surface_rows: &fixture.visible_rows,
            model_planes: &fixture.visible_planes,
            outline_planes: &[],
            plane_envelopes: &[],
            surface_parameters: &[],
            geometry_tables: &[],
            affected_ids: &[],
        },
        &[row(START), row(SKETCH)],
        &fixture.hidden_planes,
    );
    transforms
}

#[test]
fn hidden_start_cap_places_the_section_with_its_local_system() {
    let [transform] = place(&fixture()).try_into().expect("one placed section");
    assert_eq!(transform.feature_id, Some(42));
    assert_eq!(transform.origin(), [0.0, 0.0, -12.0]);
    assert_eq!(transform.u_axis(), [1.0, 0.0, 0.0]);
    assert_eq!(transform.v_axis(), [0.0, -1.0, 0.0]);
    assert!(!transform.plane_inferred);
}

#[test]
fn a_start_cap_does_not_place_a_section_with_an_ambiguous_frame() {
    let mut ambiguous = definition();
    assert_eq!(place_definition(&fixture(), ambiguous.clone()).len(), 1);
    ambiguous.parameter_frames = vec![FeatureParameterFrame {
        kind: FeatureParameterFrameKind::AmbiguousLocalSystem,
        owner: FeatureParameterFrameOwner::SectionLocation,
        body: Vec::new(),
        decoded_values: None,
        offset: 1,
    }];
    assert!(place_definition(&fixture(), ambiguous).is_empty());
}

#[test]
fn sketch_plane_outside_the_caps_marks_the_section_plane_as_inferred() {
    let mut fixture = fixture();
    fixture.hidden_planes[1] = plane(SKETCH, [1.0, 0.0, 0.0], [0.0, 0.0, -1.0], [0.0, 0.0, 20.0]);
    let [transform] = place(&fixture).try_into().expect("one placed section");
    assert_eq!(transform.origin(), [0.0, 0.0, -12.0]);
    assert!(transform.plane_inferred);
}

#[test]
fn sketch_plane_between_the_caps_states_no_section_frame() {
    let mut fixture = fixture();
    fixture.hidden_planes[1] = plane(SKETCH, [1.0, 0.0, 0.0], [0.0, 0.0, -1.0], [0.0, 0.0, -15.0]);
    assert!(place(&fixture).is_empty());
}

#[test]
fn sketch_plane_on_the_end_cap_states_no_section_frame() {
    // Just past the end cap, within the station tolerance.
    let mut fixture = fixture();
    fixture.hidden_planes[1] = plane(
        SKETCH,
        [1.0, 0.0, 0.0],
        [0.0, 0.0, -1.0],
        [0.0, 0.0, -18.0 - 1.0e-12],
    );
    assert!(place(&fixture).is_empty());
}

#[test]
fn start_cap_section_refuses_each_unproven_input() {
    let mut unread_sketch_plane = fixture();
    unread_sketch_plane.hidden_planes.truncate(1);
    assert!(place(&unread_sketch_plane).is_empty());

    let mut side_off_its_line = fixture();
    side_off_its_line.visible_planes[1] =
        plane(80, [0.0, 1.0, 0.0], [-1.0, 0.0, 0.0], [-3.0, 4.0, -12.0]);
    assert!(place(&side_off_its_line).is_empty());

    let mut one_direction = fixture();
    one_direction.sides = vec![(80, 9), (84, 7)];
    assert!(place(&one_direction).is_empty());

    let mut coplanar_caps = fixture();
    coplanar_caps.visible_planes[0] =
        plane(END, [1.0, 0.0, 0.0], [0.0, 0.0, -1.0], [0.0, 0.0, -12.0]);
    assert!(place(&coplanar_caps).is_empty());

    let mut visible_start_cap = fixture();
    visible_start_cap.visible_rows.push(row(START));
    assert!(place(&visible_start_cap).is_empty());

    let mut blend = fixture();
    blend.two_section_features.insert(42);
    assert!(place(&blend).is_empty());
}
