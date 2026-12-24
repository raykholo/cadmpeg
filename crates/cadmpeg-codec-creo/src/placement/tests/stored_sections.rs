// SPDX-License-Identifier: Apache-2.0

use super::blank_definition;
use crate::feature::definitions::{
    DefinitionIdentity, FeatureDefinition, FeatureParameterFrame, FeatureParameterFrameKind,
    FeatureParameterFrameOwner, FeatureSection3d, FeatureSectionOrientation, ReferencePlanes,
};
use crate::placement::{
    place_sections_of_feature_records, place_sections_on_sketch_plane_rows,
    FeatureSectionTransform, PlacementSources,
};
use crate::surface::{
    BoundaryType, PlaneLocalSystem, SurfaceKind, SurfaceNamedParameter, SurfaceNamedValue,
    SurfacePrototypeFamily, SurfacePrototypeRecord, SurfaceRow,
};

const SKETCH: u32 = 69;
const X: [f64; 3] = [1.0, 0.0, 0.0];
const Y: [f64; 3] = [0.0, 1.0, 0.0];
const DOWN: [f64; 3] = [0.0, 0.0, -1.0];
const ORIGIN: [f64; 3] = [0.0, 0.0, -100.0];

fn plane(u: [f64; 3], normal: [f64; 3], origin: [f64; 3]) -> PlaneLocalSystem {
    let slots: [f64; 12] = [u, [0.0; 3], normal, origin].concat().try_into().unwrap();
    PlaneLocalSystem {
        surface_id: SKETCH,
        body: Vec::new(),
        slots: slots.map(Some),
        layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
        classification: crate::surface::LocalSystemClassification::Unclassified,
        row_offset: 10,
        offset: 11,
    }
}

fn row(id: u32, offset: usize) -> SurfaceRow {
    SurfaceRow {
        id,
        kind: SurfaceKind::Plane,
        feature_id: 68,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset,
    }
}

/// A definition without an owner that stores one frame of `kind`: section x is
/// model x, section y is model -y, and the normal is -z.
fn definition(kind: FeatureParameterFrameKind) -> FeatureDefinition {
    let mut definition = blank_definition();
    definition.identity = DefinitionIdentity::Parsed {
        schema_id: std::num::NonZeroU32::new(949),
        owner_feature_id: None,
    };
    definition.offset = 50;
    let v_axis = [0.0, -1.0, 0.0];
    let values: [f64; 12] = [X, v_axis, DOWN, ORIGIN].concat().try_into().unwrap();
    definition.parameter_frames = vec![FeatureParameterFrame {
        kind,
        owner: FeatureParameterFrameOwner::SectionLocation,
        body: Vec::new(),
        decoded_values: cadmpeg_ir::units::FiniteVector::new(values),
        offset: 60,
    }];
    definition
}

fn sketch() -> FeatureDefinition {
    let mut definition = definition(FeatureParameterFrameKind::SectionRecord);
    definition.section_3d = Some(FeatureSection3d {
        sketch_plane_entity_id: Some(SKETCH),
        sketch_plane_flip: None,
        reference_planes: ReferencePlanes::Named(Vec::new()),
        reference_plane_datum_geometry_id: None,
        orientation: FeatureSectionOrientation::default(),
        dimension_ids: Vec::new(),
        offset: 100,
    });
    definition
}

fn place(
    definition: &FeatureDefinition,
    visible_rows: &[SurfaceRow],
    planes: &[PlaneLocalSystem],
    prototypes: &[SurfacePrototypeRecord],
) -> Vec<FeatureSectionTransform> {
    let mut transforms = Vec::new();
    place_sections_on_sketch_plane_rows(
        &mut transforms,
        std::slice::from_ref(definition),
        &PlacementSources {
            datums: &[],
            surface_rows: visible_rows,
            model_planes: &[],
            outline_planes: &[],
            plane_envelopes: &[],
            surface_parameters: &[],
            geometry_tables: &[],
            affected_ids: &[],
        },
        &[row(SKETCH, 10), row(70, 40)],
        planes,
        prototypes,
    );
    transforms
}

#[test]
fn a_sketch_plane_row_with_the_section_frame_places_the_sketch() {
    let planes = [plane(X, DOWN, ORIGIN)];
    let [transform]: [FeatureSectionTransform; 1] = place(&sketch(), &[], &planes, &[])
        .try_into()
        .expect("one placed sketch");
    assert_eq!(transform.offset, 100);
    assert_eq!(transform.feature_id, None);
    assert_eq!(transform.origin(), ORIGIN);
    assert_eq!(transform.u_axis(), X);
    assert_eq!(transform.normal(), DOWN);
}

#[test]
fn a_sketch_plane_row_with_another_frame_places_no_sketch() {
    for other in [
        plane(X, DOWN, [0.0; 3]),
        plane(X, [0.0, 0.0, 1.0], ORIGIN),
        plane(Y, DOWN, ORIGIN),
    ] {
        assert!(place(&sketch(), &[], &[other], &[]).is_empty());
    }
    assert!(place(&sketch(), &[], &[], &[]).is_empty());
}

#[test]
fn an_owned_section_and_a_visible_plane_are_left_to_the_other_rules() {
    let planes = [plane(X, DOWN, ORIGIN)];
    let mut owned = sketch();
    owned.identity = DefinitionIdentity::Parsed {
        schema_id: std::num::NonZeroU32::new(949),
        owner_feature_id: Some(42),
    };
    assert!(place(&owned, &[], &planes, &[]).is_empty());
    assert!(place(&sketch(), &[row(SKETCH, 5)], &planes, &[]).is_empty());
}

#[test]
fn the_labelled_prototype_in_the_slot_of_the_row_states_its_frame() {
    let prototype = |offset| SurfacePrototypeRecord {
        family: SurfacePrototypeFamily::Plane,
        parameters: vec![SurfaceNamedParameter {
            name: "local_sys".into(),
            value: SurfaceNamedValue::Opaque(Vec::new()),
            body: b"\xf9\x04\x03\x0f\x18\xe5\x10\x18\xe5\x10\x18\xe4\x48\x59\x00".to_vec(),
            offset: 0,
            value_offset: 0,
        }],
        offset,
    };
    let [transform]: [FeatureSectionTransform; 1] = place(&sketch(), &[], &[], &[prototype(20)])
        .try_into()
        .expect("one placed sketch");
    assert_eq!(transform.origin(), ORIGIN);
    // The prototype of the next row.
    assert!(place(&sketch(), &[], &[], &[prototype(45)]).is_empty());
    assert!(place(&sketch(), &[], &[], &[prototype(20), prototype(21)]).is_empty());
}

#[test]
fn a_feature_placement_frame_places_a_section_without_a_placement_record() {
    let placed = |definition: FeatureDefinition| {
        let mut transforms = Vec::new();
        place_sections_of_feature_records(&mut transforms, &[definition]);
        transforms
    };
    let section = definition(FeatureParameterFrameKind::FeaturePlacement);
    let [transform]: [FeatureSectionTransform; 1] = placed(section)
        .try_into()
        .expect("one placed section");
    assert_eq!(transform.offset, 50);
    assert_eq!(transform.feature_id, None);
    assert_eq!(transform.origin(), ORIGIN);
    assert!(placed(definition(FeatureParameterFrameKind::SectionRecord)).is_empty());
}
