// SPDX-License-Identifier: Apache-2.0

use super::{blank_definition, datum};
use crate::feature::definitions::{
    BinaryFlag, FeatureDefinition, FeatureParameterFrame, FeatureParameterFrameKind,
    FeatureParameterFrameOwner, FeatureSection3d, FeatureSectionOrientation,
    FeatureSectionReferencePlane, ReferencePlanes,
};
use crate::feature::entity::{entry_payload, FeatureEntityTable, FeatureEntityTableEntry};
use crate::placement::{place_later_blend_sections, FeatureSectionTransform, PlacementSources};
use crate::surface::PlaneLocalSystem;
use std::collections::BTreeSet;

fn blend_section(id: u32, offset: usize, reference_ids: [u32; 2]) -> FeatureDefinition {
    let mut definition = blank_definition();
    definition.identity = crate::feature::definitions::DefinitionIdentity::Parsed {
        schema_id: std::num::NonZeroU32::new(id),
        owner_feature_id: Some(42),
    };
    definition.section_3d = Some(FeatureSection3d {
        sketch_plane_entity_id: Some(119),
        sketch_plane_flip: None,
        reference_planes: ReferencePlanes::Positional(
            reference_ids
                .into_iter()
                .map(|plane_entity_id| FeatureSectionReferencePlane {
                    plane_entity_id,
                    reference_type: Some(5),
                    external_reference_id: None,
                    segment_id: None,
                    sub_index: None,
                    reference_flip: Some(BinaryFlag::Clear),
                })
                .collect(),
        ),
        reference_plane_datum_geometry_id: None,
        orientation: FeatureSectionOrientation::default(),
        dimension_ids: Vec::new(),
        offset,
    });
    definition
}

#[test]
fn later_blend_section_takes_the_stored_plane_and_the_first_axes() {
    let first = FeatureSectionTransform::new(
        42,
        Some(42),
        [0.0; 3],
        [1.0, 0.0, 0.0],
        [0.0, 0.0, -1.0],
        100,
    )
    .expect("valid section frame");
    let plane = PlaneLocalSystem {
        surface_id: 119,
        body: Vec::new(),
        slots: [1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 30.0, 0.0].map(Some),
        layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
        classification: crate::surface::LocalSystemClassification::Unclassified,
        row_offset: 10,
        offset: 11,
    };
    let datums = [
        datum(2, crate::axis::Axis::X, 0.0),
        datum(6, crate::axis::Axis::Z, 0.0),
    ];
    let place_with_cap =
        |later: FeatureDefinition, planes: &[PlaneLocalSystem], blend: bool, cap: Option<f64>| {
            let mut transforms = vec![first.clone()];
            let features: BTreeSet<u32> = blend.then_some(42).into_iter().collect();
            // The end cap of the blend, a visible plane at this `y`.
            let visible = cap.map(|y| PlaneLocalSystem {
                surface_id: 75,
                slots: [1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, y, 0.0].map(Some),
                ..plane.clone()
            });
            let entry = FeatureEntityTableEntry {
                payload: entry_payload(203, None, None, None),
                entity_id: 75,
                prefixed: false,
                offset: 0,
                end_offset: 1,
            };
            let table = FeatureEntityTable::new(42, 29, vec![entry], &BTreeSet::new(), 0);
            place_later_blend_sections(
                &mut transforms,
                &[blend_section(42, 100, [2, 6]), later],
                &features,
                std::slice::from_ref(&table),
                &PlacementSources {
                    datums: &datums,
                    surface_rows: &[],
                    model_planes: visible.as_slice(),
                    outline_planes: &[],
                    plane_envelopes: &[],
                    surface_parameters: &[],
                    geometry_tables: &[],
                    affected_ids: &[],
                },
                planes,
            );
            transforms
        };
    let place = |later: FeatureDefinition, planes: &[PlaneLocalSystem], blend: bool| {
        place_with_cap(later, planes, blend, None)
    };
    let planes = std::slice::from_ref(&plane);

    let placed = place(blend_section(43, 200, [2, 6]), planes, true);
    assert_eq!(placed.len(), 2);
    assert_eq!(placed[1].origin(), [0.0, 30.0, 0.0]);
    assert_eq!(placed[1].u_axis(), [1.0, 0.0, 0.0]);
    assert_eq!(placed[1].v_axis(), [0.0, 0.0, -1.0]);
    assert_eq!(placed[1].feature_id, None);
    assert!(placed[1].axes_inferred);

    // The same section with a stored frame of two readings.
    let mut ambiguous = blend_section(43, 200, [2, 6]);
    ambiguous.parameter_frames = vec![FeatureParameterFrame {
        kind: FeatureParameterFrameKind::AmbiguousLocalSystem,
        owner: FeatureParameterFrameOwner::SectionLocation,
        body: Vec::new(),
        decoded_values: None,
        offset: 1,
    }];
    assert_eq!(place(ambiguous, planes, true).len(), 1);

    // The end cap holds the later section, or else the first. A cap at
    // neither shows that the stored plane is that of a mirrored source.
    for (cap, count) in [(30.0, 2), (0.0, 2), (-30.0, 1)] {
        let later = blend_section(43, 200, [2, 6]);
        assert_eq!(place_with_cap(later, planes, true, Some(cap)).len(), count);
    }

    for orientation in [
        FeatureSectionOrientation {
            section_flip: Some(BinaryFlag::Set),
            ..FeatureSectionOrientation::default()
        },
        FeatureSectionOrientation {
            reference_flip: Some(BinaryFlag::Set),
            ..FeatureSectionOrientation::default()
        },
    ] {
        let mut turned = blend_section(43, 200, [2, 6]);
        turned.section_3d.as_mut().expect("section").orientation = orientation;
        assert_eq!(place(turned, planes, true).len(), 1);
    }

    assert_eq!(place(blend_section(43, 200, [2, 4]), planes, true).len(), 1);
    assert_eq!(place(blend_section(43, 200, [2, 6]), &[], true).len(), 1);
    assert_eq!(
        place(blend_section(43, 200, [2, 6]), planes, false).len(),
        1
    );
}
