// SPDX-License-Identifier: Apache-2.0

use super::{blank_definition, datum};
use crate::feature::definitions::{
    BinaryFlag, FeatureDefinition, FeatureSection3d, FeatureSectionOrientation,
    FeatureSectionReferencePlane, ReferencePlanes,
};
use crate::placement::{place_later_blend_sections, FeatureSectionTransform};
use crate::surface::PlaneLocalSystem;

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
    let place = |later: FeatureDefinition, planes: &[PlaneLocalSystem], blend: bool| {
        let mut transforms = vec![first.clone()];
        let features: std::collections::BTreeSet<u32> = blend.then_some(42).into_iter().collect();
        place_later_blend_sections(
            &mut transforms,
            &[blend_section(42, 100, [2, 6]), later],
            &features,
            &datums,
            planes,
        );
        transforms
    };
    let planes = std::slice::from_ref(&plane);

    let placed = place(blend_section(43, 200, [2, 6]), planes, true);
    assert_eq!(placed.len(), 2);
    assert_eq!(placed[1].origin(), [0.0, 30.0, 0.0]);
    assert_eq!(placed[1].u_axis(), [1.0, 0.0, 0.0]);
    assert_eq!(placed[1].v_axis(), [0.0, 0.0, -1.0]);
    assert_eq!(placed[1].feature_id, None);
    assert!(placed[1].axes_inferred);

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
