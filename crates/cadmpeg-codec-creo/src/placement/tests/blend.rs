// SPDX-License-Identifier: Apache-2.0

use super::{datum, positional_reference, NO_SOURCES};
use crate::axis::Axis;
use crate::feature::definitions::{
    BinaryFlag, FeatureDefinition, FeatureSection3d, FeatureSectionOrientation, ReferencePlanes,
};
use crate::placement::{place_later_blend_sections, FeatureSectionTransform, PlacementSources};
use crate::surface::PlaneLocalSystem;
use crate::test_support::{blank_definition, blank_section, feature_entity_table, table_entry};
use std::collections::BTreeSet;

const BLEND: u32 = 42;

fn section(id: u32, offset: usize, reference_ids: [u32; 2]) -> FeatureDefinition {
    FeatureDefinition {
        section_3d: Some(FeatureSection3d {
            sketch_plane_entity_id: Some(119),
            reference_planes: ReferencePlanes::Positional(
                reference_ids
                    .into_iter()
                    .map(|plane| positional_reference(plane, 0, BinaryFlag::Clear))
                    .collect(),
            ),
            offset,
            ..blank_section()
        }),
        ..blank_definition(id, Some(BLEND))
    }
}

fn later_section() -> FeatureDefinition {
    section(43, 200, [2, 6])
}

/// The plane `y = height`.
fn plane(surface_id: u32, height: f64) -> PlaneLocalSystem {
    PlaneLocalSystem {
        surface_id,
        body: Vec::new(),
        slots: [
            1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, height, 0.0,
        ]
        .map(Some),
        layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
        classification: crate::surface::LocalSystemClassification::Unclassified,
        row_offset: 10,
        offset: 11,
    }
}

/// The frames after the placement step, where section 42 is placed at `origin`
/// with its normal along `y`.
fn placed(
    origin: [f64; 3],
    later: Vec<FeatureDefinition>,
    sketch_planes: &[PlaneLocalSystem],
    blend_features: &[u32],
    cap: Option<f64>,
) -> Vec<FeatureSectionTransform> {
    let first = FeatureSectionTransform::new(
        BLEND,
        Some(BLEND),
        origin,
        [1.0, 0.0, 0.0],
        [0.0, 0.0, -1.0],
        100,
    )
    .expect("valid section frame");
    let mut transforms = vec![first];
    let definitions = std::iter::once(section(BLEND, 100, [2, 6]))
        .chain(later)
        .collect::<Vec<_>>();
    let cap = cap.map(|height| plane(75, height));
    let table = feature_entity_table(BLEND, 29, vec![table_entry(75, 203, None)]);
    place_later_blend_sections(
        &mut transforms,
        &definitions,
        &blend_features.iter().copied().collect::<BTreeSet<_>>(),
        std::slice::from_ref(&table),
        &PlacementSources {
            datums: &[
                datum(2, Axis::X, 0.0),
                datum(4, Axis::Y, 0.0),
                datum(6, Axis::Z, 0.0),
            ],
            model_planes: cap.as_slice(),
            ..NO_SOURCES
        },
        sketch_planes,
    );
    transforms
}

#[test]
fn later_blend_section_takes_the_stored_plane_and_the_first_axes() {
    let frames = placed(
        [0.0; 3],
        vec![later_section()],
        &[plane(119, 30.0)],
        &[BLEND],
        None,
    );
    let [first, later] = frames.as_slice() else {
        panic!("two frames: {frames:?}");
    };
    assert!(!first.axes_inferred);
    assert_eq!(later.origin(), [0.0, 30.0, 0.0]);
    assert_eq!(later.u_axis(), [1.0, 0.0, 0.0]);
    assert_eq!(later.v_axis(), [0.0, 0.0, -1.0]);
    assert_eq!(later.feature_id, None);
    assert!(later.axes_inferred);
}

#[test]
fn a_cap_that_holds_neither_section_refutes_the_stored_plane() {
    for (cap, count) in [(30.0, 2), (0.0, 2), (-30.0, 1)] {
        let frames = placed(
            [0.0; 3],
            vec![later_section()],
            &[plane(119, 30.0)],
            &[BLEND],
            Some(cap),
        );
        assert_eq!(frames.len(), count, "cap at {cap}");
    }
}

#[test]
fn a_later_blend_section_stays_unplaced_without_its_conditions() {
    let turned = |orientation| {
        let mut later = later_section();
        later.section_3d.as_mut().expect("section").orientation = orientation;
        later
    };
    let section_flip = turned(FeatureSectionOrientation {
        section_flip: Some(BinaryFlag::Set),
        ..FeatureSectionOrientation::default()
    });
    let reference_flip = turned(FeatureSectionOrientation {
        reference_flip: Some(BinaryFlag::Set),
        ..FeatureSectionOrientation::default()
    });
    let refused = |label: &str,
                   origin: [f64; 3],
                   later: FeatureDefinition,
                   planes: &[PlaneLocalSystem],
                   blends: &[u32]| {
        let frames = placed(origin, vec![later], planes, blends, None);
        assert_eq!(frames.len(), 1, "{label}");
    };
    let stored = [plane(119, 30.0)];
    let twice = [plane(119, 30.0), plane(119, 40.0)];
    let oblique = [PlaneLocalSystem {
        slots: [0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 30.0, 0.0, 0.0].map(Some),
        ..plane(119, 30.0)
    }];
    let zero = [0.0; 3];
    let other_references = section(43, 200, [2, 4]);
    refused("section flip", zero, section_flip, &stored, &[BLEND]);
    refused("reference flip", zero, reference_flip, &stored, &[BLEND]);
    refused("references", zero, other_references, &stored, &[BLEND]);
    refused("no sketch plane", zero, later_section(), &[], &[BLEND]);
    refused("two sketch planes", zero, later_section(), &twice, &[BLEND]);
    refused("not parallel", zero, later_section(), &oblique, &[BLEND]);
    let off_plane = [1.0, 0.0, 0.0];
    refused("origin", off_plane, later_section(), &stored, &[BLEND]);
    refused("no blend", zero, later_section(), &stored, &[]);
}
