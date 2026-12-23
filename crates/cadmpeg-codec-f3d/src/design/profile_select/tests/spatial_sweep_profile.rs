// SPDX-License-Identifier: Apache-2.0
//! The profile of a Sweep that a spatial Sketch holds.

use super::*;
use crate::design::profiles::ProfileRef;
use crate::records::feature::scope::{DesignParameterScope, DesignScopePayload, DesignSweepScope};
use crate::records::identity::Located;
use crate::records::references::DesignClassTag;
use crate::records::topology::sketch_profile::DesignSketchProfileOperandDraft;

const CIRCLES: [(u32, f64); 2] = [(100, 0.0), (200, 5.0)];

/// A sketch-profile operand that selects one region for each of `outlines`.
fn sketch_operand(
    placement: &DesignSketchPlacement,
    outlines: &[u32],
) -> DesignSketchProfileOperand {
    let class = |tag: &str| DesignClassTag::try_from(tag.to_owned()).unwrap();
    let regions = outlines.iter().zip(0..).map(|(primary, region_ordinal)| {
        let members = vec![profile_region_member(*primary)];
        DesignSketchProfileRegion {
            member_count_offset: 0,
            region_ordinal,
            hole: false,
            members,
        }
    });
    DesignSketchProfileOperand::try_new(DesignSketchProfileOperandDraft {
        sketch_absent: false,
        scope_reference_ordinal: 0,
        record_index: 10,
        byte_offset: 0,
        class_tag: class("300"),
        asset_id: crate::records::mesh::DesignRelaxedGuidText::try_from(
            "0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d".to_owned(),
        )
        .unwrap(),
        asset_id_offset: 32,
        entity_id: placement.entity_id.clone(),
        entity_reference_offset: 80,
        compact_tail_flags: None,
        region_selection: Some(DesignSketchProfileRegionSelection {
            atomic_regions: Vec::new(),
            record_index: 13,
            byte_offset: 0,
            class_tag: class("303"),
            region_count_offset: 0,
            regions: regions.collect(),
            companion_class_tag: class("304"),
            companion_byte_offset: 0,
        }),
        paired_class_tag: class("301"),
        paired_byte_offset: 160,
    })
    .unwrap()
}

/// What a Sweep binds for a profile group whose one member selects `outlines`
/// in a spatial Sketch of two separate circles, and the codes of its losses.
fn bound(outlines: &[u32]) -> (Option<ProfileRef>, Vec<String>) {
    let placement = placement();
    let sketch = neutral_spatial_sketch_id(&placement);
    let operand = sketch_operand(&placement, outlines);
    let curves = [curve(30, 100, 0), curve(31, 200, 0)];
    let entities = CIRCLES.map(|(primary, x)| {
        let circle = SpatialSketchGeometry::circle(
            Point3::new(x, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
            Length::new(1.0).unwrap(),
        );
        SpatialSketchEntity::new(
            neutral_spatial_sketch_curve_id(&sketch, u64::from(primary), 0),
            sketch.clone(),
            circle.unwrap(),
        )
    });
    let sketches = [SpatialSketch {
        id: sketch.clone(),
        name: None,
        visible: None,
        profiles: CIRCLES
            .iter()
            .map(|(primary, _)| spatial_profile(&sketch, &[u64::from(*primary)]))
            .collect(),
        native_ref: None,
    }];
    let placements = [placement];
    let resolution = SketchProfileResolution {
        spatial_sketches: &sketches,
        spatial_sketch_entities: &entities,
        ..planar_resolution(&[], &placements, &curves, &[], &[])
    };
    let sweep = DesignParameterScope::empty(
        "stream:scope",
        DesignScopePayload::Sweep(Some(DesignSweepScope {
            sweep_profile: Some(operand),
            ..DesignSweepScope::default()
        })),
        7,
    );
    let mut section = group();
    section
        .try_set_members(vec![Located {
            value: 10,
            offset: 0,
        }])
        .unwrap();
    section.operand_role =
        crate::records::topology::construction::DesignConstructionOperandRole::Other(
            DesignOperandRole::PROFILE,
        );
    crate::test_support::with_decode_context(|ctx| {
        let mut bound = super::super::bind_sweep_sketch_profiles(
            ctx,
            &ProfileGeometryWork::new(),
            std::slice::from_ref(&sweep),
            std::slice::from_ref(&section),
            &resolution,
        )
        .unwrap();
        assert!(bound.profiles.is_empty());
        let codes = bound
            .losses
            .iter()
            .map(|loss| loss.code.local_code().to_owned());
        let codes = codes.collect();
        let key = ("stream".to_owned(), 7, 9);
        (bound.section_profiles.remove(&key), codes)
    })
}

#[test]
fn a_sweep_profile_in_a_spatial_sketch_is_the_loop_that_it_selects() {
    let sketch = neutral_spatial_sketch_id(&placement());
    let (profile, losses) = bound(&[200]);
    let expected = ProfileRef::spatial_sketch_profiles(sketch, vec![1]).unwrap();
    assert_eq!(profile, Some(expected));
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn a_sweep_profile_of_two_spatial_loops_stays_native_in_its_sketch() {
    let sketch = neutral_spatial_sketch_id(&placement());
    let (profile, losses) = bound(&[100, 200]);
    let native = vec!["stream:group".to_owned()];
    let expected = ProfileRef::spatial_sketch_selection(sketch, native).unwrap();
    assert_eq!(profile, Some(expected));
    assert_eq!(losses, ["feature.profile-region-unresolved"]);
}
