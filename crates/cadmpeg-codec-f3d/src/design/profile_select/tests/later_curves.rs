// SPDX-License-Identifier: Apache-2.0
//! Counted region rings resolve in the arrangement that the Sketch had when
//! the profile was stored.

use super::*;
use crate::design::profile_select::{region_members, ScopedExtrudeProfileResolution};

const STREAM: &str = "stream";

fn side(sketch: &SketchId, primary: u64, start: (f64, f64), end: (f64, f64)) -> SketchEntity {
    SketchEntity::new(
        neutral_sketch_curve_id(sketch, primary, 0),
        sketch.clone(),
        SketchGeometry::try_from(SketchGeometryDefinition::Line {
            start: Point2::new(start.0, start.1),
            end: Point2::new(end.0, end.1),
        })
        .unwrap(),
    )
}

/// A square of four sides (primary identities 1 to 4, records 3 to 6) and a
/// line across it (primary identity 5, record `later_record`).
fn square_with_crossing_line(
    later_record: u32,
) -> (Sketch, Vec<SketchEntity>, Vec<SketchCurveIdentity>) {
    let sketch_id = neutral_sketch_id(&placement());
    let entities = vec![
        side(&sketch_id, 1, (0.0, 0.0), (10.0, 0.0)),
        side(&sketch_id, 2, (10.0, 0.0), (10.0, 10.0)),
        side(&sketch_id, 3, (10.0, 10.0), (0.0, 10.0)),
        side(&sketch_id, 4, (0.0, 10.0), (0.0, 0.0)),
        side(&sketch_id, 5, (5.0, -5.0), (5.0, 15.0)),
    ];
    let identities = vec![
        curve(3, 1, 0),
        curve(4, 2, 0),
        curve(5, 3, 0),
        curve(6, 4, 0),
        curve(later_record, 5, 0),
    ];
    let sketch = Sketch {
        id: sketch_id,
        name: None,
        configuration: None,
        visible: None,
        placement: SketchPlacement::Unresolved {},
        profiles: cadmpeg_ir::sketches::SketchProfiles::default(),
        native_ref: None,
    };
    (sketch, entities, identities)
}

fn square_operand() -> DesignSketchProfileOperand {
    DesignSketchProfileOperand::try_new(
        crate::records::topology::sketch_profile::DesignSketchProfileOperandDraft {
            sketch_absent: false,
            scope_reference_ordinal: 0,
            record_index: 10,
            byte_offset: 0,
            class_tag: crate::records::references::DesignClassTag::try_from("300".to_owned())
                .unwrap(),
            asset_id: crate::records::mesh::DesignRelaxedGuidText::try_from(
                "0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d".to_owned(),
            )
            .unwrap(),
            asset_id_offset: 32,
            entity_id: placement().entity_id,
            entity_reference_offset: 80,
            compact_tail_flags: None,
            region_selection: Some(DesignSketchProfileRegionSelection {
                atomic_regions: Vec::new(),
                record_index: 11,
                byte_offset: 0,
                class_tag: crate::records::references::DesignClassTag::try_from("301".to_owned())
                    .unwrap(),
                region_count_offset: 0,
                regions: vec![DesignSketchProfileRegion {
                    member_count_offset: 0,
                    region_ordinal: 0,
                    hole: false,
                    members: (1..=4).map(profile_region_member).collect(),
                }],
                companion_class_tag: crate::records::references::DesignClassTag::try_from(
                    "302".to_owned(),
                )
                .unwrap(),
                companion_byte_offset: 0,
            }),
            paired_class_tag: crate::records::references::DesignClassTag::try_from(
                "303".to_owned(),
            )
            .unwrap(),
            paired_byte_offset: 160,
        },
    )
    .unwrap()
}

type Resolver = fn(
    &str,
    &DesignSketchProfileOperand,
    &Sketch,
    &[SketchCurveIdentity],
    &[SketchEntity],
    ScopedExtrudeProfileResolution<'_>,
    bool,
) -> Result<
    Option<cadmpeg_ir::features::profiles::PlanarProfileRef>,
    cadmpeg_core::CodecError,
>;

fn resolve_with(
    resolver: Resolver,
    later_record: u32,
) -> Option<cadmpeg_ir::features::profiles::PlanarProfileRef> {
    let (sketch, entities, identities) = square_with_crossing_line(later_record);
    let operand = square_operand();
    let work = ProfileGeometryWork::new();
    let scope_histories = HashMap::new();
    crate::test_support::with_decode_context(|ctx| {
        let scoped = ExtrudeProfileResolution {
            entities: &[],
            spatial_sketches: &[],
            spatial_entities: &[],
            histories: &[],
            scope_histories: &scope_histories,
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        }
        .scoped(&[]);
        resolver(
            STREAM,
            &operand,
            &sketch,
            &identities,
            &entities,
            scoped,
            false,
        )
    })
    .unwrap()
}

#[test]
fn a_curve_stored_after_the_profile_does_not_divide_its_region() {
    // The line across the square follows the profile record, so the stored
    // ring names the whole square.
    assert_eq!(resolve_with(region_members::resolve, 30), None);
    let Some(cadmpeg_ir::features::profiles::PlanarProfileRef::SketchRegions { regions, .. }) =
        resolve_with(region_members::resolve_before_later_curves, 30)
    else {
        panic!("the square resolves without the later line");
    };
    assert_eq!(regions.iter().count(), 1);
}

#[test]
fn a_curve_stored_before_the_profile_divides_its_region() {
    // The same line stored before the profile record is part of the Sketch
    // when the profile is stored: the ring names no face.
    assert_eq!(resolve_with(region_members::resolve, 8), None);
    assert_eq!(
        resolve_with(region_members::resolve_before_later_curves, 8),
        None
    );
}
