// SPDX-License-Identifier: Apache-2.0
//! A counted ring that names one circle whose face boundary the foreign
//! nodes of the circle split into two fragments.

use super::*;
use crate::design::profile_select::{region_members, ScopedExtrudeProfileResolution};

const STREAM: &str = "stream";

fn line_entity(
    sketch: &SketchId,
    primary: u64,
    start: (f64, f64),
    end: (f64, f64),
) -> SketchEntity {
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

/// A circle of radius 5 about the origin (primary identity 1, record 3) and
/// a bar of three lines that leaves it at its top and bottom points and runs
/// round its right side (primary identities 2 to 4, records 4 to 6).
fn circle_with_bar() -> (Sketch, Vec<SketchEntity>, Vec<SketchCurveIdentity>) {
    let sketch_id = neutral_sketch_id(&placement());
    let entities = vec![
        SketchEntity::new(
            neutral_sketch_curve_id(&sketch_id, 1, 0),
            sketch_id.clone(),
            SketchGeometry::try_from(SketchGeometryDefinition::Circle {
                center: Point2::new(0.0, 0.0),
                radius: cadmpeg_ir::scalar::Length::new(5.0).unwrap(),
            })
            .unwrap(),
        ),
        line_entity(&sketch_id, 2, (0.0, 5.0), (8.0, 5.0)),
        line_entity(&sketch_id, 3, (8.0, 5.0), (8.0, -5.0)),
        line_entity(&sketch_id, 4, (8.0, -5.0), (0.0, -5.0)),
    ];
    let identities = vec![
        curve(3, 1, 0),
        curve(4, 2, 0),
        curve(5, 3, 0),
        curve(6, 4, 0),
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

fn circle_operand() -> DesignSketchProfileOperand {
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
                    members: vec![profile_region_member(1)],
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

#[test]
fn a_circle_split_at_foreign_nodes_holds_its_whole_turn_piece() {
    let (sketch, entities, identities) = circle_with_bar();
    let operand = circle_operand();
    let work = ProfileGeometryWork::new();
    let scope_histories = HashMap::new();
    let selected = crate::test_support::with_decode_context(|ctx| {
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
        region_members::resolve(
            STREAM,
            &operand,
            &sketch,
            &identities,
            &entities,
            scoped,
            true,
        )
    })
    .unwrap();
    let Some(cadmpeg_ir::features::profiles::PlanarProfileRef::SketchRegions { regions, .. }) =
        selected
    else {
        panic!("the disc resolves");
    };
    assert_eq!(regions.iter().count(), 1);
}
