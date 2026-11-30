// SPDX-License-Identifier: Apache-2.0
//! Counted region rings whose members name curves by a primary and a nonzero
//! secondary identity.

use super::*;
use crate::design::profile_select::{
    region_members::{self, Reading, Selected},
    ScopedExtrudeProfileResolution,
};

const STREAM: &str = "stream";
const SECONDARY: u64 = 70;

fn side(
    sketch: &SketchId,
    identity: (u64, u64),
    start: (f64, f64),
    end: (f64, f64),
) -> SketchEntity {
    SketchEntity::new(
        neutral_sketch_curve_id(sketch, identity.0, identity.1),
        sketch.clone(),
        SketchGeometry::try_from(SketchGeometryDefinition::Line {
            start: Point2::new(start.0, start.1),
            end: Point2::new(end.0, end.1),
        })
        .unwrap(),
    )
}

/// A square whose four sides (primary identities 1 to 4, records 3 to 6)
/// carry the secondary identity `SECONDARY`, and a line across it (primary
/// identity 5, no secondary identity) at `later_record`.
fn square(later_record: u32) -> (Sketch, Vec<SketchEntity>, Vec<SketchCurveIdentity>) {
    let sketch_id = neutral_sketch_id(&placement());
    let entities = vec![
        side(&sketch_id, (1, SECONDARY), (0.0, 0.0), (10.0, 0.0)),
        side(&sketch_id, (2, SECONDARY), (10.0, 0.0), (10.0, 10.0)),
        side(&sketch_id, (3, SECONDARY), (10.0, 10.0), (0.0, 10.0)),
        side(&sketch_id, (4, SECONDARY), (0.0, 10.0), (0.0, 0.0)),
        side(&sketch_id, (5, 0), (5.0, -5.0), (5.0, 15.0)),
    ];
    let identities = vec![
        curve(3, 1, SECONDARY),
        curve(4, 2, SECONDARY),
        curve(5, 3, SECONDARY),
        curve(6, 4, SECONDARY),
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

/// The profile operand whose one region names the four sides, each with the
/// secondary identity `secondary`.
fn operand(secondary: u32) -> DesignSketchProfileOperand {
    let member = |primary: u32| DesignSketchProfileRegionMember {
        curve_secondary_id: std::num::NonZeroU32::new(secondary),
        ..profile_region_member(primary)
    };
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
                    members: (1..=4).map(member).collect(),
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
    Selected<'_>,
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
    reading: Reading,
    secondary: u32,
    later_record: u32,
) -> Option<cadmpeg_ir::features::profiles::PlanarProfileRef> {
    let (sketch, entities, identities) = square(later_record);
    let operand = operand(secondary);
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
            Selected {
                stream: STREAM,
                profile: &operand,
                reading,
            },
            &sketch,
            &identities,
            &entities,
            scoped,
            true,
        )
    })
    .unwrap()
}

#[test]
fn a_secondary_identity_pair_names_one_curve() {
    let selected = resolve_with(
        region_members::resolve_selected,
        Reading::Identified,
        70,
        30,
    );
    // The line across the square follows the profile record, so the current
    // arrangement divides the square.
    assert_eq!(selected, None);
    let Some(cadmpeg_ir::features::profiles::PlanarProfileRef::SketchRegions { regions, .. }) =
        resolve_with(
            region_members::resolve_selected_before_later_curves,
            Reading::Identified,
            70,
            30,
        )
    else {
        panic!("the square resolves without the later line");
    };
    assert_eq!(regions.iter().count(), 1);
}

#[test]
fn a_secondary_identity_that_names_no_curve_resolves_nothing() {
    for resolver in [
        region_members::resolve_selected,
        region_members::resolve_selected_before_later_curves,
    ] {
        assert_eq!(resolve_with(resolver, Reading::Identified, 71, 30), None);
    }
}

#[test]
fn the_planar_reading_leaves_a_selection_with_secondary_identities() {
    for resolver in [
        region_members::resolve_selected,
        region_members::resolve_selected_before_later_curves,
    ] {
        assert_eq!(resolve_with(resolver, Reading::Planar, 70, 30), None);
    }
}

#[test]
fn a_curve_stored_before_the_profile_still_divides_an_identified_region() {
    assert_eq!(
        resolve_with(
            region_members::resolve_selected_before_later_curves,
            Reading::Identified,
            70,
            8,
        ),
        None
    );
}
