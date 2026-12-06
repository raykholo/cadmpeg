// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::geometry::ProfileGeometryWork;
use crate::design::profile_select::SketchProfileResolution;
use crate::layout::profile_loop_curve_entry as curve_entry;
use crate::records::topology::entity_selection::{
    DesignProfileCurveEntry, DesignProfileCurveLoop, DesignProfileCurveSelection,
    DesignProfileRegionGroup,
};
use cadmpeg_ir::math::Point2;

const LINEAR: f64 = 1.0e-7;
const ANGULAR: f64 = 1.0e-9;

fn fixture(
    spans: &[((f64, f64), (f64, f64))],
) -> (
    crate::records::sketch_placement::DesignSketchPlacement,
    Sketch,
    Vec<SketchCurveIdentity>,
    Vec<SketchEntity>,
) {
    let (placement, mut sketch) = crate::design::test_support::placed_sketch(20, 7, 42);
    let stream = crate::ids::native_stream(&placement.id).unwrap();
    let curves = spans
        .iter()
        .enumerate()
        .map(|(i, _)| SketchCurveIdentity {
            id: format!("{stream}:curve#{i}"),
            record_index: 100 + u32::try_from(i).unwrap(),
            owner_reference: Some(42),
            geometry_group: None,
            class_tag: "450".to_owned().try_into().unwrap(),
            byte_offset: 0,
            geometry_offset: 0,
            entity_genesis: None,
            primary_id: (1 + u64::try_from(i).unwrap()).try_into().unwrap(),
            secondary_id: 0,
            geometry: None,
            planar_z_noise: None,
            tail_marker: None,
            construction: None,
        })
        .collect::<Vec<_>>();
    let entities = spans
        .iter()
        .zip(&curves)
        .map(|((a, b), c)| {
            SketchEntity::new(
                crate::ids::neutral_sketch_curve_id(&sketch.id, c.primary_id.get(), 0),
                sketch.id.clone(),
                SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &sketch.id, &entities, LINEAR)
    })
    .unwrap();
    sketch.profiles = closed.profiles;
    sketch.regions = closed.regions;
    sketch.profile_tolerance = Some(LINEAR);
    (placement, sketch, curves, entities)
}

fn selection(stream: &str, members: &[(u64, bool)]) -> DesignProfileCurveSelection {
    let identity_record_offset = 500;
    let start = identity_record_offset
        + u64::try_from(
            crate::layout::compact_reference_profile_identity_record::REGION_GROUP_COUNT
                + 3 * std::mem::size_of::<u32>()
                + curve_entry::PRIMARY_ID,
        )
        .unwrap();
    let entries = members
        .iter()
        .enumerate()
        .map(|(i, (id, reverse))| DesignProfileCurveEntry {
            primary_id: *id,
            secondary_id: 0,
            primary_id_offset: start + u64::try_from(i * curve_entry::LEN).unwrap(),
            entry_fields: [u32::from(*reverse), 1, 1],
        })
        .collect();
    let mut selection = DesignProfileCurveSelection {
        id: format!("{stream}:profile"),
        scope_record_index: 7,
        group_record_index: 90,
        group_member_ordinal: 0,
        record_index: 91,
        byte_offset: 100,
        owner_text: "20".into(),
        owner_text_offset: 200,
        sketch_scope_record_index: 7,
        sketch_scope_offset: 300,
        scope_sketch_containers: Vec::new(),
        identity_record_offset,
        identity_end_offset: 0,
        lost_reference_records: Vec::new(),
        groups: vec![DesignProfileRegionGroup {
            region: vec![DesignProfileCurveLoop {
                outer: true,
                entries,
            }],
            further: Vec::new(),
        }],
    };
    selection.identity_end_offset = selection.lists_end().unwrap();
    assert!(selection.compact_references());
    assert!(selection.valid_layout());
    selection
}

fn run(
    placement: &crate::records::sketch_placement::DesignSketchPlacement,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    members: &[(u64, bool)],
    allow_skip: bool,
) -> (Option<ProfileRef>, Vec<cadmpeg_ir::report::loss::LossNote>) {
    let placements = [placement.clone()];
    let sketches = [sketch.clone()];
    let selections = [selection(
        crate::ids::native_stream(&placement.id).unwrap(),
        members,
    )];
    let mut group = crate::test_support::extrusion::profile_group(7, 90);
    group.id = format!(
        "{}:group",
        crate::ids::native_stream(&placement.id).unwrap()
    );
    let resolution = SketchProfileResolution {
        profile_curves: &selections,
        entities: &[],
        entity_selection_operands: &[],
        placements: &placements,
        curve_identities: curves,
        sketches: &sketches,
        sketch_entities: entities,
        spatial_sketches: &[],
        spatial_sketch_entities: &[],
        linear_tolerance: LINEAR,
        angular_tolerance: ANGULAR,
    };
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let scoped = ScopedExtrudeProfileResolution {
            entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: LINEAR,
            angular_tolerance: ANGULAR,
            profile_work: &work,
            ctx,
        };
        let selected = resolve(&group, &resolution.path_resolution(), scoped, allow_skip).unwrap();
        (selected, work.losses())
    })
}

fn square() -> Vec<((f64, f64), (f64, f64))> {
    vec![
        ((0.0, 0.0), (2.0, 0.0)),
        ((2.0, 0.0), (2.0, 2.0)),
        ((2.0, 2.0), (0.0, 2.0)),
        ((0.0, 2.0), (0.0, 0.0)),
    ]
}

#[test]
fn a_point_member_is_skipped_only_after_the_remaining_boundary_resolves() {
    let (placement, sketch, curves, mut entities) = fixture(&square());
    let members = [(1, false), (2, false), (3, false), (4, false), (99, false)];
    assert!(run(&placement, &sketch, &curves, &entities, &members, true)
        .0
        .is_none());
    entities.push(SketchEntity::new(
        crate::ids::neutral_sketch_point_id(&sketch.id, 99),
        sketch.id.clone(),
        SketchGeometry::point(Point2::new(0.0, 0.0)).unwrap(),
    ));
    assert!(
        run(&placement, &sketch, &curves, &entities, &members, false)
            .0
            .is_none()
    );
    let (selected, losses) = run(&placement, &sketch, &curves, &entities, &members, true);
    assert!(selected.is_some());
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::F3dLossCode::FeatureProfileNonBoundaryMemberAssumed.kind()
    );
    assert!(
        run(&placement, &sketch, &curves, &entities, &members[..3], true)
            .0
            .is_none()
    );
    entities.push(SketchEntity::new(
        crate::ids::neutral_sketch_point_id(&sketch.id, 100),
        sketch.id.clone(),
        SketchGeometry::point(Point2::new(2.0, 0.0)).unwrap(),
    ));
    let two_points = [
        (1, false),
        (2, false),
        (3, false),
        (4, false),
        (99, false),
        (100, false),
    ];
    assert!(
        run(&placement, &sketch, &curves, &entities, &two_points, true)
            .0
            .is_none()
    );
}

#[test]
fn construction_and_open_branch_members_do_not_add_a_selected_face() {
    let mut spans = square();
    spans.push(((1.0, 0.0), (1.0, 1.0)));
    let (placement, sketch, mut curves, mut entities) = fixture(&spans);
    let members = [(1, false), (2, false), (3, false), (4, false), (5, false)];
    assert!(run(&placement, &sketch, &curves, &entities, &members, true)
        .0
        .is_some());
    curves[4].construction = Some(true);
    entities[4].construction = true;
    assert!(run(&placement, &sketch, &curves, &entities, &members, true)
        .0
        .is_some());
}

#[test]
fn the_combined_boundary_selects_the_center_face_of_a_grid() {
    let mut spans = Vec::new();
    for n in 0..=3 {
        let n = f64::from(n);
        spans.push(((n, 0.0), (n, 3.0)));
    }
    for n in 0..=3 {
        let n = f64::from(n);
        spans.push(((0.0, n), (3.0, n)));
    }
    let (placement, sketch, curves, entities) = fixture(&spans);
    assert_eq!(sketch.regions.len(), 9);
    let (selected, losses) = run(
        &placement,
        &sketch,
        &curves,
        &entities,
        &[(6, false), (3, false), (7, true), (2, true)],
        false,
    );
    let Some(ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. })) = selected else {
        panic!("one selected face")
    };
    assert_eq!(regions.len(), 1);
    assert!(losses.is_empty());
}

#[test]
fn a_multi_member_profile_group_composes_two_complete_faces() {
    let mut spans = square();
    spans.extend(
        square()
            .into_iter()
            .map(|(a, b)| ((a.0 + 4.0, a.1), (b.0 + 4.0, b.1))),
    );
    let (placement, sketch, curves, entities) = fixture(&spans);
    let stream = crate::ids::native_stream(&placement.id).unwrap();
    let first = selection(stream, &[(1, false), (2, false), (3, false), (4, false)]);
    let mut second = selection(stream, &[(5, false), (6, false), (7, false), (8, false)]);
    second.id = format!("{stream}:second-profile");
    second.record_index = 92;
    second.group_member_ordinal = 1;
    let selections = [first, second];
    let placements = [placement.clone()];
    let sketches = [sketch];
    let mut group = crate::test_support::extrusion::profile_group(7, 90);
    group.id = format!("{stream}:group");
    group
        .try_set_members(vec![
            crate::records::identity::Located {
                value: 91,
                offset: 0,
            },
            crate::records::identity::Located {
                value: 92,
                offset: 11,
            },
        ])
        .unwrap();
    let resolution = SketchProfileResolution {
        profile_curves: &selections,
        entities: &[],
        entity_selection_operands: &[],
        placements: &placements,
        curve_identities: &curves,
        sketches: &sketches,
        sketch_entities: &entities,
        spatial_sketches: &[],
        spatial_sketch_entities: &[],
        linear_tolerance: LINEAR,
        angular_tolerance: ANGULAR,
    };
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let scoped = ScopedExtrudeProfileResolution {
            entities: &entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: LINEAR,
            angular_tolerance: ANGULAR,
            profile_work: &work,
            ctx,
        };
        let selected = resolve(&group, &resolution.path_resolution(), scoped, false).unwrap();
        let Some(ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. })) = selected
        else {
            panic!("two selected faces")
        };
        assert_eq!(regions.len(), 2);
    });
}

#[test]
fn a_member_of_another_face_is_not_skipped_when_the_cache_omits_that_face() {
    let mut spans = square();
    spans.extend(
        square()
            .into_iter()
            .map(|(a, b)| ((a.0 + 4.0, a.1), (b.0 + 4.0, b.1))),
    );
    let (placement, mut sketch, curves, entities) = fixture(&spans);
    assert_eq!(sketch.regions.len(), 2);
    sketch.regions.retain(|region| match region {
        crate::design::profiles::SketchProfileRegion::Trimmed { outer_boundary, .. } => {
            outer_boundary
                .iter()
                .any(|usage| &usage.entity == entities[0].id())
        }
        _ => false,
    });
    assert_eq!(sketch.regions.len(), 1);
    let selected = run(
        &placement,
        &sketch,
        &curves,
        &entities,
        &[(1, false), (2, false), (3, false), (4, false), (5, false)],
        true,
    );
    assert!(selected.0.is_none());
    assert!(selected.1.is_empty());
}

#[test]
fn exterior_flag_selects_the_inner_face_whose_ring_is_also_a_hole() {
    let mut spans = square();
    spans.extend([
        ((0.5, 0.5), (1.5, 0.5)),
        ((1.5, 0.5), (1.5, 1.5)),
        ((1.5, 1.5), (0.5, 1.5)),
        ((0.5, 1.5), (0.5, 0.5)),
    ]);
    let (placement, sketch, curves, entities) = fixture(&spans);
    let (selected, losses) = run(
        &placement,
        &sketch,
        &curves,
        &entities,
        &[(5, false), (6, false), (7, false), (8, false)],
        false,
    );
    let Some(ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. })) = selected else {
        panic!("inner face selected")
    };
    assert_eq!(regions.len(), 1);
    let crate::design::profiles::SketchProfileRegion::Trimmed {
        outer_boundary,
        hole_boundaries,
    } = &regions[0]
    else {
        panic!("trimmed face")
    };
    assert_eq!(outer_boundary.len(), 4);
    assert!(hole_boundaries.is_empty());
    assert!(losses.is_empty());
}

#[test]
fn a_thirty_two_member_curve_chain_retains_the_complete_boundary() {
    let mut spans = vec![((0.0, 0.0), (30.0, 0.0))];
    for i in 0_u32..15 {
        let y = 2.0 * f64::from(i);
        spans.push(((30.0, y), (30.0, y + 2.0)));
    }
    spans.push(((30.0, 30.0), (0.0, 30.0)));
    for i in 0_u32..15 {
        let y = 30.0 - 2.0 * f64::from(i);
        spans.push(((0.0, y), (0.0, y - 2.0)));
    }
    let (placement, sketch, curves, entities) = fixture(&spans);
    let members = (1_u64..=32).map(|id| (id, false)).collect::<Vec<_>>();
    let (selected, losses) = run(&placement, &sketch, &curves, &entities, &members, false);
    let Some(ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. })) = selected else {
        panic!("complete square boundary")
    };
    assert_eq!(regions.len(), 1);
    assert!(losses.is_empty());
}
