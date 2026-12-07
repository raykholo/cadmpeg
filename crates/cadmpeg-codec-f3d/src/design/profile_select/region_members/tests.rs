// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::design::profiles::SketchProfileRegion;
use crate::design::sketches::{SketchFrame, SketchGeometry};
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::math::{Point2, Point3, Vector3};

fn xy_frame() -> SketchFrame {
    SketchFrame::new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
    )
    .unwrap()
}

fn sketch_of(id: SketchId) -> Sketch {
    Sketch {
        id,
        name: None,
        visible: None,
        frame: xy_frame(),
        profiles: Vec::new(),
        native_ref: None,
    }
}

fn curve_identity(primary: u32, tail_marker: Option<u8>) -> SketchCurveIdentity {
    SketchCurveIdentity {
        id: format!("stream:curve-{primary}"),
        record_index: primary,
        owner_reference: Some(42),
        geometry_group: None,
        class_tag: "450".to_owned().try_into().unwrap(),
        byte_offset: 0,
        geometry_offset: 0,
        entity_genesis: None,
        primary_id: u64::from(primary).try_into().unwrap(),
        secondary_id: 0,
        geometry: None,
        planar_z_noise: None,
        tail_marker,
        construction: None,
    }
}

/// A selection that lists curves `1..=listed` as one counted ring.
fn operand(listed: u32) -> DesignSketchProfileOperand {
    let members = (1..=listed).map(|primary| cadmpeg_core::json!({"kind_offset":0,"curve_primary_id":primary,"curve_primary_id_offset":0,"incidence_words_offset":0,"incidence_words":[0,0,0,0,1,1,0,0],"kind":3})).collect::<Vec<_>>();
    cadmpeg_core::serde_erase::json::from_value(cadmpeg_core::json!({
        "scope_reference_ordinal":0,"record_index":1,"byte_offset":0,"class_tag":"411","asset_id":"00000000-0000-0000-0000-000000000001","asset_id_offset":1,"entity_id":"1_42","entity_suffix":42,"entity_reference_offset":2,"paired_class_tag":"262","paired_byte_offset":3,
        "region_selection":{"record_index":4,"byte_offset":0,"class_tag":"382","region_count_offset":0,"regions":[{"member_count_offset":0,"members":members}],"companion_class_tag":"291","companion_byte_offset":0}
    })).unwrap()
}

fn circle_and_crossing_line() -> (
    Sketch,
    Vec<SketchEntity>,
    Vec<SketchCurveIdentity>,
    DesignSketchProfileOperand,
) {
    let id = SketchId::mint("synthetic:test:sketch#counted-revolve").unwrap();
    let entities = vec![
        SketchEntity::new(
            crate::ids::neutral_sketch_curve_id(&id, 1, 0),
            id.clone(),
            SketchGeometry::circle(
                Point2::new(0., 0.),
                cadmpeg_ir::scalar::Length::new(1.).unwrap(),
            )
            .unwrap(),
        ),
        SketchEntity::new(
            crate::ids::neutral_sketch_curve_id(&id, 2, 0),
            id.clone(),
            SketchGeometry::line(Point2::new(-2., 0.), Point2::new(2., 0.)).unwrap(),
        ),
    ];
    let mut profile = operand(2);
    let members = &mut profile.region_selection.as_mut().unwrap().regions[0].members;
    members[0].incidence_values = [1, 2].map(|value| value.try_into().unwrap());
    members[1].incidence_values = [2, 3].map(|value| value.try_into().unwrap());
    (
        sketch_of(id),
        entities,
        vec![curve_identity(1, None), curve_identity(2, None)],
        profile,
    )
}

#[test]
fn a_two_member_counted_revolve_ring_selects_trimmed_pieces() {
    let (sketch, entities, curves, profile) = circle_and_crossing_line();
    crate::test_support::with_decode_context(|ctx| {
        let work = crate::design::geometry::ProfileGeometryWork::new();
        let selected = crate::design::profile_select::resolved_sketch_profile_regions(
            "stream",
            &profile,
            &sketch,
            &curves,
            &entities,
            crate::design::profile_select::ProfilePartitionResolution {
                linear_tolerance: 1.0e-7,
                profile_work: &work,
                ctx,
            },
        )
        .unwrap()
        .unwrap();
        let [SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        }] = selected.as_slice()
        else {
            panic!("one trimmed region");
        };
        assert!(hole_boundaries.is_empty());
        assert_eq!(outer_boundary.len(), 2);
        let line = outer_boundary
            .iter()
            .find(|usage| usage.entity == *entities[1].id())
            .unwrap();
        let [start, end] = line.parameter_range.endpoints();
        assert!((start - 0.25).abs() < 1.0e-7);
        assert!((end - 0.75).abs() < 1.0e-7);
        assert!(!line.reversed);
        let circle = outer_boundary
            .iter()
            .find(|usage| usage.entity == *entities[0].id())
            .unwrap();
        let [start, end] = circle.parameter_range.endpoints();
        assert!(start.abs() < 1.0e-7);
        assert!((end - std::f64::consts::PI).abs() < 1.0e-7);
        assert!(!circle.reversed);
        assert!(work.losses().iter().any(|loss| loss.code
            == crate::loss::F3dLossCode::FeatureProfilePiecePartitionAssumed.kind()));
    });
}

#[test]
fn a_counted_revolve_ring_with_a_wrong_partition_selects_nothing() {
    let (sketch, entities, curves, mut profile) = circle_and_crossing_line();
    profile.region_selection.as_mut().unwrap().regions[0].members[1].incidence_values =
        [2, 4].map(|value| value.try_into().unwrap());
    crate::test_support::with_decode_context(|ctx| {
        let work = crate::design::geometry::ProfileGeometryWork::new();
        assert!(
            crate::design::profile_select::resolved_sketch_profile_regions(
                "stream",
                &profile,
                &sketch,
                &curves,
                &entities,
                crate::design::profile_select::ProfilePartitionResolution {
                    linear_tolerance: 1.0e-7,
                    profile_work: &work,
                    ctx,
                },
            )
            .unwrap()
            .is_none()
        );
        assert!(work.losses().is_empty());
    });
}

#[test]
fn a_counted_revolve_ring_ignores_an_unnamed_split_with_a_loss() {
    let (sketch, mut entities, mut curves, profile) = circle_and_crossing_line();
    entities.push(SketchEntity::new(
        crate::ids::neutral_sketch_curve_id(&sketch.id, 3, 0),
        sketch.id.clone(),
        SketchGeometry::line(Point2::new(0.0, -2.0), Point2::new(0.0, 2.0)).unwrap(),
    ));
    entities[2].native_ref = Some("stream:curve-3".to_owned());
    curves.push(curve_identity(3, Some(1)));
    crate::test_support::with_decode_context(|ctx| {
        let work = crate::design::geometry::ProfileGeometryWork::new();
        let histories = std::collections::HashMap::new();
        let resolution = crate::design::profile_select::ExtrudeProfileResolution {
            entities: &entities,
            spatial_sketches: &[],
            spatial_entities: &[],
            histories: &[],
            scope_histories: &histories,
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        }
        .scoped(&[]);
        assert!(
            resolve("stream", &profile, &sketch, &curves, &entities, resolution, false)
                .unwrap()
                .is_none()
        );
        let mut losses = Vec::new();
        let selected = super::super::resolve_named_swept_profile(
            "stream",
            &profile,
            &sketch,
            &curves,
            &entities,
            resolution,
            &mut losses,
        )
        .unwrap()
        .unwrap();
        let PlanarProfileRef::SketchRegions { regions, .. } = selected else {
            panic!("trimmed region")
        };
        let [SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        }] = regions.as_slice()
        else {
            panic!("one region")
        };
        assert!(hole_boundaries.is_empty());
        assert_eq!(outer_boundary.len(), 2);
        for (entity, expected) in [
            (&entities[0], [0.0, std::f64::consts::PI]),
            (&entities[1], [0.25, 0.75]),
        ] {
            let usage = outer_boundary
                .iter()
                .find(|usage| usage.entity == *entity.id())
                .unwrap();
            assert!(!usage.reversed);
            for (actual, expected) in usage.parameter_range.endpoints().into_iter().zip(expected) {
                assert!((actual - expected).abs() < 1.0e-7);
            }
        }
        assert_eq!(losses.len(), 1);
        assert_eq!(
            losses[0].code,
            crate::loss::F3dLossCode::FeatureProfileUnnamedSplitIgnored.kind()
        );
    });
}
