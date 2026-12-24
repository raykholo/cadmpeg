// SPDX-License-Identifier: Apache-2.0

use super::{saved_section_arc, saved_section_arc_carrier, section_arc_geometry, BTreeMap};
use crate::decode::section::SectionGeometry;
use crate::feature::definitions::{FeatureSegment, FeatureSegmentKind};
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::{Angle, Length};

mod missing_line;

fn saved_profile_fixture() -> (SketchId, Vec<(u32, SectionGeometry)>) {
    let sketch = SketchId::mint("creo:model:sketch#917").expect("sketch identity");
    let mut geometries = Vec::new();
    geometries.push((
        30,
        SectionGeometry::arc(
            Point2::new(8.0, 8.0),
            Length::new(2.0).expect("radius"),
            Angle::new(0.0).expect("start angle"),
            Angle::new(std::f64::consts::TAU).expect("end angle"),
        )
        .expect("circle"),
    ));
    for (index, (start, end)) in [
        ([0.0, 0.0], [1.0, 0.0]),
        ([1.0, 0.0], [1.0, 1.0]),
        ([1.0, 1.0], [0.0, 1.0]),
        ([0.0, 1.0], [0.0, 0.0]),
    ]
    .into_iter()
    .enumerate()
    {
        geometries.push((
            10 + u32::try_from(index).expect("fixture value fits u32"),
            SectionGeometry::line(Point2::new(start[0], start[1]), Point2::new(end[0], end[1]))
                .expect("line"),
        ));
    }
    (sketch, geometries)
}

#[test]
fn saved_profile_collections_preserve_circle_and_line_order() {
    let (sketch, geometries) = saved_profile_fixture();
    let profiles = crate::decode::with_service_context(|ctx| {
        super::saved_profile_chains(ctx, &sketch, &geometries)
    })
    .expect("admitted profiles");
    assert_eq!(profiles.len(), 2);
    assert_eq!(
        profiles[0][0].entity.as_str(),
        "creo:featdefs:sketch_entity#917:30"
    );
    assert_eq!(profiles[1].len(), 4);
    assert_eq!(
        profiles[1][0].entity.as_str(),
        "creo:featdefs:sketch_entity#917:10"
    );
}

#[test]
fn numerical_ranges_section_arc_radius_agreement_has_no_length_floor() {
    let segment = FeatureSegment {
        kind: FeatureSegmentKind::Arc([1, 2]),
        directions: [None; 3],
        center_id: Some(3),
        arc_orientation: Some(0),
        vertical_horizontal: None,
        radius_ref: None,
        radius2_ref: None,
        construction: false,
        external_id: 4,
        body: Vec::new(),
        offset: 9,
    };
    for radius in [1e-10, 1.0, 1e100] {
        for (factor, accepted) in [(1.0, true), (5.0, false)] {
            let points =
                BTreeMap::from([(1, [radius, 0.]), (2, [0., factor * radius]), (3, [0., 0.])]);
            assert_eq!(section_arc_geometry(&points, &segment).is_some(), accepted);
        }
    }
}

#[test]
fn numerical_ranges_saved_section_arc_rejects_different_tiny_radii() {
    use crate::feature::definitions::{
        DefinitionIdentity, FeatureDefinition, FeatureOrderRow, FeatureOrderTable, FeatureSavedArc,
        FeatureSavedEntity, FeatureSavedSection,
    };
    let segment = FeatureSegment {
        kind: FeatureSegmentKind::Arc([1, 2]),
        directions: [None; 3],
        center_id: Some(3),
        arc_orientation: Some(0),
        vertical_horizontal: None,
        radius_ref: None,
        radius2_ref: None,
        construction: false,
        external_id: 4,
        body: Vec::new(),
        offset: 9,
    };
    for factor in [1.0, 5.0] {
        let radius = 1e-10;
        let definition = FeatureDefinition {
            identity: DefinitionIdentity::Parsed {
                schema_id: std::num::NonZeroU32::new(5),
                owner_feature_id: Some(6),
            },
            body: Vec::new(),
            parameter_frames: Vec::new(),
            outlines: Vec::new(),
            variables: None,
            segments: None,
            trim_entities: None,
            trim_vertices: None,
            order_table: Some(FeatureOrderTable {
                declared_count: 1,
                has_prototype: false,
                entity_ref: None,
                first_row: None,
                rows: vec![FeatureOrderRow {
                    external_id: 4,
                    internal_id: 30,
                    bitmask: 0,
                    offset: 10,
                }],
                offset: 8,
            }),
            section_3d: None,
            dimensions: None,
            relations: None,
            saved_section: Some(FeatureSavedSection {
                entities: vec![FeatureSavedEntity::Arc(FeatureSavedArc {
                    entity_id: 30,
                    center: [Some(0.), Some(0.), Some(0.)],
                    radius: None,
                    endpoints: [
                        [Some(radius), Some(0.), Some(0.)],
                        [Some(0.), Some(radius * factor), Some(0.)],
                    ],
                    parameters: [None; 2],
                    body: Vec::new(),
                    offset: 20,
                })],
                offset: 18,
            }),
            offset: 0,
        };
        assert_eq!(
            saved_section_arc_carrier(&definition, &segment).is_some(),
            factor == 1.0
        );
    }
}

#[test]
fn numerical_ranges_saved_arc_entity_checks_endpoint_radii() {
    use crate::feature::definitions::{FeatureSavedArc, FeatureSavedEntity};
    const RADIUS: f64 = 1e-10;
    for (factor, accepted) in [(1.0, true), (5.0, false)] {
        let arc = FeatureSavedEntity::Arc(FeatureSavedArc {
            entity_id: 30,
            center: [Some(0.); 3],
            radius: Some(RADIUS),
            endpoints: [
                [Some(RADIUS), Some(0.), Some(0.)],
                [Some(0.), Some(RADIUS * factor), Some(0.)],
            ],
            parameters: [None; 2],
            body: Vec::new(),
            offset: 0,
        });
        assert_eq!(
            super::saved_section_entity_geometry(&arc).is_some(),
            accepted
        );
    }
}

#[test]
fn saved_arc_entity_runs_from_its_first_endpoint_and_checks_its_parameters() {
    use crate::feature::definitions::{FeatureSavedArc, FeatureSavedEntity};
    use std::f64::consts::{FRAC_PI_2, PI};
    let arc = |parameters| {
        FeatureSavedEntity::Arc(FeatureSavedArc {
            entity_id: 30,
            center: [Some(0.0); 3],
            radius: Some(2.0),
            endpoints: [
                [Some(0.0), Some(-2.0), Some(0.0)],
                [Some(-2.0), Some(0.0), Some(0.0)],
            ],
            parameters,
            body: Vec::new(),
            offset: 0,
        })
    };
    let read = SectionGeometry::arc(
        Point2::new(0.0, 0.0),
        Length::new(2.0).expect("length"),
        Angle::new(-FRAC_PI_2).expect("angle"),
        Angle::new(PI).expect("angle"),
    )
    .expect("arc");
    for parameters in [[None; 2], [Some(3.0 * FRAC_PI_2), Some(PI)]] {
        assert_eq!(
            super::saved_section_entity_geometry(&arc(parameters)),
            Some((30, read.clone(), 0))
        );
    }
    assert_eq!(
        super::saved_section_entity_geometry(&arc([Some(PI), Some(3.0 * FRAC_PI_2)])),
        None
    );
}

fn saved_arc_carrier_definition(
    center: [Option<f64>; 3],
    radius: Option<f64>,
) -> (
    crate::feature::definitions::FeatureDefinition,
    FeatureSegment,
) {
    use crate::feature::definitions::{
        DefinitionIdentity, FeatureDefinition, FeatureOrderRow, FeatureOrderTable, FeatureSavedArc,
        FeatureSavedEntity, FeatureSavedSection,
    };
    let segment = FeatureSegment {
        kind: FeatureSegmentKind::Arc([1, 2]),
        directions: [None; 3],
        center_id: Some(3),
        arc_orientation: Some(0),
        vertical_horizontal: None,
        radius_ref: None,
        radius2_ref: None,
        construction: false,
        external_id: 4,
        body: Vec::new(),
        offset: 9,
    };
    let definition = FeatureDefinition {
        identity: DefinitionIdentity::Parsed {
            schema_id: std::num::NonZeroU32::new(5),
            owner_feature_id: Some(6),
        },
        body: Vec::new(),
        parameter_frames: Vec::new(),
        outlines: Vec::new(),
        variables: None,
        segments: None,
        trim_entities: None,
        trim_vertices: None,
        order_table: Some(FeatureOrderTable {
            declared_count: 1,
            has_prototype: false,
            entity_ref: None,
            first_row: None,
            rows: vec![FeatureOrderRow {
                external_id: 4,
                internal_id: 30,
                bitmask: 0,
                offset: 10,
            }],
            offset: 8,
        }),
        section_3d: None,
        dimensions: None,
        relations: None,
        saved_section: Some(FeatureSavedSection {
            entities: vec![FeatureSavedEntity::Arc(FeatureSavedArc {
                entity_id: 30,
                center,
                radius,
                endpoints: [
                    [Some(1.0), Some(0.0), Some(0.0)],
                    [Some(0.0), Some(1.0), Some(0.0)],
                ],
                parameters: [None; 2],
                body: Vec::new(),
                offset: 20,
            })],
            offset: 18,
        }),
        offset: 0,
    };
    (definition, segment)
}

#[test]
fn saved_arc_nonfinite_stored_radius_is_not_a_carrier() {
    let (definition, segment) = saved_arc_carrier_definition([Some(0.0); 3], Some(f64::INFINITY));
    assert!(saved_section_arc_carrier(&definition, &segment).is_none());
}

#[test]
fn saved_arc_nonfinite_stored_center_is_not_a_carrier() {
    let (definition, segment) =
        saved_arc_carrier_definition([Some(f64::NAN), Some(0.0), Some(0.0)], Some(2.0));
    assert!(saved_section_arc_carrier(&definition, &segment).is_none());
}

#[test]
fn saved_arc_overflowing_endpoint_radius_is_not_geometry() {
    let (mut definition, segment) = saved_arc_carrier_definition([Some(0.0); 3], Some(2.0));
    let Some(crate::feature::definitions::FeatureSavedEntity::Arc(arc)) = definition
        .saved_section
        .as_mut()
        .and_then(|section| section.entities.first_mut())
    else {
        panic!("saved arc fixture");
    };
    arc.endpoints[0] = [Some(f64::MAX), Some(f64::MAX), Some(0.0)];
    arc.endpoints[1] = [Some(0.0), Some(2.0), Some(0.0)];
    assert!(saved_section_arc(&definition, &segment).is_none());
}

#[test]
fn only_an_arc_dropped_for_its_parameters_without_a_segment_row_is_unread() {
    use crate::feature::definitions::{FeatureSavedArc, FeatureSavedEntity};
    use std::f64::consts::PI;
    let (definition, _) = saved_arc_carrier_definition([Some(0.0); 3], Some(2.0));
    let arc = |entity_id, parameters| {
        FeatureSavedEntity::Arc(FeatureSavedArc {
            entity_id,
            center: [Some(0.0); 3],
            radius: Some(2.0),
            endpoints: [
                [Some(0.0), Some(-2.0), Some(0.0)],
                [Some(-2.0), Some(0.0), Some(0.0)],
            ],
            parameters,
            body: Vec::new(),
            offset: 0,
        })
    };
    let wrong = [Some(PI), Some(PI)];
    assert!(super::saved_arc_dropped_for_parameters(
        &definition,
        &arc(30, wrong)
    ));
    assert!(!super::saved_arc_dropped_for_parameters(
        &definition,
        &arc(30, [None; 2])
    ));
}

#[test]
fn a_saved_point_is_section_point_geometry() {
    use crate::feature::definitions::{FeatureSavedEntity, FeatureSavedPoint};
    let point = |position| {
        FeatureSavedEntity::Point(FeatureSavedPoint {
            entity_id: 3,
            position,
            body: Vec::new(),
            offset: 20,
        })
    };
    let (id, geometry, offset) =
        super::saved_section_entity_geometry(&point([Some(-40.0), Some(20.0), Some(0.0)]))
            .expect("point geometry");
    assert_eq!((id, offset), (3, 20));
    let expected = SectionGeometry::point(Point2::new(-40.0, 20.0)).expect("point");
    assert!(geometry == expected);
    assert!(super::saved_section_entity_geometry(&point([Some(-40.0), None, None])).is_none());
}
