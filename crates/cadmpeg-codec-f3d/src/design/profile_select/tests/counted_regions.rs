// SPDX-License-Identifier: Apache-2.0
//! The regions of a counted profile-region selection.

use super::*;
use crate::design::profile_select::ScopedExtrudeProfileResolution;
use crate::design::profiles::PlanarProfileRef;
use crate::records::feature::emboss::{DesignEmbossConstruction, DesignEmbossControlWords};
use crate::records::feature::scope::{
    DesignBaseFlangeScope, DesignExtrudeScope, DesignParameterScope, DesignScopePayload,
    DesignScopePayloadMut, DesignSweepScope,
};
use crate::records::topology::sketch_profile::DesignSketchProfileOperand;

/// A scope of each kind that holds a sketch profile operand.
fn scopes(operand: &DesignSketchProfileOperand) -> [DesignParameterScope; 4] {
    let scope =
        |payload: DesignScopePayload| DesignParameterScope::empty("stream:scope", payload, 7);
    let owner = |value| crate::records::identity::Located { value, offset: 0 };
    let mut emboss = scope(DesignScopePayload::Emboss(None));
    if let DesignScopePayloadMut::Emboss(slot) = emboss.payload_mut() {
        *slot = Some(DesignEmbossConstruction {
            control_words: DesignEmbossControlWords::One([0]),
            native_pair: None,
            additional_native_pairs: None,
            depth_owner: owner(90),
            auxiliary_group: owner(91),
            horizontal_owner: owner(92),
            rotation_owner: owner(93),
            face_group: owner(94),
            vertical_owner: owner(95),
            profile_group: owner(96),
            sketch_profile: Some(operand.clone()),
        });
    }
    [
        scope(DesignScopePayload::Extrude(Some(DesignExtrudeScope {
            extrude_profile: Some(operand.clone()),
            ..DesignExtrudeScope::default()
        }))),
        scope(DesignScopePayload::BaseFlange(Some(
            DesignBaseFlangeScope {
                base_flange_profile: Some(operand.clone()),
                ..DesignBaseFlangeScope::default()
            },
        ))),
        scope(DesignScopePayload::Sweep(Some(DesignSweepScope {
            sweep_profile: Some(operand.clone()),
            ..DesignSweepScope::default()
        }))),
        emboss,
    ]
}

#[test]
fn planar_profile_regions_resolve_by_persistent_curve_members() {
    let placement = placement();
    let sketch = neutral_sketch_id(&placement);
    let curves = [curve(30, 100, 101), curve(31, 200, 201)];
    let first_entity = neutral_sketch_curve_id(&sketch, 100, 101);
    let second_entity = neutral_sketch_curve_id(&sketch, 200, 201);
    let sketch_entities = [
        SketchEntity::new(
            first_entity.clone(),
            sketch.clone(),
            SketchGeometry::line(Point2::new(0.0, 0.0), Point2::new(1.0, 0.0)).unwrap(),
        ),
        SketchEntity::new(
            second_entity.clone(),
            sketch.clone(),
            SketchGeometry::line(Point2::new(0.0, 1.0), Point2::new(1.0, 1.0)).unwrap(),
        ),
    ];
    let mut source = Sketch {
        profile_tolerance: None,
        regions: Vec::new(),
        id: sketch.clone(),
        name: None,
        visible: None,
        frame: crate::design::test_support::sketch_frame(),
        profiles: vec![
            vec![SketchEntityUse {
                entity: first_entity.clone(),
                reversed: false,
            }],
            vec![SketchEntityUse {
                entity: second_entity.clone(),
                reversed: false,
            }],
        ],
        native_ref: None,
    };
    let operand = DesignSketchProfileOperand::try_new(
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
            entity_id: placement.entity_id,
            entity_reference_offset: 80,
            compact_tail_flags: None,
            region_selection: Some(DesignSketchProfileRegionSelection {
                atomic_regions: Vec::new(),
                record_index: 11,
                byte_offset: 0,
                class_tag: crate::records::references::DesignClassTag::try_from("301".to_owned())
                    .unwrap(),
                region_count_offset: 0,
                regions: vec![
                    DesignSketchProfileRegion {
                        member_count_offset: 0,
                        region_ordinal: 0,
                        hole: false,
                        members: vec![profile_region_member(200)],
                    },
                    DesignSketchProfileRegion {
                        member_count_offset: 0,
                        region_ordinal: 1,
                        hole: false,
                        members: vec![profile_region_member(100)],
                    },
                ],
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
    .unwrap();

    assert_eq!(
        resolved_sketch_profile_regions(
            "stream",
            &operand,
            &source,
            &curves,
            &sketch_entities,
            false
        ),
        Some(vec![
            SketchProfileRegion::loops(1, vec![]).unwrap(),
            SketchProfileRegion::loops(0, vec![]).unwrap(),
        ])
    );

    let mut paired = operand.clone();
    for region in &mut paired.region_selection.as_mut().unwrap().regions {
        for member in &mut region.members {
            member.curve_secondary_id =
                std::num::NonZeroU32::new(member.curve_primary_id.get() + 1);
        }
    }
    assert_eq!(
        resolved_sketch_profile_regions(
            "stream",
            &paired,
            &source,
            &curves,
            &sketch_entities,
            false
        ),
        Some(vec![
            SketchProfileRegion::loops(1, vec![]).unwrap(),
            SketchProfileRegion::loops(0, vec![]).unwrap()
        ])
    );
    paired.region_selection.as_mut().unwrap().regions[0].members[0].curve_secondary_id =
        std::num::NonZeroU32::new(999);
    assert!(resolved_sketch_profile_regions(
        "stream",
        &paired,
        &source,
        &curves,
        &sketch_entities,
        false
    )
    .is_none());

    let outer = |region: &cadmpeg_ir::design::selection::SketchRegion| {
        assert!(region.holes.is_empty());
        region
            .outer
            .iter()
            .map(|usage| usage.entity.clone())
            .collect::<Vec<_>>()
    };
    for scope in scopes(&operand) {
        let mut scopes = [scope];
        let placements = [super::placement()];
        crate::design::swept_selections::bind_operand_regions(
            &mut scopes,
            &crate::design::swept_selections::OperandSources {
                groups: &[],
                placements: &placements,
                curves: &curves,
                sketches: std::slice::from_ref(&source),
                entities: &sketch_entities,
                arrangements: &cadmpeg_ir::design::regions::Arrangements::default(),
            },
        );
        let [bound] = scopes[0].profile_regions.as_slice() else {
            panic!(
                "expected the regions of one operand of {:?}",
                scopes[0].kind()
            )
        };
        assert_eq!(bound.record_index, 10);
        assert_eq!(bound.selected.sketch, sketch);
        assert_eq!(
            bound.selected.regions.iter().map(outer).collect::<Vec<_>>(),
            [[second_entity.clone()], [first_entity.clone()]]
        );
    }

    let one_region = |holes: [bool; 2]| {
        let mut operand = operand.clone();
        let selection = operand.region_selection.as_mut().expect("region selection");
        for (region, hole) in selection.regions.iter_mut().zip(holes) {
            region.region_ordinal = 0;
            region.hole = hole;
        }
        resolved_sketch_profile_regions(
            "stream",
            &operand,
            &source,
            &curves,
            &sketch_entities,
            false,
        )
    };
    assert_eq!(
        one_region([false, true]),
        Some(vec![SketchProfileRegion::loops(1, vec![0]).unwrap()])
    );
    assert_eq!(
        one_region([true, false]),
        Some(vec![SketchProfileRegion::loops(0, vec![1]).unwrap()])
    );
    assert_eq!(one_region([true, true]), None);
    assert_eq!(one_region([false, false]), None);

    let mut mixed_region = operand.clone();
    mixed_region
        .region_selection
        .as_mut()
        .expect("region selection")
        .regions[0]
        .members
        .push(profile_region_member(100));
    assert!(resolved_sketch_profile_regions(
        "stream",
        &mixed_region,
        &source,
        &curves,
        &sketch_entities,
        false
    )
    .is_none());

    source.profiles[1].push(SketchEntityUse {
        entity: first_entity,
        reversed: false,
    });
    source.profiles[0].push(SketchEntityUse {
        entity: second_entity,
        reversed: false,
    });
    assert!(resolved_sketch_profile_regions(
        "stream",
        &operand,
        &source,
        &curves,
        &sketch_entities,
        false
    )
    .is_none());
}

#[test]
fn counted_selection_binds_a_partial_interval_without_a_whole_curve_loop() {
    let placement = placement();
    let id = neutral_sketch_id(&placement);
    let identities = (0..4)
        .map(|i| curve(30 + i, 100 + u64::from(i), 0))
        .collect::<Vec<_>>();
    let entities = [
        ((-1.0, 0.0), (3.0, 0.0)),
        ((2.0, 0.0), (2.0, 2.0)),
        ((2.0, 2.0), (0.0, 2.0)),
        ((0.0, 2.0), (0.0, 0.0)),
    ]
    .into_iter()
    .enumerate()
    .map(|(i, (a, b))| {
        SketchEntity::new(
            neutral_sketch_curve_id(&id, 100 + u64::try_from(i).unwrap(), 0),
            id.clone(),
            SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
        )
    })
    .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &id, &entities, 1.0e-7)
    })
    .unwrap();
    assert!(closed.profiles.is_empty());
    let sketch = Sketch {
        id,
        name: None,
        visible: None,
        native_ref: None,
        frame: crate::design::test_support::sketch_frame(),
        profiles: closed.profiles,
        regions: closed.regions,
        profile_tolerance: Some(1.0e-7),
    };
    let members = (0..4)
        .map(|i| {
            let mut member = profile_region_member(100 + i);
            member.incidence_flag = false;
            member.incidence_values = if i == 0 {
                [2_u32.try_into().unwrap(), 3_u32.try_into().unwrap()]
            } else {
                [1_u32.try_into().unwrap(); 2]
            };
            member
        })
        .collect();
    let operand = DesignSketchProfileOperand::try_new(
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
            entity_id: placement.entity_id.clone(),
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
                    members,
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
            paired_byte_offset: 512,
        },
    )
    .unwrap();
    let selected =
        resolved_sketch_profile_regions("stream", &operand, &sketch, &identities, &entities, false)
            .expect("partial profile binds");
    assert_eq!(selected, sketch.regions);
    let scope = scopes(&operand).into_iter().next().unwrap();
    let mut profile_group = group();
    profile_group.operand_role =
        crate::records::topology::construction::DesignConstructionOperandRole::Other(
            DesignOperandRole::PROFILE,
        );
    let held =
        PlanarProfileRef::sketch_selection(sketch.id.clone(), vec![profile_group.id.clone()])
            .unwrap();
    profile_group
        .try_set_members(vec![crate::records::identity::Located {
            value: operand.record_index,
            offset: 0,
        }])
        .unwrap();
    let sources = super::super::SketchCurveSelectionResolution {
        groups: std::slice::from_ref(&profile_group),
        operands: &[],
        profile_curves: &[],
        placements: std::slice::from_ref(&placement),
        curve_identities: &identities,
        sketches: std::slice::from_ref(&sketch),
        sketch_entities: &entities,
        spatial_sketches: &[],
        spatial_sketch_entities: &[],
    };
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let scoped = ScopedExtrudeProfileResolution {
            entities: &entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        };
        let selected =
            super::super::resolve_named_sketch_frame(&held, &scope, &sources, scoped).unwrap();
        assert!(matches!(
            selected,
            Some(crate::design::profiles::ProfileRef::Planar(
                PlanarProfileRef::SketchRegions { .. }
            ))
        ));
        let whole_sketch = PlanarProfileRef::Sketch(sketch.id.clone());
        assert!(
            super::super::resolve_named_sketch_frame(&whole_sketch, &scope, &sources, scoped)
                .unwrap()
                .is_none()
        );
        let foreign = PlanarProfileRef::sketch_selection(
            sketch.id.clone(),
            vec!["stream:other-group".into()],
        )
        .unwrap();
        assert!(
            super::super::resolve_named_sketch_frame(&foreign, &scope, &sources, scoped)
                .unwrap()
                .is_none()
        );
    });
}

#[test]
fn counted_coincident_members_select_one_complete_inner_face() {
    let placement = placement();
    let id = neutral_sketch_id(&placement);
    let outer = [
        ((0.0, 0.0), (3.0, 0.0)),
        ((3.0, 0.0), (3.0, 3.0)),
        ((3.0, 3.0), (0.0, 3.0)),
        ((0.0, 3.0), (0.0, 0.0)),
    ];
    let inner = [
        ((1.0, 1.0), (2.0, 1.0)),
        ((2.0, 1.0), (2.0, 2.0)),
        ((2.0, 2.0), (1.0, 2.0)),
        ((1.0, 2.0), (1.0, 1.0)),
    ];
    let spans = outer
        .into_iter()
        .chain(inner)
        .chain(inner)
        .collect::<Vec<_>>();
    let identities = (0..12)
        .map(|i| curve(30 + i, 100 + u64::from(i), 0))
        .collect::<Vec<_>>();
    let entities = spans
        .into_iter()
        .enumerate()
        .map(|(i, (a, b))| {
            SketchEntity::new(
                neutral_sketch_curve_id(&id, 100 + u64::try_from(i).unwrap(), 0),
                id.clone(),
                SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &id, &entities, 1.0e-7)
    })
    .unwrap();
    let sketch = Sketch {
        id,
        name: None,
        visible: None,
        native_ref: None,
        frame: crate::design::test_support::sketch_frame(),
        profiles: closed.profiles,
        regions: closed.regions,
        profile_tolerance: Some(1.0e-7),
    };
    let members = (104..112).map(profile_region_member).collect();
    let operand = DesignSketchProfileOperand::try_new(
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
            entity_id: placement.entity_id,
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
                    members,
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
            paired_byte_offset: 512,
        },
    )
    .unwrap();

    assert!(resolved_sketch_profile_regions(
        "stream",
        &operand,
        &sketch,
        &identities,
        &entities,
        false
    )
    .is_none());
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let resolution = ScopedExtrudeProfileResolution {
            entities: &entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        };
        let selected = super::super::region_members::resolve(
            "stream",
            &operand,
            &sketch,
            &identities,
            &entities,
            resolution,
            false,
        )
        .unwrap()
        .expect("counted complete face");
        let PlanarProfileRef::SketchRegions { regions, .. } = selected else {
            panic!("selected regions")
        };
        assert_eq!(regions.len(), 1);
    });
}

#[test]
fn counted_selection_combines_a_coincident_face_and_a_partial_interval_face() {
    let placement = placement();
    let id = neutral_sketch_id(&placement);
    let outer = [
        ((0.0, 0.0), (3.0, 0.0)),
        ((3.0, 0.0), (3.0, 3.0)),
        ((3.0, 3.0), (0.0, 3.0)),
        ((0.0, 3.0), (0.0, 0.0)),
    ];
    let inner = [
        ((1.0, 1.0), (2.0, 1.0)),
        ((2.0, 1.0), (2.0, 2.0)),
        ((2.0, 2.0), (1.0, 2.0)),
        ((1.0, 2.0), (1.0, 1.0)),
    ];
    let partial = [
        ((4.0, 0.0), (8.0, 0.0)),
        ((7.0, 0.0), (7.0, 2.0)),
        ((7.0, 2.0), (5.0, 2.0)),
        ((5.0, 2.0), (5.0, 0.0)),
    ];
    let spans = outer
        .into_iter()
        .chain(inner)
        .chain(inner)
        .chain(partial)
        .collect::<Vec<_>>();
    let identities = (0..16)
        .map(|i| curve(30 + i, 100 + u64::from(i), 0))
        .collect::<Vec<_>>();
    let entities = spans
        .into_iter()
        .enumerate()
        .map(|(i, (a, b))| {
            SketchEntity::new(
                neutral_sketch_curve_id(&id, 100 + u64::try_from(i).unwrap(), 0),
                id.clone(),
                SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &id, &entities, 1.0e-7)
    })
    .unwrap();
    let sketch = Sketch {
        id,
        name: None,
        visible: None,
        native_ref: None,
        frame: crate::design::test_support::sketch_frame(),
        profiles: closed.profiles,
        regions: closed.regions,
        profile_tolerance: Some(1.0e-7),
    };
    let members = (104..112).map(profile_region_member).collect();
    let mut operand = DesignSketchProfileOperand::try_new(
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
            entity_id: placement.entity_id,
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
                    members,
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
            paired_byte_offset: 512,
        },
    )
    .unwrap();

    let mut partial_members = (112..116).map(profile_region_member).collect::<Vec<_>>();
    partial_members[0].incidence_values = [2_u32.try_into().unwrap(), 3_u32.try_into().unwrap()];
    operand
        .region_selection
        .as_mut()
        .unwrap()
        .regions
        .push(DesignSketchProfileRegion {
            member_count_offset: 0,
            region_ordinal: 1,
            hole: false,
            members: partial_members,
        });

    assert!(resolved_sketch_profile_regions(
        "stream",
        &operand,
        &sketch,
        &identities,
        &entities,
        false
    )
    .is_none());
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let resolution = ScopedExtrudeProfileResolution {
            entities: &entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        };
        let selected = super::super::region_members::resolve(
            "stream",
            &operand,
            &sketch,
            &identities,
            &entities,
            resolution,
            false,
        )
        .unwrap()
        .expect("counted complete face");
        let PlanarProfileRef::SketchRegions { regions, .. } = selected else {
            panic!("selected regions")
        };
        assert_eq!(regions.len(), 2);
    });
}

#[test]
fn counted_nested_regions_share_a_directed_hole_without_identity_uniqueness() {
    let placement = placement();
    let id = neutral_sketch_id(&placement);
    let outer = [
        ((-1.0, 0.0), (4.0, 0.0)),
        ((3.0, 0.0), (3.0, 3.0)),
        ((3.0, 3.0), (1.5, 3.0)),
        ((1.5, 3.0), (0.0, 3.0)),
        ((0.0, 3.0), (0.0, 0.0)),
    ];
    let inner = [
        ((1.0, 1.0), (2.0, 1.0)),
        ((2.0, 1.0), (2.0, 2.0)),
        ((2.0, 2.0), (1.0, 2.0)),
        ((1.0, 2.0), (1.0, 1.0)),
    ];
    let spans = outer.into_iter().chain(inner).collect::<Vec<_>>();
    let identities = (0..9)
        .map(|i| curve(30 + i, 100 + u64::from(i), 0))
        .collect::<Vec<_>>();
    let entities = spans
        .into_iter()
        .enumerate()
        .map(|(i, (a, b))| {
            SketchEntity::new(
                neutral_sketch_curve_id(&id, 100 + u64::try_from(i).unwrap(), 0),
                id.clone(),
                SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &id, &entities, 1.0e-7)
    })
    .unwrap();
    let sketch = Sketch {
        id,
        name: None,
        visible: None,
        native_ref: None,
        frame: crate::design::test_support::sketch_frame(),
        profiles: closed.profiles,
        regions: closed.regions,
        profile_tolerance: Some(1.0e-7),
    };
    let members = (105..109).map(profile_region_member).collect();
    let mut operand = DesignSketchProfileOperand::try_new(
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
            entity_id: placement.entity_id,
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
                    members,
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
            paired_byte_offset: 512,
        },
    )
    .unwrap();

    let mut exterior = (100..105).map(profile_region_member).collect::<Vec<_>>();
    exterior[0].incidence_values = [2_u32.try_into().unwrap(), 3_u32.try_into().unwrap()];
    let mut hole = (105..109).map(profile_region_member).collect::<Vec<_>>();
    for member in &mut hole {
        member.incidence_flag = true;
    }
    let selection = operand.region_selection.as_mut().unwrap();
    selection.regions.extend([
        DesignSketchProfileRegion {
            member_count_offset: 0,
            region_ordinal: 1,
            hole: false,
            members: exterior,
        },
        DesignSketchProfileRegion {
            member_count_offset: 0,
            region_ordinal: 1,
            hole: true,
            members: hole,
        },
    ]);
    crate::test_support::with_decode_context(|ctx| {
        let work = ProfileGeometryWork::new();
        let resolution = ScopedExtrudeProfileResolution {
            entities: &entities,
            spatial_entities: &[],
            histories: &[],
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
            profile_work: &work,
            ctx,
        };
        let selected = super::super::region_members::resolve_exact_faces(
            "stream",
            &operand,
            &sketch,
            &identities,
            &entities,
            resolution,
            false,
        )
        .unwrap()
        .expect("counted complete face");
        let PlanarProfileRef::SketchRegions { regions, .. } = selected else {
            panic!("selected regions")
        };
        assert_eq!(regions.len(), 2);
    });
}
