// SPDX-License-Identifier: Apache-2.0

use super::holds_selected_boundaries;
use crate::design::geometry::ProfileGeometryWork;
use crate::design::profile_select::{
    bind_extrude_profile_selections, ExtrudeBindInputs, ExtrudeProfileResolution,
    SketchCurveSelectionResolution,
};
use crate::design::profiles::{PlanarProfileRef, ProfileRef, SketchProfileRegion};
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use crate::records::sketch_geometry::SketchCurveIdentity;
use crate::records::sketch_relations::SketchRelationOperand;
use crate::records::topology::extrude_selection::{
    DesignExtrudeSelectionGroup, DesignExtrudeSelectionGroupWire, DesignExtrudeSelectionMember,
    DesignExtrudeSelectionMemberDraft,
};
use crate::records::topology::sketch_profile::{
    DesignRegionIncidence, DesignSketchProfileOperand, DesignSketchProfileRegion,
    DesignSketchProfileRegionMember, DesignSketchProfileRegionSelection,
};
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::scalar::Length;
use std::collections::{BTreeSet, HashMap};

const STREAM: &str = "f3d:Design/BulkStream.dat";

fn sketch_id() -> SketchId {
    SketchId::mint("f3d:model:sketch#group_coverage").unwrap()
}

fn entity_id(primary: u32) -> SketchEntityId {
    crate::ids::neutral_sketch_curve_id(&sketch_id(), u64::from(primary), 0)
}

fn sketch(loops: &[&[u32]]) -> Sketch {
    Sketch {
        id: sketch_id(),
        name: None,
        visible: None,
        frame: crate::design::sketches::SketchFrame::new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .unwrap(),
        origin: None,
        profiles: loops
            .iter()
            .map(|curves| {
                curves
                    .iter()
                    .map(|primary| SketchEntityUse {
                        entity: entity_id(*primary),
                        reversed: false,
                    })
                    .collect()
            })
            .collect(),
        native_ref: None,
    }
}

fn curve(primary: u32) -> SketchCurveIdentity {
    SketchCurveIdentity {
        id: format!("{STREAM}:curve#{primary}"),
        record_index: primary,
        owner_reference: Some(42),
        geometry_group: None,
        class_tag: "300".to_owned().try_into().unwrap(),
        byte_offset: 0,
        geometry_offset: 0,
        entity_genesis: None,
        primary_id: std::num::NonZeroU64::new(u64::from(primary)).unwrap(),
        secondary_id: 0,
        geometry: None,
        planar_z_noise: None,
        tail_marker: None,
        construction: None,
        fixed: None,
    }
}

fn ring(region_ordinal: u32, curves: &[u32]) -> DesignSketchProfileRegion {
    DesignSketchProfileRegion {
        member_count_offset: 0,
        members: curves
            .iter()
            .map(|primary| DesignSketchProfileRegionMember {
                kind: 3,
                kind_offset: 0,
                curve_primary_id: std::num::NonZeroU32::new(*primary).unwrap(),
                curve_primary_id_offset: 0,
                curve_secondary_id: None,
                incidence_flag: false,
                incidence_values: [DesignRegionIncidence::try_from(1).unwrap(); 2],
                incidence_words_offset: 0,
            })
            .collect(),
        region_ordinal,
        hole: false,
    }
}

fn selection(regions: Vec<DesignSketchProfileRegion>) -> DesignSketchProfileRegionSelection {
    DesignSketchProfileRegionSelection {
        record_index: 103,
        byte_offset: 300,
        class_tag: "302".to_owned().try_into().unwrap(),
        region_count_offset: 336,
        regions,
        atomic_regions: Vec::new(),
        companion_class_tag: "260".to_owned().try_into().unwrap(),
        companion_byte_offset: 700,
    }
}

fn picked_loops(loops: &[u32]) -> PlanarProfileRef {
    PlanarProfileRef::sketch_regions(
        sketch_id(),
        loops
            .iter()
            .map(|index| SketchProfileRegion::loops(*index, vec![]).unwrap())
            .collect(),
    )
    .unwrap()
}

fn holds(
    selection: &DesignSketchProfileRegionSelection,
    sketch: &Sketch,
    curves: &[u32],
    picked: &[u32],
) -> bool {
    let curves = curves.iter().copied().map(curve).collect::<Vec<_>>();
    holds_selected_boundaries(
        STREAM,
        42,
        selection,
        sketch,
        &curves,
        &picked_loops(picked),
    )
}

#[test]
fn one_cell_of_a_union_region_does_not_hold_its_boundary() {
    // Curve 3 divides the selected region into the cells {1, 3} and {2, 3}.
    let sketch = sketch(&[&[1, 3], &[2, 3]]);
    let union = selection(vec![ring(0, &[1, 2])]);
    assert!(!holds(&union, &sketch, &[1, 2, 3], &[0]));
    assert!(holds(&union, &sketch, &[1, 2, 3], &[0, 1]));
}

#[test]
fn a_face_beside_the_selected_regions_does_not_hold_their_boundaries() {
    // Curve 9 is not in the Sketch. Loop 3 is a face that is not selected.
    let sketch = sketch(&[&[1], &[2], &[3], &[1, 2, 4]]);
    let three = selection(vec![ring(0, &[1]), ring(1, &[2, 9]), ring(2, &[3])]);
    let held = [1, 2, 3, 4];
    assert!(!holds(&three, &sketch, &held, &[3]));
    assert!(!holds(&three, &sketch, &held, &[0, 1]));
    assert!(holds(&three, &sketch, &held, &[0, 1, 2]));
}

#[test]
fn one_face_cannot_stand_for_two_selected_regions_that_name_its_curves() {
    let sketch = sketch(&[&[1], &[1]]);
    let two = selection(vec![ring(0, &[1]), ring(1, &[1])]);
    assert!(!holds(&two, &sketch, &[1], &[0]));
    assert!(holds(&two, &sketch, &[1], &[0, 1]));
}

/// Bind an Extrude with a counted selection of the circles 100 and 200, whose
/// second ring also names a curve that the Sketch does not hold, and a
/// selection group whose members name `group_curves`. The circles 100, 101
/// and 200 are disjoint profile loops 0, 1 and 2.
fn bind(group_curves: &[u32]) -> (ProfileRef, Vec<cadmpeg_ir::report::loss::LossNote>) {
    use cadmpeg_core::json;

    let circles = [(100_u32, 0.0), (101, 10.0), (200, 20.0)];
    let entities = circles
        .iter()
        .map(|(primary, x)| {
            SketchEntity::new(
                entity_id(*primary),
                sketch_id(),
                SketchGeometry::circle(Point2::new(*x, 0.0), Length::new(2.0).unwrap()).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let curves = circles.map(|(primary, _)| curve(primary));
    let sketches = [sketch(&[&[100], &[101], &[200]])];

    let member = |primary: u32| {
        json!({
            "kind": 3,
            "kind_offset": 0,
            "curve_primary_id": primary,
            "curve_primary_id_offset": 4,
            "incidence_words": [0, 0, 0, 0, 1, 1, 0, 0],
            "incidence_words_offset": 8
        })
    };
    let operand: DesignSketchProfileOperand = json::from_value(json!({
        "scope_reference_ordinal": 0,
        "record_index": 100,
        "byte_offset": 10,
        "class_tag": "301",
        "asset_id": "01234567-89ab-cdef-0123-456789abcdef",
        "asset_id_offset": 20,
        "entity_id": "0_42",
        "entity_suffix": 42,
        "entity_reference_offset": 100,
        "paired_class_tag": "259",
        "paired_byte_offset": 200,
        "region_selection": {
            "record_index": 103,
            "byte_offset": 300,
            "class_tag": "302",
            "region_count_offset": 336,
            "regions": [
                {"member_count_offset": 340, "members": [member(100)]},
                {
                    "member_count_offset": 400,
                    "members": [member(200), member(999)],
                    "region_ordinal": 1
                }
            ],
            "companion_class_tag": "260",
            "companion_byte_offset": 700
        }
    }))
    .unwrap();
    let scope = crate::records::feature::scope::DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:scope#7",
        crate::records::feature::scope::DesignScopePayload::Extrude(Some(
            crate::records::feature::scope::DesignExtrudeScope {
                extrude_profile: Some(operand),
                ..crate::records::feature::scope::DesignExtrudeScope::default()
            },
        )),
        7,
    );

    let record_indices = (10..).take(group_curves.len()).collect::<Vec<u32>>();
    let group = DesignExtrudeSelectionGroup::try_from(DesignExtrudeSelectionGroupWire {
        id: "f3d:Design/BulkStream.dat:selection-group#9".into(),
        scope_record_index: 7,
        scope_reference_ordinal: 0,
        record_index: 9,
        byte_offset: 0,
        class_tag: "277".to_owned(),
        member_count_offset: 32,
        member_offsets: vec![37; record_indices.len()],
        members: record_indices.clone(),
        opaque_index: 1,
        opaque_index_offset: 47,
        opaque_scalar: 0.0,
        opaque_scalar_offset: 51,
        variant: Some(false),
        typed_references: false,
        paired_class_tag: "277".to_owned(),
        paired_byte_offset: 100,
    })
    .unwrap();
    let members = group_curves
        .iter()
        .zip(&record_indices)
        .zip(0_u32..)
        .map(|((primary, record_index), ordinal)| {
            DesignExtrudeSelectionMember::try_new(DesignExtrudeSelectionMemberDraft {
                id: format!("f3d:Design/BulkStream.dat:selection-member#{record_index}"),
                group_record_index: 9,
                group_member_ordinal: ordinal,
                record_index: *record_index,
                byte_offset: 0,
                class_tag: "278".to_owned().try_into().unwrap(),
                local_id: 200,
                local_id_offset: 21,
                asset_id: "0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d"
                    .to_owned()
                    .try_into()
                    .unwrap(),
                asset_id_offset: 33,
                context_id: "1b2c3d4e-5f6a-4b7c-8d9e-0f1a2b3c4d5e"
                    .to_owned()
                    .try_into()
                    .unwrap(),
                context_id_offset: 109,
                tail_slot_present: false,
                tail_slot_offset: 0,
                resolved_geometry: Some(SketchRelationOperand::Curve {
                    record_index: 20,
                    primary_id: u64::from(*primary),
                    secondary_id: 0,
                }),
                operand_identity_ids: Vec::new(),
                historical: None,
                scope_tail: None,
                next_record_index: record_index + 1,
                next_byte_offset: 190,
            })
            .unwrap()
        })
        .collect::<Vec<_>>();

    crate::test_support::with_decode_context(|ctx| {
        let initial = ProfileRef::Planar(PlanarProfileRef::Sketch(sketch_id()));
        let mut extrusion = crate::test_support::extrusion::new_body(&scope, initial);
        let groups = [group.clone()];
        let work = ProfileGeometryWork::new();
        let losses = bind_extrude_profile_selections(
            std::slice::from_mut(&mut extrusion),
            &ExtrudeBindInputs {
                groups: &groups,
                members: &members,
                sketches: &sketches,
                curve_resolution: &SketchCurveSelectionResolution {
                    groups: &[],
                    operands: &[],
                    profile_curves: &[],
                    placements: &[],
                    curve_identities: &curves,
                    sketches: &sketches,
                    sketch_entities: &entities,
                    spatial_sketches: &[],
                    spatial_sketch_entities: &[],
                },
                resolution: ExtrudeProfileResolution {
                    entities: &entities,
                    spatial_sketches: &[],
                    spatial_entities: &[],
                    histories: &[],
                    scope_histories: &HashMap::new(),
                    linear_tolerance: 1.0e-7,
                    angular_tolerance: 1.0e-9,
                    profile_work: &work,
                    ctx,
                },
            },
        )
        .unwrap();
        (extrusion.profile, losses)
    })
}

#[test]
fn a_group_face_outside_the_selection_gives_way_to_the_surviving_curves() {
    let (profile, losses) = bind(&[101]);

    let ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. }) = profile else {
        panic!("the surviving curves bound both selected regions: {profile:?}");
    };
    assert_eq!(regions.as_slice().len(), 2);
    let curves = regions
        .as_slice()
        .iter()
        .map(|region| {
            let SketchProfileRegion::Trimmed { outer_boundary, .. } = region else {
                panic!("an arrangement region: {region:?}");
            };
            outer_boundary
                .iter()
                .map(|use_| use_.entity.clone())
                .collect::<BTreeSet<_>>()
        })
        .collect::<BTreeSet<_>>();
    assert_eq!(
        curves,
        BTreeSet::from([
            BTreeSet::from([entity_id(100)]),
            BTreeSet::from([entity_id(200)]),
        ])
    );
    assert!(losses
        .iter()
        .any(|loss| loss.code
            == crate::loss::F3dLossCode::FeatureProfileRegionIdentitiesStale.kind()));
}

#[test]
fn a_group_that_holds_every_selected_boundary_keeps_its_loops() {
    let (profile, _) = bind(&[100, 200]);

    assert_eq!(
        profile,
        ProfileRef::Planar(PlanarProfileRef::sketch_profiles(sketch_id(), vec![0, 2]).unwrap())
    );
}
