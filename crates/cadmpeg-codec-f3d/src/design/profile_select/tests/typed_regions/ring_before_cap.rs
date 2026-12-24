// SPDX-License-Identifier: Apache-2.0
//! Stored rings of an Extrude, with and without a later state that has a cap on
//! the same area.

use super::*;
use crate::design::profile_select::tests::after_state_picks::rectangle_cap;
use crate::design::profile_select::{
    bind_extrude_profile_selections, ExtrudeBindInputs, SketchCurveSelectionResolution,
};
use crate::design::profiles::{PlanarProfileRef, ProfileRef};
use crate::history_records::AsmHistoricalTopology;
use crate::loss::F3dLossCode;
use crate::records::feature::scope::{
    DesignExtrudeScope, DesignParameterScope, DesignScopePayload,
};
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::report::loss::LossNote;

type SketchPoint = (f64, f64);
/// A line by its curve identity, its start, and its end.
type Segment = (u64, SketchPoint, SketchPoint);
/// A curve of a ring with its piece and the number of its pieces.
type Member = (u64, [u32; 2]);

/// A rectangle of 4 by 3, its divider, and a line across the part left of the
/// divider that no ring names.
const SEGMENTS: [Segment; 6] = [
    (103, (0.0, 0.0), (4.0, 0.0)),
    (106, (4.0, 0.0), (4.0, 3.0)),
    (109, (4.0, 3.0), (0.0, 3.0)),
    (112, (0.0, 3.0), (0.0, 0.0)),
    (115, (2.0, 0.0), (2.0, 3.0)),
    (118, (0.0, 1.5), (2.0, 1.5)),
];

/// The curves around the part left of the divider.
const LEFT_PART: [Member; 4] = [(103, [1, 2]), (115, [1, 1]), (109, [2, 2]), (112, [1, 1])];

/// The scope stores the ring `ring` for two regions, so no reading of one
/// exterior ring in the complete Sketch takes it.
fn scope(ring: &[Member]) -> DesignParameterScope {
    let members = ring
        .iter()
        .map(|(id, [piece, pieces])| {
            json!({
                "kind": 3, "kind_offset": 0, "curve_primary_id": id, "curve_primary_id_offset": 4,
                "incidence_words": [0, 0, 0, 0, piece, pieces, 0, 0], "incidence_words_offset": 8,
            })
        })
        .collect::<Vec<_>>();
    let regions = [0, 1].map(|region| {
        json!({
            "region_ordinal": region, "hole": false, "member_count_offset": 340,
            "members": members.clone(),
        })
    });
    let operand: DesignSketchProfileOperand = json::from_value(json!({
        "scope_reference_ordinal": 0, "record_index": 10, "byte_offset": 10,
        "class_tag": "343", "asset_id": "01234567-89ab-cdef-0123-456789abcdef",
        "asset_id_offset": 20, "entity_id": "Sketch_42", "entity_suffix": 42,
        "entity_reference_offset": 100, "paired_class_tag": "265", "paired_byte_offset": 200,
        "region_selection": {
            "record_index": 13, "byte_offset": 300, "class_tag": "302", "region_count_offset": 336,
            "regions": regions.to_vec(),
            "companion_class_tag": "260", "companion_byte_offset": 700,
        }
    }))
    .unwrap();
    let mut scope = DesignParameterScope::empty(
        "stream:scope#7",
        DesignScopePayload::Extrude(Some(DesignExtrudeScope {
            extrude_profile: Some(operand),
            ..Default::default()
        })),
        7,
    );
    scope
        .try_edit(|draft| {
            draft.frame_length = 124;
            draft.paired_byte_offset = 124;
            draft.history_state_id = Some(2);
            draft.previous_history_state_id = Some(1);
            draft.previous_history_state_id_offset = Some(78);
        })
        .unwrap();
    scope
}

/// Bind the profile of `scope` in a Sketch of the lines `segments`, whose first
/// four lines make a loop. With `cap`, the state after the Extrude has a cap on
/// the part left of the divider. Give the profile, whether it is inferred, and
/// the losses.
fn bind(
    scope: &DesignParameterScope,
    segments: &[Segment],
    cap: bool,
) -> (ProfileRef, bool, Vec<LossNote>) {
    let placements = [placement()];
    let sketch_id = neutral_sketch_id(&placements[0]);
    let curves = (1..)
        .zip(segments)
        .map(|(record, (id, ..))| stream_sketch_curve(record, *id, 0))
        .collect::<Vec<_>>();
    let entities = segments
        .iter()
        .map(|(id, start, end)| {
            SketchEntity::new(
                neutral_sketch_curve_id(&sketch_id, *id, 0),
                sketch_id.clone(),
                SketchGeometry::line(Point2::new(start.0, start.1), Point2::new(end.0, end.1))
                    .unwrap(),
            )
        })
        .collect::<Vec<_>>();
    let sketches = [Sketch {
        id: sketch_id.clone(),
        name: None,
        visible: None,
        native_ref: None,
        frame: crate::design::test_support::sketch_frame(),
        origin: None,
        profiles: vec![entities[..4]
            .iter()
            .map(|entity| SketchEntityUse {
                entity: entity.id().clone(),
                reversed: false,
            })
            .collect()],
    }];
    let mut topology = AsmHistoricalTopology::default();
    rectangle_cap(&mut topology, 100, 0.0, 2.0);
    let mut state = crate::test_support::history::linked_state(2, None);
    state.1 = Some(topology);
    let histories = [crate::test_support::history::history(
        "stream:history".into(),
        0,
        None,
        false,
        vec![state],
    )];
    let mut extrusion = crate::test_support::extrusion::new_body(
        scope,
        ProfileRef::Planar(PlanarProfileRef::Sketch(sketch_id)),
    );
    let work = ProfileGeometryWork::new();
    let losses = crate::test_support::with_decode_context(|ctx| {
        bind_extrude_profile_selections(
            std::slice::from_mut(&mut extrusion),
            &ExtrudeBindInputs {
                groups: &[],
                members: &[],
                sketches: &sketches,
                curve_resolution: &SketchCurveSelectionResolution {
                    groups: &[],
                    operands: &[],
                    profile_curves: &[],
                    placements: &placements,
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
                    histories: if cap { &histories } else { &[] },
                    scope_histories: &HashMap::new(),
                    linear_tolerance: 1.0e-7,
                    angular_tolerance: 1.0e-9,
                    profile_work: &work,
                    ctx,
                },
            },
        )
    })
    .unwrap();
    (extrusion.profile, extrusion.inferred, losses)
}

/// The rings state the picked area, so the cap does not divide it and adds no
/// assumption.
#[test]
fn a_closed_ring_comes_before_the_cap_of_the_state_after_it() {
    let (profile, _, losses) = bind(&scope(&LEFT_PART), &SEGMENTS, true);
    let ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. }) = &profile else {
        panic!("regions: {profile:?} {losses:?}");
    };
    assert!(matches!(
        regions.as_slice(),
        [SketchProfileRegion::Trimmed { .. }]
    ));
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn a_ring_with_a_spur_gives_an_inferred_profile_and_names_the_assumption() {
    let mut segments = SEGMENTS;
    segments[4] = (115, (2.0, 0.0), (2.0, 5.0));
    segments[5] = (118, (2.0, 5.0), (2.0, 3.0));
    let ring = [
        (103, [1, 2]),
        (115, [1, 1]),
        (118, [1, 1]),
        (109, [2, 2]),
        (112, [1, 1]),
    ];
    let (profile, inferred, losses) = bind(&scope(&ring), &segments, false);
    let ProfileRef::Planar(PlanarProfileRef::SketchRegions { regions, .. }) = &profile else {
        panic!("regions: {profile:?} {losses:?}");
    };
    assert!(matches!(
        regions.as_slice(),
        [SketchProfileRegion::Trimmed { .. }]
    ));
    assert!(inferred);
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}");
    };
    assert_eq!(loss.code, F3dLossCode::FeatureProfileRingSpurAssumed.kind());
}

#[test]
fn a_ring_with_a_shortened_line_on_a_side_names_the_line_that_it_leaves_out() {
    let mut segments = SEGMENTS;
    segments[5] = (118, (2.0, 0.0), (2.0, 2.0));
    let mut ring = LEFT_PART.to_vec();
    ring.push((118, [1, 2]));
    let (profile, inferred, losses) = bind(&scope(&ring), &segments, false);
    assert!(
        matches!(
            &profile,
            ProfileRef::Planar(PlanarProfileRef::SketchRegions { .. })
        ),
        "{profile:?} {losses:?}"
    );
    assert!(inferred);
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}");
    };
    assert_eq!(
        loss.code,
        F3dLossCode::FeatureProfileRingOverlapAssumed.kind()
    );
}
