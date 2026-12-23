// SPDX-License-Identifier: Apache-2.0

use std::collections::HashMap;

use super::{listed_operands, ListedOperand};
use crate::classification::FeatureClass;
use crate::test_support::hops::Class::Declared;
use crate::test_support::hops::{EdgeLane, Hop, COMP_FACE};

/// The hop of a face that the feature `5` swept.
const SIDE: Option<Hop<'static>> = Some((Declared("moFromSktEntSurfIdRep_c"), [5, 100], &[3]));

/// A lane that `write` writes after eight zero bytes.
fn lane(write: impl FnOnce(&mut EdgeLane)) -> EdgeLane {
    let mut lane = EdgeLane::new();
    lane.append_bytes(&[0; 8]);
    write(&mut lane);
    lane
}

/// The operands that a feature of `class` lists in the whole of `lane`.
fn listed(lane: &EdgeLane, class: FeatureClass) -> Option<Vec<ListedOperand>> {
    listed_operands(&lane.lane(), None, 0..lane.stream_len(), class)
}

#[test]
fn a_wrap_lists_its_face_after_a_count_word() {
    let mut marker = 0;
    let lane = lane(|lane| {
        lane.append_words(&[1]);
        marker = lane.face_operand(&[SIDE]);
    });
    assert_eq!(
        listed(&lane, FeatureClass::Wrap),
        Some(vec![ListedOperand::Face(marker)])
    );
    // A dome heads its faces with a `suObList`.
    assert_eq!(listed(&lane, FeatureClass::Dome), None);
}

#[test]
fn a_dome_lists_its_faces_in_stored_order() {
    let mut markers = Vec::new();
    let lane = lane(|lane| {
        lane.operand_list(2);
        markers.push(ListedOperand::Face(lane.face_operand(&[SIDE, None])));
        markers.push(ListedOperand::Face(lane.face_operand(&[SIDE])));
    });
    assert_eq!(listed(&lane, FeatureClass::Dome), Some(markers));
}

#[test]
fn a_thicken_lists_surface_bodies_and_surface_features() {
    let mut marker = 0;
    let lane = lane(|lane| {
        lane.operand_list(2);
        marker = lane.surface_body_operand(&[SIDE]);
        lane.surface_feature_operand(6);
    });
    assert_eq!(
        listed(&lane, FeatureClass::Thicken),
        Some(vec![
            ListedOperand::SurfaceBody(marker),
            ListedOperand::SurfaceFeature(6)
        ])
    );
    // A dome lists faces alone.
    assert_eq!(listed(&lane, FeatureClass::Dome), None);
}

#[test]
fn a_list_of_another_count_is_not_read() {
    for count in [0, 1, 3] {
        let lane = lane(|lane| {
            lane.operand_list(count);
            lane.face_operand(&[SIDE]);
            lane.face_operand(&[SIDE]);
        });
        assert_eq!(listed(&lane, FeatureClass::Dome), None, "{count}");
    }
}

#[test]
fn a_block_with_no_component_lists_nothing() {
    let lane = lane(|lane| {
        lane.operand_list(1);
    });
    for class in [
        FeatureClass::Wrap,
        FeatureClass::Dome,
        FeatureClass::Thicken,
    ] {
        assert_eq!(listed(&lane, class), None);
    }
}

#[test]
fn a_component_of_the_next_feature_is_not_an_operand() {
    let mut marker = 0;
    let mut end = 0;
    let lane = lane(|lane| {
        lane.operand_list(1);
        marker = lane.face_operand(&[SIDE]);
        end = lane.stream_len();
        lane.operand_list(1);
        lane.face_operand(&[SIDE]);
    });
    assert_eq!(
        listed_operands(&lane.lane(), None, 0..end, FeatureClass::Dome),
        Some(vec![ListedOperand::Face(marker)])
    );
}

#[test]
fn a_tag_that_the_walk_gives_another_class_is_no_operand() {
    let mut marker = 0;
    let lane = lane(|lane| {
        lane.operand_list(1);
        marker = lane.face_operand(&[SIDE]);
    });
    let read = |name: &str| {
        let known = HashMap::from([(COMP_FACE, name.to_owned())]);
        let span = 0..lane.stream_len();
        listed_operands(&lane.lane(), Some(&known), span, FeatureClass::Dome)
    };
    assert_eq!(
        read("moCompFace_c"),
        Some(vec![ListedOperand::Face(marker)])
    );
    assert_eq!(read("moCompEdge_c"), None);
}
