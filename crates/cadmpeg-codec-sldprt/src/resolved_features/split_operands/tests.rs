// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::test_support::datums::history;
use crate::test_support::splits::{feature, SplitLane};

const SPLIT: &str = "moSplit_c";
const SURFACE_CUT: &str = "moSurfCut_c";
const PLANE: &str = "moPlaneRef_w";
const FACE: &str = "moSingleFaceRef_w";

/// The operands that the feature `Op` of the class `class` reads from `lanes`,
/// or the reason that it reads none.
fn read(class: &str, lanes: &[FeatureInputLane]) -> Option<Result<SplitOperands, OperandGap>> {
    let histories = [history(vec![
        feature("Op", class, 40),
        feature("Next", "moFillet_c", 41),
    ])];
    let mut roster = SplitRoster::read(&histories, lanes);
    if let Some(unread) = roster.unread.get("Op") {
        assert!(!roster.operands.contains_key("Op"));
        return Some(Err(unread.refusal.reason));
    }
    roster.operands.remove("Op").map(Ok)
}

fn labels(operands: &SplitOperands) -> Vec<u32> {
    operands.bodies.iter().map(|body| body.label).collect()
}

/// The plane number, or the producer and the local identifier of the face, of
/// each tool.
fn tools(operands: &SplitOperands) -> Vec<(Option<u32>, Option<(u32, u32)>)> {
    let tools = operands.tools.iter();
    tools
        .map(|tool| match tool {
            SplitOperandTool::Plane(plane) => (Some(*plane), None),
            SplitOperandTool::Face(face) => (None, face.identity()),
        })
        .collect()
}

fn plane_split(body: u32, plane: u32) -> SplitLane {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(body);
    lane.count(1).declare(PLANE).plane(plane);
    lane
}

#[test]
fn a_split_reads_its_body_and_its_plane_and_leaves_the_pieces() {
    let mut lane = plane_split(105, 30);
    lane.piece(105).piece(105);
    let operands = read(SPLIT, &[lane.lane()]).unwrap().unwrap();
    assert_eq!(operands.lane, "lane");
    assert_eq!(labels(&operands), [105]);
    assert_eq!(tools(&operands), [(Some(30), None)]);
}

#[test]
fn a_split_reads_a_face_of_the_cut_body_as_its_tool() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).declare(FACE).face(105, 21, 33);
    let operands = read(SPLIT, &[lane.lane()]).unwrap().unwrap();
    assert_eq!(tools(&operands), [(None, Some((21, 33)))]);
}

#[test]
fn a_split_reads_two_bodies_and_two_tools_in_stored_order() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(2).body(105).body(99);
    lane.count(2).declare(PLANE).plane(30);
    lane.declare(FACE).face(99, 21, 33);
    let operands = read(SPLIT, &[lane.lane()]).unwrap().unwrap();
    assert_eq!(labels(&operands), [105, 99]);
    assert_eq!(tools(&operands), [(Some(30), None), (None, Some((21, 33)))]);
}

#[test]
fn a_split_without_a_tool_is_refused() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105).piece(105);
    assert_eq!(
        read(SPLIT, &[lane.lane()]),
        Some(Err(OperandGap::MissingTool))
    );
}

#[test]
fn a_count_that_leaves_two_candidate_bodies_is_refused() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105).body(99);
    lane.count(1).declare(PLANE).plane(30);
    let count = OperandGap::CountMismatch;
    assert_eq!(read(SPLIT, &[lane.lane()]), Some(Err(count)));

    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).declare(PLANE).plane(30);
    lane.declare(PLANE).plane(31);
    assert_eq!(read(SPLIT, &[lane.lane()]), Some(Err(count)));
}

#[test]
fn a_body_that_two_entries_name_is_refused() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(2).body(105).body(105);
    lane.count(1).declare(PLANE).plane(30);
    assert_eq!(
        read(SPLIT, &[lane.lane()]),
        Some(Err(OperandGap::DuplicateBody))
    );
}

#[test]
fn a_tool_of_another_class_or_of_another_body_is_refused() {
    let refused = Some(Err(OperandGap::UnknownTool));
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).declare("moSurfaceBodyRef_w").plane(30);
    assert_eq!(read(SPLIT, &[lane.lane()]), refused);

    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).declare(FACE).face(99, 21, 33);
    assert_eq!(read(SPLIT, &[lane.lane()]), refused);
}

#[test]
fn a_neighbour_keeps_its_own_references() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).object("Next", 41);
    lane.count(1).body(105).count(1).declare(PLANE).plane(30);
    assert_eq!(read(SPLIT, &[lane.lane()]), None);
    assert_eq!(
        read("moCombineBodies_c", &[plane_split(105, 30).lane()]),
        None
    );
}

#[test]
fn a_truncated_record_states_no_operands() {
    let whole = plane_split(105, 30);
    let lane = whole.lane();
    let end = whole.stream_len() - 12;
    assert!(read(SPLIT, std::slice::from_ref(&lane)).unwrap().is_ok());
    for length in 0..end {
        let mut cut = lane.clone();
        cut.native_payload = lane.native_payload[..length].to_vec().into();
        assert!(!matches!(read(SPLIT, &[cut]), Some(Ok(_))), "{length}");
    }
}

#[test]
fn lanes_agree_or_the_operands_stay_unread() {
    let [first, same, other] =
        [(105, 30), (105, 30), (99, 30)].map(|(body, plane)| plane_split(body, plane).lane());
    let agreed = read(SPLIT, &[first.clone(), same]).unwrap().unwrap();
    assert_eq!(labels(&agreed), [105]);
    assert_eq!(
        read(SPLIT, &[first, other]),
        Some(Err(OperandGap::ConflictingLanes))
    );
}

#[test]
fn a_surface_cut_reads_its_one_pointed_reference_without_a_count() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(110);
    lane.bytes(&[0; 9]).declare(PLANE).plane(5);
    let operands = read(SURFACE_CUT, &[lane.lane()]).unwrap().unwrap();
    assert_eq!(labels(&operands), [110]);
    assert_eq!(tools(&operands), [(Some(5), None)]);

    lane.declare(PLANE).plane(6);
    assert_eq!(
        read(SURFACE_CUT, &[lane.lane()]),
        Some(Err(OperandGap::MultipleCutTools))
    );

    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(110);
    let operands = read(SURFACE_CUT, &[lane.lane()]).unwrap().unwrap();
    assert!(operands.tools.is_empty());
}

#[test]
fn a_split_line_reads_the_counted_faces_of_its_projection() {
    for (count, read_back) in [(2, true), (3, false)] {
        let mut lane = SplitLane::new();
        lane.object("Op", 40).declare(PROJECTION_CLASS);
        lane.bytes(&[0x21, 0x80, 1, 0, 0, 0]).count(count);
        lane.face(105, 21, 33).face(105, 21, 35);
        let operands = read("moPLine_c", &[lane.lane()]).unwrap();
        if read_back {
            let faces = operands.unwrap().faces;
            assert_eq!(
                faces.iter().map(SplitFace::identity).collect::<Vec<_>>(),
                [Some((21, 33)), Some((21, 35))]
            );
        } else {
            assert_eq!(operands, Err(OperandGap::CountMismatch));
        }
    }
}

#[test]
fn a_split_body_export_does_not_borrow_the_split_operand_grammar() {
    assert_eq!(read("moSplitBody_c", &[plane_split(105, 30).lane()]), None);
}

#[test]
fn a_tool_without_a_unique_declared_class_stays_unread() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).count(0x8111).plane(30);
    assert_eq!(
        read(SPLIT, &[lane.lane()]),
        Some(Err(OperandGap::UnknownToolClass))
    );

    let mut lane = plane_split(105, 30).lane();
    let class = lane.classes[0].clone();
    lane.classes.push(class);
    assert_eq!(
        read(SPLIT, &[lane]),
        Some(Err(OperandGap::UnknownToolClass))
    );
}

#[test]
fn a_declared_face_cannot_supply_a_plane_tool() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(1).body(105);
    lane.count(1).declare(FACE).plane(30);
    assert_eq!(
        read(SPLIT, &[lane.lane()]),
        Some(Err(OperandGap::UnknownTool))
    );
}

#[test]
fn a_second_target_without_an_identity_is_unread() {
    let mut lane = SplitLane::new();
    lane.object("Op", 40).count(2).body(105).body(0);
    lane.count(1).declare(PLANE).plane(30);
    assert_eq!(
        read(SPLIT, &[lane.lane()]),
        Some(Err(OperandGap::MissingBody))
    );
}
