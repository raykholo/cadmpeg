// SPDX-License-Identifier: Apache-2.0
use super::super::{
    bind_historical_face_operand_candidates, FaceOperandCaches, FaceOperandTransition,
};
use crate::history::fallback_face::Withdrawals;
use crate::history_records::{
    AsmDeltaState, AsmHistoricalCarrierBinding, AsmHistoricalFaceSense,
    AsmHistoricalPersistentSubentityTag, AsmHistoricalPlane, AsmHistoricalTopology,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::topology::body_recipe::AsmHistoricalEntityKind;
use crate::records::topology::face::DesignFaceOperand;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::math::{Point3, Vector3};

/// The face that the Split tool names.
const TOOL: i64 = 100;

/// A planar face across x, with the carrier normal along +x.
#[derive(Clone, Copy)]
struct Across {
    face: i64,
    x: f64,
    forward: bool,
    plane_read: bool,
}

const fn across(face: i64, x: f64, forward: bool) -> Across {
    Across {
        face,
        x,
        forward,
        plane_read: true,
    }
}

/// A state that holds `rows`. The faces of `tagged` carry the tag that the
/// recipe reference of the tool names, as the reader takes its candidates from
/// the state and not from the operand.
fn topology(rows: &[Across], tagged: &[i64]) -> AsmHistoricalTopology {
    let mut topology = AsmHistoricalTopology::default();
    for row in rows {
        let surface = row.face + 1000;
        topology.faces.push(row.face);
        topology.surfaces.push(surface);
        topology.face_surfaces.push(AsmHistoricalCarrierBinding {
            entity: row.face,
            carrier: surface,
        });
        topology.face_senses.push(AsmHistoricalFaceSense {
            face: row.face,
            forward: row.forward,
        });
        if tagged.contains(&row.face) {
            topology
                .persistent_subentity_tags
                .push(AsmHistoricalPersistentSubentityTag {
                    entity_kind: AsmHistoricalEntityKind::Face,
                    entity_ref: row.face,
                    selector: 1,
                    token: "face".into(),
                    token_integer: 0,
                    design_references: vec![5],
                    ordinal: 0,
                });
        }
        if !row.plane_read {
            continue;
        }
        topology.surface_planes.push(AsmHistoricalPlane {
            surface,
            origin: Point3::new(row.x, 0.0, 0.0),
            normal: Vector3::new(1.0, 0.0, 0.0),
        });
    }
    topology
}

fn operand(program: [i32; 2]) -> DesignFaceOperand {
    let mut operand: DesignFaceOperand = json::from_value(cadmpeg_core::json!({
        "id": "f3d:test:face-operand#21", "scope_record_index": 10, "scope_reference_ordinal": 1,
        "record_index": 21, "byte_offset": 0,
        "class_tag": "256", "paired_byte_offset": 12, "paired_class_tag": "262",
        "recipe_record_index": 24, "recipe_record_byte_offset": 24, "recipe_id": "f3d:test:recipe#22",
        "recipe_prefix_offset": 35, "recipe_prefix_bytes": "", "recipe_references": [],
        "recipe_kind": "face", "recipe_program_offset": 0, "recipe_program": program,
        "recipe_node_offsets": [], "recipe_nodes": [], "next_record_index": 23, "next_byte_offset": 36
    }))
    .unwrap();
    operand
        .recipe_references
        .push(crate::records::dimensions::DesignRecipeReference {
            selector: 1,
            selector_offset: 0,
            token: "face".into(),
            token_integer: 0,
            token_offset: 0,
            design_reference: 5,
            design_reference_offset: 0,
            candidate_faces: Vec::new(),
            alternate_selector_faces: Vec::new(),
            candidate_edges: Vec::new(),
            alternate_selector_edges: Vec::new(),
            operand_offset: None,
        });
    operand
}

fn state(state_id: i64) -> AsmDeltaState {
    AsmDeltaState {
        id: format!("f3d:test:state#{state_id}"),
        parent: "f3d:test:history#1".into(),
        byte_offset: 0,
        state_id,
        version_flag: 0,
        state_flag: 0,
        previous_ref: None,
        next_ref: None,
        node_index: state_id,
        partner_ref: None,
        owner_ref: 0,
        bulletin_boards: Vec::new(),
        records: Vec::new(),
        transition: None,
    }
}

/// The faces that the tool operand of a Split names, where its recipe has the
/// terminal `program` and leads to the faces `candidates`. `states` holds the state
/// before the Split first and the state after it last. One state alone has no
/// stored state after the Split.
fn named(program: [i32; 2], candidates: &[i64], states: &[&[Across]]) -> Vec<i64> {
    named_after(program, candidates, states, None)
}

/// As [`named`], where the Split states `previous` as the state before it.
fn named_after(
    program: [i32; 2],
    candidates: &[i64],
    states: &[&[Across]],
    previous: Option<&AsmDeltaState>,
) -> Vec<i64> {
    let mut operand = operand(program);
    let scope = DesignParameterScope::empty("f3d:test:scope#10", DesignFeatureKind::Split, 10);
    let mut newest_first: Vec<_> = (1..)
        .zip(states)
        .map(|(id, rows)| (state(id), Some(topology(rows, candidates)), Vec::new()))
        .collect();
    newest_first.reverse();
    let histories = vec![crate::test_support::history::history(
        "f3d:test:history#1".into(),
        0,
        None,
        false,
        newest_first,
    )];
    let history = &histories[0];
    let held = crate::history_records::HeldTopologies::new(&histories);
    let unlinked = state(9);
    bind_historical_face_operand_candidates(
        &mut operand,
        &FaceOperandTransition {
            scope: &scope,
            history,
            state: if states.len() > 1 {
                &history.states()[0]
            } else {
                &unlinked
            },
            previous: previous.unwrap_or_else(|| history.states().last().unwrap()),
            topology: &topology(states[0], candidates),
            held: &held,
        },
        &[],
        &crate::history_records::fast_map::FastMap::default(),
        &mut FaceOperandCaches::default(),
        &mut Withdrawals::default(),
    )
    .unwrap();
    operand.resolved_face_slots
}

const STEP: Across = across(TOOL, 4.0, true);
const LEFT: Across = across(101, 0.0, false);
const RIGHT: Across = across(102, 10.0, true);
/// A stepped block: the step face at x = 4 and the end faces at 0 and 10.
const BLOCK: [Across; 3] = [STEP, LEFT, RIGHT];
/// The block after a cut along its step face.
const CUT: [Across; 4] = [STEP, LEFT, RIGHT, across(103, 4.0, false)];

#[test]
fn a_cut_along_the_plane_of_the_one_candidate_names_it() {
    assert_eq!(named([0, 0], &[TOOL], &[&BLOCK, &CUT]), [TOOL]);
}

#[test]
fn a_cut_on_another_plane_leaves_the_tool_unnamed() {
    let after = [
        STEP,
        LEFT,
        RIGHT,
        across(103, 7.0, false),
        across(104, 7.0, true),
    ];
    assert!(named([0, 0], &[TOOL], &[&BLOCK, &after]).is_empty());
}

#[test]
fn a_piece_of_the_divided_candidate_proves_no_cut_along_it() {
    let after = [STEP, LEFT, RIGHT, across(103, 4.0, true)];
    assert!(named([0, 0], &[TOOL], &[&BLOCK, &after]).is_empty());
}

/// A new opposed face can be a piece of the one that was there, so a real cut
/// beside an untouched opposed face stays unproven too.
#[test]
fn an_opposed_face_before_the_split_leaves_the_tool_unnamed() {
    let opposed = across(105, 4.0, false);
    let after = [STEP, opposed, across(107, 4.0, false)];
    assert!(named([0, 0], &[TOOL], &[&[STEP, opposed], &after]).is_empty());
}

#[test]
fn an_opposed_face_whose_plane_was_not_read_before_is_not_new() {
    let opposed = across(103, 4.0, false);
    let unread = Across {
        plane_read: false,
        ..opposed
    };
    let before = [STEP, LEFT, RIGHT, unread];
    assert!(named([0, 0], &[TOOL], &[&before, &CUT]).is_empty());
}

#[test]
fn a_split_without_a_state_after_it_leaves_the_tool_unnamed() {
    assert!(named([0, 0], &[TOOL], &[&BLOCK]).is_empty());
}

/// A Split can store states of its own between the state it follows and the
/// state it ends in. The cut can appear in any of them.
#[test]
fn a_cut_across_a_state_between_names_the_tool() {
    for between in [&BLOCK[..], &CUT] {
        assert_eq!(named([0, 0], &[TOOL], &[&BLOCK, between, &CUT]), [TOOL]);
    }
}

#[test]
fn a_cut_that_only_the_state_between_holds_leaves_the_tool_unnamed() {
    assert!(named([0, 0], &[TOOL], &[&BLOCK, &CUT, &BLOCK]).is_empty());
}

#[test]
fn a_chain_that_does_not_reach_the_stated_state_leaves_the_tool_unnamed() {
    let elsewhere = state(8);
    for states in [&[&BLOCK[..], &CUT][..], &[&BLOCK, &BLOCK, &CUT]] {
        assert!(named_after([0, 0], &[TOOL], states, Some(&elsewhere)).is_empty());
    }
}

#[test]
fn two_candidates_leave_the_tool_unnamed() {
    assert!(named([0, 0], &[TOOL, 102], &[&BLOCK, &CUT]).is_empty());
}
