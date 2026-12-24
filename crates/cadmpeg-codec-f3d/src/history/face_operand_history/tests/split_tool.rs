// SPDX-License-Identifier: Apache-2.0
use super::super::{
    bind_historical_face_operand_candidates, FaceOperandCaches, FaceOperandTransition,
};
use crate::history::fallback_face::Withdrawals;
use crate::history_records::{
    AsmDeltaState, AsmHistoricalCarrierBinding, AsmHistoricalFaceSense, AsmHistoricalPlane,
    AsmHistoricalTopology,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::topology::face::DesignFaceOperand;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::math::{Point3, Vector3};

/// The face that the Split tool names.
const TOOL: i64 = 100;

/// A planar face across x, with the carrier normal along +x.
struct Across {
    face: i64,
    x: f64,
    forward: bool,
}

const fn across(face: i64, x: f64, forward: bool) -> Across {
    Across { face, x, forward }
}

fn topology(rows: &[Across]) -> AsmHistoricalTopology {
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
        topology.surface_planes.push(AsmHistoricalPlane {
            surface,
            origin: Point3::new(row.x, 0.0, 0.0),
            normal: Vector3::new(1.0, 0.0, 0.0),
        });
    }
    topology
}

fn operand(program: [i32; 2], candidates: &[i64]) -> DesignFaceOperand {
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
            candidate_faces: candidates
                .iter()
                .copied()
                .map(crate::ids::brep_face_id)
                .collect(),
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

/// The faces that the tool operand of a Split names, between the state of
/// `before` and the state of `after`. Without `after`, no stored state follows.
fn named(mut operand: DesignFaceOperand, before: &[Across], after: Option<&[Across]>) -> Vec<i64> {
    let previous = topology(before);
    let result = after.map_or_else(|| previous.clone(), topology);
    let scope = DesignParameterScope::empty("f3d:test:scope#10", DesignFeatureKind::Split, 10);
    let history = crate::test_support::history::history(
        "f3d:test:history#1".into(),
        0,
        None,
        false,
        vec![
            (state(2), Some(result), Vec::new()),
            (state(1), Some(previous.clone()), Vec::new()),
        ],
    );
    let unlinked = state(3);
    let histories = Vec::new();
    let held = crate::history_records::HeldTopologies::new(&histories);
    bind_historical_face_operand_candidates(
        &mut operand,
        &FaceOperandTransition {
            scope: &scope,
            history: &history,
            state: if after.is_some() {
                &history.states()[0]
            } else {
                &unlinked
            },
            previous: &history.states()[1],
            topology: &previous,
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

/// A stepped block: the step face at x = 4 and the end faces at 0 and 10.
const BLOCK: [Across; 3] = [
    across(TOOL, 4.0, true),
    across(101, 0.0, false),
    across(102, 10.0, true),
];

#[test]
fn a_cut_along_the_plane_of_the_one_candidate_names_it() {
    let after = [
        across(TOOL, 4.0, true),
        across(101, 0.0, false),
        across(102, 10.0, true),
        across(103, 4.0, false),
    ];
    assert_eq!(
        named(operand([0, 0], &[TOOL]), &BLOCK, Some(&after)),
        [TOOL]
    );
}

#[test]
fn a_cut_on_another_plane_leaves_the_tool_unnamed() {
    let after = [
        across(TOOL, 4.0, true),
        across(101, 0.0, false),
        across(102, 10.0, true),
        across(103, 7.0, false),
        across(104, 7.0, true),
    ];
    assert!(named(operand([0, 0], &[TOOL]), &BLOCK, Some(&after)).is_empty());
}

#[test]
fn a_piece_of_the_divided_candidate_proves_no_cut_along_it() {
    let after = [
        across(TOOL, 4.0, true),
        across(101, 0.0, false),
        across(102, 10.0, true),
        across(103, 4.0, true),
    ];
    assert!(named(operand([0, 0], &[TOOL]), &BLOCK, Some(&after)).is_empty());
}

#[test]
fn a_replaced_opposed_face_proves_no_cut_along_the_candidate() {
    let before = [across(TOOL, 4.0, true), across(105, 4.0, false)];
    let after = [
        across(TOOL, 4.0, true),
        across(106, 4.0, false),
        across(107, 4.0, false),
    ];
    assert!(named(operand([0, 0], &[TOOL]), &before, Some(&after)).is_empty());
}

#[test]
fn a_split_without_a_state_after_it_leaves_the_tool_unnamed() {
    assert!(named(operand([0, 0], &[TOOL]), &BLOCK, None).is_empty());
}

#[test]
fn two_candidates_leave_the_tool_unnamed() {
    let after = [
        across(TOOL, 4.0, true),
        across(101, 0.0, false),
        across(102, 10.0, true),
        across(103, 4.0, false),
    ];
    assert!(named(operand([0, 0], &[TOOL, 102]), &BLOCK, Some(&after)).is_empty());
}
