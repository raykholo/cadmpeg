// SPDX-License-Identifier: Apache-2.0
use super::first_side_pairs::two_reference_operand;
use super::{group, recipe_edge_operand, treatment_edges, GroupEdges};
use crate::design::edge_resolve::EdgeTreatmentInputs;

#[test]
fn standard_recipe_group_keeps_proven_members_and_unresolved_recipe_identity() {
    let mut selection_group = group(2, 10);
    selection_group
        .try_set_members(vec![
            crate::records::identity::Located {
                value: 10,
                offset: 0,
            },
            crate::records::identity::Located {
                value: 11,
                offset: 11,
            },
        ])
        .unwrap();
    let mut first = recipe_edge_operand(10, &[], &[]);
    first.recipe_state_id = Some(7);
    first.recipe_structure = Some(
        crate::records::topology::edge_recipe::DesignEdgeRecipeStructure {
            root: 1,
            sides: vec![
                crate::records::topology::edge_recipe::DesignTopologyRecipeSide {
                    header_value: 1,
                    scalars: Vec::new(),
                    payload_prefix: vec![0],
                    entries: Vec::new(),
                },
            ],
        },
    );
    first.resolved_edge_slot = Some(17);
    let mut second = recipe_edge_operand(11, &[], &[]);
    second.recipe_state_id = Some(7);
    second.recipe_structure = first.recipe_structure.clone();
    second.terminal_reference_edge_slots = vec![vec![18], vec![19]];
    let selected = treatment_edges(
        &selection_group,
        std::slice::from_ref(&selection_group),
        &[first, second.clone()],
        &[],
        Some(7),
        None,
    )
    .unwrap();
    let GroupEdges::State {
        state_id: 7,
        slots,
        unresolved,
        ..
    } = selected
    else {
        panic!("partial historical selection");
    };
    assert_eq!(slots.as_slice(), &[17]);
    assert_eq!(unresolved, [second.id.as_str()]);
}

/// The selection and losses of a treatment group of two-reference members,
/// each with its candidate edges, after a transition that deletes `deleted`.
fn candidate_group(
    candidates: &[&[i64]],
    deleted: &[i64],
) -> (GroupEdges, Vec<cadmpeg_ir::report::loss::LossNote>) {
    let operands = (10..)
        .zip(candidates)
        .map(|(record, edges)| two_reference_operand(record, [edges, edges], deleted))
        .collect::<Vec<_>>();
    let mut selection_group = group(2, 10);
    selection_group
        .try_set_members(
            operands
                .iter()
                .map(|operand| crate::records::identity::Located {
                    value: operand.record_index(),
                    offset: u64::from(operand.record_index()) * 11,
                })
                .collect(),
        )
        .unwrap();
    let mut losses = Vec::new();
    let selection = crate::test_support::with_decode_context(|ctx| {
        crate::design::edge_resolve::treatment_group(
            &selection_group,
            EdgeTreatmentInputs {
                groups: std::slice::from_ref(&selection_group),
                operands: &operands,
                identity_operands: &[],
                vertex_operands: &[],
                histories: &[],
                previous_state_id: Some(7),
                treatment_radius: None,
            },
            None,
            ctx,
            &mut losses,
        )
    })
    .unwrap();
    (selection, losses)
}

#[test]
fn members_whose_candidates_close_take_the_edge_set() {
    let (selection, losses) = candidate_group(
        &[&[11, 12], &[11, 12], &[13, 14], &[13, 14]],
        &[11, 12, 13, 14, 15],
    );
    assert_eq!(selection.complete(), Some((7, &[11, 12, 13, 14][..])));
    assert_eq!(
        losses,
        vec![crate::loss::F3dLossCode::HistoricalEdgeSelectionDistinctMembersAssumed.note(
            "Group f3d:test:group-2 is read with the assumption that its members select distinct edges; their candidates then name one edge set, without saying which member selects which edge."
        )]
    );
}

#[test]
fn members_whose_candidates_leave_a_choice_of_set_take_none() {
    let open: [(&[&[i64]], &[i64]); 3] = [
        // Two members, three edges.
        (&[&[11, 12], &[12, 13]], &[11, 12, 13]),
        // Two members that only one edge can take.
        (&[&[11], &[11], &[12, 13]], &[11, 12, 13, 14]),
        // A candidate that the transition keeps.
        (
            &[&[11, 12, 13], &[11, 12, 13], &[11, 12, 13]],
            &[11, 12, 14, 15],
        ),
    ];
    for (candidates, deleted) in open {
        let (selection, losses) = candidate_group(candidates, deleted);
        assert_eq!(selection.complete(), None, "{candidates:?}");
        assert!(losses.is_empty(), "{candidates:?}");
    }
}
