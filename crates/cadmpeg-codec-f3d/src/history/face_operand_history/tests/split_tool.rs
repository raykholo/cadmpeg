// SPDX-License-Identifier: Apache-2.0
//! The tool faces of a `Split` scope in the state before the split.

use std::collections::HashMap;

use super::super::bind_face_operand_history_candidates;
use crate::test_support::history::{
    box_topology, delta_state, face_name_tag, history_scope, operand_group_wire,
    recipe_operand_reference,
};
use cadmpeg_core::serde_erase::json;
use cadmpeg_f3d_native::history_records::{AsmEntityVersion, AsmHistory};
use cadmpeg_f3d_native::records::feature::scope::DesignFeatureKind;
use cadmpeg_f3d_native::records::topology::construction::DesignConstructionOperandGroup;
use cadmpeg_f3d_native::records::topology::extrude_selection::DesignOperandRole;
use cadmpeg_f3d_native::records::topology::face::DesignFaceOperand;

const STREAM: &str = "f3d:Design/BulkStream.dat";
const SCOPE: u32 = 42;
/// The Design reference of every fixture face name.
const DESIGN: i64 = 300;

/// The operand `110 + ordinal` at `ordinal` of the scope references, with one
/// reference per name of `tokens`.
fn tool_face(ordinal: u32, tokens: &[&str]) -> DesignFaceOperand {
    let record = 110 + ordinal;
    let mut operand: DesignFaceOperand = json::from_value(cadmpeg_core::json!({
        "id": format!("{STREAM}:design-face-operand#{record}"),
        "scope_record_index": SCOPE,
        "scope_reference_ordinal": ordinal,
        "record_index": record,
        "byte_offset": 0,
        "class_tag": "310",
        "paired_byte_offset": 16,
        "paired_class_tag": "259",
        "recipe_record_index": record + 3,
        "recipe_record_byte_offset": 32,
        "recipe_id": format!("{STREAM}:construction-recipe#{}", record + 3),
        "recipe_prefix_offset": 43,
        "recipe_prefix_bytes": "",
        "recipe_references": [],
        "recipe_kind": "face",
        "recipe_program_offset": 0,
        "recipe_program": [0, -1],
        "recipe_node_offsets": [],
        "recipe_nodes": [],
        "next_record_index": record + 4,
        "next_byte_offset": 160
    }))
    .unwrap();
    operand.recipe_references = (0..)
        .zip(tokens)
        .map(|(position, token)| recipe_operand_reference(position, token, DESIGN, &[]))
        .collect();
    operand
}

/// The tool group at reference zero that lists `members`.
fn tool_group(members: &[u32]) -> DesignConstructionOperandGroup {
    let id = format!("{STREAM}:design-construction-operand-group#100");
    let mut wire = operand_group_wire(&id, SCOPE, members);
    wire["record_index"] = cadmpeg_core::json!(100);
    wire["role"] = cadmpeg_core::json!(DesignOperandRole::ROLE_0X9.raw());
    json::from_value(wire).unwrap()
}

/// The states 3, 2 and 1, newest first, each with the names of its faces.
fn history(names: [&[(&str, i64)]; 3]) -> AsmHistory {
    let states = [3, 2, 1]
        .into_iter()
        .zip(names)
        .map(|(state_id, names)| {
            let mut topology = box_topology();
            for (token, face) in names {
                topology
                    .persistent_subentity_tags
                    .push(face_name_tag(*face, token, &[DESIGN]));
            }
            let versions = topology
                .faces
                .iter()
                .map(|face| AsmEntityVersion {
                    entity_ref: *face,
                    record_ref: *face,
                })
                .collect();
            let id = format!("f3d:history:state#{state_id}");
            (
                delta_state(id, "f3d:history", state_id),
                Some(topology),
                versions,
            )
        })
        .collect();
    crate::test_support::history::history("f3d:history".into(), 0, None, false, states)
}

fn bound(
    mut operands: Vec<DesignFaceOperand>,
    groups: &[DesignConstructionOperandGroup],
    history: &AsmHistory,
) -> Vec<Vec<i64>> {
    let scope = history_scope(
        &format!("{STREAM}:design-parameter-scope#{SCOPE}"),
        DesignFeatureKind::Split,
        SCOPE,
        Some(3),
        Some(2),
    );
    crate::test_support::with_decode_context(|ctx| {
        bind_face_operand_history_candidates(
            ctx,
            &mut operands,
            &[scope],
            groups,
            &[],
            std::slice::from_ref(history),
            &HashMap::new(),
        )
    })
    .unwrap();
    operands
        .into_iter()
        .map(|operand| operand.resolved_face_slots)
        .collect()
}

#[test]
fn each_member_of_a_split_tool_group_selects_its_named_face() {
    let names: &[(&str, i64)] = &[("a", 10), ("b", 20), ("c", 30)];
    let history = history([names; 3]);
    let operands = || {
        vec![
            tool_face(1, &["a"]),
            tool_face(2, &["b"]),
            tool_face(3, &["c"]),
        ]
    };
    assert_eq!(
        bound(operands(), &[tool_group(&[111, 112, 113])], &history),
        [vec![10], vec![20], vec![30]]
    );
    // A face record that the tool group does not list is no tool.
    assert_eq!(
        bound(operands(), &[tool_group(&[111, 112])], &history),
        [vec![10], vec![20], vec![]]
    );
}

#[test]
fn a_split_tool_face_without_a_group_selects_its_named_face() {
    let names: &[(&str, i64)] = &[("a", 10), ("b", 20)];
    assert_eq!(
        bound(vec![tool_face(0, &["b"])], &[], &history([names; 3])),
        [vec![20]]
    );
}

#[test]
fn a_split_tool_name_that_two_faces_carry_selects_none() {
    let names: &[(&str, i64)] = &[("a", 10), ("b", 20), ("b", 30)];
    let history = history([names; 3]);
    let group = tool_group(&[111, 112]);
    assert_eq!(
        bound(
            vec![tool_face(1, &["a"]), tool_face(2, &["b"])],
            std::slice::from_ref(&group),
            &history
        ),
        [vec![10], vec![]]
    );
}

#[test]
fn only_the_one_group_at_reference_zero_of_the_scope_lists_split_tools() {
    let names: &[(&str, i64)] = &[("a", 10), ("b", 20)];
    let history = history([names; 3]);
    let tools = tool_group(&[111, 112]);
    let mut targets = tools.clone();
    targets.scope_reference_ordinal = 1;
    let mut other_scope = tools.clone();
    other_scope.scope_record_index = SCOPE + 1;
    for (groups, selected) in [
        (vec![tools.clone()], vec![20]),
        (vec![tools.clone(), other_scope.clone()], vec![20]),
        (vec![tools.clone(), tools], vec![]),
        (vec![targets], vec![]),
        (vec![other_scope], vec![]),
    ] {
        assert_eq!(
            bound(vec![tool_face(2, &["b"])], &groups, &history),
            [selected]
        );
    }
}

#[test]
fn every_reference_of_a_split_tool_face_names_the_one_face() {
    let names: &[(&str, i64)] = &[("a", 10), ("b", 10), ("c", 20)];
    let history = history([names; 3]);
    for (tokens, selected) in [
        (["a", "b"], vec![10]),
        (["a", "c"], vec![]),
        (["a", "absent"], vec![]),
    ] {
        assert_eq!(
            bound(vec![tool_face(1, &tokens)], &[tool_group(&[111])], &history),
            [selected],
            "{tokens:?}"
        );
    }
}

#[test]
fn a_split_tool_name_counts_in_the_state_before_the_split() {
    // The split divides the named face, and an older state holds the name on
    // another face.
    let history = history([&[("a", 20), ("a", 50)], &[("a", 20)], &[("a", 40)]]);
    assert_eq!(
        bound(
            vec![tool_face(2, &["a"])],
            &[tool_group(&[111, 112])],
            &history
        ),
        [vec![20]]
    );
}
