// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::test_support::history::{
    changed_boundary_operand, four_face_bounded_operand, tetrahedron_topology,
};

/// The operand of [`four_face_bounded_operand`] whose last prefix operand names
/// no face, so that no complete boundary binds.
fn operand_without_last_neighbour() -> DesignFaceOperand {
    let mut operand = four_face_bounded_operand();
    operand.recipe_references[3].candidate_faces.clear();
    operand
}

fn common(operand: &DesignFaceOperand) -> Option<i64> {
    let index = FaceRecipeIndex::new(&tetrahedron_topology());
    common_operand_face(operand).filter(|face| index.holds_boundary(*face))
}

#[test]
fn the_operand_that_every_node_names_supplies_the_face() {
    let index = FaceRecipeIndex::new(&tetrahedron_topology());
    let operand = operand_without_last_neighbour();
    assert_eq!(index.resolve(&operand), None);
    assert_eq!(common(&operand), Some(100));
}

#[test]
fn a_common_operand_with_no_or_several_faces_supplies_no_face() {
    for faces in [&[][..], &[100, 101], &[999]] {
        let mut operand = operand_without_last_neighbour();
        operand.recipe_references[0].candidate_faces = faces
            .iter()
            .map(|face| cadmpeg_f3d_native::ids::brep_face_id(*face))
            .collect();
        assert_eq!(common(&operand), None, "{faces:?}");
    }
}

#[test]
fn nodes_with_no_or_several_common_operands_supply_no_face() {
    let with_pairs = |pairs: [[i32; 2]; 3]| {
        let mut operand = operand_without_last_neighbour();
        for (node, [root, other]) in operand.recipe_nodes.iter_mut().zip(pairs) {
            let structure = node.recipe_structure.as_mut().unwrap();
            structure.root = root;
            structure.prelude[0] = other;
        }
        operand
    };
    for (pairs, expected) in [
        ([[1, 0], [0, 2], [3, 0]], Some(100)),
        ([[0, 1], [1, 0], [0, 1]], None),
        ([[0, 1], [1, 2], [2, 0]], None),
    ] {
        assert_eq!(common(&with_pairs(pairs)), expected, "{pairs:?}");
    }
}

#[test]
fn one_node_supplies_no_common_operand_face() {
    let mut operand = operand_without_last_neighbour();
    operand.recipe_nodes.truncate(1);
    operand.recipe_program = vec![0, -1, 1];
    operand
        .recipe_program
        .extend_from_slice(&operand.recipe_nodes[0].program);
    assert!(FaceRecipeIndex::reads(&operand));
    assert_eq!(common(&operand), None);
}

#[test]
fn a_recipe_with_a_standard_prefix_keeps_the_own_face_rule() {
    let operand = changed_boundary_operand();
    assert!(FaceRecipeIndex::reads(&operand));
    assert_eq!(common(&operand), None);
}
