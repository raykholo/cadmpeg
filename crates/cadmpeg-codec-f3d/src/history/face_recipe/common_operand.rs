// SPDX-License-Identifier: Apache-2.0
//! Select the face of the only prefix operand that every node of a counted
//! recipe names, for a recipe whose nodes bind no complete boundary.

use std::collections::BTreeSet;

use super::FaceRecipeIndex;
use crate::design::decode::dimension_frames::is_standard_recipe_reference_frame;
use crate::design::face_resolve::effective_faces;
use crate::history::body_closures::stable_ref;
use crate::loss::F3dLossCode;
use cadmpeg_f3d_native::records::topology::face::DesignFaceOperand;
use cadmpeg_ir::report::loss::LossNote;

pub(in crate::history) fn common_operand_loss(operand: &str, face: i64) -> LossNote {
    F3dLossCode::FeatureExtrudeFaceRecipeCommonOperandAssumed.note(format!(
        "Face operand {operand} binds no complete counted boundary and selects preceding face {face}, the one face of the prefix operand that every node names, assuming that the boundary of the face differs from the counted one."
    ))
}

/// The one face of the prefix operand that every node of the counted recipe of
/// `operand` names as incident to its boundary edge. `None` for a standard
/// prefix, whose operand zero names the own face, for fewer than two nodes, for
/// no or several such operands, and for an operand that names no or several
/// faces.
pub(in crate::history) fn common_operand_face(operand: &DesignFaceOperand) -> Option<i64> {
    if is_standard_recipe_reference_frame(&operand.recipe_prefix_bytes) {
        return None;
    }
    let (ordinals, nodes) = FaceRecipeIndex::counted(operand)?;
    let [first, others @ ..] = nodes.as_slice() else {
        return None;
    };
    if others.is_empty() {
        return None;
    }
    let mut common = BTreeSet::from([first.root, first.prelude[0]]);
    common.retain(|ordinal| {
        others
            .iter()
            .all(|node| node.root == *ordinal || node.prelude[0] == *ordinal)
    });
    if common.len() != 1 {
        return None;
    }
    let common = usize::try_from(common.pop_first()?).ok()?;
    let mut faces = BTreeSet::new();
    for (reference, &ordinal) in operand.recipe_references.iter().zip(&ordinals) {
        if ordinal != common || reference.design_reference < 0 {
            continue;
        }
        for face in effective_faces(reference) {
            faces.insert(stable_ref(face.as_str())?);
        }
    }
    if faces.len() != 1 {
        return None;
    }
    faces.pop_first()
}

impl FaceRecipeIndex {
    pub(in crate::history) fn holds_boundary(&self, face: i64) -> bool {
        self.boundaries.contains_key(&face)
    }
}

#[cfg(test)]
mod tests;
