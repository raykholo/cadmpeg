// SPDX-License-Identifier: Apache-2.0
//! `DeleteFace` members whose recipe binds no complete face boundary.

use super::super::{
    bind_historical_face_operand_candidates, FaceOperandCaches, FaceOperandTransition,
};
use crate::history::fallback_face::Withdrawals;
use crate::history_records::AsmHistoricalPersistentSubentityTag;
use crate::loss::F3dLossCode;
use crate::records::dimensions::DesignRecipeReference;
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::topology::body_recipe::AsmHistoricalEntityKind;
use crate::test_support::history::{
    face_operand_21, recipe_operand_reference, tetrahedron_topology,
};

/// The selection of the one member of a `DeleteFace` whose operation deletes
/// `deleted` of the faces 100 to 103, with the codes of its losses. Each row of
/// `tags` is a face with its token and Design references. The recipe has
/// `references` and no node.
fn selection(
    deleted: &[i64],
    tags: &[(i64, &str, &[i64])],
    references: Vec<DesignRecipeReference>,
) -> (Vec<i64>, Vec<cadmpeg_ir::report::loss::LossKind>) {
    let mut previous = tetrahedron_topology();
    for (face, token, design_references) in tags {
        previous
            .persistent_subentity_tags
            .push(AsmHistoricalPersistentSubentityTag {
                entity_kind: AsmHistoricalEntityKind::Face,
                entity_ref: *face,
                selector: 1,
                token: (*token).into(),
                token_integer: 0,
                design_references: design_references.to_vec(),
                ordinal: 0,
            });
    }
    let mut result = previous.clone();
    let kept = |face: i64| !deleted.contains(&face);
    result.faces.retain(|face| kept(*face));
    result.face_loops.retain(|row| kept(row.owner_ref));
    result.loop_coedges.retain(|row| kept(row.owner_ref - 100));
    result
        .coedge_topology
        .retain(|row| kept(row.owner_loop - 100));
    result
        .persistent_subentity_tags
        .retain(|tag| kept(tag.entity_ref));
    let mut operand = face_operand_21(2, &[0, -1, 3]);
    operand.recipe_references = references;
    let scope = DesignParameterScope::empty("f3d:test:scope#10", DesignFeatureKind::DeleteFace, 10);
    let [earlier, current] = [1, 2].map(|state_id| {
        crate::test_support::history::delta_state(
            format!("f3d:test:state#{state_id}"),
            "f3d:test:history#1",
            state_id,
        )
    });
    let history = crate::test_support::history::history(
        "f3d:test:history#1".into(),
        0,
        None,
        false,
        vec![
            (current, Some(result), Vec::new()),
            (earlier, Some(previous.clone()), Vec::new()),
        ],
    );
    let histories = Vec::new();
    let held = crate::history_records::HeldTopologies::new(&histories);
    let mut withdrawals = Withdrawals::default();
    bind_historical_face_operand_candidates(
        &mut operand,
        &FaceOperandTransition {
            scope: &scope,
            history: &history,
            state: &history.states()[0],
            previous: &history.states()[1],
            topology: &previous,
            held: &held,
        },
        &[super::group(0x10_0000_0000, 21, 10)],
        &crate::history_records::fast_map::FastMap::default(),
        &mut FaceOperandCaches::default(),
        &mut withdrawals,
    )
    .unwrap();
    let codes = withdrawals
        .losses
        .into_iter()
        .map(|loss| loss.code)
        .collect();
    (operand.resolved_face_slots, codes)
}

/// The recipe of an imported face: prefix operand 0 names face 100 and the
/// operands after it name its neighbors.
fn imported_recipe() -> Vec<DesignRecipeReference> {
    (0..4)
        .map(|operand| recipe_operand_reference(operand, &format!("t{operand}"), -300, &[]))
        .collect()
}

const IMPORTED: [(i64, &str, &[i64]); 4] = [
    (100, "t0", &[-300]),
    (101, "t1", &[-300]),
    (102, "t2", &[-300]),
    (103, "t3", &[-300]),
];

#[test]
fn a_delete_face_selects_the_deleted_face_that_its_first_operand_names() {
    let (faces, losses) = selection(&[100], &IMPORTED, imported_recipe());
    assert_eq!(faces, [100]);
    assert!(losses.is_empty(), "{losses:?}");
}

#[test]
fn a_delete_face_that_deletes_further_faces_charges_its_first_operand() {
    let (faces, losses) = selection(&[100, 102], &IMPORTED, imported_recipe());
    assert_eq!(faces, [100]);
    assert_eq!(
        losses,
        [F3dLossCode::FeatureDeleteFaceFirstOperandAssumed.kind()]
    );
}

#[test]
fn a_delete_face_selects_no_face_where_its_first_operand_names_a_kept_face() {
    for deleted in [&[101][..], &[101, 102][..]] {
        let (faces, losses) = selection(deleted, &IMPORTED, imported_recipe());
        assert!(faces.is_empty(), "{faces:?}");
        assert!(losses.is_empty(), "{losses:?}");
    }
}

#[test]
fn a_first_operand_names_the_face_that_carries_all_its_names() {
    // A split leaves both parts the first name and gives one part a second.
    let tags: [(i64, &str, &[i64]); 2] = [(100, "t0", &[-300]), (101, "t0", &[-300, 309])];
    let references = vec![
        recipe_operand_reference(0, "t0", -300, &[]),
        recipe_operand_reference(0, "t0", 309, &[]),
    ];
    assert_eq!(selection(&[100, 101], &tags, references).0, [101]);
    let references = vec![recipe_operand_reference(0, "t0", -300, &[])];
    assert!(selection(&[100, 101], &tags, references).0.is_empty());
}

#[test]
fn a_recipe_without_names_selects_the_only_face_that_the_operation_deletes() {
    let (faces, losses) = selection(&[102], &[], Vec::new());
    assert_eq!(faces, [102]);
    assert!(losses.is_empty(), "{losses:?}");
    assert!(selection(&[101, 102], &[], Vec::new()).0.is_empty());
    // Every face that the recipe names stays.
    let references = vec![
        recipe_operand_reference(0, "absent", -300, &[]),
        recipe_operand_reference(1, "t1", -300, &[]),
    ];
    assert!(selection(&[102], &IMPORTED, references).0.is_empty());
}
