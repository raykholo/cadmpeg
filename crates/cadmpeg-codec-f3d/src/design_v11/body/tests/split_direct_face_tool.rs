// SPDX-License-Identifier: Apache-2.0
//! Splits whose reference zero is the tool face itself, with no tool group.

use super::*;
use cadmpeg_f3d_native::records::recipes::ConstructionRecipeKind;

const TOOL: u32 = 101;

/// A split of kind `kind` by the face record 101, whose targets form a group
/// of role `role` at reference one.
fn document(kind: DesignFeatureKind, role: DesignOperandRole, slots: Vec<i64>) -> Document {
    let mut split = scope(kind);
    split
        .try_edit(|draft| {
            draft.previous_history_state_id = Some(4);
            draft.layout_fixture_tail();
        })
        .unwrap();
    split.input_states = vec![state(4, vec![face_at(7, 0.0), face_at(8, 5.0)])];
    let mut document = Document::new([split]).groups([group(1, 102, &[103], role)]);
    let mut tool = face_operand(TOOL, 7);
    tool.recipe_kind = ConstructionRecipeKind::Face;
    tool.resolved_face_slots = slots;
    document.records.design_face_operands.push(tool);
    document
}

/// A split of bodies by the face record 101 with the stored choice `extend`.
fn body_split(extend: bool, slots: Vec<i64>) -> Document {
    let mut document = document(DesignFeatureKind::Split, DesignOperandRole::BODIES_A, slots);
    let scope = &mut document.records.design_parameter_scopes[0];
    let DesignScopePayloadMut::Split(split) = scope.payload_mut() else {
        panic!("split scope")
    };
    split.extend_tool = Some(Located {
        value: extend,
        offset: 0,
    });
    document
}

fn tool(stated: Stated) -> (SetSelection, Option<ToolExtension>) {
    let FeatureOperation::Split(split) = stated.operation else {
        panic!("expected a split")
    };
    let SplitMode::ByTools {
        targets,
        tools: SplitTool::Geometry { tools, extend },
        ..
    } = split.mode
    else {
        panic!("expected a split by geometry")
    };
    assert_eq!(names(&targets.unwrap()), [103]);
    (tools, extend)
}

#[test]
fn a_body_split_by_a_face_without_a_group_keeps_its_face_and_its_extension() {
    let stated = body_split(true, vec![7]).stated();
    assert!(stated.noted(F3dLossCode::FeatureSplitBodyDirectFaceToolAssumed));
    assert!(!stated.noted(F3dLossCode::FeatureSplitToolFaceUnresolved));
    let (tools, extend) = tool(stated);
    assert_eq!(names(&tools), [i64::from(TOOL)]);
    assert_eq!(picks(&tools)[0].witness, Some(face_at(7, 0.0).witness));
    assert_eq!(extend, Some(ToolExtension::Extended { method: None }));
}

#[test]
fn an_unresolved_face_without_a_group_stays_the_native_tool() {
    let stated = body_split(false, Vec::new()).stated();
    assert!(stated.noted(F3dLossCode::FeatureSplitToolFaceUnresolved));
    let (tools, extend) = tool(stated);
    assert_eq!(names(&tools), [i64::from(TOOL)]);
    assert_eq!(picks(&tools)[0].witness, None);
    assert_eq!(extend, Some(ToolExtension::Off));
}

#[test]
fn a_bounded_face_at_reference_zero_is_no_body_split_tool() {
    let mut document = body_split(true, vec![7]);
    document.records.design_face_operands[0].recipe_kind = ConstructionRecipeKind::BoundedFace;
    assert!(!matches!(
        document.stated().operation,
        FeatureOperation::Split(_)
    ));
}

#[test]
fn a_face_split_reads_its_tool_face_without_a_group() {
    let stated = document(
        DesignFeatureKind::SplitFace,
        DesignOperandRole::ROLE_0X10,
        vec![8],
    )
    .stated();
    assert!(stated.noted(F3dLossCode::FeatureSplitFaceGroupsUnresolved));
    assert!(!stated.lost("the splitting tool"));
    let (tools, _) = tool(stated);
    assert_eq!(picks(&tools)[0].witness, Some(face_at(8, 5.0).witness));
}
