// SPDX-License-Identifier: Apache-2.0
use super::bind;
use crate::design::decode::body_reference_tails::TailBodyNodes;
use crate::history::body_selections::FeatureBodySelectionInputs;
use crate::records::bodies::{DesignBodyBinding, DesignBodyBindingWire};
use crate::records::feature::combine::DesignCombineBodyNode;
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::identity::Located;
use crate::records::references::DesignClassTag;
use crate::records::topology::construction::{
    DesignConstructionOperandGroup, DesignConstructionOperandGroupDraft,
    DesignConstructionOperandGroupFrame, DesignConstructionOperandGroupFrameDraft,
    DesignConstructionOperandRole,
};
use crate::records::topology::extrude_selection::DesignOperandRole;
use cadmpeg_ir::features::evaluation::FeatureEvaluation;
use cadmpeg_ir::features::selections::{BodySelection, FaceSelection};
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureId, FeatureOperation};
use cadmpeg_ir::ids::BodyId;

const STREAM: &str = "f3d:Design/BulkStream.dat";

/// Group 20 of scope 10 whose members are the records `members`.
fn group(members: &[u32]) -> DesignConstructionOperandGroup {
    DesignConstructionOperandGroup::try_from(DesignConstructionOperandGroupDraft {
        id: format!("{STREAM}:design-construction-operand-group#20"),
        scope_record_index: 10,
        scope_reference_ordinal: 0,
        record_index: 20,
        byte_offset: 0,
        class_tag: DesignClassTag::try_from("280".to_owned()).unwrap(),
        members: members
            .iter()
            .enumerate()
            .map(|(index, value)| Located {
                value: *value,
                offset: u64::try_from(index).unwrap() * 11,
            })
            .collect(),
        lost_edge_references: Vec::new(),
        frame: DesignConstructionOperandGroupFrame::try_from(
            DesignConstructionOperandGroupFrameDraft {
                member_count_offset: 0,
                auxiliary_records: Vec::new(),
                auxiliary_paths: Vec::new(),
                trailing_records: Vec::new(),
                trailing_transforms: Vec::new(),
                trailing_dual_transforms: Vec::new(),
                trailing_flags: Vec::new(),
                opaque_index: 1,
                opaque_index_offset: 18,
                opaque_scalar: 0.0,
                opaque_scalar_offset: 22,
                variant: false,
                closing_flag: false,
            },
        )
        .unwrap(),
        operand_role: DesignConstructionOperandRole::Other(DesignOperandRole::BODIES_A),
        role_offset: 0,
        paired_class_tag: DesignClassTag::try_from("259".to_owned()).unwrap(),
        paired_byte_offset: 0,
    })
    .unwrap()
}

/// The browser node of tail record `member`, which names body entity `entity`
/// created by scope `creator`.
fn tail(member: u32, entity: u32, creator: u32) -> TailBodyNodes {
    TailBodyNodes {
        tail_id: format!("{STREAM}:design-body-reference-tail#{member}"),
        tail_record_index: u64::from(member),
        nodes: vec![DesignCombineBodyNode {
            record_index: 40 + member,
            body_entity_suffix: entity,
            creating_scope_record_index: creator,
        }],
    }
}

fn body(ordinal: u32) -> BodyId {
    BodyId::mint(format!("f3d:brep:entity#{ordinal}")).unwrap()
}

fn binding(entity: u64, body: Option<BodyId>) -> DesignBodyBinding {
    DesignBodyBinding::try_from(DesignBodyBindingWire {
        component_owner: None,
        component_owner_unresolved: false,
        history_only: false,
        consumers: Vec::new(),
        id: format!("{STREAM}:design-body-binding#0"),
        stream: "Design/BulkStream.dat".into(),
        pair_count: 1,
        pair_ordinal: 0,
        asm_body_key: 5,
        asm_body_key_offset: 0,
        entity_suffix: entity,
        entity_suffix_offset: 8,
        blob_name: "BREP.a.smbh".into(),
        blob_name_offset: 16,
        body,
    })
    .unwrap()
}

fn shell(scope: &DesignParameterScope, bodies: Option<BodySelection>) -> Feature {
    Feature {
        product_definition: None,
        id: FeatureId::mint("f3d:test:feature#shell").unwrap(),
        ordinal: 0,
        name: None,
        suppressed: None,
        dependencies: Default::default(),
        source_properties: Default::default(),
        source_tag: None,
        source_text: None,
        source_content: Default::default(),
        evaluation: FeatureEvaluation::from_definition(FeatureDefinition::Operation(
            FeatureOperation::Shell {
                bodies,
                removed_faces: FaceSelection::Faces(Vec::new()),
                thickness: None,
                outward: None,
                mode: None,
                join: None,
                resolve_intersections: None,
                allow_self_intersections: None,
            },
        )),
        native_ref: Some(scope.id.clone()),
    }
}

/// Bind a Shell whose native body group has the members `members`.
fn bound(
    tails: &[TailBodyNodes],
    bindings: &[DesignBodyBinding],
    members: &[u32],
    stated: bool,
) -> Feature {
    let scope = DesignParameterScope::empty(
        &format!("{STREAM}:design-parameter-scope#10"),
        DesignFeatureKind::Shell,
        10,
    );
    let group = group(members);
    let mut features = [shell(
        &scope,
        stated.then(|| BodySelection::Native(group.id.clone())),
    )];
    let inputs = FeatureBodySelectionInputs {
        scopes: std::slice::from_ref(&scope),
        groups: std::slice::from_ref(&group),
        body_recipe_operands: &[],
        construction_recipes: &[],
        persistent_design_links: &[],
        histories: &[],
        scope_histories: &std::collections::HashMap::new(),
        bodies: &[],
        regions: &[],
        shells: &[],
        faces: &[],
        body_tail_nodes: tails,
        body_bindings: bindings,
    };
    bind(&mut features, &inputs);
    let [feature] = features;
    feature
}

fn selection(feature: &Feature) -> Option<&BodySelection> {
    let FeatureDefinition::Operation(FeatureOperation::Shell { bodies, .. }) =
        feature.evaluation.definition()
    else {
        panic!("Shell");
    };
    bodies.as_ref()
}

#[test]
fn a_shell_selects_the_solved_bodies_its_tail_nodes_name() {
    let feature = bound(
        &[tail(21, 7, 3), tail(22, 8, 3)],
        &[binding(7, Some(body(4))), binding(8, Some(body(5)))],
        &[21, 22],
        true,
    );
    let Some(BodySelection::Resolved { bodies, .. }) = selection(&feature) else {
        panic!("the selection stays native");
    };
    assert_eq!(bodies.as_slice(), [body(4), body(5)]);
}

#[test]
fn a_shell_whose_node_has_no_solved_body_stays_native() {
    let feature = bound(&[tail(21, 7, 3)], &[binding(7, None)], &[21], true);
    assert!(matches!(
        selection(&feature),
        Some(BodySelection::Native(_))
    ));
}

#[test]
fn a_shell_whose_member_has_no_tail_stays_native() {
    let feature = bound(
        &[tail(21, 7, 3)],
        &[binding(7, Some(body(4)))],
        &[21, 22],
        true,
    );
    assert!(matches!(
        selection(&feature),
        Some(BodySelection::Native(_))
    ));
}

#[test]
fn a_shell_without_a_body_group_stays_without_one() {
    let feature = bound(
        &[tail(21, 7, 3)],
        &[binding(7, Some(body(4)))],
        &[21],
        false,
    );
    assert!(selection(&feature).is_none());
}
