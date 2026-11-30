// SPDX-License-Identifier: Apache-2.0
use super::{bind, Inputs};
use crate::records::bodies::{DesignBodyBinding, DesignBodyBindingWire};
use crate::records::body_reference_tail::{
    BodyTailReference, DesignBodyReferenceTail, DesignBodyReferenceTailWire,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::identity::Located;
use crate::records::references::DesignClassTag;
use crate::records::topology::{
    construction::{
        DesignConstructionOperandGroup, DesignConstructionOperandGroupDraft,
        DesignConstructionOperandGroupFrame, DesignConstructionOperandGroupFrameDraft,
        DesignConstructionOperandRole,
    },
    extrude_selection::DesignOperandRole,
};
use cadmpeg_ir::features::operation_settings::BodyRetentionMode;
use cadmpeg_ir::features::patterns::PatternSeed;
use cadmpeg_ir::features::selections::BodySelection;
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureId, FeatureOperation};
use cadmpeg_ir::ids::BodyId;

const STREAM: &str = "f3d:Design/BulkStream.dat";
const NODE_GUID: &str = "D26351F0-5940-4D23-AA20-2C35475A6D9E";
const SCOPE: u32 = 100;
const GROUP: u32 = 101;
const MEMBER: u32 = 104;

fn scope_id() -> String {
    format!("{STREAM}:design-parameter-scope#{SCOPE}")
}

fn group_id() -> String {
    format!("{STREAM}:design-construction-operand-group#{GROUP}")
}

fn group(role: DesignOperandRole) -> DesignConstructionOperandGroup {
    DesignConstructionOperandGroup::try_from(DesignConstructionOperandGroupDraft {
        id: group_id(),
        scope_record_index: SCOPE,
        scope_reference_ordinal: 0,
        record_index: GROUP,
        byte_offset: 0,
        class_tag: DesignClassTag::try_from("272".to_owned()).unwrap(),
        members: vec![Located {
            value: MEMBER,
            offset: 0,
        }],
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
        operand_role: DesignConstructionOperandRole::Other(role),
        role_offset: 0,
        paired_class_tag: DesignClassTag::try_from("260".to_owned()).unwrap(),
        paired_byte_offset: 0,
    })
    .unwrap()
}

/// The 51-byte typed local reference to record `target` of type `guid`.
fn typed_reference(target: u64, guid: &str) -> Vec<u8> {
    let mut bytes = vec![1];
    bytes.extend_from_slice(&target.to_le_bytes());
    bytes.extend_from_slice(&36_u32.to_le_bytes());
    bytes.extend_from_slice(guid.as_bytes());
    bytes.extend_from_slice(&[0, 0]);
    bytes
}

fn tail(record_index: u64, reference: Vec<u8>) -> DesignBodyReferenceTail {
    DesignBodyReferenceTail::try_from(DesignBodyReferenceTailWire {
        id: format!("{STREAM}:design-body-reference-tail#{record_index}"),
        record_index,
        byte_offset: 10,
        serialization_form: Located {
            value: 0,
            offset: 30,
        },
        first_count_offset: 34,
        first_references: Vec::new(),
        second_count_offset: 38,
        second_references: vec![BodyTailReference::new(42, reference).unwrap()],
        extra_zero: None,
        trailing_form: Located {
            value: 8,
            offset: 42 + 51,
        },
    })
    .unwrap()
}

fn body(name: &str) -> BodyId {
    BodyId::mint(format!("f3d:brep/{name}.smbh/brep:entity#1")).unwrap()
}

fn binding(entity_suffix: u64, body: Option<BodyId>) -> DesignBodyBinding {
    DesignBodyBinding::try_from(DesignBodyBindingWire {
        component_owner: None,
        component_owner_unresolved: false,
        history_only: false,
        consumers: Vec::new(),
        id: format!("{STREAM}:design-body-binding#{}", entity_suffix * 100),
        stream: "Design/BulkStream.dat".into(),
        pair_count: 1,
        pair_ordinal: 0,
        asm_body_key: 9,
        asm_body_key_offset: entity_suffix * 100,
        entity_suffix,
        entity_suffix_offset: entity_suffix * 100 + 8,
        blob_name: "BREP.tool.smbh".into(),
        blob_name_offset: entity_suffix * 100 + 16,
        body,
    })
    .unwrap()
}

fn feature(definition: FeatureDefinition) -> Feature {
    Feature {
        product_definition: None,
        id: FeatureId::mint("f3d:test:feature#tail").unwrap(),
        ordinal: 0,
        name: None,
        suppressed: None,
        dependencies: Default::default(),
        source_properties: Default::default(),
        source_tag: None,
        source_text: None,
        source_content: Default::default(),
        evaluation: cadmpeg_ir::features::evaluation::FeatureEvaluation::from_definition(
            definition,
        ),
        native_ref: Some(scope_id()),
    }
}

fn delete_body() -> Feature {
    feature(FeatureDefinition::Operation(FeatureOperation::DeleteBody {
        bodies: BodySelection::Native(group_id()),
        mode: BodyRetentionMode::DeleteSelected,
    }))
}

fn run(
    feature: &mut Feature,
    role: DesignOperandRole,
    tails: &[DesignBodyReferenceTail],
    bindings: &[DesignBodyBinding],
) {
    let scope = DesignParameterScope::empty(&scope_id(), DesignFeatureKind::RemoveBody, SCOPE);
    let group = group(role);
    bind(
        std::slice::from_mut(feature),
        &Inputs {
            scopes: std::slice::from_ref(&scope),
            groups: std::slice::from_ref(&group),
            tails,
            bindings,
        },
    );
}

fn delete_selection(feature: &Feature) -> &BodySelection {
    let FeatureDefinition::Operation(FeatureOperation::DeleteBody { bodies, .. }) =
        feature.evaluation.definition()
    else {
        panic!("not a DeleteBody");
    };
    bodies
}

/// The browser node of a body names the body whose entity suffix is one less.
#[test]
fn delete_body_resolves_its_member_through_the_browser_node() {
    let mut feature = delete_body();
    run(
        &mut feature,
        DesignOperandRole::BODIES_A,
        &[tail(u64::from(MEMBER), typed_reference(46, NODE_GUID))],
        &[binding(45, Some(body("a"))), binding(46, Some(body("b")))],
    );
    let BodySelection::Resolved { bodies, native } = delete_selection(&feature) else {
        panic!("selection stays unresolved");
    };
    assert_eq!(bodies.as_slice(), [body("a")]);
    assert_eq!(native.as_str(), group_id());
}

#[test]
fn a_reference_to_another_record_type_resolves_nothing() {
    let mut feature = delete_body();
    run(
        &mut feature,
        DesignOperandRole::BODIES_A,
        &[tail(
            u64::from(MEMBER),
            typed_reference(46, "9716F783-676D-42E0-93F9-EBF273E7C035"),
        )],
        &[binding(45, Some(body("a")))],
    );
    assert!(matches!(
        delete_selection(&feature),
        BodySelection::Native(_)
    ));
}

#[test]
fn a_body_suffix_without_a_solved_body_resolves_nothing() {
    let mut feature = delete_body();
    run(
        &mut feature,
        DesignOperandRole::BODIES_A,
        &[tail(u64::from(MEMBER), typed_reference(46, NODE_GUID))],
        &[binding(45, None)],
    );
    assert!(matches!(
        delete_selection(&feature),
        BodySelection::Native(_)
    ));
}

#[test]
fn a_group_of_another_role_resolves_nothing() {
    let mut feature = delete_body();
    run(
        &mut feature,
        DesignOperandRole::ROLE_0X5,
        &[tail(u64::from(MEMBER), typed_reference(46, NODE_GUID))],
        &[binding(45, Some(body("a")))],
    );
    assert!(matches!(
        delete_selection(&feature),
        BodySelection::Native(_)
    ));
}

#[test]
fn a_body_pattern_seed_resolves_through_its_second_role_group() {
    let pattern = cadmpeg_ir::features::patterns::PatternKind::new(
        cadmpeg_ir::features::patterns::PatternTransform::Mirror {
            plane_origin: cadmpeg_ir::features::geometry::FinitePoint3::new(
                cadmpeg_ir::math::Point3::new(0.0, 0.0, 0.0),
            )
            .unwrap(),
            plane_normal: cadmpeg_ir::features::geometry::FeatureDirection3::new(
                cadmpeg_ir::math::Vector3::new(1.0, 0.0, 0.0),
            )
            .unwrap(),
        },
    )
    .unwrap();
    let mut feature = feature(FeatureDefinition::Operation(FeatureOperation::Pattern {
        seeds: vec![PatternSeed::Bodies(BodySelection::Native(group_id()))],
        pattern,
    }));
    run(
        &mut feature,
        DesignOperandRole::BODIES_B,
        &[tail(u64::from(MEMBER), typed_reference(46, NODE_GUID))],
        &[binding(45, Some(body("a")))],
    );
    let FeatureDefinition::Operation(FeatureOperation::Pattern { seeds, .. }) =
        feature.evaluation.definition()
    else {
        panic!("not a Pattern");
    };
    let [PatternSeed::Bodies(BodySelection::Resolved { bodies, .. })] = seeds.as_slice() else {
        panic!("seed stays unresolved");
    };
    assert_eq!(bodies.as_slice(), [body("a")]);
}
