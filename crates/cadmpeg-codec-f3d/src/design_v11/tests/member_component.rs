// SPDX-License-Identifier: Apache-2.0
use super::*;

#[test]
fn a_member_design_without_a_scope_is_held_by_the_nearest_member_that_places_it() {
    const OUTER: &str = "outer.f3d@";
    let definitions = [
        definition(
            "f3d:xref:product-definition#outer.f3d",
            Storage::Embedded,
            &[],
        ),
        definition(
            "f3d:outer.f3d@xref:product-definition#inner.f3d",
            Storage::Embedded,
            &[],
        ),
        definition(
            "f3d:inner.f3d@xref:product-definition#deep.f3d",
            Storage::Embedded,
            &[],
        ),
        definition(
            "f3d:deep.f3d@model:component#c",
            Storage::Embedded,
            &["f3d:deep.f3d@brep:entity#1"],
        ),
    ];
    let placers = crate::design_v11::Placers::new(&definitions);
    let scopes = BTreeMap::from([(String::new(), 0_u8), (OUTER.to_owned(), 0)]);
    assert_eq!(crate::design_v11::host(&scopes, &placers, OUTER), OUTER);
    assert_eq!(
        crate::design_v11::host(&scopes, &placers, "inner.f3d@"),
        OUTER
    );
    assert_eq!(
        crate::design_v11::host(&scopes, &placers, "deep.f3d@"),
        OUTER
    );
    assert_eq!(crate::design_v11::host(&scopes, &placers, "stray.f3d@"), "");
    assert_eq!(
        crate::design_v11::host(&BTreeMap::<String, u8>::new(), &placers, "deep.f3d@"),
        ""
    );

    let scopes = BTreeMap::from([
        (String::new(), (crate::tree::file_root_id(), ())),
        (
            OUTER.to_owned(),
            (
                ProductDefinitionId::mint("f3d:xref:product-definition#outer.f3d").unwrap(),
                (),
            ),
        ),
    ]);
    let spans = crate::design_v11::span(&definitions, &placers, &scopes);
    assert!(spans[OUTER]
        .bodies
        .contains(&BodyId::mint("f3d:deep.f3d@brep:entity#1").unwrap()));
}

#[test]
fn a_group_scope_excludes_unreachable_member_bodies() {
    use cadmpeg_ir::design::feature::{Feature, FeatureDefinition};
    let member = "f3d:xref:product-definition#member.f3d";
    let mut ir = cadmpeg_ir::CadIr::empty();
    ir.model.product_definitions = vec![
        definition(member, Storage::Embedded, &[]),
        definition(
            "f3d:member.f3d@model:component#part",
            Storage::Embedded,
            &["f3d:member.f3d@brep:entity#1"],
        ),
    ];
    let feature = Feature {
        id: FeatureId::mint("f3d:member.f3d@model:feature#sketch").unwrap(),
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation: FeatureOperation::unresolved(OperationFamily::Sketch),
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        native_ref: None,
        unstated: None,
    };
    let mut projected = super::super::timeline::Projected::default();
    crate::test_support::with_decode_context(|ctx| {
        super::super::sketch::hold(
            ctx,
            "member.f3d@",
            vec![feature],
            (
                &super::super::sketch::ScopeKeys::new(),
                &super::super::states::Tails::new(),
            ),
            &mut projected,
            &mut Vec::new(),
        )
    })
    .unwrap();
    let scopes = BTreeMap::from([(
        "member.f3d@".to_owned(),
        (ProductDefinitionId::mint(member).unwrap(), projected),
    )]);
    let placers = super::super::Placers::new(&ir.model.product_definitions);
    let mut losses = Vec::new();
    let mut spans = super::super::span(&ir.model.product_definitions, &placers, &scopes);
    super::super::restrict_group_spans(&ir, &scopes, &mut spans, &mut losses);
    assert_eq!(scopes.len(), 1);
    assert!(spans["member.f3d@"].bodies.is_empty());
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::F3dLossCode::DesignScopeBodyUnspanned.kind()
    );
    assert_eq!(ir.model.product_definitions[1].bodies.len(), 1);
}

#[test]
fn a_group_scope_with_its_own_bodies_is_retained() {
    let mut ir = cadmpeg_ir::CadIr::empty();
    let root = crate::tree::file_root_id();
    ir.model.product_definitions = vec![definition(
        root.as_str(),
        Storage::Embedded,
        &["f3d:brep:entity#1"],
    )];
    let mut projected = super::super::timeline::Projected::default();
    crate::test_support::with_decode_context(|ctx| {
        super::super::sketch::hold(
            ctx,
            "",
            Vec::new(),
            (
                &super::super::sketch::ScopeKeys::new(),
                &super::super::states::Tails::new(),
            ),
            &mut projected,
            &mut Vec::new(),
        )
    })
    .unwrap();
    let scopes = BTreeMap::from([(String::new(), (root, projected))]);
    let placers = super::super::Placers::new(&ir.model.product_definitions);
    let mut losses = Vec::new();
    let mut spans = super::super::span(&ir.model.product_definitions, &placers, &scopes);
    super::super::restrict_group_spans(&ir, &scopes, &mut spans, &mut losses);
    assert_eq!(scopes.len(), 1);
    assert!(losses.is_empty());
    assert!(spans[""]
        .bodies
        .contains(&BodyId::mint("f3d:brep:entity#1").unwrap()));
}

#[test]
fn a_root_group_excludes_unplaced_member_bodies() {
    let mut ir = cadmpeg_ir::CadIr::empty();
    let root = crate::tree::file_root_id();
    ir.model.product_definitions = vec![
        definition(root.as_str(), Storage::Embedded, &[]),
        definition(
            "f3d:member.f3d@model:component#part",
            Storage::Embedded,
            &["f3d:member.f3d@brep:entity#1"],
        ),
    ];
    let mut projected = super::super::timeline::Projected::default();
    crate::test_support::with_decode_context(|ctx| {
        super::super::sketch::hold(
            ctx,
            "",
            Vec::new(),
            (
                &super::super::sketch::ScopeKeys::new(),
                &super::super::states::Tails::new(),
            ),
            &mut projected,
            &mut Vec::new(),
        )
    })
    .unwrap();
    let scopes = BTreeMap::from([(String::new(), (root, projected))]);
    let placers = super::super::Placers::new(&ir.model.product_definitions);
    let mut spans = super::super::span(&ir.model.product_definitions, &placers, &scopes);
    let mut losses = Vec::new();
    super::super::restrict_group_spans(&ir, &scopes, &mut spans, &mut losses);
    assert!(spans[""].bodies.is_empty());
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::F3dLossCode::DesignScopeBodyUnspanned.kind()
    );
    assert_eq!(ir.model.product_definitions[1].bodies.len(), 1);
}

#[test]
fn a_base_feature_binding_only_bodies_of_its_owner_names_the_owner() {
    use crate::records::bodies::{DesignBodyBinding, DesignBodyBindingWire};
    use crate::records::feature::base_feature::{
        DesignBaseFeatureConstruction, DesignBaseFeatureEntry,
    };
    use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
    let scope = "f3d:xref/role-1/reference-0/occurrence-0/archive:product-definition#0";
    let owner = "f3d:xref/role-1/reference-0/occurrence-0/model:component#embedded";
    let occurrence = cadmpeg_ir::ids::OccurrenceId::mint("f3d:model:occurrence#embedded").unwrap();
    let mut member = file_definition(scope);
    member.occurrences.push(occurrence.clone());
    let (mut ir, ids, owners) = component_document(
        scope,
        vec![
            member,
            definition(owner, Storage::Embedded, &["f3d:brep:entity#1"]),
        ],
        &[
            ("held", owner),
            ("foreign", owner),
            ("bodiless", owner),
            ("insert", owner),
        ],
    );
    ir.model
        .occurrences
        .push(cadmpeg_ir::products::Occurrence::new(
            occurrence,
            ProductDefinitionId::mint(owner).unwrap(),
            None,
        ));
    let binding = |suffix: u64, body: &str| {
        DesignBodyBinding::try_from(DesignBodyBindingWire {
            component_owner: None,
            component_owner_unresolved: false,
            history_only: false,
            consumers: Vec::new(),
            id: format!("{STREAM}:design-body-binding#{}", suffix * 100),
            stream: "FusionAssetName[Active]/Design1/BulkStream.dat".to_owned(),
            pair_count: 1,
            pair_ordinal: 0,
            asm_body_key: 7,
            asm_body_key_offset: suffix * 100,
            entity_suffix: suffix,
            entity_suffix_offset: suffix * 100 + 8,
            blob_name: "BREP.body".to_owned(),
            blob_name_offset: suffix * 100 + 20,
            body: Some(BodyId::mint(body).unwrap()),
        })
        .unwrap()
    };
    let bindings = [
        binding(20, "f3d:brep:entity#1"),
        binding(21, "f3d:brep:entity#2"),
    ];
    let records = [
        ("Base Feature", &[20][..]),
        ("Base Feature", &[21]),
        ("Base Feature", &[]),
        ("Component Insert", &[]),
    ]
    .into_iter()
    .enumerate()
    .map(|(index, (kind, suffixes))| {
        let id = format!("{STREAM}:design-parameter-scope#{}", 100 + index);
        ir.design.features[index].native_ref = Some(id.clone());
        let mut record = DesignParameterScope::empty(
            &id,
            DesignFeatureKind::try_from(kind.to_owned()).unwrap(),
            100 + u32::try_from(index).unwrap(),
        );
        if let crate::records::feature::scope::DesignScopePayloadMut::BaseFeature(slot) =
            record.payload_mut()
        {
            let entry = |value: u64| DesignBaseFeatureEntry {
                value,
                offset: 0,
                field: [0; 6],
            };
            *slot = Some(DesignBaseFeatureConstruction::TimelineOwnedBodies {
                parameter_bodies: suffixes.iter().map(|suffix| entry(suffix + 100)).collect(),
                bodies: suffixes.iter().copied().map(entry).collect(),
                owner_record: 9,
                owner_reference_offset: 0,
                copy_sources: Vec::new(),
                owner_timeline_name: None,
            });
        }
        record
    })
    .collect::<Vec<_>>();
    let features = records
        .iter()
        .map(|record| {
            let mut feature = crate::test_support::configuration_table::neutral_feature(
                record,
                "f3d:design:feature#held",
            );
            feature.native_ref = Some(record.id.clone());
            feature.product_definition = Some(ProductDefinitionId::mint(owner).unwrap());
            feature
        })
        .collect::<Vec<_>>();
    let unstated = super::super::unstated_components(
        &records,
        &bindings,
        &ir.model.product_definitions,
        &features,
    );
    let mut losses = Vec::new();
    super::super::settle_components(
        &mut ir,
        &[(ProductDefinitionId::mint(scope).unwrap(), ids)],
        &owners,
        &unstated,
        &mut losses,
    );
    let components = ir
        .design
        .features
        .iter()
        .map(|feature| feature.component.as_ref().map(ProductDefinitionId::as_str))
        .collect::<Vec<_>>();
    assert_eq!(components, [Some(owner), None, None, None]);
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}")
    };
    assert!(!loss.message.contains("f3d:design:feature#held"));
    for key in ["foreign", "bodiless", "insert"] {
        assert!(loss.message.contains(&format!("f3d:design:feature#{key}")));
    }
}

#[test]
fn scope_ownership_uses_the_model_feature_before_the_document_definition() {
    use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
    let root = ProductDefinition::root(
        ProductDefinitionId::mint("f3d:model:component#root").unwrap(),
        ExternalDocument::path("part.f3d"),
    );
    let member = file_definition("f3d:xref:product-definition#part.f3d");
    let owner = definition("f3d:model:component#child", Storage::Embedded, &[]);
    let definitions = vec![root.clone(), member.clone(), owner.clone()];
    let root_scope = DesignParameterScope::empty(
        "f3d:Design/BulkStream.dat:design-parameter-scope#1",
        DesignFeatureKind::BaseFeature,
        1,
    );
    let member_scope = DesignParameterScope::empty(
        "f3d:part.f3d@Design/BulkStream.dat:design-parameter-scope#1",
        DesignFeatureKind::BaseFeature,
        1,
    );
    assert_eq!(
        super::super::owning_definition(&definitions, &[], &root_scope),
        Some(root.id.clone())
    );
    assert_eq!(
        super::super::owning_definition(&definitions, &[], &member_scope),
        Some(member.id)
    );
    let mut feature = crate::test_support::configuration_table::neutral_feature(
        &member_scope,
        "f3d:design:feature#held",
    );
    feature.native_ref = Some(member_scope.id.clone());
    feature.product_definition = Some(owner.id.clone());
    assert_eq!(
        super::super::owning_definition(
            &definitions,
            std::slice::from_ref(&feature),
            &member_scope
        ),
        Some(owner.id)
    );
    assert_eq!(
        super::super::owning_definition(&definitions, std::slice::from_ref(&feature), &root_scope),
        Some(root.id)
    );
    feature.product_definition = None;
    assert_eq!(
        super::super::owning_definition(&definitions, &[feature], &member_scope),
        None
    );
}
