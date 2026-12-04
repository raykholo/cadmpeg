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
    let mut spanned = BTreeMap::<String, BTreeSet<String>>::new();
    for definition in &definitions {
        let prefix = crate::ids::document_prefix(definition.id.as_str());
        let scope = crate::design_v11::host(&scopes, &placers, prefix);
        spanned
            .entry(scopes[&scope].0.as_str().to_owned())
            .or_default()
            .insert(definition.id.as_str().to_owned());
    }
    let spans = crate::design_v11::span(&definitions, &spanned, &scopes);
    assert!(spans[OUTER]
        .bodies
        .contains(&BodyId::mint("f3d:deep.f3d@brep:entity#1").unwrap()));
}

/// The root component of an archive member folds into the definition that
/// stands for the member, and its scopes keep the id of the component.
#[test]
fn a_feature_of_a_folded_root_component_belongs_to_the_definition_of_its_member() {
    let member = "f3d:xref:product-definition#outer.f3d";
    let part = "f3d:outer.f3d@model:component#part";
    let definitions =
        [member, part].map(|definition_id| definition(definition_id, Storage::Embedded, &[]));
    let owner = |owner| {
        let stream = "f3d:outer.f3d@FusionAssetName[Active]/Design1/BulkStream.dat";
        let mut scope = scope(stream, DesignFeatureKind::Extrude, 10);
        scope.product_owner = Some(owner);
        crate::design_v11::owning_definition(&definitions, &scope)
    };
    let component = |id: &str| {
        crate::records::feature::owner::DesignScopeOwner::Component(
            ProductDefinitionId::mint(id).unwrap(),
        )
    };
    let id = |id: &str| ProductDefinitionId::mint(id).ok();
    assert_eq!(owner(component(part)), id(part));
    assert_eq!(
        owner(component("f3d:outer.f3d@model:component#root")),
        id(member)
    );
    assert_eq!(
        owner(crate::records::feature::owner::DesignScopeOwner::Document),
        id(member)
    );
}

#[test]
fn a_scope_does_not_assign_features_to_a_definition_with_its_own_scope() {
    let root = "f3d:archive:product-definition#root";
    let child = "f3d:member.f3d@model:component#child";
    let occurrence = cadmpeg_ir::ids::OccurrenceId::mint("f3d:model:occurrence#child").unwrap();
    let mut definition = file_definition(root);
    definition.occurrences.push(occurrence.clone());
    let (mut ir, ids, owners) = component_document(
        root,
        vec![definition, file_definition(child)],
        &[("child", child)],
    );
    ir.model
        .occurrences
        .push(cadmpeg_ir::products::Occurrence::new(
            occurrence,
            ProductDefinitionId::mint(child).unwrap(),
            None,
        ));
    let mut child_scope = ir.design.scopes[0].clone();
    child_scope.definition = ProductDefinitionId::mint(child).unwrap();
    child_scope.roots.clear();
    ir.design.scopes.push(child_scope);
    let mut losses = Vec::new();
    super::super::settle_components(
        &mut ir,
        &[(ProductDefinitionId::mint(root).unwrap(), ids)],
        &owners,
        &BTreeSet::new(),
        &mut losses,
    );
    assert!(ir.design.features[0].component.is_none());
    assert_eq!(
        ir.spanned_definitions(&ProductDefinitionId::mint(root).unwrap()),
        BTreeSet::from([root])
    );
    let [loss] = losses.as_slice() else {
        panic!("one loss: {losses:?}")
    };
    assert_eq!(
        loss.code,
        crate::loss::F3dLossCode::HistoryMemberComponentUnstated.kind()
    );
    assert!(loss.message.contains(child));
    assert!(loss.message.contains("f3d:design:feature#child"));
}

#[test]
fn a_stored_frame_feature_belongs_to_its_component_definition() {
    let member = "f3d:xref:product-definition#outer.f3d";
    let part = "f3d:outer.f3d@model:component#part";
    let stored = format!("{part}/stored-frame");
    let (mut ir, ids, mut owners) = component_document(
        member,
        [member, part, stored.as_str()]
            .map(|id| definition(id, Storage::Embedded, &[]))
            .to_vec(),
        &[("stored", stored.as_str())],
    );
    let stream = "f3d:outer.f3d@FusionAssetName[Active]/Design1/BulkStream.dat";
    let mut record = scope(stream, DesignFeatureKind::Extrude, 10);
    record.product_owner = Some(crate::records::feature::owner::DesignScopeOwner::Component(
        ProductDefinitionId::mint(&stored).unwrap(),
    ));
    let owner = super::super::owning_definition(&ir.model.product_definitions, &record).unwrap();
    assert_eq!(owner.as_str(), part);
    owners.insert(ir.design.features[0].id.clone(), owner);
    let mut losses = Vec::new();
    super::super::settle_components(
        &mut ir,
        &[(ProductDefinitionId::mint(member).unwrap(), ids)],
        &owners,
        &BTreeSet::new(),
        &mut losses,
    );
    assert_eq!(
        ir.design.features[0].component.as_ref().unwrap().as_str(),
        part
    );
    assert!(losses.is_empty());

    ir.model
        .product_definitions
        .retain(|definition| definition.id.as_str() != part);
    assert_eq!(
        super::super::owning_definition(&ir.model.product_definitions, &record)
            .unwrap()
            .as_str(),
        member
    );
}
