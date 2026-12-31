// SPDX-License-Identifier: Apache-2.0
//! Derive items whose record creates component occurrences only.

use std::num::NonZeroU64;

use super::super::*;
use crate::records::bodies::{DesignBodyBinding, DesignBodyBindingWire};
use crate::records::feature::assembly_features::{
    DesignComponentOccurrence, DesignComponentOccurrenceDraft, DesignComponentOccurrencePlacement,
};
use cadmpeg_ir::design::feature::FeatureDefinition;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::products::Storage;

const STREAM: &str = "f3d:Design/BulkStream.dat";
const ITEM: u64 = 172;
const BODY: u64 = 265;

fn definition(key: &str) -> ProductDefinitionId {
    ProductDefinitionId::mint(format!("f3d:model:product-definition#{key}")).unwrap()
}

fn carrier(source_bodies: Option<Vec<u64>>) -> DesignComponentOccurrence {
    let mut carrier = DesignComponentOccurrence::try_new(DesignComponentOccurrenceDraft {
        id: format!("{STREAM}:design-component-occurrence#300"),
        class_tag: "300".to_owned().try_into().unwrap(),
        record_index: 244,
        byte_offset: 300,
        component_record_index: 183,
        component_guid: "11111111-2222-4333-8444-555555555555"
            .to_owned()
            .try_into()
            .unwrap(),
        occurrence_guid: "123".to_owned().try_into().unwrap(),
        placement: DesignComponentOccurrencePlacement::Base,
        owner_entity: 4,
    })
    .unwrap()
    .with_source_record(NonZeroU64::new(ITEM).unwrap())
    .unwrap();
    carrier.source_bodies = source_bodies;
    carrier
}

/// The kind of the derive item of the root component after the projection.
/// The occurrence places the component `new`, and `owner` lists the body.
fn kind_of(source_bodies: Option<Vec<u64>>, owner: Option<&str>) -> String {
    let body = BodyId::mint("f3d:model:body#1").unwrap();
    let carrier = carrier(source_bodies);
    let mut occurrence = Occurrence::new(
        OccurrenceId::mint("f3d:model:occurrence#a").unwrap(),
        definition("new"),
        None,
    );
    occurrence.native_ref = cadmpeg_ir::native::native_record_id(carrier.id.clone());
    let records = Records {
        design_component_occurrences: vec![carrier],
        design_body_bindings: vec![DesignBodyBinding::try_from(DesignBodyBindingWire {
            component_owner: None,
            component_owner_unresolved: false,
            history_only: false,
            selector_ordinal: false,
            consumers: Vec::new(),
            id: format!("{STREAM}:design-body-binding#20"),
            stream: "Design/BulkStream.dat".into(),
            pair_count: 1,
            pair_ordinal: 0,
            asm_body_key: 1,
            asm_body_key_offset: 20,
            entity_suffix: BODY,
            entity_suffix_offset: 28,
            blob_name: "BREP.a.smbh".into(),
            blob_name_offset: 40,
            body: Some(body.clone()),
        })
        .unwrap()],
        ..Default::default()
    };
    let definitions = ["root", "new", "other"].map(|key| {
        let mut held = ProductDefinition::new(definition(key), Storage::Embedded);
        if owner == Some(key) {
            held.bodies.push(body.clone());
        }
        held
    });
    let id = FeatureId::mint("f3d:model:feature#item").unwrap();
    let mut features = [Feature {
        unstated: None,
        id: id.clone(),
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation: FeatureOperation::Native {
                kind: CodecName::new(&cadmpeg_ir::codec_id!("f3d"), EXTERNAL_DERIVE_TYPE).unwrap(),
                marker: None,
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
            },
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        native_ref: None,
    }];
    derived_components(
        &mut features,
        &BTreeMap::from([(id, (STREAM.to_owned(), ITEM))]),
        &records,
        (&definition("root"), &definitions),
        &[occurrence],
    );
    let FeatureOperation::Native { kind, .. } = &features[0].definition.operation else {
        panic!("the item stays native")
    };
    kind.as_str().to_owned()
}

#[test]
fn a_derive_whose_bodies_belong_to_its_new_component_creates_that_component() {
    let component = format!("f3d:{DERIVED_COMPONENT}");
    assert_eq!(kind_of(Some(vec![BODY]), Some("new")), component);
    assert_eq!(kind_of(Some(Vec::new()), None), component);
}

#[test]
fn a_derive_with_a_body_elsewhere_or_an_unread_result_stays_as_it_is() {
    let unread = format!("f3d:{EXTERNAL_DERIVE_TYPE}");
    for (bodies, owner) in [
        (Some(vec![BODY]), Some("root")),
        (Some(vec![BODY]), Some("other")),
        (Some(vec![BODY]), None),
        (Some(vec![BODY, 999]), Some("new")),
        (None, Some("new")),
    ] {
        assert_eq!(
            kind_of(bodies.clone(), owner),
            unread,
            "{bodies:?} {owner:?}"
        );
    }
}
