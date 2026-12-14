use super::pattern_operands;
use crate::records::{
    Feature, FeatureHistory, FeatureInputComponentPathEntry, FeatureInputGeneratedSurfaceIdentity,
    FeatureInputLane, FeatureInputName, FeatureSource, ObjectId,
};
use cadmpeg_core::text::NonBlankString;
use std::collections::BTreeMap;

fn feature(name: &str, source: &str, class: &str, parameters: &[(&str, &str)]) -> Feature {
    Feature {
        id: name.into(),
        parent: "history".into(),
        xml_tag: "Feature".into(),
        tree_parent: None,
        source_id: Some(FeatureSource::try_from(source).expect("test feature source id")),
        ordinal: 0,
        name: name.into(),
        kind: String::new(),
        input_class: Some(class.into()),
        suppressed: false,
        parameters: parameters
            .iter()
            .map(|(key, value)| (NonBlankString::new(*key).unwrap(), (*value).to_owned()))
            .collect(),
        dimension_properties: BTreeMap::default(),
        properties: BTreeMap::default(),
        text: None,
        content: Vec::new(),
    }
}

fn lane(between: &[u8]) -> FeatureInputLane {
    let mut payload = vec![0; 400];
    payload[120..120 + between.len()].copy_from_slice(between);
    let name = |value: &str, ordinal, offset, source| FeatureInputName {
        id: format!("{value}-name"),
        parent: "lane".into(),
        ordinal,
        offset,
        object_id: ObjectId::from_value(source),
        value: value.into(),
    };
    FeatureInputLane {
        id: "lane".into(),
        configuration: None,
        native_payload: payload.into(),
        classes: Vec::new(),
        names: vec![
            name("Cut-Extrude2", 0, 10, 41),
            name("CirPattern1", 1, 100, 86),
        ],
        scalars: Vec::new(),
        relation_bindings: Vec::new(),
        relation_instances: Vec::new(),
        body_selections: Vec::new(),
        edge_selections: Vec::new(),
        surface_selections: Vec::new(),
        generated_surface_identities: Vec::new(),
        references: Vec::new(),
        sketch_entities: Vec::new(),
    }
}

fn identity(offset: u64, first: u32) -> FeatureInputGeneratedSurfaceIdentity {
    let signature = |source: u32, local: u32| {
        let mut signature = [0; 12];
        signature[4..8].copy_from_slice(&source.to_le_bytes());
        signature[8..12].copy_from_slice(&local.to_le_bytes());
        signature
    };
    FeatureInputGeneratedSurfaceIdentity {
        id: "identity".into(),
        parent: "lane".into(),
        ordinal: 0,
        offset,
        type_prefix: [0xc2, 0x83, 0xfb, 0x08].into(),
        feature_source_id: 41_u32.try_into().unwrap(),
        local_identity: 2,
        components: vec![
            FeatureInputComponentPathEntry {
                instance: Some(0x8aaa),
                type_signature: signature(first, 1).into(),
                local_id: None,
            },
            FeatureInputComponentPathEntry {
                instance: Some(0x89c9),
                type_signature: signature(41, 2).into(),
                local_id: Some(2),
            },
        ],
    }
}

#[test]
fn mirror_seed_identity_must_belong_to_the_mirror_interval() {
    let history = FeatureHistory {
        id: "history".into(),
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features: vec![
            feature("Cut-Extrude2", "41", "moExtrusion_c", &[]),
            feature("CirPattern1", "86", "moMirrorPattern_c", &[]),
        ],
    };
    for (offset, owner, expected) in [(150, 86, 1), (50, 86, 0), (150, 99, 0)] {
        let mut lane = lane(b"");
        lane.generated_surface_identities
            .push(identity(offset, owner));
        let operands =
            pattern_operands(std::slice::from_ref(&history), std::slice::from_ref(&lane)).unwrap();
        let seeds = &operands["CirPattern1"].seeds;
        assert_eq!(seeds.len(), expected);
        if expected == 1 {
            assert_eq!(seeds[0].source_value(), Some(41));
        }
    }
}
