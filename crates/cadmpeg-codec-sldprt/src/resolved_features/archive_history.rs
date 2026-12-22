use crate::records::{Feature, FeatureHistory, FeatureInputClassRole, FeatureSource};
use std::collections::BTreeMap;

pub(super) fn project(
    parent: &str,
    named_objects: &std::collections::HashMap<usize, (String, String, u32)>,
) -> Result<Option<FeatureHistory>, cadmpeg_core::CodecError> {
    let id = format!("{parent}:history");
    let mut objects = named_objects.iter().collect::<Vec<_>>();
    objects.sort_by_key(|(at, _)| **at);
    let features = objects
        .into_iter()
        .filter(|(_, (class, _, _))| {
            matches!(
                crate::classification::native_object_class(class).role(),
                FeatureInputClassRole::Feature | FeatureInputClassRole::Sketch
            )
        })
        .enumerate()
        .map(|(ordinal, (at, (class, name, oid)))| {
            Ok(Feature {
                id: format!("{id}:feature@{at}"),
                parent: id.clone(),
                xml_tag: "Feature".into(),
                tree_parent: None,
                source_id: FeatureSource::from_value(*oid),
                ordinal: u32::try_from(ordinal).map_err(|_| {
                    cadmpeg_core::CodecError::malformed("SLDPRT archive feature ordinal exceeds u32")
                })?,
                name: name.clone(),
                kind: class.clone(),
                input_class: Some(class.clone()),
                suppressed: false,
                parameters: BTreeMap::new(),
                dimension_properties: BTreeMap::new(),
                properties: BTreeMap::new(),
                text: None,
                content: Vec::new(),
            })
        })
        .collect::<Result<Vec<_>, cadmpeg_core::CodecError>>()?;
    Ok((!features.is_empty()).then_some(FeatureHistory {
        id,
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features,
    }))
}
