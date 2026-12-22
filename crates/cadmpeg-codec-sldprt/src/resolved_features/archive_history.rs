use crate::records::{Feature, FeatureHistory, FeatureInputClassRole, FeatureSource};
use std::collections::BTreeMap;

pub(crate) fn project(
    parent: &str,
    flags: &BTreeMap<u32, super::suppression::Flag>,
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
                    cadmpeg_core::CodecError::malformed(
                        "SLDPRT archive feature ordinal exceeds u32",
                    )
                })?,
                name: name.clone(),
                kind: class.clone(),
                input_class: Some(class.clone()),
                suppressed: flags.get(oid) == Some(&super::suppression::Flag::Suppressed),
                parameters: BTreeMap::new(),
                dimension_properties: BTreeMap::new(),
                properties: BTreeMap::from([(
                    cadmpeg_core::nonblank_literal!("archive.suppression"),
                    match flags.get(oid) {
                        Some(super::suppression::Flag::Built) => "built",
                        Some(super::suppression::Flag::Suppressed) => "suppressed",
                        _ => "unknown",
                    }
                    .into(),
                )]),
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

pub(super) fn merge(
    histories: &mut Vec<FeatureHistory>,
    mut history: FeatureHistory,
) -> Result<(), cadmpeg_core::CodecError> {
    let Some(held) = histories.first_mut() else {
        histories.push(history);
        return Ok(());
    };
    for mut feature in history.features.drain(..) {
        if let Some(other) = held.features.iter_mut().find(|other| {
            other.source_id == feature.source_id
                && other.name == feature.name
                && other.input_class == feature.input_class
        }) {
            if other.suppression_state() != feature.suppression_state() {
                other.properties.insert(
                    cadmpeg_core::nonblank_literal!("archive.suppression"),
                    "unknown".into(),
                );
                other.suppressed = false;
            }
            continue;
        }
        feature.ordinal = u32::try_from(held.features.len()).map_err(|_| {
            cadmpeg_core::CodecError::malformed("SLDPRT archive feature ordinal exceeds u32")
        })?;
        feature.parent.clone_from(&held.id);
        held.features.push(feature);
    }
    Ok(())
}
