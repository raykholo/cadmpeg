// SPDX-License-Identifier: Apache-2.0
//! The feature history that the named-object headers of an archive walk state.

use crate::carchive::reader::NamedObject;
use crate::classification::{native_object_class, NativeClassKind};
use crate::design_v11::operation::is_step_class;
use crate::history::classify::is_metadata_class;
use crate::records::{Feature, FeatureHistory, FeatureSource};
use std::collections::{BTreeMap, BTreeSet, HashMap};

/// What a named object is in the feature list.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ListRole {
    /// A step of the history.
    Step,
    /// An object with a feature-object block whose class is not known. It is a step of an
    /// unknown operation.
    UnknownStep,
    /// A folder, a parameter or another object that is no step.
    NoStep,
}

fn list_role(object: &NamedObject) -> ListRole {
    if is_step_class(&object.class) {
        ListRole::Step
    } else if object.block_end.is_some()
        && native_object_class(&object.class) == NativeClassKind::Unknown
        && !is_metadata_class(&object.class)
    {
        ListRole::UnknownStep
    } else {
        ListRole::NoStep
    }
}

/// The classes of the steps in `named_objects` whose operation is not known.
pub(super) fn unknown_classes(named_objects: &HashMap<usize, NamedObject>) -> BTreeSet<&str> {
    named_objects
        .values()
        .filter(|object| list_role(object) == ListRole::UnknownStep)
        .map(|object| object.class.as_str())
        .collect()
}

/// The steps of `named_objects` in the order of the feature list.
///
/// The order is that of the object tags. The sketches that a hole wizard's block holds are its
/// inputs, so they precede the hole. An object that has more than one header is one step.
fn steps(named_objects: &HashMap<usize, NamedObject>) -> Vec<(usize, &NamedObject)> {
    let holes = named_objects
        .iter()
        .filter(|(_, object)| native_object_class(&object.class) == NativeClassKind::HoleWizard)
        .filter_map(|(&at, object)| Some((at, object.block_end?)))
        .collect::<Vec<_>>();
    let mut steps = named_objects
        .iter()
        .filter(|(_, object)| list_role(object) != ListRole::NoStep)
        .map(|(&at, object)| {
            let hole = holes
                .iter()
                .filter(|_| native_object_class(&object.class) == NativeClassKind::ProfileFeature)
                .filter(|&&(start, end)| start < at && at < end)
                .map(|&(start, _)| start)
                .min();
            ((hole.unwrap_or(at), hole.is_none(), at), object)
        })
        .collect::<Vec<_>>();
    steps.sort_by_key(|(place, _)| *place);
    let mut read = BTreeSet::new();
    steps
        .into_iter()
        .filter(|(_, object)| {
            FeatureSource::from_value(object.id).is_none()
                || read.insert((object.id, object.name.as_str(), object.class.as_str()))
        })
        .map(|((_, _, at), object)| (at, object))
        .collect()
}

pub(crate) fn project(
    parent: &str,
    flags: &BTreeMap<u32, super::suppression::Flag>,
    named_objects: &HashMap<usize, NamedObject>,
) -> Result<Option<FeatureHistory>, cadmpeg_core::CodecError> {
    let id = format!("{parent}:history");
    let features = steps(named_objects)
        .into_iter()
        .enumerate()
        .map(|(ordinal, (at, object))| {
            Ok(Feature {
                id: format!("{id}:feature@{at}"),
                parent: id.clone(),
                xml_tag: "Feature".into(),
                tree_parent: None,
                source_id: FeatureSource::from_value(object.id),
                ordinal: u32::try_from(ordinal).map_err(|_| {
                    cadmpeg_core::CodecError::malformed(
                        "SLDPRT archive feature ordinal exceeds u32",
                    )
                })?,
                name: object.name.clone(),
                kind: object.class.clone(),
                input_class: Some(object.class.clone()),
                suppressed: flags.get(&object.id) == Some(&super::suppression::Flag::Suppressed),
                parameters: BTreeMap::new(),
                dimension_properties: BTreeMap::new(),
                properties: BTreeMap::from([(
                    cadmpeg_core::nonblank_literal!("archive.suppression"),
                    match flags.get(&object.id) {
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
