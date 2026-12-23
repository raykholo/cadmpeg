// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;

use super::*;
use crate::records::{FeatureInputName, FeatureSource};

const PROFILE_CLASS: &str = "moProfileFeature_c";

fn feature(id: &str, source: u32, class: Option<&str>) -> Feature {
    Feature {
        id: id.into(),
        parent: "history".into(),
        xml_tag: "Feature".into(),
        tree_parent: None,
        source_id: FeatureSource::from_value(source),
        ordinal: source,
        name: id.into(),
        kind: "Feature".into(),
        input_class: class.map(Into::into),
        suppressed: false,
        parameters: BTreeMap::new(),
        dimension_properties: BTreeMap::new(),
        properties: BTreeMap::new(),
        text: None,
        content: Vec::new(),
    }
}

fn history(objects: &[(&str, u32, Option<&str>)]) -> FeatureHistory {
    FeatureHistory {
        id: "history".into(),
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features: objects
            .iter()
            .map(|&(id, source, class)| feature(id, source, class))
            .collect(),
    }
}

/// A lane that names the objects `order`, one after another.
fn lane(order: &[u32]) -> FeatureInputLane {
    FeatureInputLane {
        id: "lane".into(),
        configuration: None,
        native_payload: vec![0; 64].into(),
        classes: Vec::new(),
        names: (0_u32..)
            .zip(order)
            .map(|(ordinal, &source)| FeatureInputName {
                id: format!("name:{ordinal}"),
                parent: "lane".into(),
                ordinal,
                offset: u64::from(ordinal) * 4,
                object_id: ObjectId::from_value(source),
                value: format!("object-{source}"),
            })
            .collect(),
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

fn pairs(found: &BTreeMap<String, String>) -> Vec<(&str, &str)> {
    found
        .iter()
        .map(|(child, owner)| (child.as_str(), owner.as_str()))
        .collect()
}

#[test]
fn each_bend_after_a_flange_and_its_sketches_belongs_to_the_flange() {
    let history = history(&[
        ("flange", 1, Some(EDGE_FLANGE_CLASS)),
        ("sketch", 2, Some(PROFILE_CLASS)),
        ("a", 3, Some(BEND_CLASS)),
        ("b", 4, Some(BEND_CLASS)),
        ("cut", 5, Some("moICE_c")),
    ]);
    let found = owners(&[history], &[lane(&[1, 2, 3, 4, 5])]);
    assert_eq!(pairs(&found), [("a", "flange"), ("b", "flange")]);
}

#[test]
fn a_body_copy_and_a_sketched_bend_own_the_bends_after_them() {
    let history = history(&[
        ("copy", 1, Some("moMoveCopyBody_c")),
        ("copied", 2, Some(BEND_CLASS)),
        ("line-bend", 3, Some("moSM3dBend_c")),
        ("line", 4, Some(PROFILE_CLASS)),
        ("folder", 5, Some(SKETCH_FOLDER_CLASS)),
        ("made", 6, Some(BEND_CLASS)),
    ]);
    let found = owners(&[history], &[lane(&[1, 2, 3, 4, 5, 6])]);
    assert_eq!(pairs(&found), [("copied", "copy"), ("made", "line-bend")]);
}

#[test]
fn a_bend_after_another_class_or_an_unknown_object_has_no_owner() {
    for before in [Some("moICE_c"), Some("moSheetMetal_c"), None] {
        let history = history(&[
            ("flange", 1, Some(EDGE_FLANGE_CLASS)),
            ("other", 2, before),
            ("bend", 3, Some(BEND_CLASS)),
        ]);
        assert!(owners(&[history], &[lane(&[1, 2, 3])]).is_empty());
    }
    let history = history(&[
        ("flange", 1, Some(EDGE_FLANGE_CLASS)),
        ("bend", 3, Some(BEND_CLASS)),
    ]);
    let histories = [history];
    assert!(owners(&histories, &[lane(&[1, 9, 3])]).is_empty());
    assert!(owners(&histories, &[lane(&[3, 1])]).is_empty());
    assert!(owners(&histories, &[lane(&[1])]).is_empty());
    assert!(owners(&histories, &[]).is_empty());
}

#[test]
fn lanes_that_name_different_owners_bind_no_bend() {
    let histories = [history(&[
        ("first", 1, Some(EDGE_FLANGE_CLASS)),
        ("second", 2, Some(EDGE_FLANGE_CLASS)),
        ("bend", 3, Some(BEND_CLASS)),
    ])];
    let agreeing = [lane(&[1, 2, 3]), lane(&[2, 3]), lane(&[1])];
    assert_eq!(pairs(&owners(&histories, &agreeing)), [("bend", "second")]);
    let differing = [lane(&[1, 2, 3]), lane(&[2, 1, 3])];
    assert!(owners(&histories, &differing).is_empty());
}

#[test]
fn a_shared_object_identifier_binds_no_bend() {
    let shared_child = history(&[
        ("flange", 1, Some(EDGE_FLANGE_CLASS)),
        ("a", 2, Some(BEND_CLASS)),
        ("b", 2, Some(BEND_CLASS)),
    ]);
    assert!(owners(&[shared_child], &[lane(&[1, 2])]).is_empty());
    let shared_owner = history(&[
        ("flange", 1, Some(EDGE_FLANGE_CLASS)),
        ("twin", 1, Some(EDGE_FLANGE_CLASS)),
        ("bend", 2, Some(BEND_CLASS)),
    ]);
    assert!(owners(&[shared_owner], &[lane(&[1, 2])]).is_empty());
}

#[test]
fn a_profile_flange_owns_the_corner_bends_after_it_and_no_other_class_does() {
    let history = history(&[
        ("base", 1, Some("moSMBaseFlange_c")),
        ("a", 2, Some(SKETCH_BEND_CLASS)),
        ("b", 3, Some(SKETCH_BEND_CLASS)),
        ("miter", 4, Some("moSMMiteredFlange_c")),
        ("c", 5, Some(SKETCH_BEND_CLASS)),
        ("edge", 6, Some(EDGE_FLANGE_CLASS)),
        ("d", 7, Some(SKETCH_BEND_CLASS)),
        ("flat", 8, Some("moSMBaseFlange_c")),
        ("e", 9, Some(BEND_CLASS)),
    ]);
    let found = owners(&[history], &[lane(&[1, 2, 3, 4, 5, 6, 7, 8, 9])]);
    assert_eq!(
        pairs(&found),
        [("a", "base"), ("b", "base"), ("c", "miter")]
    );
}
