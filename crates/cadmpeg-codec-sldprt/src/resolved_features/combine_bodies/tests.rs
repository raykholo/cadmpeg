// SPDX-License-Identifier: Apache-2.0
//! Operand lists of synthetic `moCombineBodies_c` objects.

use std::collections::BTreeMap;

use cadmpeg_core::nonblank_literal;
use cadmpeg_ir::design::options::BooleanOp;

use super::{combine_bodies, CombineRoster, Refusal};
use crate::records::{
    Feature, FeatureHistory, FeatureInputLane, FeatureInputName, FeatureSource, ObjectId,
};

const BODY_TAG: u16 = 0x8457;
const COMPONENT_TAG: u16 = 0x802d;
const POINTER_TAG: u16 = 0x8f91;

/// A body object of identity `label`, whose list starts with `first`, and the
/// bytes of its face reference.
fn body(label: u32, first: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend(BODY_TAG.to_le_bytes());
    bytes.extend(COMPONENT_TAG.to_le_bytes());
    bytes.extend(2_u32.to_le_bytes());
    bytes.extend([0; 3]);
    bytes.extend(label.to_le_bytes());
    bytes.extend(first.to_le_bytes());
    bytes.extend([0; 28]);
    bytes.extend([0xff; 16]);
    bytes.extend([0; 20]);
    bytes.extend([0x9c, 0x82, 1, 0, 0, 0, 5, 0, 0, 0]);
    bytes
}

fn identifiers(ids: &[u32]) -> Vec<u8> {
    let mut bytes = u32::try_from(ids.len()).unwrap().to_le_bytes().to_vec();
    bytes.extend(ids.iter().flat_map(|id| id.to_le_bytes()));
    bytes
}

fn tail() -> Vec<u8> {
    let mut bytes = u32::MAX.to_le_bytes().to_vec();
    bytes.extend([0; 16]);
    bytes.extend(101_u32.to_le_bytes());
    bytes.extend([0; 4]);
    bytes.extend(u32::MAX.to_le_bytes());
    bytes.extend([0; 4]);
    bytes.extend((-12345_i32).to_le_bytes().repeat(3));
    bytes.extend([0; 4]);
    bytes.extend(10000_u32.to_le_bytes());
    bytes.extend([0; 12]);
    bytes.extend(809_u32.to_le_bytes());
    bytes.extend([0; 4]);
    bytes
}

/// The own bytes of a complete combine that states `count` tools and holds
/// `tools`.
fn record(target: (u32, &[u32]), count: u16, tools: &[u32], closing: u32) -> Vec<u8> {
    let mut bytes = vec![0; 40];
    bytes.extend(body(target.0, target.1[0]));
    bytes.extend(identifiers(target.1));
    bytes.extend(u32::MAX.to_le_bytes());
    bytes.extend([0; 8]);
    bytes.extend(count.to_le_bytes());
    for (index, tool) in tools.iter().enumerate() {
        if index == 0 {
            bytes.extend(super::TOOL_DECLARATION);
        } else {
            bytes.extend(POINTER_TAG.to_le_bytes());
        }
        bytes.extend(body(*tool, *tool));
        bytes.extend(identifiers(&[*tool, 300]));
        bytes.extend(tail());
    }
    bytes.extend(closing.to_le_bytes());
    bytes.extend([0; 6]);
    bytes
}

/// The target, the tools and the closing word of a combine.
type Read = (u32, Vec<u32>, u32);

fn read(bytes: &[u8]) -> Option<Result<Read, Refusal>> {
    combine_bodies(bytes, "7", 0, bytes.len()).map(|read| {
        read.map(|read| {
            let tools = read.tools.iter().map(|tool| tool.label).collect();
            (read.target.label, tools, read.closing)
        })
    })
}

fn reason(bytes: &[u8]) -> &'static str {
    read(bytes).unwrap().unwrap_err().reason
}

#[test]
fn a_combine_lists_its_target_then_its_tools() {
    let bytes = record((107, &[107, 104]), 1, &[106], 1);
    assert_eq!(read(&bytes), Some(Ok((107, vec![106], 1))));
    let bytes = record((168, &[168]), 3, &[169, 170, 171], 0);
    assert_eq!(read(&bytes), Some(Ok((168, vec![169, 170, 171], 0))));
}

/// The body list names an earlier state of the target; the first identity is
/// the one of the input state.
#[test]
fn the_identity_of_a_body_can_differ_from_the_head_of_its_list() {
    let bytes = record((119, &[112, 105, 103]), 1, &[116], 1);
    assert_eq!(read(&bytes), Some(Ok((119, vec![116], 1))));
}

#[test]
fn a_tool_count_that_differs_from_the_tools_is_refused() {
    let fewer = "fewer tool bodies follow than the tool count states";
    let more = "more tool bodies follow than the tool count states";
    assert_eq!(reason(&record((107, &[107]), 2, &[106], 1)), fewer);
    assert_eq!(reason(&record((107, &[107]), 1, &[105, 106], 1)), more);
    let none = "the tool count is zero";
    assert_eq!(reason(&record((107, &[107]), 0, &[106], 1)), none);
}

#[test]
fn a_target_without_a_tool_is_refused() {
    let refusal = read(&record((107, &[107]), 1, &[], 1))
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.offset, 40);
    assert_eq!(refusal.reason, "no tool body follows the target body");
}

#[test]
fn a_truncated_or_altered_record_is_refused() {
    let bytes = record((107, &[107]), 1, &[106], 1);
    let closing = bytes.len() - 10;
    assert!(read(&bytes[..closing]).unwrap().is_err());
    assert!(read(&bytes[..closing + 3]).unwrap().is_err());
    assert!(read(&bytes[..closing + 4]).unwrap().is_ok());
    // The first identifier of the tool's list.
    let mut altered = bytes.clone();
    altered[closing - 84] ^= 1;
    assert!(read(&altered).unwrap().is_err());
}

#[test]
fn a_tail_without_an_identifier_puts_a_zero_word_before_the_closing_word() {
    let mut bytes = record((107, &[107]), 1, &[106], 1);
    let closing = bytes.len() - 10;
    bytes[closing - 8..closing - 4].copy_from_slice(&u32::MAX.to_le_bytes());
    assert!(read(&bytes).unwrap().is_err());
    bytes.splice(closing..closing, [0; 4]);
    assert_eq!(read(&bytes), Some(Ok((107, vec![106], 1))));
}

#[test]
fn an_object_without_a_body_reference_lists_nothing() {
    assert_eq!(read(&[0; 400]), None);
}

/// A history of one combine, whose Keywords record states `operation`.
fn history(operation: Option<&str>) -> FeatureHistory {
    let mut properties = BTreeMap::new();
    if let Some(operation) = operation {
        properties.insert(nonblank_literal!("Operation"), operation.into());
    }
    FeatureHistory {
        id: "history".into(),
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features: vec![Feature {
            id: "combine".into(),
            parent: "history".into(),
            xml_tag: "Feature".into(),
            tree_parent: None,
            source_id: FeatureSource::from_value(44),
            ordinal: 0,
            name: "Combine1".into(),
            kind: "Combine".into(),
            input_class: Some("moCombineBodies_c".into()),
            suppressed: false,
            parameters: BTreeMap::new(),
            dimension_properties: BTreeMap::new(),
            properties,
            text: None,
            content: Vec::new(),
        }],
    }
}

/// The lane `key`, which holds the own bytes `own` of the combine.
fn lane(key: &str, own: &[u8]) -> FeatureInputLane {
    let id = format!("lane#{key}");
    FeatureInputLane {
        configuration: None,
        native_payload: own.to_vec().into(),
        classes: Vec::new(),
        names: vec![FeatureInputName {
            id: format!("name#{key}"),
            parent: id.clone(),
            ordinal: 0,
            offset: 0,
            object_id: ObjectId::from_value(44),
            value: "Combine1".into(),
        }],
        id,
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

/// The roster of one combine, and the codes of its losses.
fn roster(operation: Option<&str>, lanes: &[FeatureInputLane]) -> (CombineRoster, Vec<String>) {
    let histories = [history(operation)];
    let roster = CombineRoster::read(&histories, lanes);
    let codes = roster
        .losses(&histories)
        .iter()
        .map(|note| note.code.local_code().to_owned())
        .collect();
    (roster, codes)
}

#[test]
fn the_closing_word_states_an_assumed_operation() {
    for (closing, operation) in [
        (0, Some(BooleanOp::Join)),
        (1, Some(BooleanOp::Cut)),
        (2, None),
    ] {
        let own = record((107, &[107]), 1, &[106], closing);
        let (roster, codes) = roster(None, &[lane("7", &own)]);
        assert_eq!(roster.bodies["combine"].operation(), operation);
        assert_eq!(codes, ["feature.combine-operation-assumed"]);
    }
}

#[test]
fn a_keywords_operation_leaves_nothing_to_assume() {
    let own = record((107, &[107]), 1, &[106], 1);
    let (roster, codes) = roster(Some("Cut"), &[lane("7", &own)]);
    assert_eq!(roster.bodies["combine"].target.label, 107);
    assert!(codes.is_empty(), "{codes:?}");
}

#[test]
fn a_refused_operand_list_keeps_its_reason() {
    let own = record((107, &[107]), 2, &[106], 1);
    let (roster, codes) = roster(None, &[lane("7", &own)]);
    assert!(roster.bodies.is_empty());
    assert_eq!(roster.refusals["combine"].len(), 1);
    assert!(codes.is_empty(), "{codes:?}");
}

#[test]
fn lanes_that_disagree_state_no_operands() {
    let own = record((107, &[107]), 1, &[106], 1);
    let other = record((107, &[107]), 1, &[105], 1);
    let (same, _) = roster(None, &[lane("7", &own), lane("8", &own)]);
    assert_eq!(same.bodies["combine"].lane, "7");
    let (silent, _) = roster(None, &[lane("7", &own), lane("8", &[0; 400])]);
    assert_eq!(silent.bodies.len(), 1);
    let (differs, _) = roster(None, &[lane("7", &own), lane("8", &other)]);
    assert!(differs.bodies.is_empty());
    assert_eq!(
        differs.refusals["combine"][0].1.reason,
        "another lane states other operands"
    );
}
