// SPDX-License-Identifier: Apache-2.0

use super::Event;
use cadmpeg_ir::design::ids::SketchId;

#[test]
fn member_identity_retains_all_u64_bits_as_a_number() {
    let sketch = SketchId::mint("synthetic:probe:sketch#1").unwrap();
    let event = Event {
        sketch: &sketch,
        record: Some(7),
        stage: "program-compact-member",
        counts: &[("primary", u64::MAX), ("secondary", 0)],
    };
    let json = cadmpeg_core::serde_erase::json::to_value(&event).unwrap();
    assert_eq!(json["counts"][0][1].as_u64(), Some(u64::MAX));
    assert_eq!(json["counts"][1][1].as_u64(), Some(0));
    assert_eq!(json["record"].as_u64(), Some(7));
}

#[test]
fn history_scope_and_operand_records_remain_distinct() {
    let event = super::ScopedEvent {
        stream: "synthetic:stream",
        scope_record: 11,
        record: 19,
        stage: "program-face-lane",
        counts: &[("lane", 2), ("topology_faces", 0)],
    };
    let json = cadmpeg_core::serde_erase::json::to_value(&event).unwrap();
    assert_eq!(json["scope_record"].as_u64(), Some(11));
    assert_eq!(json["record"].as_u64(), Some(19));
    assert_eq!(json["counts"][1][1].as_u64(), Some(0));
}
