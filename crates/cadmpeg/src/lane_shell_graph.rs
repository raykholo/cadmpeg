// SPDX-License-Identifier: Apache-2.0
//! Emit primary topology witnesses as JSON from an inflated XT stream on stdin.

use std::io::Read;

use cadmpeg_parasolid::records::PrimaryRecords;
use serde_json::{Map, Value};

pub(super) fn run() -> Result<(), Box<dyn std::error::Error>> {
    let mut bytes = Vec::new();
    std::io::stdin().read_to_end(&mut bytes)?;
    let records = PrimaryRecords::read(&bytes)?.ok_or("no primary framing")?;
    let mut nodes = Vec::new();
    for node in records.nodes().filter(|node| (12..=19).contains(&node.kind())) {
        let mut row = Map::new();
        row.insert("kind".into(), Value::from(node.kind()));
        row.insert("xmt".into(), Value::from(node.index()));
        if let Some(id) = node.integer("node_id") {
            row.insert("id".into(), Value::from(id));
        }
        if let Some(kind) = node.byte("body_type") {
            row.insert("body_type".into(), Value::from(kind));
        }
        for field in [
            "loop", "face", "shell", "region", "body", "halfedge", "edge", "other",
            "forward", "backward", "vertex", "curve", "owner", "next_at_vx",
        ] {
            if let Some(target) = node.pointer(field) {
                row.insert(field.into(), Value::from(target));
            }
        }
        nodes.push(Value::Object(row));
    }
    let mut result = Map::new();
    result.insert("nodes".into(), Value::Array(nodes));
    result.insert("complete".into(), Value::Bool(records.stop_offset().is_none()));
    println!("{}", Value::Object(result));
    Ok(())
}
