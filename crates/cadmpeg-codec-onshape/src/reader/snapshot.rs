// SPDX-License-Identifier: Apache-2.0
use serde_json::Value;

use super::{rows, text, Mapping};

pub(super) fn decode(response: &Value) -> Mapping<Value> {
    let snapshot = value(
        response
            .get("result")
            .ok_or("the snapshot result is missing")?,
        0,
    )?;
    if snapshot.get("schemaVersion").and_then(Value::as_u64) != Some(1) {
        return Err("the snapshot schemaVersion is not 1".into());
    }
    Ok(snapshot)
}

fn value(source: &Value, depth: usize) -> Mapping<Value> {
    if depth > 100 {
        return Err("the snapshot exceeds the nesting limit".into());
    }
    let kind = text(source, "typeName")?;
    if kind == "undefined" {
        return Ok(Value::Null);
    }
    let inner = source.get("value").ok_or("the snapshot value is missing")?;
    match kind {
        "Map" => {
            let mut map = serde_json::Map::new();
            for entry in rows(source, "value")? {
                let key = value(
                    entry.get("key").ok_or("the snapshot key is missing")?,
                    depth + 1,
                )?;
                let key = key.as_str().ok_or("the snapshot key is not text")?;
                if map.contains_key(key) {
                    return Err("the snapshot repeats a map key".into());
                }
                let child = value(
                    entry.get("value").ok_or("the snapshot entry is missing")?,
                    depth + 1,
                )?;
                map.insert(key.to_owned(), child);
            }
            Ok(Value::Object(map))
        }
        "Array" => rows(source, "value")?
            .iter()
            .map(|child| value(child, depth + 1))
            .collect::<Mapping<Vec<_>>>()
            .map(Value::Array),
        _ if inner.is_array() || inner.is_object() => {
            Err("the snapshot scalar has a container value".into())
        }
        _ => Ok(inner.clone()),
    }
}

#[cfg(test)]
mod tests {
    use super::decode;
    use crate::test_support::snapshot_value;
    use cadmpeg_core::json;

    #[test]
    fn rejects_unknown_schema() {
        assert!(decode(&json!({"result":snapshot_value(&json!({"schemaVersion":2}))})).is_err());
    }

    #[test]
    fn rejects_repeated_map_key() {
        let entry = json!({"key":snapshot_value(&json!("schemaVersion")),"value":snapshot_value(&json!(1))});
        assert!(
            decode(&json!({"result":{"typeName":"Map","value":[entry.clone(),entry]}}))
                .unwrap_err()
                .contains("repeats")
        );
    }

    #[test]
    fn bounds_nesting_and_rows() {
        let mut nested = snapshot_value(&json!(0));
        for _ in 0..102 {
            nested = json!({"typeName":"Array","value":[nested]});
        }
        assert!(decode(&json!({"result":nested}))
            .unwrap_err()
            .contains("nesting"));
        let rows = vec![snapshot_value(&json!(0)); super::super::ROWS + 1];
        assert!(decode(&json!({"result":{"typeName":"Array","value":rows}})).is_err());
    }
}
