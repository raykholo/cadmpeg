// SPDX-License-Identifier: Apache-2.0
//! Source length declarations for decode report notes.

use super::{Exchange, Value, ValueExt};
use std::collections::BTreeSet;

pub(super) fn notes(exchange: &Exchange) -> Vec<String> {
    let mut pending = exchange
        .records()
        .iter()
        .filter(|(_, record)| record.partial("LENGTH_UNIT").is_some())
        .map(|(&id, _)| id)
        .collect::<Vec<_>>();
    let mut seen = BTreeSet::new();
    let mut notes = Vec::new();
    while let Some(id) = pending.pop() {
        if !seen.insert(id) {
            continue;
        }
        let Some(record) = exchange.records().get(id) else {
            continue;
        };
        if let Some(unit) = record.partial("SI_UNIT") {
            if let Some(name) = unit.parameters.get(1).and_then(Value::enumeration) {
                let prefix = unit
                    .parameters
                    .first()
                    .and_then(Value::enumeration)
                    .unwrap_or("none");
                notes.push(format!(
                    "source length unit #{id}: SI name={name}, prefix={prefix}"
                ));
            }
        } else if let Some(unit) = record.partial("CONVERSION_BASED_UNIT") {
            let Some(Value::String(bytes)) = unit.parameters.first() else {
                continue;
            };
            let Ok(name) = exchange.decode_string(bytes) else {
                continue;
            };
            let factor = unit
                .parameters
                .get(1)
                .and_then(Value::reference)
                .and_then(|id| exchange.records().get(id));
            if let Some(factor) = factor {
                let values = factor
                    .partials
                    .iter()
                    .flat_map(|partial| &partial.parameters)
                    .collect::<Vec<_>>();
                if let (Some(value), Some(base)) = (
                    values.iter().find_map(|value| value.typed_number()),
                    values.iter().find_map(|value| value.reference()),
                ) {
                    notes.push(format!("source length unit #{id}: conversion name={name:?}, factor={value}, reference unit=#{base}"));
                    pending.push(base);
                }
            }
        }
    }
    notes
}
