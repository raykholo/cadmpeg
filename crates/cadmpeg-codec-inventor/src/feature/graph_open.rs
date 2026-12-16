// SPDX-License-Identifier: Apache-2.0
use std::collections::{BTreeMap, HashSet};

use super::node::Nodes;
use super::operation::operands::ChamferSize;
use super::operation::Operation;
use super::FeatureInventory;

fn cause(native: bool, placed: bool, chamfer: bool, profile: bool, section: bool) -> Option<usize> {
    [native, !placed, chamfer, profile, section]
        .into_iter()
        .position(|open| open)
}

pub(crate) fn counts(inventory: &FeatureInventory, closed: &HashSet<String>, read: Nodes<'_>) -> String {
    let mut counts = [const { BTreeMap::<String, usize>::new() }; 5];
    let records = inventory
        .features
        .iter()
        .map(|record| (&record.identity, record.id()))
        .chain(inventory.pattern_features.iter().map(|record| (&record.identity, record.id())));
    for (identity, id) in records {
        let node = read.nodes.iter().find(|node| node.record == id);
        let operation = read.operations.get(&id);
        let native_section = operation.is_some_and(Operation::has_native_section);
        if closed.contains(&id) && !native_section
            && !matches!(operation, Some(Operation::Chamfer { size: ChamferSize::Unread { .. }, .. })) {
            continue;
        }
        if operation.is_some() && !native_section
            && !matches!(operation, Some(Operation::Chamfer { size: ChamferSize::Unread { .. }, .. })) {
            continue;
        }
        let reason = cause(
            node.is_some() && operation.is_none(),
            node.is_some(),
            matches!(operation, Some(Operation::Chamfer { size: ChamferSize::Unread { .. }, .. })),
            native_section && matches!(operation, Some(Operation::Extrude { .. })),
            native_section && matches!(operation, Some(Operation::Loft { .. })),
        );
        if let Some(reason) = reason {
            let label = inventory.labels.iter().find(|label| {
                label.identity.segment_token == identity.segment_token
                    && label.header.owner.record_ordinal() == Some(identity.record_ordinal)
            });
            let kind = super::native_kind(label.map(|label| label.class_id())).into_owned();
            *counts[reason].entry(kind).or_default() += 1;
        }
    }
    ["native-record", "no-history-placement", "chamfer-edge-group", "native-profile", "native-section"]
        .into_iter()
        .zip(counts)
        .map(|(cause, kinds)| {
            let total: usize = kinds.values().sum();
            let kinds = kinds.into_iter().map(|(kind, count)| format!("{kind}={count}")).collect::<Vec<_>>().join(",");
            format!("{cause}={total}[{kinds}]")
        })
        .collect::<Vec<_>>()
        .join("; ")
}

#[cfg(test)]
mod tests {
    use super::cause;

    #[test]
    fn native_record_precedes_other_causes() {
        assert_eq!(cause(true, false, true, true, true), Some(0));
    }

    #[test]
    fn missing_history_precedes_operand_causes() {
        assert_eq!(cause(false, false, true, true, true), Some(1));
    }

    #[test]
    fn unresolved_chamfer_precedes_native_selections() {
        assert_eq!(cause(false, true, true, true, true), Some(2));
    }

    #[test]
    fn native_profile_precedes_native_section() {
        assert_eq!(cause(false, true, false, true, true), Some(3));
    }

    #[test]
    fn native_section_is_the_last_cause() {
        assert_eq!(cause(false, true, false, false, true), Some(4));
        assert_eq!(cause(false, true, false, false, false), None);
    }
}
