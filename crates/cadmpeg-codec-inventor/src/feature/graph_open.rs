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

pub(crate) fn counts(
    inventory: &FeatureInventory,
    closed: &HashSet<String>,
    read: Nodes<'_>,
) -> (usize, String) {
    let mut counts = [const { BTreeMap::<String, usize>::new() }; 5];
    let records = inventory
        .features
        .iter()
        .map(|record| (&record.identity, record.id()))
        .chain(
            inventory
                .pattern_features
                .iter()
                .map(|record| (&record.identity, record.id())),
        );
    for (identity, id) in records {
        let node = read.nodes.iter().find(|node| node.record == id);
        let operation = read.operations.get(&id);
        let native_section = operation.is_some_and(Operation::has_native_section);
        let unread_chamfer = matches!(
            operation,
            Some(Operation::Chamfer {
                size: ChamferSize::Unread { .. },
                ..
            })
        );
        if (closed.contains(&id) || operation.is_some()) && !native_section && !unread_chamfer {
            continue;
        }
        let reason = cause(
            node.is_some() && operation.is_none(),
            node.is_some(),
            unread_chamfer,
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
    let total = counts.iter().flat_map(|kinds| kinds.values()).sum();
    let message = [
        "native-record",
        "no-history-placement",
        "chamfer-edge-group",
        "native-profile",
        "native-section",
    ]
    .into_iter()
    .zip(counts)
    .map(|(cause, kinds)| {
        let total: usize = kinds.values().sum();
        let kinds = kinds
            .into_iter()
            .map(|(kind, count)| format!("{kind}={count}"))
            .collect::<Vec<_>>()
            .join(",");
        format!("{cause}={total}[{kinds}]")
    })
    .collect::<Vec<_>>()
    .join("; ");
    (total, message)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::feature::maps::ProfileRead;
    use crate::feature::node::Node;
    use crate::feature::operation::operands::{EdgeRead, UnreadChamfer};
    use crate::feature::operation::{BodyBoolean, Extent, ExtrudeOrigin, Side, Termination};
    use crate::feature::tests::{test_feature, test_label};
    use cadmpeg_ir::units::{PositiveLength, UnitVector3};

    fn report(operation: Option<Operation>, placed: bool) -> String {
        let source = test_feature(0, 0, &[]);
        let label = test_label(0, 0, crate::feature::EXTRUSION_CLASS_ID, &[]);
        let mut node = Node::feature(&source.identity, source.id(), 0, Some(&label))
            .expect("feature node");
        node.placed = placed;
        let mut operations = BTreeMap::new();
        if let Some(operation) = operation {
            operations.insert(source.id(), operation);
        }
        let inventory = FeatureInventory {
            features: vec![source],
            labels: vec![label],
            ..Default::default()
        };
        let nodes = if placed { vec![node] } else { Vec::new() };
        counts(
            &inventory,
            &HashSet::new(),
            Nodes {
                nodes: &nodes,
                operations: &operations,
            },
        )
        .1
    }

    #[test]
    fn native_record_has_one_cause_and_kind() {
        let report = report(None, true);
        assert!(report.contains("native-record=1[Extrude=1]"));
        assert!(report.contains("no-history-placement=0[]"));
    }

    #[test]
    fn record_without_a_history_node_has_one_cause() {
        let report = report(None, false);
        assert!(report.contains("native-record=0[]"));
        assert!(report.contains("no-history-placement=1[Extrude=1]"));
    }

    #[test]
    fn unread_chamfer_group_has_one_cause() {
        let length = PositiveLength::new(1.0).expect("length");
        let report = report(
            Some(Operation::Chamfer {
                edges: EdgeRead::Native("edges".into()),
                size: ChamferSize::Unread {
                    values: UnreadChamfer::TwoDistances {
                        first: length,
                        second: length,
                    },
                    support: "support".into(),
                },
                flip: false,
            }),
            true,
        );
        assert!(report.contains("chamfer-edge-group=1[Extrude=1]"));
    }

    #[test]
    fn native_extrusion_profile_has_one_cause() {
        let report = report(
            Some(Operation::Extrude {
                profile_normal: None,
                profile: ProfileRead::Native("profile".into()),
                direction: UnitVector3::X_AXIS,
                origin: ExtrudeOrigin::ProfilePlane,
                extent: Box::new(Extent::One(Side {
                    termination: Termination::ThroughAll,
                    draft: None,
                })),
                op: BodyBoolean::NewBody,
                solid: true,
            }),
            true,
        );
        assert!(report.contains("native-profile=1[Extrude=1]"));
        assert!(report.contains("native-section=0[]"));
    }

    #[test]
    fn native_loft_section_has_one_cause() {
        let report = report(
            Some(Operation::Loft {
                sections: vec![ProfileRead::Native("section".into())],
                op: BodyBoolean::NewBody,
                solid: false,
            }),
            true,
        );
        assert!(report.contains("native-profile=0[]"));
        assert!(report.contains("native-section=1[Extrude=1]"));
    }

    #[test]
    fn closed_records_are_excluded_and_kinds_are_sorted() {
        let records = vec![test_feature(0, 0, &[]), test_feature(1, 0, &[])];
        let labels = vec![
            test_label(0, 0, crate::feature::REVOLVE_CLASS_ID, &[]),
            test_label(1, 1, crate::feature::EXTRUSION_CLASS_ID, &[]),
        ];
        let inventory = FeatureInventory {
            features: records,
            labels,
            ..Default::default()
        };
        let (total, message) = counts(&inventory, &HashSet::new(), Nodes::EMPTY);
        assert_eq!(total, 2);
        assert_eq!(message, "native-record=0[]; no-history-placement=2[Extrude=1,Revolve=1]; chamfer-edge-group=0[]; native-profile=0[]; native-section=0[]");
        let closed = inventory.features.iter().map(|record| record.id()).collect();
        let (total, _) = counts(&inventory, &closed, Nodes::EMPTY);
        assert_eq!(total, 0);
    }

    #[test]
    fn first_cause_wins() {
        assert_eq!(cause(true, false, true, true, true), Some(0));
        assert_eq!(cause(false, false, true, true, true), Some(1));
        assert_eq!(cause(false, true, true, true, true), Some(2));
        assert_eq!(cause(false, true, false, true, true), Some(3));
        assert_eq!(cause(false, true, false, false, false), None);
    }
}
