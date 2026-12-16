// SPDX-License-Identifier: Apache-2.0

use crate::design_read::nodes::Role;
use crate::design_read::DesignRead;
use crate::rollback::Reading;

pub(super) fn missing_reason(read: &DesignRead, rollback: Option<&Reading>) -> Option<String> {
    let solids = read
        .nodes
        .iter()
        .filter(|node| {
            matches!(
                node.role,
                Role::Extrude(_) | Role::Revolve(_) | Role::Sweep { .. }
            )
        })
        .collect::<Vec<_>>();
    if solids.is_empty() {
        return None;
    }
    let before_solids = match rollback {
        Some(Reading::RolledBack { later, .. }) => solids.iter().all(|node| {
            node.suppressed || node.name.as_ref().is_some_and(|name| later.contains(name))
        }),
        _ => false,
    };
    let reason = if solids.iter().all(|node| node.suppressed) {
        "every solid feature is suppressed"
    } else if before_solids {
        "rolled back before the first solid feature"
    } else {
        "no stored body"
    };
    Some(format!("Part has solid features but no body: {reason}."))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::design_read::nodes::{Node, Profile};

    fn part() -> DesignRead {
        DesignRead {
            nodes: vec![Node {
                id: crate::history::project::neutral_feature_id("Boss").unwrap(),
                name: Some("Boss".to_owned()),
                suppressed: false,
                native_ref: String::new(),
                role: Role::Extrude(Profile::Unread),
                component: None,
                references: Vec::new(),
                repeats: None,
            }],
            ..DesignRead::default()
        }
    }

    #[test]
    fn solid_feature_without_body_states_the_reason() {
        assert_eq!(
            missing_reason(&part(), None).as_deref(),
            Some("Part has solid features but no body: no stored body.")
        );
    }

    #[test]
    fn each_solid_operation_reports_a_missing_body() {
        for role in [
            Role::Extrude(Profile::Unread),
            Role::Revolve(Profile::Unread),
            Role::Sweep {
                profile: Profile::Unread,
                path: false,
            },
        ] {
            let mut read = part();
            read.nodes[0].role = role;
            assert_eq!(
                missing_reason(&read, None).as_deref(),
                Some("Part has solid features but no body: no stored body.")
            );
        }
    }

    #[test]
    fn rollback_after_a_solid_does_not_explain_an_empty_model() {
        let rollback = Reading::RolledBack {
            after: "Boss".to_owned(),
            later: vec!["Sketch".to_owned()],
            recorded: Default::default(),
        };
        assert_eq!(
            missing_reason(&part(), Some(&rollback)).as_deref(),
            Some("Part has solid features but no body: no stored body.")
        );
    }

    #[test]
    fn rolled_back_part_states_the_mark_reason() {
        let rollback = Reading::RolledBack {
            after: "Sketch".to_owned(),
            later: vec!["Boss".to_owned()],
            recorded: Default::default(),
        };
        assert_eq!(
            missing_reason(&part(), Some(&rollback)).as_deref(),
            Some("Part has solid features but no body: rolled back before the first solid feature.")
        );
    }

    #[test]
    fn empty_template_and_sketch_have_no_missing_body() {
        let mut read = DesignRead::default();
        assert_eq!(missing_reason(&read, None), None);
        read = part();
        read.nodes[0].role = Role::Sketch(None);
        assert_eq!(missing_reason(&read, None), None);
    }

    #[test]
    fn suppressed_solid_states_suppression() {
        let mut read = part();
        read.nodes[0].suppressed = true;
        assert_eq!(
            missing_reason(&read, None).as_deref(),
            Some("Part has solid features but no body: every solid feature is suppressed.")
        );
    }
}
