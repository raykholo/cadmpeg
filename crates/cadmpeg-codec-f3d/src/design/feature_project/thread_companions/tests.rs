// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::records::identity::Located;

fn scope(
    kind: DesignFeatureKind,
    record: u32,
    previous: i64,
    current: i64,
) -> DesignParameterScope {
    let mut scope =
        DesignParameterScope::empty(&format!("f3d:Design:scope#{record}"), kind, record);
    scope
        .try_edit(|draft| {
            draft.history_state_id = Some(current);
            draft.previous_history_state_id = Some(previous);
            draft.layout_fixture_tail();
        })
        .unwrap();
    scope.companion_suppressed = Some(Located {
        value: true,
        offset: scope.feature_ordinal_offset(),
    });
    scope
}

#[test]
fn a_companion_without_construction_takes_its_unique_hole_history_position() {
    let hole = scope(DesignFeatureKind::Hole, 10, 2, 3);
    let thread = scope(DesignFeatureKind::Thread, 20, 3, 4);
    let scopes = HashMap::from([(10, &hole), (20, &thread)]);
    let mut positions = HashMap::from([(("Design", 10), 7), (("Design", 30), 8)]);
    insert_positions("Design", &scopes, &mut positions).unwrap();
    assert_eq!(positions[&("Design", 20)], 8);
    assert_eq!(positions[&("Design", 30)], 9);
    assert!(thread.thread_construction().is_none());
}

#[test]
fn a_history_join_requires_one_reciprocal_hole_and_a_companion_tail() {
    let hole = scope(DesignFeatureKind::Hole, 10, 2, 3);
    let other = scope(DesignFeatureKind::Hole, 11, 2, 3);
    let mut thread = scope(DesignFeatureKind::Thread, 20, 3, 4);
    assert_eq!(
        history_owner(&thread, &HashMap::from([(10, &hole), (11, &other)])),
        None
    );
    thread.companion_suppressed = None;
    assert_eq!(history_owner(&thread, &HashMap::from([(10, &hole)])), None);
    let unrelated = scope(DesignFeatureKind::Thread, 20, 5, 6);
    assert_eq!(
        history_owner(&unrelated, &HashMap::from([(10, &hole)])),
        None
    );
}

#[test]
fn a_companion_keeps_its_direct_timeline_position() {
    let hole = scope(DesignFeatureKind::Hole, 10, 2, 3);
    let thread = scope(DesignFeatureKind::Thread, 20, 3, 4);
    let scopes = HashMap::from([(10, &hole), (20, &thread)]);
    let mut positions = HashMap::from([(("Design", 10), 7), (("Design", 20), 10)]);
    insert_positions("Design", &scopes, &mut positions).unwrap();
    assert_eq!(positions[&("Design", 20)], 10);
}
