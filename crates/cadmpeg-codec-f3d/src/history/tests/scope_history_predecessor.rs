// SPDX-License-Identifier: Apache-2.0
use crate::history::scope_histories::bind_scope_histories;
use crate::history_records::{AsmDeltaState, AsmHistoricalTopology, AsmHistory};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};

/// A history of the given `(state, node, next)` rows, newest state first.
fn history(id: &str, rows: &[(i64, i64, Option<i64>)]) -> AsmHistory {
    let states = rows
        .iter()
        .map(|&(state_id, node_index, next_ref)| {
            (
                AsmDeltaState {
                    id: format!("{id}:state#{state_id}"),
                    parent: id.into(),
                    byte_offset: 0,
                    state_id,
                    version_flag: 1,
                    state_flag: 0,
                    previous_ref: None,
                    next_ref,
                    node_index,
                    partner_ref: None,
                    owner_ref: 0,
                    bulletin_boards: Vec::new(),
                    records: Vec::new(),
                    transition: None,
                },
                Some(AsmHistoricalTopology::default()),
                Vec::new(),
            )
        })
        .collect();
    crate::test_support::history::history(id.into(), 0, None, false, states)
}

fn scope(record: u32, state: i64, previous: i64) -> DesignParameterScope {
    let mut scope = DesignParameterScope::empty(
        &format!("f3d:native:scope#{record}"),
        DesignFeatureKind::EdgeFlange,
        record,
    );
    scope
        .try_edit(|draft| {
            draft.history_state_id = Some(state);
            draft.previous_history_state_id = Some(previous);
            draft.layout_fixture_tail();
        })
        .unwrap();
    scope
}

#[test]
fn a_scope_takes_the_history_that_its_predecessor_scope_reads() {
    // Only `first` holds state 1, so the scope with states 1 to 2 reads it. Both
    // histories hold the pair 2 to 3, and the scope that follows reads the history
    // of the scope whose result state is its preceding state.
    let histories = [
        history("first", &[(3, 0, Some(1)), (2, 1, Some(2)), (1, 2, None)]),
        history("second", &[(3, 0, Some(1)), (2, 1, None)]),
    ];
    let scopes = [scope(1, 2, 1), scope(2, 3, 2)];
    let mut losses = Vec::new();
    let bindings = bind_scope_histories(
        &scopes,
        &[],
        &[],
        Default::default(),
        &histories,
        &mut losses,
    );
    assert_eq!(bindings["f3d:native:scope#1"], "first");
    assert_eq!(bindings["f3d:native:scope#2"], "first");
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::F3dLossCode::HistoricalPredecessorHistoryInferred.kind()
    );
}

#[test]
fn a_scope_whose_predecessor_scope_is_unbound_stays_unbound() {
    let rows = [(3, 0, Some(1)), (2, 1, Some(2)), (1, 2, None)];
    let histories = [history("first", &rows), history("second", &rows)];
    let scopes = [scope(1, 2, 1), scope(2, 3, 2)];
    let bindings = bind_scope_histories(
        &scopes,
        &[],
        &[],
        Default::default(),
        &histories,
        &mut Vec::new(),
    );
    assert!(!bindings.contains_key("f3d:native:scope#2"));
}
