// SPDX-License-Identifier: Apache-2.0
use super::*;

#[test]
fn reordered_items_stop_only_their_history_with_repeated_state_ids() {
    let design = design(&["a", "b", "c", "d", "e", "f"], "f", Vec::new());
    let stored = [
        Stored {
            name: "BREP.x",
            states: &[1, 2, 3, 4],
        },
        Stored {
            name: "BREP.y",
            states: &[1, 2, 3, 4],
        },
    ];
    let (entries, _) = walk(
        &design,
        vec![
            Kind::Ambiguous {
                state: 1,
                stored: vec![0, 1],
                previous: None,
                contested: None,
            },
            bound(0, 3, Some(2)),
            bound(1, 2, Some(1)),
            bound(0, 2, Some(1)),
            bound(1, 4, Some(2)),
            bound(0, 4, Some(2)),
        ],
        &stored,
    );
    assert_eq!(entries[0].kind, bound(1, 1, None));
    let plan = plan_of(&entries, &stored);
    assert_eq!(
        plan.planned
            .iter()
            .map(|item| item.entry)
            .collect::<Vec<_>>(),
        [4, 3, 2, 0]
    );
    assert_eq!(plan.planned.last().unwrap().targets, [None, Some(1)]);
    assert_eq!(plan.stop.unwrap().features, [feature_id("b")]);
}

#[test]
fn each_stopped_history_states_its_own_reason() {
    let design = design(&["a", "b", "c", "d"], "d", Vec::new());
    let stored = [
        Stored {
            name: "BREP.x",
            states: &[1, 2, 3, 4],
        },
        Stored {
            name: "BREP.y",
            states: &[1, 2, 3, 4],
        },
    ];
    let (entries, _) = walk(
        &design,
        vec![
            bound(1, 3, Some(2)),
            bound(0, 3, Some(2)),
            bound(1, 4, Some(2)),
            bound(0, 4, Some(2)),
        ],
        &stored,
    );
    let (plan, stopped) =
        super::super::plan_histories(&entries, &[Some(4), Some(4)], &["BREP.x", "BREP.y"]);
    assert_eq!(stopped.keys().copied().collect::<Vec<_>>(), [0, 1]);
    assert!(stopped[&0].contains(feature_id("b").as_str()));
    assert!(!stopped[&0].contains("BREP.y"));
    assert!(stopped[&1].contains(feature_id("a").as_str()));
    assert!(!stopped[&1].contains("BREP.x"));
    assert_eq!(
        plan.stop.unwrap().features,
        [feature_id("b"), feature_id("a")]
    );
}

#[test]
fn an_item_that_holds_every_history_has_no_state_where_one_stops() {
    let design = design(&["a", "b", "c", "d", "e"], "e", Vec::new());
    let stored = [
        Stored {
            name: "BREP.x",
            states: &[1, 2, 3, 4],
        },
        Stored {
            name: "BREP.y",
            states: &[1, 2, 3, 4],
        },
    ];
    let (mut entries, _) = walk(
        &design,
        vec![
            bound(0, 3, Some(2)),
            bound(1, 2, Some(1)),
            Kind::NoState,
            bound(0, 4, Some(2)),
            bound(1, 4, Some(2)),
        ],
        &stored,
    );
    entries[2].moves = Moves::Holds;
    let plan = plan_of(&entries, &stored);
    assert_eq!(
        plan.planned
            .iter()
            .map(|item| (item.entry, item.targets.clone()))
            .collect::<Vec<_>>(),
        [(3, vec![Some(4), Some(2)]), (1, vec![None, Some(2)])]
    );
    assert_eq!(
        plan.stop.unwrap().features,
        [feature_id("c"), feature_id("a")]
    );
}

#[test]
fn a_stopped_history_leaves_a_forward_gap_of_its_state_id_unplaced() {
    let design = design(&["a", "b", "c", "d", "e"], "e", Vec::new());
    let stored = [
        Stored {
            name: "BREP.x",
            states: &[1, 2, 3, 4],
        },
        Stored {
            name: "BREP.y",
            states: &[1, 2, 3, 4],
        },
    ];
    let ambiguous = Kind::Ambiguous {
        state: 1,
        stored: vec![0, 1],
        previous: None,
        contested: None,
    };
    let (entries, placed) = walk(
        &design,
        vec![
            ambiguous.clone(),
            bound(0, 3, Some(2)),
            bound(1, 3, Some(2)),
            bound(0, 2, Some(1)),
            bound(0, 4, Some(2)),
        ],
        &stored,
    );
    assert_eq!(entries[0].kind, ambiguous);
    assert!(placed.is_empty());
}

#[test]
fn independent_states_are_emitted_after_another_history_stops() {
    let design = design(&["a", "b", "c", "d", "e", "f"], "f", Vec::new());
    let x = |at| points(vec![point("p", at)]);
    let y = |at| points(vec![point("q", at)]);
    let outcome = run(
        &design,
        vec![
            bound(1, 1, None),
            bound(0, 3, Some(2)),
            bound(1, 2, Some(1)),
            bound(0, 2, Some(1)),
            bound(1, 4, Some(2)),
            bound(0, 4, Some(2)),
        ],
        &[
            Stored {
                name: "BREP.x",
                states: &[1, 2, 3, 4],
            },
            Stored {
                name: "BREP.y",
                states: &[1, 2, 3, 4],
            },
        ],
        &[
            Ok(read(4, x(4.0), vec![(want(2, &[]), Ok(records(x(2.0))))])),
            Ok(read(
                4,
                y(4.0),
                vec![
                    (want(2, &[]), Ok(records(y(2.0)))),
                    (want(1, &[]), Ok(records(y(1.0)))),
                ],
            )),
        ],
        &[Consumed::default(), Consumed::default()],
        &no_fidelity(),
    );
    assert_eq!(
        outcome
            .evaluations
            .iter()
            .map(|item| item.of.clone())
            .collect::<Vec<_>>(),
        [after("e"), after("d"), after("c"), after("a")]
    );
    assert_eq!(
        content(outcome.evaluations.last().unwrap())
            .1
            .records
            .points,
        [point("q", 1.0)]
    );
    for loss in &outcome.losses {
        if loss.code == F3dLossCode::HistoryStateUnread.kind() {
            assert!(!loss.message.contains(feature_id("a").as_str()));
            assert!(!loss.message.contains(feature_id("c").as_str()));
        }
    }
}

#[test]
fn a_stopped_body_uses_the_existing_omitted_body_loss() {
    let design = design(&["a", "b"], "b", Vec::new());
    let bodies = BTreeSet::from([BodyId::mint("f3d:brep:entity#stopped").unwrap()]);
    let reason = "the states contradict";
    let loss = super::super::omitted_stop(&design.scope.definition, "BREP.x", &bodies, reason)
        .expect("an omitted-body loss");
    assert_eq!(loss.code, F3dLossCode::HistoryStateBodyOmitted.kind());
    assert_eq!(
        loss.message,
        format!(
            "scope {}: the states after its timeline items omit the bodies f3d:brep:entity#stopped of the head of BREP.x: {reason}.",
            design.scope.definition
        )
    );
    assert!(super::super::omitted_stop(
        &design.scope.definition,
        "BREP.x",
        &BTreeSet::new(),
        reason,
    )
    .is_none());
}
