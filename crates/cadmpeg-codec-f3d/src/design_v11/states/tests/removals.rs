// SPDX-License-Identifier: Apache-2.0
//! Body removals whose scope tail stores no state id.

use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::design::ops::body::{DeleteBodies, Retention};
use cadmpeg_ir::design::selection::{Members, PickTarget};

use crate::design_v11::read::named;
use crate::records::bodies::DesignBodyBinding;

use super::*;

/// The stream of the body-map pairs of [`pair`].
const DESIGN: &str = "f3d:Design/BulkStream.dat";

/// A history-only pair of the body with entity suffix `entity` that the
/// scope records `consumers` consume.
fn pair(ordinal: u32, entity: u64, consumers: &[u64]) -> DesignBodyBinding {
    json::from_value(cadmpeg_core::json!({
        "id": format!("{DESIGN}:design-body-binding#{}", 1000 + 100 * ordinal),
        "stream": "Design/BulkStream.dat",
        "pair_count": 4,
        "pair_ordinal": ordinal,
        "asm_body_key": ordinal,
        "asm_body_key_offset": 1000 + 100 * ordinal,
        "entity_suffix": entity,
        "entity_suffix_offset": 1008 + 100 * ordinal,
        "blob_name": "BREP.synthetic.smb",
        "blob_name_offset": 1050 + 100 * ordinal,
        "history_only": true,
        "consumers": consumers,
    }))
    .expect("a body-map pair")
}

/// A removal of `bodies` bodies that retains as `retain` states.
fn removal(bodies: i64, retain: Retention) -> FeatureOperation {
    let picks = (0..bodies)
        .map(|record| named(PickTarget::Native { within: None }, record))
        .collect::<Vec<_>>();
    FeatureOperation::DeleteBodies(Box::new(DeleteBodies {
        bodies: Selection {
            at: Anchor::Input,
            picks: Picks::Named(Members::try_from(picks).expect("distinct picks")),
            native: None,
        },
        retain: Some(retain),
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    }))
}

#[test]
fn a_removal_is_identified_where_as_many_bodies_name_it_as_it_selects() {
    let selects = removal(2, Retention::DeleteSelected);
    let identified =
        |bindings: &[DesignBodyBinding]| removal_identified(&selects, bindings, DESIGN, 20);
    assert!(identified(&[pair(0, 7, &[20]), pair(1, 8, &[12, 20])]));
    assert!(!identified(&[]));
    assert!(!identified(&[pair(0, 7, &[20])]));
    assert!(!identified(&[pair(0, 7, &[20]), pair(1, 8, &[21])]));
    // Two pairs of one body name one body.
    assert!(!identified(&[pair(0, 7, &[20]), pair(1, 7, &[20])]));
    assert!(!removal_identified(
        &selects,
        &[pair(0, 7, &[20]), pair(1, 8, &[20])],
        "f3d:Other/BulkStream.dat",
        20
    ));
}

#[test]
fn a_removal_that_keeps_its_selection_or_names_no_bodies_is_not_identified() {
    let bindings = [pair(0, 7, &[20])];
    let identified =
        |operation: &FeatureOperation| removal_identified(operation, &bindings, DESIGN, 20);
    assert!(identified(&removal(1, Retention::DeleteSelected)));
    assert!(!identified(&removal(1, Retention::KeepSelected)));
    assert!(!identified(&FeatureOperation::unresolved(
        OperationFamily::DeleteBodies
    )));
    assert!(!identified(&FeatureOperation::unresolved(
        OperationFamily::Extrude
    )));
}

#[test]
fn an_identified_removal_has_the_state_before_the_next_item_without_its_body() {
    let design = design(
        &["a", "removeidentified", "b", "c"],
        "c",
        vec![body("1", None)],
    );
    let head = Topology {
        bodies: vec![body("1", None)],
        ..Topology::default()
    };
    let with_removed = Topology {
        bodies: vec![body("1", None), body("gone", None)],
        ..Topology::default()
    };
    let consumed = Consumed {
        placed: BTreeMap::from([(7, Some(1))]),
        owners: BTreeMap::from([(7, (design.scope.definition.clone(), Rule::Container))]),
        ..Consumed::default()
    };
    let mut stored = read(
        3,
        head.clone(),
        vec![
            (want(2, &[]), Ok(records(head.clone()))),
            (want(1, &[]), Ok(records(head.clone()))),
            (want(1, &[7]), Ok(records(with_removed))),
        ],
    );
    stored.read.head_consumed = BTreeMap::from([(7, body("gone", None).id)]);
    let outcome = run(
        &design,
        vec![
            bound(0, 1, None),
            Kind::NoState,
            bound(0, 2, Some(1)),
            bound(0, 3, Some(2)),
        ],
        &[Stored {
            name: "BREP.x",
            states: &[1, 2, 3],
        }],
        &[Ok(stored)],
        &[consumed],
        &no_fidelity(),
    );
    let [b, removed, a] = outcome.evaluations.as_slice() else {
        panic!("three evaluations: {:#?}", outcome.evaluations);
    };
    assert_eq!(
        [&b.of, &removed.of, &a.of],
        [&after("b"), &after("removeidentified"), &after("a")]
    );
    assert!(content(removed).1.records.bodies.is_empty());
    assert_eq!(content(a).1.records.bodies, [body("gone", None)]);
    assert!(outcome.losses.is_empty(), "{:#?}", outcome.losses);
}

#[test]
fn a_removal_after_one_that_does_not_identify_its_bodies_has_no_evaluation() {
    let design = design(
        &[
            "a",
            "removeidentified1",
            "removeunknown",
            "removeidentified2",
            "b",
        ],
        "b",
        Vec::new(),
    );
    let stored = [Stored {
        name: "BREP.x",
        states: &[1, 2],
    }];
    let (entries, _) = walk(
        &design,
        vec![
            bound(0, 1, None),
            Kind::NoState,
            Kind::NoState,
            Kind::NoState,
            bound(0, 2, Some(1)),
        ],
        &stored,
    );
    let planned = plan_of(&entries, &stored)
        .planned
        .iter()
        .map(|planned| planned.entry)
        .collect::<Vec<_>>();
    assert_eq!(planned, [1, 0]);
    let loss = unstated(
        &design.scope.definition,
        &entries,
        &plan_of(&entries, &stored).planned,
    )
    .expect("a loss");
    assert_eq!(loss.code, F3dLossCode::HistoryStateUnread.kind());
    assert!(
        loss.message.contains(feature_id("removeunknown").as_str())
            && loss
                .message
                .contains(feature_id("removeidentified2").as_str())
            && !loss
                .message
                .contains(feature_id("removeidentified1").as_str()),
        "{}",
        loss.message
    );
}

#[test]
fn an_identified_removal_has_no_state_where_a_history_stops() {
    let design = design(&["a", "b", "removeidentified", "d", "e"], "e", Vec::new());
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
            bound(0, 3, Some(2)),
            bound(1, 2, Some(1)),
            Kind::NoState,
            bound(0, 4, Some(2)),
            bound(1, 4, Some(2)),
        ],
        &stored,
    );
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
        [feature_id("removeidentified"), feature_id("a")]
    );
}

#[test]
fn a_built_removal_is_identified_from_the_body_maps() {
    let mut design = design(&["a", "remove"], "remove", Vec::new());
    design.ir.design.features[1].definition.operation = removal(1, Retention::DeleteSelected);
    // The item lies in the stream of the body-map pairs.
    design
        .scope
        .items
        .insert(feature_id("remove"), (DESIGN.to_owned(), 11));
    let stored = [Stored {
        name: "BREP.x",
        states: &[1],
    }];
    let histories = histories(&stored);
    let tail = Tail {
        state: None,
        previous: None,
        flags: None,
        history: None,
    };
    let tails = Tails::from([((DESIGN, 11), tail)]);
    let fidelity = no_fidelity();
    for (bindings, removes) in [(vec![pair(0, 7, &[11])], true), (Vec::new(), false)] {
        crate::test_support::with_decode_context(|ctx| {
            let pairs = std::collections::HashMap::new();
            let mut losses = Vec::new();
            let mut head_consumed = BTreeMap::new();
            let shared_ids = crate::design_v11::states::SharedDocumentIds::new(
                cadmpeg_ir::codec::Codec::native_token(&crate::F3dCodec),
            );
            let reader = Reader {
                workers: 1,
                projected_ends: 0,
                ctx,
                ir: &design.ir,
                fidelity: &fidelity,
                scope: &design.scope,
                tails: &tails,
                pairs: &pairs,
                bindings: &bindings,
                body_states: &BTreeSet::new(),
                shared_ids: &shared_ids,
                digests: crate::design_v11::states::DigestCache::default(),
                losses: &mut losses,
                head_consumed: &mut head_consumed,
            };
            let entry = reader
                .entry(&design.scope.members[1], 1, &histories, None)
                .unwrap()
                .unwrap();
            assert_eq!(entry.kind, Kind::NoState);
            assert_eq!(entry.removes, removes);
            assert_eq!(entry.evaluated(), removes);
        });
    }
}
