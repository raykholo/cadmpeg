// SPDX-License-Identifier: Apache-2.0
//! The names and the bodies of the states of a chain, taken from one state to
//! the next.

use std::collections::{BTreeMap, BTreeSet, HashSet};

use super::super::{step_bodies, StateNames};
use super::body;
use cadmpeg_ir::design::evaluation::StateDelta;
use cadmpeg_ir::design::ids::EvaluationId;
use cadmpeg_ir::design::names::NameEntry;
use cadmpeg_ir::design::refs::{EntityRef, RecordRef};
use cadmpeg_ir::document::Topology;
use cadmpeg_ir::ids::BodyId;

fn id(name: &str) -> BodyId {
    body(name, None).id
}

fn bodies(names: &[&str]) -> Topology {
    Topology {
        bodies: names.iter().map(|name| body(name, None)).collect(),
        ..Topology::default()
    }
}

fn change(removed: &[&str], records: &[&str]) -> StateDelta {
    StateDelta {
        removed: removed
            .iter()
            .map(|name| RecordRef::Body(id(name)))
            .collect(),
        records: bodies(records),
        ..StateDelta::default()
    }
}

#[test]
fn the_names_taken_over_changes_equal_those_of_a_scan_of_each_state() {
    // Two histories hold the entities `a…` and `b…`; the current geometry
    // holds `c1` in no history, and no state holds `c2`.
    let current = ["a1", "a2", "a3", "b1", "b2", "c1", "c2"]
        .iter()
        .map(|name| {
            (
                EntityRef::Body(id(name)),
                NameEntry {
                    name: None,
                    native: None,
                },
            )
        })
        .collect::<BTreeMap<_, _>>();
    let geometry = bodies(&["a1", "a2", "a3", "b1", "b2", "c1"]);
    let stepped = |id: &str| !id.contains("#c");
    let evaluation = EvaluationId::mint("f3d:design:evaluation#1").expect("identity grammar");
    // The bodies of each history before the first evaluation and at each one,
    // and the records that each evaluation changes.
    let first = [vec!["a1", "a2"], vec!["b1", "b2"]];
    let states = [
        ([vec!["a1", "a2"], vec!["b1", "b2"]], vec!["a2"]),
        ([vec!["a2", "a3"], vec!["b1", "b2"]], vec!["a3"]),
        ([vec!["a2", "a3"], vec![]], vec![]),
        ([vec!["a1", "a2"], vec!["b2"]], vec!["a1", "b2", "c1"]),
        ([vec![], vec!["b2"]], vec!["b2"]),
    ];

    let owned = |names: &[&str], than: &[&str]| {
        names
            .iter()
            .filter(|name| !than.contains(name))
            .map(|name| id(name).as_str().to_owned())
            .collect::<Vec<_>>()
    };
    let mut names = StateNames::new(&current, &geometry, stepped);
    for bodies in &first {
        names.step(&owned(bodies, &[]), &[]);
    }
    let mut before = first;
    let mut named = current.keys().cloned().collect::<BTreeSet<_>>();
    for (state, changed) in states {
        let mut delta = change(&[], &changed);
        let mut losses = Vec::new();
        for (from, into) in before.iter().zip(&state) {
            names.step(&owned(into, from), &owned(from, into));
        }
        names.state(&mut delta, &evaluation, &mut losses);

        let held = |entity: &EntityRef| {
            entity.id() == id("c1").as_str()
                || state
                    .iter()
                    .flatten()
                    .any(|name| id(name).as_str() == entity.id())
        };
        let mut stated = BTreeMap::new();
        let mut inherited = 0;
        for (entity, entry) in &current {
            if held(entity) && named.insert(entity.clone()) {
                stated.insert(entity.clone(), Some(entry.clone()));
            } else if !held(entity) && named.remove(entity) {
                stated.insert(entity.clone(), None);
            }
            if held(entity)
                && changed.iter().any(|name| id(name).as_str() == entity.id())
            {
                inherited += 1;
            }
        }
        assert_eq!(delta.names, stated);
        assert_eq!(losses.len(), inherited);
        before = state;
    }
}

#[test]
fn a_step_moves_only_the_bodies_that_one_of_its_states_holds() {
    let mut held = HashSet::from([id("1"), id("2")]);
    let (left, entered) = step_bodies(&mut held, &change(&["1"], &["2", "4", "3"]));
    assert_eq!(left, [id("1")]);
    assert_eq!(entered, [id("4"), id("3")]);
    assert_eq!(held, HashSet::from([id("2"), id("3"), id("4")]));
}
