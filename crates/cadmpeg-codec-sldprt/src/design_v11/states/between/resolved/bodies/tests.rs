// SPDX-License-Identifier: Apache-2.0
//! The bodies that Move/Copy Body and Delete Body picks resolve to.

use std::collections::BTreeMap;

use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::design::evaluation::HeldState;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::NameEntry;
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::ids::BodyId;

use crate::design_v11::names::native;

/// A state whose bodies carry the identities `identities`.
fn state(identities: &[u32]) -> HeldState {
    let mut records = cadmpeg_ir::examples::unit_cube().unwrap().geometry;
    let body = records.bodies[0].clone();
    records.bodies.clear();
    let mut names = BTreeMap::new();
    for (index, identity) in identities.iter().enumerate() {
        let mut body = body.clone();
        body.id = BodyId::mint(format!("synthetic:picked:body#{index}")).unwrap();
        names.insert(
            EntityRef::Body(body.id.clone()),
            NameEntry {
                name: None,
                native: Some(native(&[*identity])),
            },
        );
        records.bodies.push(body);
    }
    HeldState { records, names }
}

/// The operation `kind` whose picks store the identity lists `picks`.
fn operation(kind: &str, picks: &[&[u32]]) -> FeatureOperation {
    let picks = picks
        .iter()
        .map(|values| {
            json!({
                "target": {"kind": "native", "value": {}},
                "native": {"codec": "sldprt", "value": {"kind": "integers", "value": values}}
            })
        })
        .collect::<Vec<_>>();
    let mut value = json!({
        "bodies": {"at": {"kind": "input"}, "picks": {"kind": "named", "value": picks}},
        "native_options": {},
        "source_settings": {}
    });
    if kind == "transform_bodies" {
        value["transformation"] = json!({"steps": []});
    }
    json::from_value(json!({"kind": kind, "value": value})).unwrap()
}

/// The index of the body that each pick resolves to, by the pick's identity.
fn resolved(operation: &FeatureOperation, state: &HeldState) -> Option<Vec<usize>> {
    let (operation, derived) = super::super::resolve_operation(operation, state, &[])
        .unwrap()
        .resolved?;
    assert!(derived.is_empty());
    let bodies = match &operation {
        FeatureOperation::TransformBodies(moved) => &moved.bodies,
        FeatureOperation::DeleteBodies(deleted) => &deleted.bodies,
        _ => panic!("body step"),
    };
    let Picks::Named(picks) = &bodies.picks else {
        panic!("named bodies");
    };
    picks
        .as_slice()
        .iter()
        .map(|pick| {
            let [EntityRef::Body(id)] = pick.resolved.as_deref()? else {
                panic!("one body");
            };
            state.records.bodies.iter().position(|body| body.id == *id)
        })
        .collect()
}

const STEPS: [&str; 2] = ["transform_bodies", "delete_bodies"];

#[test]
fn a_picked_body_is_the_one_that_carries_its_identity() {
    let state = state(&[126, 113, 116, 119]);
    for kind in STEPS {
        assert_eq!(resolved(&operation(kind, &[&[116]]), &state), Some(vec![2]));
        let mut three = resolved(&operation(kind, &[&[113], &[116], &[119]]), &state).unwrap();
        three.sort_unstable();
        assert_eq!(three, [1, 2, 3]);
    }
}

#[test]
fn a_step_with_a_body_that_the_state_does_not_hold_resolves_none() {
    let state = state(&[126, 113]);
    for kind in STEPS {
        assert_eq!(resolved(&operation(kind, &[&[126], &[99]]), &state), None);
    }
}

#[test]
fn a_step_with_an_identity_that_two_bodies_carry_resolves_none() {
    let state = state(&[126, 113, 113]);
    for kind in STEPS {
        assert_eq!(resolved(&operation(kind, &[&[126], &[113]]), &state), None);
        assert_eq!(resolved(&operation(kind, &[&[126]]), &state), Some(vec![0]));
    }
}

#[test]
fn a_pick_that_stores_a_longer_list_resolves_none() {
    let state = state(&[111, 109]);
    for kind in STEPS {
        assert_eq!(resolved(&operation(kind, &[&[111, 109]]), &state), None);
    }
}
