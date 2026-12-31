// SPDX-License-Identifier: Apache-2.0
//! The source bodies of a paste that a Base Feature stores by entity suffix.

use super::tail_bodies::{history, pair, with_states, CREATOR, HISTORY};
use super::*;
use crate::design_v11::body::tests::{picks, Document};
use crate::records::feature::base_feature::{
    DesignBaseFeatureConstruction, DesignBaseFeatureEntry, DesignPasteSource,
};
use crate::records::feature::scope::DesignScopePayloadMut;

/// The resolved entities of the picks of a paste with the source suffixes
/// `sources`. `bound` states the body of each bound suffix, and `held` the
/// bodies of the state that the paste enters.
fn resolved(sources: &[u64], bound: &[(u64, &str)], held: &[&str]) -> Vec<Option<Vec<EntityRef>>> {
    let mut paste = scope_at(DesignFeatureKind::BaseFeature, SCOPE);
    let DesignScopePayloadMut::BaseFeature(stored) = paste.payload_mut() else {
        panic!("expected a base feature")
    };
    *stored = Some(DesignBaseFeatureConstruction::TimelineOwnedBodies {
        parameter_bodies: Vec::new(),
        bodies: (0..)
            .zip(sources)
            .map(|(ordinal, _)| DesignBaseFeatureEntry {
                value: 90 + ordinal,
                offset: 0,
                field: [0; 6],
            })
            .collect(),
        owner_record: 400,
        owner_reference_offset: 0,
        copy_sources: sources
            .iter()
            .map(|&entity_suffix| DesignPasteSource {
                entity_suffix,
                node_guid_offset: 0,
            })
            .collect(),
        owner_timeline_name: None,
    });
    let paste = with_states(paste, 2, 1);
    let creator = with_states(scope_at(DesignFeatureKind::Split, CREATOR), 1, 0);
    let mut document = Document::new([paste.clone(), creator.clone()]);
    document.records.design_body_bindings = bound
        .iter()
        .zip(0..)
        .map(|(&(suffix, body), ordinal)| pair(ordinal, suffix, Some(body), false))
        .collect();
    let operation = document.stated().operation;
    let mut state = Topology::default();
    for id in held {
        let mut body = cadmpeg_ir::examples::unit_cube()
            .unwrap()
            .geometry
            .bodies
            .remove(0);
        body.id = BodyId::mint(*id).unwrap();
        state.bodies.push(body);
    }
    let creator_id = crate::record_ids::neutral_feature_id(&creator);
    let features = vec![
        feature(
            creator_id.as_str(),
            Some(&creator.id),
            FeatureOperation::unresolved(OperationFamily::Extrude),
        ),
        feature(
            crate::record_ids::neutral_feature_id(&paste).as_str(),
            Some(&paste.id),
            operation,
        ),
    ];
    let (mut ir, definition) = base_ir(features, Some((&creator_id, state)));
    let mut records = document.records;
    records.histories.push(history(&[5], &[5, 6]));
    let scope_histories = [&paste, &creator]
        .map(|scope| (scope.id.clone(), HISTORY.to_owned()))
        .into();
    resolve(
        &mut ir,
        &records,
        &definition,
        &Inputs {
            scope_histories: &scope_histories,
            body_tails: &[],
            bound_move_faces: &BTreeSet::new(),
        },
        &mut Vec::new(),
        &mut Vec::new(),
    )
    .unwrap();
    let FeatureOperation::Extract(extract) =
        &ir.design.features.last().unwrap().definition.operation
    else {
        panic!("expected an Extract")
    };
    picks(&extract.source)
        .iter()
        .map(|pick| pick.resolved.clone())
        .collect()
}

const FIRST: &str = "f3d:brep:entity#5";
const SECOND: &str = "f3d:brep:entity#6";

fn body(id: &str) -> Vec<EntityRef> {
    vec![EntityRef::Body(BodyId::mint(id).unwrap())]
}

#[test]
fn a_source_binds_only_a_body_that_the_entering_state_holds() {
    let bound = [(41, FIRST)];
    assert_eq!(
        resolved(&[41], &bound, &[FIRST, SECOND]),
        [Some(body(FIRST))]
    );
    assert_eq!(resolved(&[41], &bound, &[SECOND]), [None]);
    assert_eq!(resolved(&[41], &[(42, FIRST)], &[FIRST, SECOND]), [None]);
}

#[test]
fn each_of_several_sources_binds_on_its_own() {
    let bound = [(41, SECOND), (42, FIRST)];
    let held = [FIRST, SECOND];
    assert_eq!(
        resolved(&[41, 42], &bound, &held),
        [Some(body(SECOND)), Some(body(FIRST))]
    );
    assert_eq!(
        resolved(&[41, 42], &bound, &[FIRST]),
        [None, Some(body(FIRST))]
    );
    assert_eq!(
        resolved(&[41, 43], &bound, &held),
        [Some(body(SECOND)), None]
    );
}

#[test]
fn a_body_that_two_sources_bind_is_no_source() {
    let bound = [(41, FIRST), (42, FIRST)];
    assert_eq!(resolved(&[41, 42], &bound, &[FIRST]), [None, None]);
}
