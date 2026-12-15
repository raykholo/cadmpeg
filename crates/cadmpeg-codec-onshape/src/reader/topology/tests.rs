// SPDX-License-Identifier: Apache-2.0
use super as topology;
use super::*;

#[test]
fn missing_topology_uses_only_a_unique_earlier_query_feature() {
    let features = [
        json!({"featureId":"sketch"}),
        json!({"featureId":"consumer"}),
    ];
    assert_eq!(
        assumed_query_producer(&features, 1, &["sketch".into()]).unwrap(),
        "sketch"
    );
    for explicit in [
        vec![],
        vec!["sketch".into(), "consumer".into()],
        vec!["consumer".into()],
        vec!["absent".into()],
    ] {
        assert!(assumed_query_producer(&features, 1, &explicit).is_err());
    }
    assert!(assumed_query_producer(
        &[features[0].clone(), features[0].clone()],
        2,
        &["sketch".into()]
    )
    .is_err());
}

#[test]
fn rollback_records_track_edge_and_face_changes_separately() {
    let first = json!({"bodies":[{"id":"body","edges":[{"id":"edge","revision":1}],"faces":[{"id":"face","loops":[{"coedges":[{"edgeId":"edge"}]}]}]}]});
    let changed = json!({"bodies":[{"id":"body","edges":[{"id":"edge","revision":2}],"faces":[{"id":"face","loops":[{"coedges":[{"edgeId":"edge"}]}]}]}]});
    let mut provenance = Provenance::default();
    provenance.observe(1, operands(&first).unwrap()).unwrap();
    provenance.observe(2, operands(&changed).unwrap()).unwrap();
    for kind in [OperandKind::Edge, OperandKind::Face] {
        let id = if kind == OperandKind::Edge {
            "edge"
        } else {
            "face"
        };
        let transition = provenance.history[&kind][id].last().unwrap();
        assert_eq!(transition.interval, Some(1..2));
    }
}

#[test]
fn absent_query_topology_charges_the_exact_assumption() {
    use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
    let bytes = crate::test_support::fixture("plate-fillet");
    let arena = DecodeArena::new();
    let policy = DecodePolicy::default();
    let (ctx, view) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
    let bundle = Bundle::open(&ctx, view).unwrap();
    let features = [
        json!({"featureId":"sketch","featureType":"newSketch"}),
        json!({"featureId":"consumer"}),
    ];
    let inputs = Inputs::new(
        &bundle,
        "partstudios/studio",
        "synthetic-microversion",
        &features,
        &mut super::super::Report::default(),
    );
    assert_eq!(
        inputs
            .query_producer(1, "missing-face", OperandKind::Face, &["sketch".into()])
            .unwrap(),
        "sketch"
    );
    let report = inputs.sampling_report.borrow();
    let note = report
        .notes
        .iter()
        .find(|note| crate::loss::OnshapeLossCode::QueryProducerAssumed.matches(note))
        .unwrap();
    assert!(note.message.contains("missing-face"));
    assert!(note.message.contains("sole earlier feature sketch"));
    assert!(inputs
        .query_producer(1, "missing-face", OperandKind::Face, &[])
        .is_err());
}

#[test]
fn stored_rollback_producer_precedes_query_assumptions() {
    use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
    let bytes = crate::test_support::fixture("plate-fillet");
    let arena = DecodeArena::new();
    let policy = DecodePolicy::default();
    let (ctx, view) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
    let bundle = Bundle::open(&ctx, view).unwrap();
    let features = [
        json!({"featureId":"sketch","featureType":"newSketch"}),
        json!({"featureId":"plate","featureType":"extrude"}),
        json!({"featureId":"consumer"}),
    ];
    let inputs = Inputs::new(
        &bundle,
        "partstudios/studio",
        "synthetic-microversion",
        &features,
        &mut super::super::Report::default(),
    );
    assert_eq!(
        inputs
            .query_producer(2, "upright", OperandKind::Edge, &["sketch".into()])
            .unwrap(),
        "plate"
    );
    assert!(!inputs
        .sampling_report
        .borrow()
        .notes
        .iter()
        .any(|note| crate::loss::OnshapeLossCode::QueryProducerAssumed.matches(note)));
}

#[test]
fn tangent_propagation_follows_vertices_and_refuses_incomplete_chains() {
    let edge = |name: &str, vertices: Value, tangent: Value| {
        json!({"id":name,"vertices":vertices,
        "geometry":{"startVector":tangent,"endVector":tangent}})
    };
    let state = topology::State::testing(vec![
        edge("first", json!(["a", "b"]), topology::point([1.0, 0.0, 0.0])),
        edge("next", json!(["b", "c"]), topology::point([-1.0, 0.0, 0.0])),
        edge(
            "corner",
            json!(["c", "d"]),
            topology::point([0.0, 1.0, 0.0]),
        ),
    ]);
    let selected = topology::Picked {
        ids: vec!["first".to_owned()],
    };
    let expanded = state.tangent_chain(&selected).unwrap();
    assert_eq!(expanded.ids, ["first", "next"]);
    let state = topology::State::testing(vec![edge("first", json!(["a", "b"]), Value::Null)]);
    assert!(state
        .tangent_chain(&selected)
        .unwrap_err()
        .contains("endpoint tangents"));
}
