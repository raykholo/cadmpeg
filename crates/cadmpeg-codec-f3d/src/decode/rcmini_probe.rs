// SPDX-License-Identifier: Apache-2.0
//! TEMPORARY probe, not for commit: prints counts about the Fillet, Chamfer
//! and MoveFace selections and the input topologies they name. Gated by the
//! environment variable `CADMPEG_RCMINI_TRACE`; prints nothing without it.

use cadmpeg_ir::features::evaluation::FeatureInputTopology;
use cadmpeg_ir::features::selections::{EdgeSelection, FaceSelection};
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::ids::FeatureInputTopologyId;
use std::collections::HashMap;

pub(super) fn probe(features: &[Feature], topologies: &[FeatureInputTopology]) {
    if std::env::var_os("CADMPEG_RCMINI_TRACE").is_none() {
        return;
    }
    let by_id: HashMap<&FeatureInputTopologyId, &FeatureInputTopology> = topologies
        .iter()
        .map(|topology| (&topology.id, topology))
        .collect();
    for feature in features {
        let operation = match feature.evaluation.definition() {
            FeatureDefinition::Operation(operation) => operation,
            FeatureDefinition::PostProcess { operation, .. } => operation,
        };
        match operation {
            FeatureOperation::MoveFace { faces, .. } => face_line(feature, faces, &by_id),
            FeatureOperation::Fillet { groups } => {
                for (index, group) in groups.iter().enumerate() {
                    edge_line(feature, "fillet", index, &group.edges, &by_id);
                }
            }
            FeatureOperation::Chamfer { groups, .. } => {
                for (index, group) in groups.iter().enumerate() {
                    edge_line(feature, "chamfer", index, &group.edges, &by_id);
                }
            }
            _ => {}
        }
    }
}

fn face_line(
    feature: &Feature,
    selection: &FaceSelection,
    by_id: &HashMap<&FeatureInputTopologyId, &FeatureInputTopology>,
) {
    let (kind, state, faces, unresolved) = match selection {
        FaceSelection::Historical { state, faces, .. } => {
            ("historical", Some(state), faces.as_slice(), 0)
        }
        FaceSelection::HistoricalPartial {
            state,
            faces,
            unresolved,
            ..
        } => (
            "historical_partial",
            Some(state),
            faces.as_slice(),
            unresolved.iter().count(),
        ),
        FaceSelection::Native(_) => ("native", None, &[][..], 0),
        FaceSelection::Unresolved => ("unresolved", None, &[][..], 0),
        _ => ("other", None, &[][..], 0),
    };
    let Some(topology) = state.and_then(|state| by_id.get(state)) else {
        eprintln!(
            "RCMINI move_face feature={} selection={kind} faces={} unresolved={unresolved} state=none",
            feature.id,
            faces.len()
        );
        return;
    };
    let in_state = faces
        .iter()
        .filter(|face| topology.faces.iter().any(|member| member == *face))
        .count();
    let with_owner = faces
        .iter()
        .filter(|face| {
            topology
                .face_owners
                .iter()
                .any(|owner| &owner.face == *face)
        })
        .count();
    let with_geometry = faces
        .iter()
        .filter(|face| {
            topology
                .face_geometry
                .iter()
                .any(|geometry| &geometry.face == *face)
        })
        .count();
    let mut owner_bodies = Vec::new();
    for face in faces {
        for owner in topology
            .face_owners
            .iter()
            .filter(|owner| &owner.face == face)
        {
            if !owner_bodies.contains(&&owner.body) {
                owner_bodies.push(&owner.body);
            }
        }
    }
    eprintln!(
        "RCMINI move_face feature={} selection={kind} faces={} unresolved={unresolved} state_bodies={} state_faces={} state_owners={} selected_in_state={in_state} selected_with_owner={with_owner} selected_with_geometry={with_geometry} owner_bodies={}",
        feature.id,
        faces.len(),
        topology.bodies.iter().count(),
        topology.faces.iter().count(),
        topology.face_owners.len(),
        owner_bodies.len()
    );
}

fn edge_line(
    feature: &Feature,
    operation: &str,
    group: usize,
    selection: &EdgeSelection,
    by_id: &HashMap<&FeatureInputTopologyId, &FeatureInputTopology>,
) {
    let (kind, state, edges, unresolved) = match selection {
        EdgeSelection::Historical { state, edges, .. } => {
            ("historical", Some(state), edges.as_slice(), 0)
        }
        EdgeSelection::HistoricalPartial {
            state,
            edges,
            unresolved,
            ..
        } => (
            "historical_partial",
            Some(state),
            edges.as_slice(),
            unresolved.iter().count(),
        ),
        EdgeSelection::Native(_) => ("native", None, &[][..], 0),
        EdgeSelection::Unresolved => ("unresolved", None, &[][..], 0),
        EdgeSelection::All => ("all", None, &[][..], 0),
        EdgeSelection::Edges(edges) => ("edges", None, &[][..], edges.len()),
        EdgeSelection::Resolved { edges, .. } => ("resolved", None, &[][..], edges.len()),
        EdgeSelection::Generated { .. } => ("generated", None, &[][..], 0),
    };
    let Some(topology) = state.and_then(|state| by_id.get(state)) else {
        eprintln!(
            "RCMINI {operation} feature={} group={group} selection={kind} edges={} unresolved={unresolved} state=none",
            feature.id,
            edges.len()
        );
        return;
    };
    let in_state = edges
        .iter()
        .filter(|edge| topology.edges.iter().any(|member| member == *edge))
        .count();
    let with_geometry = edges
        .iter()
        .filter(|edge| {
            topology
                .edge_geometry
                .iter()
                .any(|geometry| &geometry.edge == *edge)
        })
        .count();
    let with_carrier = edges
        .iter()
        .filter(|edge| {
            topology
                .edge_geometry
                .iter()
                .any(|geometry| &geometry.edge == *edge && geometry.carrier.is_some())
        })
        .count();
    eprintln!(
        "RCMINI {operation} feature={} group={group} selection={kind} edges={} unresolved={unresolved} state_bodies={} state_edges={} selected_in_state={in_state} selected_with_geometry={with_geometry} selected_with_carrier={with_carrier}",
        feature.id,
        edges.len(),
        topology.bodies.iter().count(),
        topology.edges.iter().count()
    );
}
