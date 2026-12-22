// SPDX-License-Identifier: Apache-2.0
//! Missing-selector edge picks from variable-fillet endpoints.

use super::*;
use crate::feature::history_states::Closed;
use cadmpeg_ir::units::FinitePoint3;

use super::super::geometry::EPS_STATION_ENDPOINT_MM;

fn eligible(stored: bool, bound: bool) -> bool {
    !stored && bound
}

fn near(a: FinitePoint3, b: FinitePoint3) -> bool {
    a.as_raw().distance(*b.as_raw()) <= EPS_STATION_ENDPOINT_MM
}

fn pick(
    first: FinitePoint3,
    last: FinitePoint3,
    candidates: &[EdgeGeometry],
) -> Result<EdgeGeometry, &'static str> {
    if near(first, last) {
        return Err("closed-edge");
    }
    let mut matches = candidates.iter().filter(|edge| {
        (near(first, edge.start) && near(last, edge.end))
            || (near(first, edge.end) && near(last, edge.start))
    });
    let edge = matches.next().ok_or("no-match")?;
    if near(edge.start, edge.end) {
        return Err("closed-edge");
    }
    if matches.next().is_some() {
        return Err("multiple-matches");
    }
    Ok(edge.clone())
}

fn candidates(
    ctx: &DecodeContext<'_>,
    closed: &Closed<'_>,
    feature: u32,
) -> Result<Option<Vec<EdgeGeometry>>, CodecError> {
    let Some(ordinal) = closed
        .index
        .first
        .get(&feature)
        .and_then(|v| v.checked_sub(1))
    else {
        return Ok(None);
    };
    let Some(archive) = closed.archive() else {
        return Ok(None);
    };
    let work = cadmpeg_core::decode::WorkBudget::new(super::state::MAX_INPUT_STATE_WORK);
    let mut visited = 0usize;
    let mut bounded = false;
    let mut outcome = None;
    let mut failure = None;
    let complete = cadmpeg_asm::history::walk_entity_versions(
        &closed.views,
        closed.active_count,
        &closed.archived_ids,
        |_, versions| {
            let current = closed.views.len().checked_sub(visited + 1);
            visited += 1;
            if bounded || failure.is_some() {
                return;
            }
            if !work.charge_by(cadmpeg_core::decode::work_units(versions.len())) {
                bounded = true;
                return;
            }
            if current != usize::try_from(ordinal).ok() {
                return;
            }
            let records = versions
                .iter()
                .filter_map(|(slot, revision)| Some((*slot, archive.get(revision)?)))
                .collect::<HashMap<_, _>>();
            let live = versions
                .values()
                .filter_map(|revision| archive.get(revision))
                .collect::<Vec<_>>();
            let subtypes = SubtypeTable::from_record_refs(&live);
            let mut edges = Vec::new();
            for record in records
                .values()
                .filter(|record| super::super::is_edge(record))
            {
                match super::super::geometry::revision(ctx, record, &records, &subtypes) {
                    Ok(Some((edge, _))) => edges.push(edge),
                    Ok(None) => {
                        outcome = None;
                        return;
                    }
                    Err(error) => {
                        failure = Some(error);
                        return;
                    }
                }
            }
            outcome = Some(edges);
        },
    );
    if let Some(error) = failure {
        return Err(error);
    }
    Ok(if complete && !bounded { outcome } else { None })
}

pub(super) fn project(
    ctx: &DecodeContext<'_>,
    nodes: &[Node],
    operations: &mut Operations,
    inventory: &crate::feature::FeatureInventory,
    states: Option<&dyn ResultStates>,
) -> Result<(), CodecError> {
    let inputs = &inventory.edge_inputs;
    let Some(join) = &inputs.state_join else {
        return Ok(());
    };
    let properties = unique_index(inventory.properties.iter().map(|p| {
        (
            (p.identity.segment_token.as_str(), p.identity.record_ordinal),
            p,
        )
    }));
    for node in nodes {
        let Some(feature) = inventory.features.iter().find(|f| f.id() == node.record) else {
            continue;
        };
        let token = feature.identity.segment_token.as_str();
        if token != join.token {
            continue;
        }
        let Some(Operation::Fillet { sets }) = operations.get_mut(&node.record) else {
            continue;
        };
        for set in sets {
            let (Some(first), Some(last)) = (set.stations.first(), set.stations.last()) else {
                continue;
            };
            let EdgeRead::Native(native) = &set.edges else {
                continue;
            };
            let Some(collection) = inventory.properties.iter().find(|p| p.id() == *native) else {
                continue;
            };
            let Some(selected) = listed_sources(collection, |r| {
                properties
                    .get(&(token, r.record_ordinal()?))?
                    .as_ref()
                    .copied()
            }) else {
                continue;
            };
            let [(_, selector)] = selected.as_slice() else {
                continue;
            };
            if !eligible(
                inputs
                    .segment_sources
                    .contains(&(token.to_owned(), *selector)),
                true,
            ) {
                continue;
            }
            let result = match states.and_then(|s| s.chain()) {
                Some(closed)
                    if eligible(
                        false,
                        closed
                            .index
                            .first
                            .get(&feature.header.source_index)
                            .is_some_and(|ordinal| *ordinal > 0),
                    ) =>
                {
                    match candidates(ctx, closed, feature.header.source_index)? {
                        Some(edges) => pick(first.0, last.0, &edges),
                        None => Err("unbound-or-unread-input-state"),
                    }
                }
                _ => Err("unbound-input-state"),
            };
            let note = match result {
                Ok(sample) => {
                    let id = edge_id(token, *selector)?;
                    set.edges = EdgeRead::Historical {
                        edges: vec![InputEdge {
                            id,
                            selector: *selector,
                            sample,
                        }],
                        native: native.clone(),
                    };
                    crate::loss::InventorLossCode::FeatureVariableFilletEdgeAssumed.note(format!("{}: first and last stations are assumed to be the endpoints of the unique input edge; the listed selector is absent.", feature.id()))
                }
                Err(reason) => crate::loss::InventorLossCode::FeatureVariableFilletEdgeNative
                    .note(format!("{}: {reason}", feature.id())),
            };
            inputs.station_notes.borrow_mut().push(note);
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use cadmpeg_ir::{
        math::{Point3, Vector3},
        units::UnitVector3,
    };

    fn point(x: f64, y: f64) -> FinitePoint3 {
        FinitePoint3::new(Point3::new(x, y, 0.0)).unwrap()
    }

    fn edge(y: f64) -> EdgeGeometry {
        EdgeGeometry {
            start: point(0.0, 0.0),
            end: point(10.0, 0.0),
            interior: point(5.0, y),
            tangent: UnitVector3::new(Vector3::new(1.0, 0.0, 0.0)).unwrap(),
        }
    }

    #[test]
    fn unique_endpoints_supply_input_edge_witness() {
        let sample = edge(0.0);
        let selected = pick(
            point(10.0, 0.0),
            point(0.0, 0.0),
            std::slice::from_ref(&sample),
        )
        .unwrap();
        let read = EdgeRead::Historical {
            edges: vec![InputEdge {
                id: edge_id("synthetic", 1).unwrap(),
                selector: 1,
                sample: selected,
            }],
            native: "synthetic-collection".into(),
        };
        assert_eq!(read.input_edges()[0].sample, sample);
    }

    #[test]
    fn two_curves_between_same_vertices_refuse() {
        assert_eq!(
            pick(point(0.0, 0.0), point(10.0, 0.0), &[edge(0.0), edge(2.0)]),
            Err("multiple-matches")
        );
    }

    #[test]
    fn unmatched_endpoints_refuse() {
        assert_eq!(
            pick(point(0.0, 1.0), point(10.0, 1.0), &[edge(0.0)]),
            Err("no-match")
        );
    }

    #[test]
    fn closed_endpoints_refuse() {
        assert_eq!(
            pick(point(0.0, 0.0), point(0.0, 0.0), &[edge(0.0)]),
            Err("closed-edge")
        );
    }

    #[test]
    fn stored_selector_keeps_existing_rule() {
        assert!(!eligible(true, true));
        assert!(eligible(false, true));
    }

    #[test]
    fn unbound_step_cannot_use_station_fallback() {
        assert!(!eligible(false, false));
    }
}
