// SPDX-License-Identifier: Apache-2.0
use super::{FastMap, HistoricalRecordArchive, Record, Token};
use crate::history_records::AsmHistoricalTransition;
use std::collections::{BTreeMap, BTreeSet};

/// Slot-to-revision lookup abstraction so both `BTreeMap` (tests) and
/// `FastMap` (production binder) share one implementation.
pub(crate) trait SlotVersions {
    fn revision_of(&self, slot: i64) -> Option<i64>;
}

impl SlotVersions for BTreeMap<i64, i64> {
    #[inline]
    fn revision_of(&self, slot: i64) -> Option<i64> {
        self.get(&slot).copied()
    }
}

impl SlotVersions for FastMap<i64, i64> {
    #[inline]
    fn revision_of(&self, slot: i64) -> Option<i64> {
        self.get(&slot).copied()
    }
}

/// Edge record chunks: start vertex, end vertex, coedge, and curve.
const EDGE_START_VERTEX: usize = 3;
const EDGE_END_VERTEX: usize = 5;
const EDGE_COEDGE: usize = 7;
const EDGE_CURVE: usize = 8;

pub(crate) fn unchanged<V: SlotVersions>(
    transition: &AsmHistoricalTransition,
    older: &V,
    newer: &V,
    archive: &HistoricalRecordArchive,
) -> bool {
    let topology = &transition.topology;
    let families = [
        &topology.bodies,
        &topology.regions,
        &topology.shells,
        &topology.faces,
        &topology.loops,
        &topology.coedges,
        &topology.edges,
        &topology.vertices,
        &topology.surfaces,
        &topology.curves,
        &topology.pcurves,
        &topology.points,
    ];
    let record = |versions: &V, slot: &i64| {
        versions
            .revision_of(*slot)
            .and_then(|revision| archive.get(&revision))
    };
    let same = |slot: &i64| {
        record(older, slot)
            .zip(record(newer, slot))
            .is_some_and(|(before, after)| same_content(before, after))
    };
    let free_edges = inserted_saved_free_edges(transition, newer, archive);
    let tracing = crate::history::body_history_tail::trace_on();
    let trace = crate::history::body_history_tail::trace;
    if tracing {
        trace(format_args!(
            "unchanged previous={:?} free_edges_ok={} records inserted={:?} deleted={:?} updated={:?}",
            transition.previous_state_id,
            free_edges.is_some(),
            transition.records.inserted,
            transition.records.deleted,
            transition.records.updated
        ));
    }
    let Some(free_edges) = free_edges else {
        return false;
    };
    let describe = |versions: &V, slot: &i64| {
        let revision = versions.revision_of(*slot);
        let found = revision.and_then(|revision| archive.get(&revision));
        format!(
            "slot={slot} rev={revision:?} record={:?}",
            found.map(|r| (&r.name, &r.tokens))
        )
    };
    let mut ok = transition.previous_state_id.is_some();
    for (index, family) in families.iter().enumerate() {
        let inserted = family.inserted.iter().all(|slot| free_edges.contains(slot));
        let deleted = family.deleted.is_empty();
        let updated = family.updated.iter().all(same);
        if tracing && !(inserted && deleted && updated && family.updated.is_empty()) {
            trace(format_args!(
                "unchanged family={index} inserted_ok={inserted} deleted_empty={deleted} updated_ok={updated} updated={:?}",
                family.updated
            ));
            for slot in &family.updated {
                trace(format_args!(
                    "unchanged family={index} older[{}] newer[{}] same={}",
                    describe(older, slot),
                    describe(newer, slot),
                    same(slot)
                ));
            }
        }
        ok &= inserted && deleted && updated;
    }
    let inserted_ok = transition
        .records
        .inserted
        .iter()
        .all(|slot| free_edges.contains(slot) || record(newer, slot).is_some_and(attribute));
    let deleted_ok = transition
        .records
        .deleted
        .iter()
        .all(|slot| record(older, slot).is_some_and(attribute));
    let updated_ok = transition.records.updated.iter().all(|slot| {
        record(older, slot)
            .zip(record(newer, slot))
            .is_some_and(|(before, after)| {
                (attribute(before) && attribute(after)) || same_content(before, after)
            })
    });
    if tracing {
        trace(format_args!(
            "unchanged records inserted_ok={inserted_ok} deleted_ok={deleted_ok} updated_ok={updated_ok}"
        ));
        for slot in &transition.records.inserted {
            trace(format_args!(
                "unchanged inserted newer[{}]",
                describe(newer, slot)
            ));
        }
        for slot in &transition.records.deleted {
            trace(format_args!(
                "unchanged deleted older[{}]",
                describe(older, slot)
            ));
        }
        for slot in &transition.records.updated {
            trace(format_args!(
                "unchanged updated older[{}] newer[{}]",
                describe(older, slot),
                describe(newer, slot)
            ));
        }
    }
    let result = ok && inserted_ok && deleted_ok && updated_ok;
    trace(format_args!("unchanged result={result}"));
    result
}

/// The slots of the saved free edges that a transition inserts, with their
/// curves, vertices, and points. A saved free edge is an edge record with a
/// null coedge reference, so no loop, face, shell, or solid uses it. The stable
/// topology holds each one as a wire body, region, and shell on the edge's own
/// slot. Returns `None` when the inserted topology is not exactly such a set.
fn inserted_saved_free_edges<V: SlotVersions>(
    transition: &AsmHistoricalTransition,
    newer: &V,
    archive: &HistoricalRecordArchive,
) -> Option<BTreeSet<i64>> {
    let topology = &transition.topology;
    let edges = &topology.edges.inserted;
    if topology.bodies.inserted != *edges
        || topology.regions.inserted != *edges
        || topology.shells.inserted != *edges
    {
        return None;
    }
    let record = |slot: i64| {
        newer
            .revision_of(slot)
            .and_then(|revision| archive.get(&revision))
    };
    let mut vertices = BTreeSet::new();
    let mut curves = BTreeSet::new();
    for &slot in edges {
        let edge = record(slot)?;
        if !matches!(edge.head(), "edge" | "tedge")
            || !matches!(edge.chunk(EDGE_COEDGE), Some(Token::Ref(-1)))
        {
            return None;
        }
        vertices.extend([
            edge.ref_at(EDGE_START_VERTEX)?,
            edge.ref_at(EDGE_END_VERTEX)?,
        ]);
        curves.insert(edge.ref_at(EDGE_CURVE)?);
    }
    let mut points = BTreeSet::new();
    for &slot in &vertices {
        let vertex = record(slot)?;
        if !matches!(vertex.head(), "vertex" | "tvertex") {
            return None;
        }
        points.extend(vertex.chunks().filter_map(|token| match token {
            Token::Ref(reference) if *reference >= 0 => Some(*reference),
            _ => None,
        }));
    }
    let within =
        |inserted: &[i64], used: &BTreeSet<i64>| inserted.iter().all(|slot| used.contains(slot));
    (within(&topology.vertices.inserted, &vertices)
        && within(&topology.curves.inserted, &curves)
        && within(&topology.points.inserted, &points))
    .then(|| {
        edges
            .iter()
            .chain(&topology.vertices.inserted)
            .chain(&topology.curves.inserted)
            .chain(&topology.points.inserted)
            .copied()
            .collect()
    })
}

fn attribute(record: &Record) -> bool {
    record.name.ends_with("-attrib")
}

pub(crate) fn same_content(before: &Record, after: &Record) -> bool {
    if before.name != after.name {
        return false;
    }
    match (before.tokens.split_first(), after.tokens.split_first()) {
        (Some((Token::Ref(_), before)), Some((Token::Ref(_), after))) => before == after,
        _ => before.tokens == after.tokens,
    }
}

#[cfg(test)]
mod tests;
