// SPDX-License-Identifier: Apache-2.0
//! The edges a round or chamfer was given.
//!
//! The `SpecTopolRefs` record of an `AllFeatur` row can hold the array
//! `edge_refs`: the edges that the feature refers to. The row that carries the
//! label of the array names its class. Other rows omit the label.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::bytes::find_iter;
use cadmpeg_core::decode::bounded_len;

use crate::psb;

use super::contours::{array_header, reference_end};
use super::rows::{FeatureRow, AFFECTED_BODIES};
use super::schema::SchemaClass;

/// The edges one feature refers to, in stored order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FeatureEdgeRefs {
    /// Owning feature identifier.
    pub(crate) feature_id: u32,
    /// The stored edge identifiers.
    pub(crate) edges: Vec<u32>,
}

const LABEL: &[u8] = b"\xe0\x00edge_refs\0";

/// The value after the identifier in each entry.
const ENTRY_VALUE: u8 = 1;

/// The offset after an `f7 <reference>` at `offset`, or `offset` where none
/// stands there.
pub(super) fn skip_reference(body: &[u8], offset: usize) -> usize {
    reference_end(body, offset).unwrap_or(offset)
}

/// The offset after `bytes`, where they stand at `offset`.
pub(super) fn skip(body: &[u8], offset: usize, bytes: &[u8]) -> Option<usize> {
    body.get(offset..)?
        .starts_with(bytes)
        .then_some(offset + bytes.len())
}

/// The `f7 <class>` bytes of the array whose label starts at `label`.
fn labelled_class(body: &[u8], label: usize) -> Option<&[u8]> {
    let mut array = label + LABEL.len();
    if matches!(body.get(array), Some(0xf1..=0xf3)) {
        array += 1;
    }
    array_header(body, array).map(|(_, class, _)| class)
}

/// The class of the array in each stream. `None` where a labelled array states
/// no class or two of them state different classes.
fn classes(rows: &[&FeatureRow]) -> BTreeMap<usize, Option<Vec<u8>>> {
    let mut classes = BTreeMap::new();
    for row in rows {
        for label in find_iter(&row.body, LABEL) {
            let class = labelled_class(&row.body, label).map(<[u8]>::to_vec);
            let agreed = classes
                .entry(row.stream_offset)
                .or_insert_with(|| class.clone());
            if *agreed != class {
                *agreed = None;
            }
        }
    }
    classes
}

/// The count of the array of a `SpecTopolRefs` record, and the offset of its
/// entries. The record follows the affected bodies at `bodies` and their flags.
fn array(body: &[u8], bodies: usize, class: &[u8]) -> Option<(u32, usize)> {
    let flags = skip(body, bodies, AFFECTED_BODIES)?;
    let field = skip(body, flags, b"\0")?;
    let record = skip(body, skip_reference(body, field), b"\xe3")?;
    let member = skip(body, skip_reference(body, record), b"\xe3")?;
    let header = match skip(body, member, LABEL) {
        Some(value) if matches!(body.get(value), Some(0xf1..=0xf3)) => value + 1,
        Some(value) => value,
        // The class can stand before the array to name the field.
        None => skip(body, member, class).unwrap_or(member),
    };
    let (count, stated, entries) = array_header(body, header)?;
    (stated == class).then_some((count, entries))
}

/// The edges of the array whose `count` entries start at `cursor`.
fn entries(body: &[u8], class: &[u8], count: u32, cursor: usize) -> Option<Vec<u32>> {
    bounded_len(u64::from(count), 2, body.len().checked_sub(cursor)?)?;
    let mut cursor = reference_end(body, cursor)?;
    let mut edges = Vec::new();
    for index in 0..count {
        if index == 1 {
            cursor = skip(body, skip(body, cursor, b"\xf1")?, class)?;
        }
        if index > 0 {
            cursor = skip(body, cursor, b"\xe2")?;
        }
        let (edge, next) = psb::reference_id(body, cursor).ok()?;
        cursor = skip(body, next, &[ENTRY_VALUE])?;
        edges.push(edge);
    }
    if count > 1 {
        cursor = reference_end(body, skip(body, cursor, b"\xf3")?)?;
    }
    let distinct = edges.iter().collect::<BTreeSet<_>>().len() == edges.len();
    let closed = matches!(body.get(cursor), Some(&(0xe1 | psb::token::COMPOUND_CLOSE)));
    (!edges.is_empty() && distinct && closed).then_some(edges)
}

/// The `edge_refs` array of every round and chamfer row where it reads
/// completely.
///
/// `rows` holds all rows of the `AllFeatur` streams, listed or not. A row of any
/// feature can carry the label.
pub(crate) fn edge_refs<'a>(
    rows: impl IntoIterator<Item = &'a FeatureRow>,
) -> Vec<FeatureEdgeRefs> {
    let mut rows = rows.into_iter().collect::<Vec<_>>();
    rows.sort_by_key(|row| row.offset);
    let classes = classes(&rows);
    rows.into_iter()
        .filter(|row| {
            matches!(
                row.root_schema_class,
                Some(SchemaClass::Round | SchemaClass::Chamfer)
            )
        })
        .filter_map(|row| {
            let body: &[u8] = &row.body;
            let class = classes.get(&row.stream_offset)?.as_deref()?;
            let mut arrays =
                find_iter(body, AFFECTED_BODIES).filter_map(|bodies| array(body, bodies, class));
            let (count, start) = arrays.next()?;
            arrays.next().is_none().then_some(())?;
            Some(FeatureEdgeRefs {
                feature_id: row.feature_id,
                edges: entries(body, class, count, start)?,
            })
        })
        .collect()
}

/// The edges `feature_id` was given, where one row of it lists them.
pub(crate) fn sole_edge_refs(lists: &[FeatureEdgeRefs], feature_id: u32) -> Option<&[u32]> {
    let mut owned = lists.iter().filter(|list| list.feature_id == feature_id);
    let list = owned.next()?;
    owned.next().is_none().then_some(list.edges.as_slice())
}

#[cfg(test)]
mod tests;
