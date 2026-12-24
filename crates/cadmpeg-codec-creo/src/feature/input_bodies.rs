// SPDX-License-Identifier: Apache-2.0
//! The body that enters each feature.
//!
//! The `topology_increment` record of an `AllFeatur` row starts with the array
//! `h_body_geom`: the bodies of the model before the feature. The label of the
//! array stands once in a stream and names its class. Rows omit the label. An
//! entry holds `body_id`, `first_geom_id`, and `first_hybrid_body_id`.

use std::collections::BTreeMap;

use cadmpeg_core::bytes::find_iter;

use crate::psb;

use super::contours::array_header;
use super::edge_refs::{skip, skip_reference};
use super::rows::{FeatureRow, AFFECTED_BODIES};

/// The one body before a feature.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FeatureInputBody {
    /// The feature that the body enters.
    pub(crate) feature_id: u32,
    /// The first geometry of the body, or `None` for a body without geometry.
    pub(crate) first_geometry: Option<u32>,
}

const LABEL: &[u8] = b"\xe0\x00h_body_geom\0";
const BODY_LABEL: &[u8] = b"\xe0\x01body_id\0";
const GEOMETRY_LABEL: &[u8] = b"\xe0\x01first_geom_id\0";
const NULL_ID: u8 = 0xf6;

/// The `f7 <class>` bytes of the array whose label starts at `label`, where
/// the labels of its first entry are the known ones.
fn labelled_class(stream: &[u8], label: usize) -> Option<&[u8]> {
    let mut array = label + LABEL.len();
    if matches!(stream.get(array), Some(0xf1..=0xf3)) {
        array += 1;
    }
    let (_, class, entry) = array_header(stream, array)?;
    let body = skip(stream, entry, BODY_LABEL)?;
    skip(stream, skip(stream, body, AFFECTED_BODIES)?, GEOMETRY_LABEL).map(|_| class)
}

/// The class that every labelled array of `stream` states.
fn stream_class(stream: &[u8]) -> Option<&[u8]> {
    let mut classes = find_iter(stream, LABEL).map(|label| labelled_class(stream, label));
    let class = classes.next()??;
    classes.all(|other| other == Some(class)).then_some(class)
}

/// The first geometry of the one body of an array of `count` entries, which
/// start at `entry`. The only body identifier read is the one that
/// `sld_bodies_affected` holds, and the body has no hybrid body.
fn sole_body(body: &[u8], count: u32, entry: usize) -> Option<Option<u32>> {
    (count == 1).then_some(())?;
    let geometry = skip(body, skip_reference(body, entry), AFFECTED_BODIES)?;
    let (first, hybrid) = if body.get(geometry) == Some(&NULL_ID) {
        (None, geometry + 1)
    } else {
        let (id, next) = psb::reference_id(body, geometry).ok()?;
        (Some(id), next)
    };
    (body.get(hybrid) == Some(&NULL_ID)).then_some(first)
}

/// The body that every array of class `class` in a row states.
fn row_body(row: &FeatureRow, class: &[u8]) -> Option<FeatureInputBody> {
    let body: &[u8] = &row.body;
    let mut bodies = find_iter(body, &[psb::token::ARRAY_OPEN])
        .filter_map(|at| array_header(body, at))
        .filter(|(_, stated, _)| *stated == class)
        .map(|(count, _, entry)| sole_body(body, count, entry));
    let first_geometry = bodies.next()??;
    bodies
        .all(|other| other == Some(first_geometry))
        .then_some(FeatureInputBody {
            feature_id: row.feature_id,
            first_geometry,
        })
}

/// The body before the feature of each of `rows`, where the row states one
/// body and no other. `streams` holds the offset and the bytes of each
/// `AllFeatur` section.
pub(crate) fn input_bodies<'a>(
    streams: impl IntoIterator<Item = (usize, &'a [u8])>,
    rows: &[FeatureRow],
) -> Vec<FeatureInputBody> {
    let classes = streams
        .into_iter()
        .filter_map(|(offset, stream)| Some((offset, stream_class(stream)?)))
        .collect::<BTreeMap<_, _>>();
    rows.iter()
        .filter_map(|row| row_body(row, classes.get(&row.stream_offset)?))
        .collect()
}

/// The one record of the body before `feature_id`.
pub(crate) fn sole_input_body(
    bodies: &[FeatureInputBody],
    feature_id: u32,
) -> Option<&FeatureInputBody> {
    let mut owned = bodies.iter().filter(|body| body.feature_id == feature_id);
    let body = owned.next()?;
    owned.next().is_none().then_some(body)
}

#[cfg(test)]
mod tests;
