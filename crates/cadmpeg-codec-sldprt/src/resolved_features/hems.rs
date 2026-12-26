// SPDX-License-Identifier: Apache-2.0
//! The sheet-metal Hem (`moHem_c`) as its object stream states it: the bend
//! that folds it, the radius and the angle of that fold, and the edge it
//! folds at (`docs/formats/sldprt.md` §2, sheet metal).

use std::collections::HashSet;
use std::ops::Range;

use cadmpeg_core::decode::View;

use super::component_paths::is_profile_feature_object;
use super::lane_objects::{declared, from_object};
use super::profiles::ExactProfiles;
use super::selections::{compact_component_reference_list, COMPACT_EDGE_VECTOR_MARKER};
use super::sheet_classes::{BEND_CLASS, HEM_CLASS};
use super::terminations::compact_surface_selection_value;
use crate::records::{Feature, FeatureHistory, FeatureInputLane};

const CHAIN_CLASS: &str = "moHemEdgeChain_c";
const ELEMENT_CLASS: &str = "moHemEdgeChainElement_c";
/// The bend's scalar that holds its inner radius.
const RADIUS_NAME: &str = "D1";
/// The bend's scalar that holds its angle.
const ANGLE_NAME: &str = "D4";
/// The bytes from the u32 count of an edge reference to its marker.
const COUNT_BEFORE_MARKER: usize = 12;
/// The faces beside an edge.
const FACES_BESIDE: usize = 2;
/// The bytes of a producer identifier and of a time stamp in a type signature.
const PRODUCER_AT: usize = 4;
const STAMP_AT: usize = 8;

/// A face by the feature that made it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct MadeFace {
    /// The object identifier of the feature that made the face.
    pub(crate) producer: u32,
    /// The time stamp of that feature.
    pub(crate) stamp: u32,
    /// The identifier of the face within the feature.
    pub(crate) local: u32,
}

/// An edge that a hem folds at.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Edge {
    /// The faces read from a compact component reference.
    pub(crate) faces: Option<[MadeFace; FACES_BESIDE]>,
    /// The text of a compact component reference.
    pub(crate) path: String,
    /// The identity lists read by the archive walk.
    pub(crate) hops: Option<Vec<Vec<u32>>>,
}

/// The bend that folds a hem.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Fold {
    /// The history record of the bend.
    pub(crate) bend: String,
    /// The object identifier of the bend.
    pub(crate) source: u32,
    /// The inner radius in metres.
    pub(crate) radius: f64,
    /// The angle in radians.
    pub(crate) angle: f64,
}

/// What the object stream states of one hem.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Hem {
    /// The history record of the hem.
    pub(crate) feature: String,
    pub(crate) fold: Option<Fold>,
    pub(crate) edges: Option<Vec<Edge>>,
}

/// The hems of `histories`, with what the lanes of `lanes` that hold the
/// object state alike.
pub(crate) fn read(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
    exact: &ExactProfiles,
) -> Vec<Hem> {
    let mut hems = Vec::new();
    for history in histories {
        let by_source = history.features_by_source();
        for feature in history
            .features
            .iter()
            .filter(|feature| feature.input_class.as_deref() == Some(HEM_CLASS))
        {
            let mut stated: Option<(Option<Fold>, Option<Vec<Edge>>)> = None;
            for lane in lanes {
                let Some((start, after)) = feature
                    .source_value()
                    .and_then(|source| from_object(lane, source))
                else {
                    continue;
                };
                let children = after
                    .iter()
                    .take_while(|&&(_, id)| {
                        by_source
                            .get(&id)
                            .copied()
                            .flatten()
                            .is_some_and(is_profile_feature_object)
                    })
                    .count();
                let bend = after.get(children).and_then(|&(_, id)| {
                    let bend = by_source.get(&id).copied().flatten()?;
                    Some((id, bend))
                });
                let end = after
                    .get(children + 1)
                    .map_or(lane.native_payload.len(), |&(offset, _)| offset);
                let fold = bend.and_then(|(source, bend)| fold(lane, source, bend));
                let edges = edges(lane, start..end, exact);
                match &mut stated {
                    None => stated = Some((fold, edges)),
                    Some(first) => {
                        if first.0 != fold {
                            first.0 = None;
                        }
                        if first.1 != edges {
                            first.1 = None;
                        }
                    }
                }
            }
            let (fold, edges) = stated.unwrap_or_default();
            hems.push(Hem {
                feature: feature.id.clone(),
                fold,
                edges,
            });
        }
    }
    hems
}

/// The fold that `bend`, the object `source`, states. A record of a class
/// other than a bend's states none.
fn fold(lane: &FeatureInputLane, source: u32, bend: &Feature) -> Option<Fold> {
    if bend
        .input_class
        .as_deref()
        .is_some_and(|class| class != BEND_CLASS)
    {
        return None;
    }
    Some(Fold {
        bend: bend.id.clone(),
        source,
        radius: first_scalar(lane, bend, RADIUS_NAME)?,
        angle: first_scalar(lane, bend, ANGLE_NAME)?,
    })
}

/// The value of the first scalar named `name`, in stream order, that `lane`
/// holds for `bend`. The bend stands inside the hem, before the hem's own
/// dimensions, so later scalars of that name are the hem's.
fn first_scalar(lane: &FeatureInputLane, bend: &Feature, name: &str) -> Option<f64> {
    let named = lane
        .names
        .iter()
        .filter(|entry| entry.value == name)
        .map(|entry| entry.id.as_str())
        .collect::<HashSet<_>>();
    let first = lane
        .scalars
        .iter()
        .filter(|scalar| scalar.feature_ref.as_deref() == Some(bend.id.as_str()))
        .filter(|scalar| named.contains(scalar.name.as_str()))
        .min_by_key(|scalar| scalar.offset)?;
    Some(first.value?.get())
}

fn edges(
    lane: &FeatureInputLane,
    window: Range<usize>,
    exact: &ExactProfiles,
) -> Option<Vec<Edge>> {
    let chains = exact
        .hem_chains(&lane.id)
        .iter()
        .filter(|chain| window.contains(&chain.start) && chain.end <= window.end)
        .collect::<Vec<_>>();
    let chain = match chains.as_slice() {
        [] => return edge(lane, window).map(|edge| vec![edge]),
        [only] => only,
        _ => return None,
    };
    if chain.edges.is_empty() {
        return None;
    }
    chain
        .edges
        .iter()
        .map(|edge| {
            let hops = edge.as_ref()?;
            Some(Edge {
                faces: None,
                path: String::new(),
                hops: Some(hops.clone()),
            })
        })
        .collect()
}

/// The edge that the one element of the edge chain in `window` names.
fn edge(lane: &FeatureInputLane, window: Range<usize>) -> Option<Edge> {
    let payload = &lane.native_payload;
    let chain = declared(lane, window.clone(), CHAIN_CLASS)?;
    let element = declared(lane, window.clone(), ELEMENT_CLASS)?;
    if element < chain || View::u16_le_at(payload, chain)? != 1 {
        return None;
    }
    let marker = element
        + memchr::memmem::find(
            payload.get(element..window.end)?,
            &COMPACT_EDGE_VECTOR_MARKER,
        )?;
    let references = compact_component_reference_list(payload, marker, false)?;
    let count = View::u32_le_at(payload, marker.checked_sub(COUNT_BEFORE_MARKER)?)?;
    if u32::try_from(references.len()) != Ok(count) {
        return None;
    }
    let hops = references
        .iter()
        .map(|reference| match reference.as_slice() {
            [hop] => Some(hop.clone()),
            _ => None,
        })
        .collect::<Option<Vec<_>>>()?;
    let face = |index: usize| {
        let hop = hops.get(index)?;
        let signature = hop.type_signature.as_ref();
        Some(MadeFace {
            producer: View::u32_le_at(signature, PRODUCER_AT)?,
            stamp: View::u32_le_at(signature, STAMP_AT)?,
            local: hop.local_id?,
        })
    };
    Some(Edge {
        faces: Some([face(0)?, face(1)?]),
        path: compact_surface_selection_value(&hops),
        hops: None,
    })
}

#[cfg(test)]
mod tests;
