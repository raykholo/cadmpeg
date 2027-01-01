// SPDX-License-Identifier: Apache-2.0
//! The selections of a design operation (§5.8).
//!
//! A face or edge an Onshape feature selects is a deterministic id that the
//! reader found in the feature's stored input state. It is a `Native` pick
//! named by that id, with the edge's stored sample as its witness. A body a
//! derived Boolean selects is a `Native` pick within the feature that made
//! it, named by its local id.

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{kinds, Construction, ConstructionInput, InputReference};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::{NameKind, NativeName, NativeNameValue};
use cadmpeg_ir::design::selection::{
    Anchor, Continuity, MemberOrder, Members, NativeOwner, OrderedSelection, PickTarget, Picked,
    Picks, PrincipalEntity, Propagation, RuleTerm, Selection, SelectionRule, Witness,
};
use cadmpeg_ir::scalar::FinitePoint3;
use cadmpeg_ir::scalar::UnitVector3;

use super::Context;
use crate::reader::derived::BooleanBody;
use crate::reader::design::Source;
use crate::reader::refusal::{Cause, Reading, Refusal};
use crate::reader::selection::{Entities, Profile};
use crate::reader::sketch::{External, Located, ModelVertex};
use crate::reader::topology::{EdgeSample, FaceSample, InputState};
use crate::reader::{features, query, rows};

pub(in crate::reader::design) type Mapping<T> = Result<T, &'static str>;

pub(super) fn selection<O: MemberOrder>(picks: Vec<Picked>) -> Mapping<Selection<O>> {
    Selection::named(Anchor::Input, picks).map_err(|_| "the selection is empty or repeats a pick")
}

pub(in crate::reader::design) fn support(
    source: &Source<'_>,
    key: &str,
) -> Mapping<Vec<ConstructionInput>> {
    let Some(owners) = source.dependencies.get(key) else {
        return Ok(Vec::new());
    };
    let mut feature_only = std::collections::BTreeSet::new();
    let mut inputs = Vec::new();
    for (selected, producer) in owners {
        let feature =
            cadmpeg_ir::design::ids::FeatureId::mint(crate::reader::id("feature", producer))
                .map_err(|_| "invalid support feature")?;
        if selected == producer {
            if feature_only.insert(feature.clone()) {
                inputs.push(ConstructionInput {
                    reference: Some(InputReference::Picks(selection(vec![Picked::new(
                        PickTarget::Feature(feature),
                    )])?)),
                    ..ConstructionInput::new()
                });
            }
        } else {
            inputs.push(ConstructionInput {
                reference: Some(InputReference::Picks(selection(vec![native(
                    selected,
                    Some(NativeOwner::Feature(feature)),
                )?])?)),
                ..ConstructionInput::new()
            });
        }
    }
    Ok(inputs)
}

pub(super) fn native(id: &str, within: Option<NativeOwner>) -> Mapping<Picked> {
    let mut picked = Picked::new(PickTarget::Native { within });
    picked.native = Some(NativeName {
        codec: cadmpeg_ir::codec_id!(crate::dialect::registry_ids::FORMAT),
        value: NativeNameValue::Text(NonBlankString::new(id).ok_or("a selected id is blank")?),
    });
    Ok(picked)
}

/// The stored body edge `sample`, named by its Onshape id.
pub(in crate::reader::design) fn body_edge(sample: &EdgeSample) -> Mapping<OrderedSelection> {
    let mut picked = native(&sample.edge, None)?;
    picked.witness = Some(witness(sample));
    selection(vec![picked])
}

/// The remark of a query list whose ids are not all read.
pub(super) const UNREADABLE: &str = "contains a query with no readable deterministic ids";

/// The explicit ids in the query list, in source order.
pub(super) fn ids<'a>(source: &'a Source<'_>, key: &'static str) -> Reading<Vec<&'a str>> {
    let mut ids = Vec::new();
    let mut partial = false;
    let refuse = |reason: String| Refusal::new(Cause::Parameter(key.to_owned()), reason);
    for query in rows(features::parameter(source.record, key)?, "queries").map_err(refuse)? {
        let producer = matches!(key, "booleanScope" | "scope")
            .then(|| crate::reader::sketch::created_by(query, "BODY"))
            .flatten();
        if let Some(producer) = producer {
            let (body, _) = source
                .dependencies
                .get(key)
                .and_then(|owners| owners.iter().find(|(_, owner)| **owner == producer))
                .ok_or("the created-by scope has no proven body")?;
            ids.push(body.as_str());
            continue;
        }
        if query::needs_deterministic_ids(query) {
            partial = true;
            continue;
        }
        for value in rows(query, "deterministicIds").map_err(refuse)? {
            ids.push(
                value
                    .as_str()
                    .ok_or_else(|| refuse("a selected id is not a string".into()))?,
            );
        }
    }
    if partial {
        source.usage.partial(key, UNREADABLE);
    } else {
        source.usage.account(&[key]);
    }
    Ok(ids)
}

/// The native references the query list states: its explicit ids, and for a
/// suppressed feature also the text of each query that stores no id.
pub(super) fn references<'a>(source: &'a Source<'_>, key: &'static str) -> Reading<Vec<&'a str>> {
    let mut references = ids(source, key)?;
    if source.suppressed == Some(true) {
        let mut seen: std::collections::BTreeSet<&str> = references.iter().copied().collect();
        for query in rows(features::parameter(source.record, key)?, "queries").unwrap_or_default() {
            let text = query
                .get("queryString")
                .and_then(serde_json::Value::as_str)
                .filter(|text| query::needs_deterministic_ids(query) && seen.insert(text));
            references.extend(text);
        }
    }
    Ok(references)
}

/// `ids` without their repeats. A query list that takes a set selects an
/// entity once however often its queries name it.
pub(super) fn distinct(mut ids: Vec<&str>) -> Vec<&str> {
    let mut seen = std::collections::BTreeSet::new();
    ids.retain(|id| seen.insert(*id));
    ids
}

/// The [`references`] of a query list that takes a set.
pub(super) fn set_references<'a>(
    source: &'a Source<'_>,
    key: &'static str,
) -> Reading<Vec<&'a str>> {
    references(source, key).map(distinct)
}

/// How a query list is read: with its repeats, or as a set.
type Listed = for<'a, 'b> fn(&'a Source<'b>, &'static str) -> Reading<Vec<&'a str>>;

#[derive(Clone, Copy)]
pub(super) enum WitnessKind {
    Edge,
    Face,
}

fn produced(source: &Source<'_>, key: &str, id: &str) -> Mapping<Picked> {
    native(id, source.producer(key, id).map(NativeOwner::Feature))
}

pub(super) fn witnessed_picks(
    source: &Source<'_>,
    key: &str,
    ids: &[&str],
    state: Option<&InputState>,
    kind: WitnessKind,
) -> Mapping<Vec<Picked>> {
    let edges = matches!(kind, WitnessKind::Edge)
        .then_some(())
        .and(state)
        .filter(|s| ids.len() > 1 && s.samples.len() > 1)
        .map(|s| {
            s.samples
                .iter()
                .map(|e| (e.edge.as_str(), e))
                .collect::<std::collections::HashMap<_, _>>()
        });
    let faces = matches!(kind, WitnessKind::Face)
        .then_some(())
        .and(state)
        .filter(|s| ids.len() > 1 && s.faces.len() > 1)
        .map(|s| {
            s.faces
                .iter()
                .map(|f| (f.face.as_str(), f))
                .collect::<std::collections::HashMap<_, _>>()
        });
    ids.iter()
        .map(|id| {
            let mut picked = produced(source, key, id)?;
            picked.witness = match (kind, state) {
                (WitnessKind::Edge, Some(s)) => edges
                    .as_ref()
                    .map_or_else(
                        || s.samples.iter().find(|e| e.edge == *id),
                        |m| m.get(id).copied(),
                    )
                    .map(witness),
                (WitnessKind::Face, Some(s)) => faces
                    .as_ref()
                    .map_or_else(
                        || s.faces.iter().find(|f| f.face == *id),
                        |m| m.get(id).copied(),
                    )
                    .and_then(face_witness),
                (_, None) => None,
            };
            Ok(picked)
        })
        .collect()
}

/// The start that edges under `startOffsetEntity` name.
pub(super) struct EdgeStart {
    pub(super) point: Construction<kinds::Point>,
    /// Another stored edge lies on a different plane than the one read.
    pub(super) other_planes: bool,
}

/// The start of an extrude set to edges of the input state: the plane through
/// the first stored edge normal to the extrude direction. `None` when no id
/// names an input edge.
pub(super) fn edge_start(
    source: &Source<'_>,
    profile: &'static str,
    context: &Context<'_, '_>,
) -> Reading<Option<EdgeStart>> {
    const KEY: &str = "startOffsetEntity";
    let Some(state) = context.state(source) else {
        return Ok(None);
    };
    let edge = |id: &str| state.samples.iter().find(|sample| sample.edge == id);
    let ids = ids(source, KEY)?;
    let samples: Vec<&EdgeSample> = ids.iter().filter_map(|id| edge(id)).collect();
    let (Some(&first), Some(&id)) = (samples.first(), ids.first()) else {
        return Ok(None);
    };
    let refuse = |reason: &str| Refusal::new(Cause::Parameter(KEY.to_owned()), reason);
    if samples.len() != ids.len() {
        return Err(refuse("the start names edges together with other entities"));
    }
    let normal = profile_normal(source, profile, context)
        .ok_or_else(|| refuse("an edge start needs the profile of one sketch plane"))?;
    let height = |point: [f64; 3]| dot(point, normal);
    let level = |sample: &EdgeSample| {
        let start = height(sample.start);
        (dot(sample.tangent, normal).abs() <= EDGE_PARALLEL
            && [sample.interior, sample.end]
                .into_iter()
                .all(|point| (height(point) - start).abs() <= EDGE_LEVEL_MM))
        .then_some(start)
    };
    // Three samples fix the plane of a line or a conic, not of another curve.
    if !context
        .topology
        .input_edge_is_analytic(source.ordinal, source.record, id)
    {
        return Err(refuse("the start edge is not a line, circle or ellipse"));
    }
    let start = level(first)
        .ok_or_else(|| refuse("the start edge does not lie on a plane parallel to the profile"))?;
    let other_planes = samples
        .iter()
        .any(|sample| level(sample).is_none_or(|other| (other - start).abs() > EDGE_LEVEL_MM));
    let picked = witnessed_picks(source, KEY, &[id], Some(&state), WitnessKind::Edge)?;
    source.usage.account(&[KEY]);
    Ok(Some(EdgeStart {
        point: Construction::new(
            vec![ConstructionInput::coincident(selection(picked)?)],
            None,
        ),
        other_planes,
    }))
}

/// How far the sampled points of one edge can differ in height, in millimetres.
const EDGE_LEVEL_MM: f64 = 1e-6;
/// How far a unit tangent can leave the profile plane.
const EDGE_PARALLEL: f64 = 1e-9;

fn dot(left: [f64; 3], right: [f64; 3]) -> f64 {
    left[0] * right[0] + left[1] * right[1] + left[2] * right[2]
}

/// The normal of the sketch that the profile query under `key` depends on.
fn profile_normal(source: &Source<'_>, key: &str, context: &Context<'_, '_>) -> Option<[f64; 3]> {
    let producers = source.dependencies.get(key)?;
    let sketches = context.topology.sketches.borrow();
    let mut normals = producers.values().filter_map(|producer| {
        let id = crate::reader::id("sketch", producer);
        sketches
            .iter()
            .find(|sketch| sketch.id.as_str() == id)
            .map(|sketch| sketch.frame.normal)
    });
    let first = normals.next()?;
    normals
        .all(|other| dot(first, other).abs() >= 1.0 - EDGE_PARALLEL)
        .then_some(first)
}

/// The construction-plane feature that the one query under `key` names.
fn datum(source: &Source<'_>, key: &str) -> Reading<Option<cadmpeg_ir::design::ids::FeatureId>> {
    let Some(native) = features::datum_plane(source.record, key)? else {
        return Ok(None);
    };
    if source
        .dependencies
        .get(key)
        .and_then(|producers| producers.get(&native))
        != Some(&native)
    {
        return Ok(None);
    }
    Ok(Some(
        cadmpeg_ir::design::ids::FeatureId::mint(crate::reader::id("feature", &native))
            .map_err(|_| "invalid datum plane feature")?,
    ))
}

/// The construction input of the default plane `name`.
pub(super) fn principal_plane_input(name: &str) -> Reading<ConstructionInput> {
    let entity = principal_entity(name).ok_or("the default plane name is unknown")?;
    Ok(ConstructionInput {
        reference: Some(InputReference::Picks(selection(vec![Picked::new(
            PickTarget::Principal {
                entity,
                container: None,
            },
        )])?)),
        ..ConstructionInput::new()
    })
}

fn principal_entity(name: &str) -> Option<PrincipalEntity> {
    match name {
        "Top" => Some(PrincipalEntity::XyPlane),
        "Front" => Some(PrincipalEntity::XzPlane),
        "Right" => Some(PrincipalEntity::YzPlane),
        _ => None,
    }
}

/// The construction-plane feature that the one query under `key` names or, where
/// `allow_principal` holds, the default plane.
fn plane_target(
    source: &Source<'_>,
    key: &str,
    allow_principal: bool,
) -> Reading<Option<PickTarget>> {
    if allow_principal {
        let name = features::datum_plane(source.record, key)?;
        if let Some(entity) = name.as_deref().and_then(principal_entity) {
            return Ok(Some(PickTarget::Principal {
                entity,
                container: None,
            }));
        }
    }
    Ok(datum(source, key)?.map(|feature| PickTarget::Datum {
        feature,
        part: None,
    }))
}

/// The plane coincident with `target`.
fn coincident_plane(target: PickTarget) -> Reading<Construction<kinds::Plane>> {
    Ok(Construction::new(
        vec![ConstructionInput::coincident(selection(vec![
            Picked::new(target),
        ])?)],
        None,
    ))
}

/// The point at the sketch vertex that the one query under `key` names. A
/// curve end without a point entity is the stored vertex id within its sketch.
pub(super) fn vertex_construction(
    source: &Source<'_>,
    key: &'static str,
    context: &Context<'_, '_>,
) -> Reading<Construction<kinds::Point>> {
    let vertex = features::sketch_vertex(source.record, key, &context.topology.sketches.borrow())?;
    stated_before(vertex.sketch.as_str(), context)?;
    let picked = match vertex.point {
        Some(point) if context.entities.contains_key(point.as_str()) => {
            Picked::new(PickTarget::SketchEntity(point))
        }
        _ => native(&vertex.native, Some(NativeOwner::Sketch(vertex.sketch)))?,
    };
    source.usage.account(&[key]);
    Ok(Construction::new(
        vec![ConstructionInput::coincident(selection(vec![picked])?)],
        None,
    ))
}

/// The construction plane, or where `allow_principal` holds the default plane, that the one
/// query under `key` names.
pub(super) fn plane_construction(
    source: &Source<'_>,
    key: &'static str,
    allow_principal: bool,
) -> Reading<Option<Construction<kinds::Plane>>> {
    let Some(target) = plane_target(source, key, allow_principal)? else {
        return Ok(None);
    };
    source.usage.account(&[key]);
    coincident_plane(target).map(Some)
}

/// The construction plane that the one query under `key` names, as a native reference.
pub(super) fn datum_native<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
) -> Reading<Option<Selection<O>>> {
    let Some(feature) = datum(source, key)? else {
        return Ok(None);
    };
    let id = features::datum_plane(source.record, key)?.ok_or("the datum bound has no plane")?;
    source.usage.account(&[key]);
    Ok(Some(selection(vec![native(
        &id,
        Some(NativeOwner::Feature(feature)),
    )?])?))
}

/// A selection of the ids under `key`; each id that names a face of `state`
/// with a plane or cylinder surface carries that surface's origin and
/// direction as its witness.
pub(super) fn selected_in<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
    state: Option<&InputState>,
) -> Reading<Selection<O>> {
    listed_in(source, key, state, references)
}

/// [`selected_in`] for a query list that takes a set.
pub(super) fn set_selected_in<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
    state: Option<&InputState>,
) -> Reading<Selection<O>> {
    listed_in(source, key, state, set_references)
}

fn listed_in<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
    state: Option<&InputState>,
    listed: Listed,
) -> Reading<Selection<O>> {
    if let Some(target) = plane_target(source, key, true)? {
        source.usage.account(&[key]);
        return Ok(selection(vec![Picked::new(target)])?);
    }
    let ids = listed(source, key)?;
    if ids.is_empty() {
        return Err(Refusal::new(
            Cause::Parameter(key.to_owned()),
            format!("{key} has no selected ids"),
        ));
    }
    Ok(selection(witnessed_picks(
        source,
        key,
        &ids,
        state,
        WitnessKind::Face,
    )?)?)
}

/// Whether every face that `key` selects is a plane in `state`.
pub(super) fn planar(
    source: &Source<'_>,
    key: &'static str,
    state: Option<&InputState>,
) -> Reading<bool> {
    let ids = ids(source, key)?;
    Ok(state.is_some_and(|state| {
        ids.iter().all(|id| {
            state
                .faces
                .iter()
                .any(|sample| sample.face == *id && sample.planar)
        })
    }))
}

fn face_witness(sample: &FaceSample) -> Option<Witness> {
    Some(Witness {
        point: Some(FinitePoint3::new(sample.origin.into())?),
        direction: Some(UnitVector3::new(sample.direction.into())?),
        ..Witness::default()
    })
}

#[derive(Clone, Copy)]
pub(in crate::reader::design) enum ModelRef<'a> {
    Edge(&'a EdgeSample),
    Vertex(&'a ModelVertex),
}

/// The pick of `external`, geometry outside the sketch that names it.
pub(in crate::reader::design) fn outside(external: &External) -> Mapping<OrderedSelection> {
    let principal = |entity| {
        selection(vec![Picked::new(PickTarget::Principal {
            entity,
            container: None,
        })])
    };
    let (id, maker, located) = match external {
        External::Origin(_) => return principal(PrincipalEntity::Origin),
        External::Plane(name) => {
            return principal(principal_entity(name).ok_or("the default plane name is unknown")?)
        }
        External::Topology {
            native,
            maker,
            witness,
        } => (native, maker, witness),
    };
    let mut picked = native(id, maker.clone().map(NativeOwner::Feature))?;
    picked.witness = match located {
        Located::Vertex(at) => FinitePoint3::new((*at).into()).map(|point| Witness {
            point: Some(point),
            ..Witness::default()
        }),
        Located::Edge(sample) => sample.as_deref().map(witness),
    };
    selection(vec![picked])
}

pub(in crate::reader::design) fn model_pick(
    target: ModelRef<'_>,
    maker: Option<&FeatureId>,
) -> Mapping<OrderedSelection> {
    let (id, witness) = match target {
        ModelRef::Edge(sample) => (sample.edge.as_str(), witness(sample)),
        ModelRef::Vertex(vertex) => (
            vertex.id.as_str(),
            Witness {
                point: FinitePoint3::new(vertex.at.into()),
                ..Witness::default()
            },
        ),
    };
    let mut picked = native(id, maker.cloned().map(NativeOwner::Feature))?;
    picked.witness = Some(witness);
    selection(vec![picked])
}

fn witness(sample: &EdgeSample) -> Witness {
    let point = |at: [f64; 3]| FinitePoint3::new(at.into());
    Witness {
        point: point(sample.interior),
        direction: UnitVector3::new(sample.tangent.into()),
        endpoints: point(sample.start)
            .zip(point(sample.end))
            .map(|(start, end)| [start, end]),
        ..Witness::default()
    }
}

fn propagation(tangent: bool) -> Propagation {
    if tangent {
        Propagation::Connected {
            continuity: Some(Continuity::G1),
            angle: None,
            gap: None,
        }
    } else {
        Propagation::Off
    }
}

/// The selection of a fillet that names `faces` beside its `edges`: each face
/// stands for the edges that bound it. `tangent` is `None` where the record
/// states no tangent propagation.
pub(super) fn face_blend<O: MemberOrder>(
    edges: Vec<Picked>,
    faces: Vec<Picked>,
    tangent: Option<bool>,
) -> Mapping<Selection<O>> {
    let bounding = SelectionRule::Of {
        kind: NameKind::Edge,
    };
    let terms = [(SelectionRule::Explicit, edges), (bounding, faces)]
        .into_iter()
        .filter(|(_, seeds)| !seeds.is_empty())
        .map(|(rule, seeds)| {
            Ok(RuleTerm {
                propagation: tangent.map(propagation),
                ..RuleTerm::new(rule, Members::new(seeds)?)
            })
        })
        .collect::<Mapping<_>>()?;
    Ok(Selection::new(
        Anchor::Input,
        Picks::Rule {
            terms,
            excluded: Vec::new(),
            resolved: None,
        },
    ))
}

pub(super) fn blend<O: MemberOrder>(
    seeds: Vec<Picked>,
    tangent: bool,
    excluded: Vec<Picked>,
) -> Mapping<Selection<O>> {
    Ok(Selection::new(
        Anchor::Input,
        Picks::Rule {
            terms: vec![RuleTerm {
                propagation: Some(propagation(tangent)),
                ..RuleTerm::new(SelectionRule::Explicit, Members::new(seeds)?)
            }],
            excluded: if excluded.is_empty() {
                Vec::new()
            } else {
                vec![RuleTerm {
                    propagation: Some(Propagation::Off),
                    ..RuleTerm::new(SelectionRule::Explicit, Members::new(excluded)?)
                }]
            },
            resolved: None,
        },
    ))
}

pub(super) fn face_profile(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<OrderedSelection> {
    Ok(selection(face_picks(
        source,
        &ids(source, "entities")?,
        context,
    )?)?)
}

/// The regions of `profile`, then the body faces `faces`.
pub(super) fn mixed_profile(
    source: &Source<'_>,
    profile: &Profile,
    faces: &[String],
    context: &Context<'_, '_>,
) -> Reading<OrderedSelection> {
    let faces: Vec<&str> = faces.iter().map(String::as_str).collect();
    let mut picks = profile_picks(profile, context)?;
    picks.extend(face_picks(source, &faces, context)?);
    Ok(selection(picks)?)
}

fn face_picks(
    source: &Source<'_>,
    ids: &[&str],
    context: &Context<'_, '_>,
) -> Reading<Vec<Picked>> {
    let state = features::load(context.topology, source.ordinal, source.record)?;
    let mut picks = Vec::new();
    for &id in ids {
        let frame = state.profile_face_frame(id)?;
        let origin = crate::reader::topology::vector(&frame["origin"], 1.0)?;
        let normal = crate::reader::topology::vector(&frame["normal"], 1.0)?;
        let mut picked = native(
            id,
            source.producer("entities", id).map(NativeOwner::Feature),
        )?;
        picked.witness = Some(Witness {
            point: FinitePoint3::new(origin.into()),
            direction: UnitVector3::new(normal.into()),
            ..Witness::default()
        });
        picks.push(picked);
    }
    Ok(picks)
}

pub(super) fn selected<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
) -> Reading<Selection<O>> {
    listed_ids(source, key, references)
}

/// [`selected`] for a query list that takes a set.
pub(super) fn set_selected<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
) -> Reading<Selection<O>> {
    listed_ids(source, key, set_references)
}

fn listed_ids<O: MemberOrder>(
    source: &Source<'_>,
    key: &'static str,
    listed: Listed,
) -> Reading<Selection<O>> {
    let ids = listed(source, key)?;
    if ids.is_empty() {
        return Err(Refusal::new(
            Cause::Parameter(key.to_owned()),
            format!("{key} has no selected ids"),
        ));
    }
    Ok(native_ids(&ids, Some((source, key)))?)
}

pub(in crate::reader::design) fn native_ids<O: MemberOrder>(
    ids: &[&str],
    owner: Option<(&Source<'_>, &str)>,
) -> Mapping<Selection<O>> {
    selection(
        ids.iter()
            .map(|id| match owner {
                Some((source, key)) => produced(source, key, id),
                None => native(id, None),
            })
            .collect::<Mapping<_>>()?,
    )
}

pub(super) fn bodies<O: MemberOrder>(values: &[BooleanBody<'_>]) -> Mapping<Selection<O>> {
    selection(
        values
            .iter()
            .map(|body| {
                let feature = cadmpeg_ir::design::ids::FeatureId::mint(&body.producer)
                    .map_err(|_| "a selected body has an invalid producer identity")?;
                native(body.native, Some(NativeOwner::Feature(feature)))
            })
            .collect::<Mapping<_>>()?,
    )
}

pub(super) fn profile(profile: &Profile, context: &Context<'_, '_>) -> Mapping<OrderedSelection> {
    selection(profile_picks(profile, context)?)
}

fn profile_picks(profile: &Profile, context: &Context<'_, '_>) -> Mapping<Vec<Picked>> {
    let (sketch, picks) = match profile {
        Profile::Sketch(sketch) => (
            sketch,
            vec![Picked::new(PickTarget::Sketch(sketch.clone()))],
        ),
        Profile::Entities(Entities { sketch, entities }) => (
            sketch,
            entities
                .iter()
                .map(|entity| {
                    context
                        .entities
                        .contains_key(entity.as_str())
                        .then(|| Picked::new(PickTarget::SketchEntity(entity.clone())))
                        .ok_or("a profile entity is not stated in the design")
                })
                .collect::<Mapping<_>>()?,
        ),
        Profile::Regions {
            sketch, regions, ..
        } => {
            let arrangement = context.arrangements.get(context.curves, sketch)?;
            let picks = regions
                .iter()
                .map(|region| {
                    let region = arrangement.region(&region.outer, &region.holes)?;
                    if region
                        .outer
                        .iter()
                        .chain(region.holes.iter().flatten())
                        .any(|usage| !context.entities.contains_key(usage.entity.as_str()))
                    {
                        return Err("a region boundary entity is not stated in the design");
                    }
                    Ok(Picked::new(PickTarget::SketchRegion {
                        sketch: sketch.clone(),
                        region,
                    }))
                })
                .collect::<Mapping<_>>()?;
            (sketch, picks)
        }
        Profile::Several(parts) => {
            let mut picks = Vec::new();
            for part in parts {
                picks.extend(profile_picks(part, context)?);
            }
            return Ok(picks);
        }
    };
    stated_before(sketch.as_str(), context)?;
    Ok(picks)
}

pub(super) fn path(path: &Entities, context: &Context<'_, '_>) -> Mapping<OrderedSelection> {
    stated_before(path.sketch.as_str(), context)?;
    selection(
        path.entities
            .iter()
            .map(|curve| {
                let owner = context
                    .entities
                    .get(curve.as_str())
                    .ok_or("a path curve is not stated in the design")?;
                stated_before(owner, context)?;
                Ok(Picked::new(PickTarget::SketchEntity(curve.clone())))
            })
            .collect::<Mapping<_>>()?,
    )
}

/// Whether the design states the sketch `sketch` earlier in the timeline.
pub(super) fn stated_before(sketch: &str, context: &Context<'_, '_>) -> Mapping<()> {
    if !context.sketches.contains(sketch) {
        return Err("the profile sketch is not stated in the design");
    }
    if !context.preceding.contains(sketch) {
        return Err("the profile sketch does not precede the feature in the timeline");
    }
    Ok(())
}
