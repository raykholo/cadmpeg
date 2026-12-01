// SPDX-License-Identifier: Apache-2.0
//! Retain body changes after the last feature with a bound result.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::decode::{work_units, WorkBudget};
use cadmpeg_core::CodecError;
use cadmpeg_ir::document::Model;
use cadmpeg_ir::features::evaluation::FeatureEvaluation;
use cadmpeg_ir::features::selections::DistinctMembers;
use cadmpeg_ir::features::{
    Feature, FeatureContent, FeatureDefinition, FeatureId, FeatureOperation,
};
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::report::loss::LossNote;

use super::history_states::PlacedState;
use crate::history_records::{AsmDeltaState, AsmHistory};
use crate::loss::F3dLossCode;

// resource-cap: MAX_HISTORY_TAIL_WORK = 4
const MAX_HISTORY_TAIL_WORK: usize = 1 << 21;

#[derive(Debug)]
pub(crate) struct BodyHistoryTail {
    body: BodyId,
    previous: FeatureId,
    native: String,
    state: Option<i64>,
    start: TailStart,
    bounded: bool,
    produced: bool,
}

#[derive(Debug)]
enum TailStart {
    Unread,
    Known(i64),
    Repeated(i64),
}

/// Bodies whose changes after the last feature are retained or not checked.
#[derive(Debug, Default)]
pub(crate) struct BodyHistoryTails {
    pub(crate) tails: Vec<BodyHistoryTail>,
    /// Bodies no decoded history holds, with the last feature that outputs each.
    pub(crate) unread: Vec<(BodyId, FeatureId)>,
}

pub(crate) fn collect(
    features: &[Feature],
    histories: &[AsmHistory],
    results: &[cadmpeg_ir::features::evaluation::FeatureResultTopology],
    placements: &[Option<PlacedState>],
    primary_brep: Option<&str>,
) -> BodyHistoryTails {
    let mut latest = BTreeMap::<&BodyId, (usize, &Feature)>::new();
    for (index, feature) in features
        .iter()
        .enumerate()
        .filter(|(_, feature)| feature.suppressed != Some(true))
    {
        for body in feature.evaluation.outputs() {
            if latest
                .get(body)
                .is_none_or(|(_, previous)| previous.ordinal < feature.ordinal)
            {
                latest.insert(body, (index, feature));
            }
        }
    }
    let mut tails = Vec::new();
    let mut unread = Vec::new();
    let mut state_maps = HashMap::new();
    let mut touch_cache = HashMap::new();
    for (body, (feature_index, feature)) in latest {
        let Some(history_id) = super::history_bodies::output_history(
            std::iter::once(body.as_str()),
            histories,
            primary_brep,
        ) else {
            unread.push((body.clone(), feature.id.clone()));
            continue;
        };
        let Some((history_index, history)) = histories
            .iter()
            .enumerate()
            .find(|(_, history)| history.id == history_id)
        else {
            unread.push((body.clone(), feature.id.clone()));
            continue;
        };
        let unproved = |native: String, start, state, bounded| BodyHistoryTail {
            body: body.clone(),
            previous: feature.id.clone(),
            native,
            state,
            start,
            bounded,
            produced: false,
        };
        let Some(head) = history
            .states_oldest_first()
            .and_then(|order| order.last().copied())
        else {
            tails.push(unproved(history.id.clone(), TailStart::Unread, None, false));
            continue;
        };
        let head = &history.states()[head];
        let Some(placement) = placements
            .get(feature_index)
            .and_then(Option::as_ref)
            .filter(|p| p.history == history_index)
        else {
            tails.push(unproved(
                head.id.clone(),
                TailStart::Unread,
                Some(head.state_id),
                false,
            ));
            continue;
        };
        let current = placement.state_id;
        let states = state_maps
            .entry(history_index)
            .or_insert_with(|| super::history_states::history_state_index(history));
        if matches!(states.get(&current), Some(None)) {
            tails.push(unproved(
                head.id.clone(),
                TailStart::Repeated(current),
                Some(head.state_id),
                false,
            ));
            continue;
        }
        if current == head.state_id {
            continue;
        }
        let Some(slot) = super::body_closures::stable_ref(body.as_str()) else {
            tails.push(unproved(
                head.id.clone(),
                TailStart::Known(current),
                Some(head.state_id),
                false,
            ));
            continue;
        };
        let work = WorkBudget::new(MAX_HISTORY_TAIL_WORK);
        if changed_after_with_cache(
            history,
            histories,
            states,
            (current, head.state_id),
            slot,
            &work,
            &mut touch_cache,
        ) {
            let slot_text = slot.to_string();
            let produced_output = features.iter().enumerate().any(|(index, producer)| {
                producer.suppressed != Some(true)
                    && producer.evaluation.outputs().contains(body)
                    && placements
                        .get(index)
                        .and_then(Option::as_ref)
                        .is_some_and(|placed| {
                            placed.history == history_index
                                && states.get(&placed.state_id).copied().flatten().is_some_and(
                                    |state| same_body(history, state, head, slot, &work),
                                )
                        })
            });
            let produced = produced_output
                || results.iter().any(|result| {
                    if !work.charge_by(work_units(features.len()))
                        || !work.charge_by(work_units(history.states().len()))
                    {
                        return false;
                    }
                    let Some((index, producer)) =
                        features.iter().enumerate().find(|(_, candidate)| {
                            candidate.id == result.output_of && candidate.suppressed != Some(true)
                        })
                    else {
                        return false;
                    };
                    if !placements
                        .get(index)
                        .and_then(Option::as_ref)
                        .is_some_and(|placed| placed.history == history_index)
                        || !result
                            .bodies()
                            .iter()
                            .any(|member| member.as_str() == slot_text)
                    {
                        return false;
                    }
                    history.states().iter().any(|state| {
                        result.id
                            == crate::ids::history_result_state_id(&producer.id, state.state_id)
                            && states.get(&state.state_id).is_some_and(Option::is_some)
                            && (state.state_id == head.state_id
                                || same_body(history, state, head, slot, &work)
                                || !changed_after_with_cache(
                                    history,
                                    histories,
                                    states,
                                    (state.state_id, head.state_id),
                                    slot,
                                    &work,
                                    &mut touch_cache,
                                ))
                    })
                });
            let mut tail = unproved(
                head.id.clone(),
                TailStart::Known(current),
                Some(head.state_id),
                work.exhausted(),
            );
            tail.produced = produced;
            // A final state that a projected feature produces proves nothing
            // about the states before it: another body's feature can change
            // this body between two of its own features.
            if produced {
                if let Some((start, end, previous)) = interior_gap(
                    (features, placements),
                    (history_index, history, histories),
                    states,
                    (body, slot, &work),
                    &mut touch_cache,
                ) {
                    tail.produced = false;
                    tail.start = TailStart::Known(start);
                    tail.state = Some(end);
                    tail.previous = previous;
                }
            }
            tails.push(tail);
        }
    }
    BodyHistoryTails { tails, unread }
}

/// The first interval between two states of `body`, each placed by a
/// projected feature that outputs the body, that changes the body and that no
/// such feature places. Returns the start state, the last state of the
/// interval, and the feature that places the start state.
fn interior_gap(
    (features, placements): (&[Feature], &[Option<PlacedState>]),
    (history_index, history, histories): (usize, &AsmHistory, &[AsmHistory]),
    states: &HashMap<i64, Option<&AsmDeltaState>>,
    (body, slot, work): (&BodyId, i64, &WorkBudget),
    touch_cache: &mut HashMap<(*const AsmDeltaState, bool), CachedStateTouch>,
) -> Option<(i64, i64, FeatureId)> {
    let placed = features
        .iter()
        .enumerate()
        .filter(|(_, feature)| {
            feature.suppressed != Some(true) && feature.evaluation.outputs().contains(body)
        })
        .filter_map(|(index, feature)| {
            let placement = placements.get(index)?.as_ref()?;
            (placement.history == history_index).then_some((placement.state_id, &feature.id))
        })
        .collect::<BTreeMap<_, _>>();
    let previous_of = |state: i64| {
        states
            .get(&state)
            .copied()
            .flatten()
            .and_then(|state| state.transition.as_ref())
            .and_then(|transition| transition.previous_state_id)
    };
    for &state in placed.keys() {
        let Some(previous) = previous_of(state) else {
            continue;
        };
        let mut anchor = previous;
        let mut hops = 0;
        while !placed.contains_key(&anchor) {
            hops += 1;
            match previous_of(anchor) {
                Some(older) if hops <= states.len() => anchor = older,
                _ => break,
            }
        }
        if anchor == previous || !placed.contains_key(&anchor) {
            continue;
        }
        if changed_after_with_cache(
            history,
            histories,
            states,
            (anchor, previous),
            slot,
            work,
            touch_cache,
        ) {
            return Some((anchor, previous, (*placed.get(&anchor)?).clone()));
        }
    }
    None
}

fn same_body(
    history: &AsmHistory,
    before: &AsmDeltaState,
    after: &AsmDeltaState,
    body: i64,
    work: &WorkBudget,
) -> bool {
    let Some(archive) = history.cached_record_archive() else {
        return false;
    };
    let Some((left, right)) = history.topology(before).zip(history.topology(after)) else {
        return false;
    };
    if !work.charge_by(work_units(history.states().len()))
        || !work.charge_by(work_units(left.slots().len()))
        || !work.charge_by(work_units(right.slots().len()))
    {
        return false;
    }
    let closure = |topology| {
        let mut members = BTreeSet::new();
        super::body_closures::walk_body_closures(topology, |owner, entity| {
            if owner == body {
                members.insert(entity);
            }
        })?;
        (!members.is_empty()).then_some(members)
    };
    let Some((left, right)) = closure(left).zip(closure(right)) else {
        return false;
    };
    if left != right {
        return false;
    }
    let memberships = history.identity_memberships(
        &archive.archive.keys().copied().collect(),
        &left.iter().copied().collect(),
    );
    let versions = |state: &AsmDeltaState| {
        let ordinal = history
            .states()
            .iter()
            .position(|member| std::ptr::eq(member, state));
        memberships
            .revisions
            .iter()
            .filter(|(index, _)| Some(*index) == ordinal)
            .map(|(_, version)| (version.entity_ref, version.record_ref))
            .collect::<BTreeMap<_, _>>()
    };
    let older = versions(before);
    let newer = versions(after);
    left.iter().all(|slot| {
        older
            .get(slot)
            .and_then(|revision| archive.archive.get(revision))
            .zip(
                newer
                    .get(slot)
                    .and_then(|revision| archive.archive.get(revision)),
            )
            .is_some_and(|(before, after)| same_body_record(before, after))
    })
}

fn same_body_record(before: &cadmpeg_asm::sab::Record, after: &cadmpeg_asm::sab::Record) -> bool {
    use cadmpeg_asm::sab::Token;

    match (
        super::binding::transition_geometry::content_tokens(before),
        super::binding::transition_geometry::content_tokens(after),
    ) {
        (
            [Token::Ref(_), Token::Long(_), left @ ..],
            [Token::Ref(_), Token::Long(_), right @ ..],
        ) if matches!(before.name.as_str(), "body" | "face") => {
            before.name == after.name && left == right
        }
        _ => same_record(before, after),
    }
}

/// Equal name and payload, ignoring the attribute link and the leading name
/// of an archived record.
fn same_record(before: &cadmpeg_asm::sab::Record, after: &cadmpeg_asm::sab::Record) -> bool {
    use cadmpeg_asm::sab::Token;

    let tokens = super::binding::transition_geometry::content_tokens;
    before.name == after.name
        && match (tokens(before).split_first(), tokens(after).split_first()) {
            (Some((Token::Ref(_), left)), Some((Token::Ref(_), right))) => left == right,
            (left, right) => left == right,
        }
}

enum CachedStateTouch {
    NoChange,
    MissingTopology,
    Touched {
        slots: usize,
        bodies: Option<BTreeSet<i64>>,
    },
}

#[cfg(test)]
fn changed_after(
    history: &AsmHistory,
    histories: &[AsmHistory],
    previous: i64,
    current: i64,
    body: i64,
    work: &WorkBudget,
) -> bool {
    let states = super::history_states::history_state_index(history);
    let mut touch_cache = HashMap::new();
    changed_after_with_cache(
        history,
        histories,
        &states,
        (previous, current),
        body,
        work,
        &mut touch_cache,
    )
}

fn changed_after_with_cache(
    history: &AsmHistory,
    histories: &[AsmHistory],
    states: &HashMap<i64, Option<&AsmDeltaState>>,
    (previous, current): (i64, i64),
    body: i64,
    work: &WorkBudget,
    touch_cache: &mut HashMap<(*const AsmDeltaState, bool), CachedStateTouch>,
) -> bool {
    if !work.charge_by(work_units(history.states().len())) {
        return true;
    }
    let Some(chain) =
        super::output_chain::OutputChain::resolve(histories, current, previous, Some(&history.id))
    else {
        return true;
    };
    for id in chain.states {
        let Some(state) = states.get(&id).copied().flatten() else {
            return true;
        };
        let Some(transition) = state.transition.as_ref() else {
            return true;
        };
        if transition.geometry_unchanged {
            continue;
        }
        let Some(before) = transition
            .previous_state_id
            .and_then(|id| states.get(&id).copied().flatten())
        else {
            return true;
        };
        for (target_state, deleted) in [(state, false), (before, true)] {
            let cached = touch_cache
                .entry((std::ptr::from_ref(state), deleted))
                .or_insert_with(|| {
                    let changed = super::body_closures::changed_topology_family_refs(
                        &transition.topology,
                        deleted,
                    );
                    if changed.is_empty() {
                        return CachedStateTouch::NoChange;
                    }
                    let Some(topology) = history.topology(target_state) else {
                        return CachedStateTouch::MissingTopology;
                    };
                    let slots = [
                        &topology.bodies,
                        &topology.regions,
                        &topology.shells,
                        &topology.faces,
                        &topology.loops,
                        &topology.coedges,
                        &topology.edges,
                        &topology.vertices,
                        &topology.points,
                        &topology.surfaces,
                        &topology.curves,
                        &topology.pcurves,
                    ]
                    .iter()
                    .map(|family| family.len())
                    .sum();
                    let bodies = super::body_closures::bodies_touching(topology, &[&changed])
                        .and_then(|touched| touched.into_iter().next());
                    CachedStateTouch::Touched { slots, bodies }
                });
            match cached {
                CachedStateTouch::NoChange => {}
                CachedStateTouch::MissingTopology => return true,
                CachedStateTouch::Touched { slots, bodies } => {
                    if !work.charge_by(work_units(*slots)) {
                        return true;
                    }
                    let Some(bodies) = bodies else {
                        return true;
                    };
                    if bodies.contains(&body) {
                        return true;
                    }
                }
            }
        }
    }
    false
}

pub(crate) fn append(
    model: &mut Model,
    found: &BodyHistoryTails,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    for (body, feature) in &found.unread {
        losses.push(F3dLossCode::FeatureBodyHistoryUnread.note(format!(
            "No single decoded history holds body {body}; changes after feature {feature} are not checked."
        )));
    }
    let tails = &found.tails;
    let mut ordinal = model
        .features
        .iter()
        .map(|feature| feature.ordinal)
        .max()
        .unwrap_or(0);
    for tail in tails {
        if tail.produced {
            losses.push(F3dLossCode::FeatureBodyHistoryIncomplete.note(format!(
                "Body {} has a native history interval whose final state {} is already produced by a projected feature result; the interval adds no output.",
                tail.body, tail.state.map_or_else(|| "unread".into(), |state| state.to_string()),
            )));
            continue;
        }
        ordinal = ordinal
            .checked_add(1)
            .ok_or_else(|| CodecError::malformed("body history ordinal"))?;
        let start = match tail.start {
            TailStart::Unread => "an unread state".into(),
            TailStart::Known(state) => format!("state {state}"),
            TailStart::Repeated(state) => format!("an ambiguous occurrence of state {state}"),
        };
        let end = tail
            .state
            .map_or_else(|| "an unread state".into(), |state| state.to_string());
        let mut candidates = model
            .product_definitions
            .iter()
            .filter(|definition| definition.bodies.contains(&tail.body))
            .map(|definition| definition.id.clone())
            .collect::<BTreeSet<_>>();
        candidates.extend(
            model
                .features
                .iter()
                .filter(|feature| feature.id == tail.previous)
                .filter_map(|feature| feature.product_definition.clone()),
        );
        let mut owners = candidates.iter();
        let (owner, ownership) = match (owners.next(), owners.next()) {
            (Some(definition), None) => (
                Some(definition.clone()),
                format!(
                    " Product definition {} holds the body and owns the native history interval.",
                    definition
                ),
            ),
            (first, _) => {
                let gap = if first.is_some() {
                    "several owners"
                } else {
                    "no owner"
                };
                losses.push(F3dLossCode::FeatureBodyHistoryOwnerUnresolved.note(format!(
                    "Body {} has {gap} in product definitions; the native history interval from {start} to {end} remains unowned and retains the imported final shape.",
                    tail.body,
                )));
                (None, String::new())
            }
        };
        let id = crate::ids::body_history_tail_feature_id(&tail.body);
        model.features.push(Feature {
            id,
            ordinal,
            product_definition: owner,
            name: Some("Unprojected body history".into()),
            suppressed: Some(false),
            dependencies: DistinctMembers::try_from(vec![tail.previous.clone()])
                .map_err(CodecError::from)?,
            source_properties: BTreeMap::new(),
            source_tag: Some("Body history change".into()),
            source_text: None,
            source_content: FeatureContent::default(),
            evaluation: FeatureEvaluation::new(
                FeatureDefinition::Operation(FeatureOperation::Native {
                    kind: "Body history change".into(),
                    parameters: BTreeMap::new(),
                }),
                DistinctMembers::try_from(vec![tail.body.clone()]).map_err(CodecError::from)?,
            ),
            native_ref: Some(tail.native.clone()),
        });
        let bound = if tail.bounded {
            " MAX_HISTORY_TAIL_WORK bounds the interval proof."
        } else {
            ""
        };
        losses.push(F3dLossCode::FeatureBodyHistoryIncomplete.note(format!(
            "Body {} retains the native history interval from {start} to {end} after feature {}.{ownership}{bound}",
            tail.body,
            tail.previous,
        )));
    }
    Ok(())
}

#[cfg(test)]
pub(crate) mod tests;
