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

/// Temporary diagnostic switch: `CADMPEG_F3D_BHIST_TRACE=1`.
pub(crate) fn trace_on() -> bool {
    static ON: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *ON.get_or_init(|| {
        std::env::var_os("CADMPEG_F3D_BHIST_TRACE").is_some_and(|value| value == "1")
    })
}

/// Temporary diagnostic line; callers guard costly arguments with `trace_on`.
pub(crate) fn trace(args: std::fmt::Arguments<'_>) {
    if trace_on() {
        eprintln!("BHIST_TRACE {args}");
    }
}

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
        trace(format_args!(
            "collect body={body} last_feature={} ordinal={}",
            feature.id, feature.ordinal
        ));
        let Some(history_id) = super::history_bodies::output_history(
            std::iter::once(body.as_str()),
            histories,
            primary_brep,
        ) else {
            trace(format_args!(
                "collect body={body} no output_history; unread"
            ));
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
            trace(format_args!("collect body={body} head state unread"));
            tails.push(unproved(history.id.clone(), TailStart::Unread, None, false));
            continue;
        };
        let head = &history.states()[head];
        trace(format_args!(
            "collect body={body} history={} head_state={} placement={:?}",
            history.id,
            head.state_id,
            placements
                .get(feature_index)
                .and_then(Option::as_ref)
                .map(|p| (p.history, p.state_id)),
        ));
        let Some(placement) = placements
            .get(feature_index)
            .and_then(Option::as_ref)
            .filter(|p| p.history == history_index)
        else {
            trace(format_args!(
                "collect body={body} no placement in history; tail unproved"
            ));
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
            trace(format_args!(
                "collect body={body} repeated state {current}; tail unproved"
            ));
            tails.push(unproved(
                head.id.clone(),
                TailStart::Repeated(current),
                Some(head.state_id),
                false,
            ));
            continue;
        }
        if current == head.state_id {
            trace(format_args!("collect body={body} current == head; no tail"));
            continue;
        }
        let Some(slot) = super::body_closures::stable_ref(body.as_str()) else {
            trace(format_args!(
                "collect body={body} no stable slot; tail unproved"
            ));
            tails.push(unproved(
                head.id.clone(),
                TailStart::Known(current),
                Some(head.state_id),
                false,
            ));
            continue;
        };
        let work = WorkBudget::new(MAX_HISTORY_TAIL_WORK);
        let changed = changed_after_with_cache(
            history,
            histories,
            states,
            (current, head.state_id),
            slot,
            &work,
            &mut touch_cache,
        );
        trace(format_args!(
            "collect body={body} slot={slot} current={current} head={} changed_after={changed} cached_archive={}",
            head.state_id,
            history.cached_record_archive().is_some()
        ));
        if changed {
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
            trace(format_args!(
                "collect body={body} produced_output={produced_output} results={}",
                results.len()
            ));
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
            trace(format_args!(
                "collect body={body} produced={produced} budget_exhausted={}",
                work.exhausted()
            ));
            let mut tail = unproved(
                head.id.clone(),
                TailStart::Known(current),
                Some(head.state_id),
                work.exhausted(),
            );
            tail.produced = produced;
            tails.push(tail);
        }
    }
    BodyHistoryTails { tails, unread }
}

fn same_body(
    history: &AsmHistory,
    before: &AsmDeltaState,
    after: &AsmDeltaState,
    body: i64,
    work: &WorkBudget,
) -> bool {
    trace(format_args!(
        "same_body before_state={} after_state={} body={body}",
        before.state_id, after.state_id
    ));
    let Some(archive) = history.cached_record_archive() else {
        trace(format_args!("same_body: no cached record archive"));
        return false;
    };
    let Some((left, right)) = history.topology(before).zip(history.topology(after)) else {
        trace(format_args!("same_body: topology missing for a state"));
        return false;
    };
    if !work.charge_by(work_units(history.states().len()))
        || !work.charge_by(work_units(left.slots().len()))
        || !work.charge_by(work_units(right.slots().len()))
    {
        trace(format_args!("same_body: work budget exhausted"));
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
        trace(format_args!("same_body: closure unavailable or empty"));
        return false;
    };
    trace(format_args!(
        "same_body closure sizes left={} right={} equal={}",
        left.len(),
        right.len(),
        left == right
    ));
    if left != right {
        trace(format_args!(
            "same_body closure only_left={:?} only_right={:?}",
            left.difference(&right).collect::<Vec<_>>(),
            right.difference(&left).collect::<Vec<_>>()
        ));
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
    trace(format_args!(
        "same_body versions older={} newer={} archive_keys={} body_slot older_rev={:?} newer_rev={:?}",
        older.len(),
        newer.len(),
        archive.archive.len(),
        older.get(&body),
        newer.get(&body)
    ));
    let mut all_same = true;
    for slot in &left {
        let old_rev = older.get(slot);
        let new_rev = newer.get(slot);
        let old_record = old_rev.and_then(|revision| archive.archive.get(revision));
        let new_record = new_rev.and_then(|revision| archive.archive.get(revision));
        let same = old_record
            .zip(new_record)
            .is_some_and(|(before, after)| same_body_record(before, after));
        if !same {
            all_same = false;
            trace(format_args!(
                "same_body slot={slot} DIFFERS old_rev={old_rev:?} new_rev={new_rev:?} old={:?} new={:?}",
                old_record.map(|r| (&r.name, &r.tokens)),
                new_record.map(|r| (&r.name, &r.tokens)),
            ));
            if !trace_on() {
                return false;
            }
        }
    }
    trace(format_args!("same_body result={all_same}"));
    all_same
}

fn same_body_record(before: &cadmpeg_asm::sab::Record, after: &cadmpeg_asm::sab::Record) -> bool {
    use cadmpeg_asm::sab::Token;

    match (before.tokens.as_ref(), after.tokens.as_ref()) {
        (
            [Token::Ref(_), Token::Long(_), left @ ..],
            [Token::Ref(_), Token::Long(_), right @ ..],
        ) if matches!(before.name.as_str(), "body" | "face") => {
            before.name == after.name && left == right
        }
        _ => super::binding::transition_geometry::same_content(before, after),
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
        trace(format_args!(
            "changed_after {previous}->{current} body={body}: output chain unresolved"
        ));
        return true;
    };
    for id in chain.states {
        let Some(state) = states.get(&id).copied().flatten() else {
            trace(format_args!("changed_after chain state {id} missing"));
            return true;
        };
        let Some(transition) = state.transition.as_ref() else {
            trace(format_args!(
                "changed_after chain state {id} has no transition"
            ));
            return true;
        };
        trace(format_args!(
            "changed_after {previous}->{current} body={body} chain_state={id} previous_state_id={:?} geometry_unchanged={}",
            transition.previous_state_id, transition.geometry_unchanged
        ));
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
                    trace(format_args!(
                        "changed_after chain_state={id} deleted_side={deleted} touched_bodies={bodies:?}"
                    ));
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
