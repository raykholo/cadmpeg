// SPDX-License-Identifier: Apache-2.0
//! Targets of a document whose stored bodies are not one design body
//! (`docs/formats/solidedge.md` §12.2).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::body_count::BodyEffect;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::options::Targets;
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picked, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use super::{creates_body, effect, targets_of, unrecorded::unread};
use crate::body_records::DesignBody;
use crate::extents::{create_body, named_of_class, slot};
use crate::features::{feature_id, part_functions, Listed};
use crate::layout::cutout_target_slot;
use crate::loss::SolidEdgeLossCode;
use crate::proxy::{picked_bodies, PROXY_CLASS};
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{extrusion_profiles, LOFT_SECTION_STRIDE};

/// The function whose target slot has a known position (§6.1).
const CUTOUT_FUNCTION: &str = "JMCutoutFunction";

/// What the target slot of a feature states.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Operand {
    /// The slot names no object: the feature took the active body.
    Empty,
    /// The identifiers of the picked bodies.
    Bodies(BTreeSet<u32>),
    /// The slot does not read, or its position is not known.
    Unread,
}

/// The bodies that a feature combines with.
struct Reading<'a> {
    bodies: Vec<&'a DesignBody>,
    /// Whether the reading goes further than the settled rule.
    assumed: bool,
}

/// State the target bodies of the features of a document whose body records
/// read.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let Some(records) = crate::body_records::design_bodies(cluster, types) else {
        return;
    };
    let operands = part_functions(cluster, types, listed, |name| name == CUTOUT_FUNCTION)
        .map(|(id, _, object, end)| (id, operand(cluster, types, &object, end)))
        .collect();
    state(listed, &records, &operands, ir, losses);
}

/// The target slot of a cutout. Each profile after the first one moves the
/// slot by one profile entry.
pub(crate) fn operand(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Operand {
    let read = || -> Result<Operand, String> {
        let later = extrusion_profiles(cluster, types, object, end)?.len() - 1;
        let id = slot(
            object,
            end,
            later * LOFT_SECTION_STRIDE + cutout_target_slot::TARGET,
        )?;
        if id == 0 {
            return Ok(Operand::Empty);
        }
        let proxy = named_of_class(cluster, types, id, "target body", PROXY_CLASS)?;
        Ok(picked_bodies(proxy.bytes).map_or(Operand::Unread, Operand::Bodies))
    };
    read().unwrap_or(Operand::Unread)
}

/// State the bodies that `records` and `operands` give for each active feature
/// of `listed`. `operands` holds the target slot of each cutout.
pub(crate) fn state(
    listed: &[Listed],
    records: &[DesignBody],
    operands: &BTreeMap<u32, Operand>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    if records.is_empty() {
        return;
    }
    let (mut assumed, mut unstated) = (0_usize, 0_usize);
    for (at, entry) in listed.iter().enumerate() {
        let id = feature_id(entry.object);
        let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) else {
            continue;
        };
        let operation = &mut feature.definition.operation;
        if creates_recorded_body(entry, records) {
            create_body(operation);
        }
        let Some(targets) =
            targets_of(operation).filter(|targets| targets.as_ref().is_none_or(unread))
        else {
            continue;
        };
        let operand = operands.get(&entry.object).unwrap_or(&Operand::Unread);
        let stated = reading(listed, at, records, operand)
            .and_then(|reading| Some((selected(&reading.bodies)?, reading.assumed)));
        if let Some((bodies, by_assumption)) = stated {
            *targets = Some(bodies);
            assumed += usize::from(by_assumption);
        } else {
            unstated += 1;
        }
    }
    if assumed > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetAssumed.note(format!(
            "{assumed} feature(s) take the design bodies whose records list them; the reader \
             assumes that the list names the target bodies of each feature kind and that no \
             later protrusion or pattern merged two bodies"
        )));
    }
    if unstated > 0 {
        losses.push(SolidEdgeLossCode::FeatureBooleanTargetUnread.note(format!(
            "the target bodies of {unstated} feature(s) do not read: the body records and the \
             target slot do not name bodies that exist at the position of the feature"
        )));
    }
}

/// Whether the active feature created the body of one of `records`.
fn creates_recorded_body(entry: &Listed, records: &[DesignBody]) -> bool {
    creates_body(entry) && records.iter().any(|record| record.creator == entry.object)
}

/// The target bodies of the feature at position `at`.
fn reading<'a>(
    listed: &[Listed],
    at: usize,
    records: &'a [DesignBody],
    operand: &Operand,
) -> Option<Reading<'a>> {
    let entry = listed.get(at)?;
    if entry.suppressed != Some(false) {
        return None;
    }
    let holders = records
        .iter()
        .filter(|record| record.features.contains(&entry.object))
        .collect::<Vec<_>>();
    if holders.is_empty() {
        return None;
    }
    let identified = holders
        .iter()
        .map(|record| record.body)
        .collect::<Option<BTreeSet<_>>>();
    let reading = match (operand, identified) {
        (Operand::Bodies(picked), Some(holding)) => {
            let bodies = records
                .iter()
                .filter(|record| record.body.is_some_and(|body| picked.contains(&body)))
                .collect::<Vec<_>>();
            if bodies.len() != picked.len() || !holding.is_subset(picked) {
                return None;
            }
            Reading {
                bodies,
                assumed: holding != *picked,
            }
        }
        _ => {
            let later = listed.get(at + 1..)?;
            let effects = later
                .iter()
                .filter(|entry| !creates_recorded_body(entry, records))
                .map(effect)
                .collect::<Vec<_>>();
            if effects.contains(&BodyEffect::Unknown) {
                return None;
            }
            Reading {
                bodies: holders,
                assumed: *operand != Operand::Empty
                    || effects.contains(&BodyEffect::MayMergeOrRemove),
            }
        }
    };
    // A target exists at the position of the feature.
    let earlier = listed.get(..at)?;
    reading
        .bodies
        .iter()
        .all(|body| {
            earlier
                .iter()
                .any(|entry| entry.object == body.creator && creates_body(entry))
        })
        .then_some(reading)
}

/// A selection of `bodies`, each named by the feature that created it.
fn selected(bodies: &[&DesignBody]) -> Option<Targets> {
    let picks = bodies
        .iter()
        .map(|body| Picked {
            target: PickTarget::FeatureResult(feature_id(body.creator)),
            context: None,
            native: body.body.map(|id| NativeName {
                codec: cadmpeg_ir::codec_id!("solidedge"),
                value: NativeNameValue::Integers(vec![i64::from(id)]),
            }),
            domain: None,
            witness: None,
            resolved: None,
            resolution: None,
        })
        .collect();
    Selection::named(Anchor::Input, picks)
        .ok()
        .map(Targets::Selected)
}

#[cfg(test)]
mod tests;
