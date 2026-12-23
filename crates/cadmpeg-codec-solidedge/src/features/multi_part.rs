// SPDX-License-Identifier: Apache-2.0
//! Multi-part features (`docs/formats/solidedge.md` §9.19): a feature of an
//! assembly that cuts several occurrences.
//!
//! The object names the occurrences, its operands as keyed pairs, and the
//! feature of the embedded document that does the work. The feature states its
//! participants and names each operand object in its native options.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::assembly::{AssemblyContext, ContextEffect};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OccurrencePath, PathStep, PickContext, PickTarget, Picked, Picks,
    SetSelection, StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::Unstated;

use super::{feature_id, state_group, word};
use crate::assembly::occurrence_id;
use crate::layout::{embedded_feature_key, multi_part_header as header};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

/// The class of a multi-part feature.
const CLASS: &str = "CLSID_JAsmMultiPartFeature";
/// The first key part of an item that names an occurrence.
const OCCURRENCE_TEXT: &str = "References";
/// The first key part of an item that names a feature of the embedded document.
const EMBEDDED_TEXT: &str = "JAsmEmbeddedOccurrencesManager";

/// What a multi-part feature object stores.
#[derive(Debug, Default, PartialEq, Eq)]
struct Stored {
    /// The occurrence objects, in item order.
    occurrences: Vec<u32>,
    /// The feature objects of the embedded document.
    embedded: Vec<u32>,
    /// The objects of the items of another form.
    other: Vec<u32>,
    /// Each key and the object it names.
    pairs: Vec<(u32, u32)>,
    name: Option<String>,
}

/// `length` bytes at `*at`, advancing past them.
fn take<'b>(bytes: &'b [u8], at: &mut usize, length: usize) -> Option<&'b [u8]> {
    let end = at.checked_add(length)?;
    let taken = bytes.get(*at..end)?;
    *at = end;
    Some(taken)
}

/// Bytes after their `u32` byte count.
fn counted<'b>(bytes: &'b [u8], at: &mut usize) -> Option<&'b [u8]> {
    let length = usize::try_from(word(bytes, at)?).ok()?;
    take(bytes, at, length)
}

/// Whether `bytes` are the UTF-16LE code units of `text`, with no terminator.
fn is_text(bytes: &[u8], text: &str) -> bool {
    text.encode_utf16()
        .flat_map(u16::to_le_bytes)
        .eq(bytes.iter().copied())
}

/// The text of the UTF-16LE `bytes`; `None` where it is not a name.
fn text(bytes: &[u8]) -> Option<String> {
    let units = (0..bytes.len() / 2)
        .map(|unit| View::u16_le_at(bytes, unit * 2))
        .collect::<Option<Vec<_>>>()?;
    let text = String::from_utf16(&units).ok()?;
    (!text.is_empty() && !text.chars().any(char::is_control)).then_some(text)
}

/// The items, the pairs and the name of a multi-part feature. `None` where the
/// items or the pairs do not fit in the object.
fn read(bytes: &[u8]) -> Option<Stored> {
    let mut stored = Stored::default();
    let mut at = header::ITEM_COUNT;
    for _ in 0..word(bytes, &mut at)? {
        let object = word(bytes, &mut at)?;
        let zero = word(bytes, &mut at)?;
        let mut key = Vec::new();
        for _ in 0..word(bytes, &mut at)? {
            key.push(counted(bytes, &mut at)?);
        }
        match *key.as_slice() {
            [kind, id]
                if zero == 0 && is_text(kind, OCCURRENCE_TEXT) && id == object.to_le_bytes() =>
            {
                stored.occurrences.push(object);
            }
            [kind, engine, _, path]
                if zero == 0
                    && is_text(kind, EMBEDDED_TEXT)
                    && engine == object.to_le_bytes()
                    && path.len() == embedded_feature_key::LEN =>
            {
                stored
                    .embedded
                    .push(View::u32_le_at(path, embedded_feature_key::FEATURE)?);
            }
            _ => stored.other.push(object),
        }
    }
    for _ in 0..word(bytes, &mut at)? {
        stored
            .pairs
            .push((word(bytes, &mut at)?, word(bytes, &mut at)?));
    }
    stored.name = word(bytes, &mut at)
        .and_then(|units| usize::try_from(units).ok()?.checked_mul(2))
        .and_then(|length| take(bytes, &mut at, length))
        .and_then(text);
    Some(stored)
}

/// The component of `occurrence`.
fn component_pick(occurrence: &Occurrence) -> Picked {
    Picked {
        target: PickTarget::Component,
        context: Some(PickContext::Occurrence(OccurrencePath(vec![PathStep {
            occurrence: StepRef::Occurrence(occurrence.id.clone()),
            configuration: None,
        }]))),
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

/// The participants of a feature: the stated occurrences that its items name.
/// The second value is the number of items that name no stated occurrence.
fn participants(
    stored: &Stored,
    occurrences: &BTreeMap<OccurrenceId, &Occurrence>,
) -> (AssemblyContext, usize) {
    let mut seen = BTreeSet::new();
    let mut picks = Vec::new();
    let mut missing = 0;
    for &object in &stored.occurrences {
        if !seen.insert(object) {
            continue;
        }
        match occurrences.get(&occurrence_id(object)) {
            Some(occurrence) => picks.push(component_pick(occurrence)),
            None => missing += 1,
        }
    }
    let picks = if picks.is_empty() {
        Picks::Unread
    } else {
        Members::new(picks).map_or(Picks::Unread, Picks::Named)
    };
    let selection = SetSelection {
        at: Anchor::Current,
        picks,
        native: None,
    };
    let participants = BTreeMap::from([(Some(ContextEffect::Instances), selection)]);
    (AssemblyContext { participants }, missing)
}

fn integers(values: impl Iterator<Item = u32>) -> NativeOption {
    NativeOption::List(
        values
            .map(|value| NativeOption::Integer(Dimension::Literal(i64::from(value))))
            .collect(),
    )
}

/// The object identifiers of the items and of the pairs, in stored order.
fn operand_options(stored: &Stored) -> NativeOptions {
    [
        (
            "multi-part-occurrence-objects",
            integers(stored.occurrences.iter().copied()),
        ),
        (
            "multi-part-embedded-features",
            integers(stored.embedded.iter().copied()),
        ),
        (
            "multi-part-other-objects",
            integers(stored.other.iter().copied()),
        ),
        (
            "multi-part-operand-keys",
            integers(stored.pairs.iter().map(|(key, _)| *key)),
        ),
        (
            "multi-part-operand-objects",
            integers(stored.pairs.iter().map(|(_, object)| *object)),
        ),
    ]
    .into_iter()
    .filter_map(|(name, value)| {
        Some((
            CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)?,
            value,
        ))
    })
    .collect()
}

/// State each multi-part feature of an assembly on the occurrences that it
/// names. A stored placement and the bodies of a part do not change.
pub(super) fn project(
    ctx: &DecodeContext<'_>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    definition: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let objects: Vec<Object<'_>> = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(CLASS))
        .collect();
    let Some(kind) = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), CLASS) else {
        return Ok(());
    };
    if objects.is_empty() {
        return Ok(());
    }
    let occurrences: BTreeMap<OccurrenceId, &Occurrence> = ir
        .model
        .occurrences
        .iter()
        .map(|occurrence| (occurrence.id.clone(), occurrence))
        .collect();
    let mut features = Vec::new();
    for object in &objects {
        ctx.charge_entities(1, "project Solid Edge multi-part feature")?;
        let stored = read(object.bytes);
        let (context, missing) =
            participants(stored.as_ref().unwrap_or(&Stored::default()), &occurrences);
        if missing > 0 {
            losses.push(SolidEdgeLossCode::AssemblyFeatureUnread.note(format!(
                "multi-part feature object {:#x} names {missing} occurrence object(s) that are \
                 not stated; its participants are incomplete",
                object.id
            )));
        }
        features.push(Feature {
            id: feature_id(object.id),
            name: stored.as_ref().and_then(|stored| stored.name.clone()),
            suppressed: None,
            definition: FeatureDefinition {
                operation: FeatureOperation::Native {
                    kind: kind.clone(),
                    marker: None,
                    native_options: stored.as_ref().map(operand_options).unwrap_or_default(),
                    source_settings: NativeOptions::new(),
                },
                assembly: Some(context),
                refine: None,
                fuzzy_tolerance: None,
            },
            placement: None,
            component: None,
            driven_by: None,
            unstated: Some(Unstated::Members),
            native_ref: None,
        });
        let reason = match stored {
            Some(_) => "the meaning of its operands is not read",
            None => "its items and operand pairs do not read",
        };
        losses.push(SolidEdgeLossCode::AssemblyFeatureUnread.note(format!(
            "multi-part feature object {:#x} stays native with the identifiers of its operands: \
             {reason}",
            object.id
        )));
    }
    losses.push(SolidEdgeLossCode::FeatureSuppressionUnread.note(format!(
        "the suppressed state of {} multi-part feature(s) is not read",
        features.len()
    )));
    state_group(
        cadmpeg_ir::identity_key!("multi-part-features"),
        features,
        definition,
        ir,
    );
    Ok(())
}

#[cfg(test)]
mod tests;
