// SPDX-License-Identifier: Apache-2.0
//! Multi-part features (`docs/formats/solidedge.md` §9.19): a feature of an
//! assembly that cuts several occurrences.
//!
//! The object names the occurrences, its operands as keyed pairs, and the
//! feature of the embedded document that does the work. The function and the
//! operand slots of that feature state what the keys of the pairs mean, so the
//! decoder reads the feature only where the pairs and the slots agree. A
//! feature that does not read keeps its participants and names each operand
//! object in its native options.
//!
//! The feature of the embedded document lists the parts that it creates. Their
//! state words give the suppressed state of the feature.

use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::FrameValue;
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
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::Unstated;
use cadmpeg_ir::units::UnitVector3;

use super::{
    construction_function, feature_id, function_span, part_suppressed, state_group, word, Kind,
    Listed, PART_CLASS,
};
use crate::assembly::{occurrence_id, SITE_CLASSES};
use crate::container::DocStreams;
use crate::embedded::CUTOUT_FUNCTION as PART_CUTOUT_FUNCTION;
use crate::extents::{
    embedded_cutout, named, number, optional_double_slot, profile_selection, EmbeddedCutout,
    EPS_CODE, KIND_AFTER_NAME, SIDE_AFTER_NAME,
};
use crate::layout::{
    embedded_feature_key, multi_part_header as header, multi_profile_slots, reference_engine,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, SpaceMap, TypeTable, SPACE_MAP_STREAM, TYPE_TABLE_STREAM};
use crate::settings::CLUSTER_STREAM;

/// The class of a multi-part feature.
pub(crate) const CLASS: &str = "CLSID_JAsmMultiPartFeature";
/// The class of the object that names the site of the embedded document.
const ENGINE_CLASS: &str = "CLSID_JReferenceEngine";
/// The class of the feature of the embedded document.
const EMBEDDED_CLASS: &str = "CLSID_JMWeldFeature";
/// The first key part of an item that names an occurrence.
const OCCURRENCE_TEXT: &str = "References";
/// The first key part of an item that names a feature of the embedded document.
const EMBEDDED_TEXT: &str = "JAsmEmbeddedOccurrencesManager";
/// The function of an extruded cutout of the embedded document.
const CUTOUT_FUNCTION: &str = "JMWeldExtrudedCutoutFunction";

/// The number of zero bytes after the part list of the embedded feature.
const LIST_TAIL: usize = 16;

/// The key of the pair that names the profile.
const KEY_PROFILE: u32 = 2;
/// The key of each pair that names a value, with the slot of the cutout that
/// holds the same value.
const VALUE_KEYS: [(u32, usize, &str); 3] = [
    (4, KIND_AFTER_NAME, "extent kind"),
    (5, SIDE_AFTER_NAME, "side"),
    (17, multi_profile_slots::PROFILE_SIDE, "profile side"),
];

/// Largest distance between the origins of the two profile frames, in
/// millimetres.
const EPS_ORIGIN_MM: f64 = 1e-6;
/// Largest deviation between two axes of the two profile frames.
const EPS_DIRECTION: f64 = 1e-6;

/// The assembly document.
pub(super) struct Source<'c, 's, 'a> {
    pub(super) snapshot: &'c DocStreams<'s, 'a>,
    pub(super) cluster: &'c Cluster<'c>,
    pub(super) types: &'c TypeTable,
}

/// The feature of the embedded document that an item names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct EmbeddedKey {
    /// The reference engine object of the assembly.
    engine: u32,
    /// The feature object of the embedded document.
    feature: u32,
}

/// What a multi-part feature object stores.
#[derive(Debug, Default, PartialEq, Eq)]
struct Stored {
    /// The occurrence objects, in item order.
    occurrences: Vec<u32>,
    embedded: Vec<EmbeddedKey>,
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
                stored.embedded.push(EmbeddedKey {
                    engine: object,
                    feature: View::u32_le_at(path, embedded_feature_key::FEATURE)?,
                });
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

/// The object that `key` names, `None` where no pair has the key.
fn pair(stored: &Stored, key: u32) -> Result<Option<u32>, String> {
    let mut found = stored.pairs.iter().filter(|(other, _)| *other == key);
    let first = found.next().map(|(_, object)| *object);
    if found.next().is_some() {
        return Err(format!("the pair key {key} occurs more than once"));
    }
    Ok(first)
}

/// The profile object that a multi-part feature names.
pub(crate) fn profile(bytes: &[u8]) -> Option<u32> {
    pair(&read(bytes)?, KEY_PROFILE).ok().flatten()
}

/// The object storage of an embedded document.
struct Embedded<'a> {
    cluster: View<'a>,
    map: SpaceMap,
    types: TypeTable,
}

/// The object storage in the site storage of `site`; `None` where it does not
/// read.
fn embedded<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &DocStreams<'_, 'a>,
    site: u32,
) -> Result<Option<Embedded<'a>>, CodecError> {
    let open = |stream: &str| -> Result<Option<View<'a>>, CodecError> {
        let Some(entry) = snapshot.stream(&format!("JSite{site}/{stream}")) else {
            return Ok(None);
        };
        match snapshot.open(ctx, entry) {
            Ok(stream) => Ok(Some(stream)),
            Err(error @ CodecError::ResourceLimit(_)) => Err(error),
            Err(_) => Ok(None),
        }
    };
    let (Some(cluster), Some(map), Some(types)) = (
        open(CLUSTER_STREAM)?,
        open(SPACE_MAP_STREAM)?,
        open(TYPE_TABLE_STREAM)?,
    ) else {
        return Ok(None);
    };
    Ok(SpaceMap::parse(map.window())
        .zip(TypeTable::parse(types.window()))
        .map(|(map, types)| Embedded {
            cluster,
            map,
            types,
        }))
}

/// The site of the embedded document that the one embedded key names.
fn embedded_site(source: &Source<'_, '_, '_>, key: EmbeddedKey) -> Result<u32, String> {
    let (engine, class) = named(source.cluster, source.types, key.engine, "reference engine")?;
    if class != ENGINE_CLASS {
        return Err(format!("the reference engine object is of class {class}"));
    }
    let site = View::u32_le_at(engine.bytes, reference_engine::SITE)
        .ok_or("the reference engine object is too short")?;
    let (_, class) = named(source.cluster, source.types, site, "site")?;
    if !SITE_CLASSES.contains(&class) {
        return Err(format!("the site object is of class {class}"));
    }
    Ok(site)
}

/// Whether two profile frames are the same frame.
fn same_frame(first: &FrameValue, second: &FrameValue) -> bool {
    let (a, b) = (first.origin.get(), second.origin.get());
    let near = |a: UnitVector3, b: UnitVector3| {
        let (a, b) = (Vector3::from(a), Vector3::from(b));
        Vector3::new(a.x - b.x, a.y - b.y, a.z - b.z).norm() <= EPS_DIRECTION
    };
    Vector3::new(a.x - b.x, a.y - b.y, a.z - b.z).norm() <= EPS_ORIGIN_MM
        && near(first.x_axis, second.x_axis)
        && near(first.z_axis, second.z_axis)
}

/// The feature of the embedded document: its object, its function and the
/// offset after the function name.
struct Function<'a> {
    object: Object<'a>,
    name: String,
    end: usize,
}

fn function<'a>(
    cluster: &Cluster<'a>,
    types: &'a TypeTable,
    feature: u32,
) -> Result<Function<'a>, String> {
    let (object, class) = named(cluster, types, feature, "embedded feature")?;
    if class != EMBEDDED_CLASS {
        return Err(format!("the embedded feature object is of class {class}"));
    }
    let (name, end) = construction_function(object.bytes)
        .ok_or("the embedded feature states no single function name")?;
    Ok(Function { object, name, end })
}

/// The parts that the embedded feature `bytes` creates: the one list of
/// distinct part functions that ends before the zero bytes at the end of the
/// object.
fn created_parts<'o>(
    cluster: &Cluster<'o>,
    types: &TypeTable,
    bytes: &[u8],
) -> Option<Vec<Object<'o>>> {
    let end = bytes.len().checked_sub(LIST_TAIL)?;
    if bytes.get(end..)?.iter().any(|byte| *byte != 0) {
        return None;
    }
    let part = |id: u32| {
        cluster
            .object(id)
            .filter(|object| types.class_name(object.form, object.flags) == Some(PART_CLASS))
    };
    let mut parts = Vec::new();
    let mut seen = BTreeSet::new();
    let mut found = None;
    let mut at = end;
    while let Some(id_at) = at.checked_sub(4) {
        let value = View::u32_le_at(bytes, id_at)?;
        if !parts.is_empty() && usize::try_from(value).ok() == Some(parts.len()) {
            if found.is_some() {
                return None;
            }
            found = Some(parts.len());
        }
        let Some(object) = part(value).filter(|_| seen.insert(value)) else {
            break;
        };
        parts.push(object);
        at = id_at;
    }
    parts.truncate(found?);
    parts.reverse();
    Some(parts)
}

/// The state of a multi-part feature.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum State {
    Active,
    /// An extruded cutout whose parts are suppressed cutouts.
    Suppressed,
    /// A feature of another form whose parts are suppressed.
    AssumedSuppressed,
}

/// The state that the parts of the embedded feature give; `None` where they do
/// not read or do not agree.
fn state(cluster: &Cluster<'_>, types: &TypeTable, function: &Function<'_>) -> Option<State> {
    let parts = created_parts(cluster, types, function.object.bytes)?;
    let mut states = parts.iter().map(|part| part_suppressed(part.bytes));
    let first = states.next()??;
    if !states.all(|state| state == Some(first)) {
        return None;
    }
    let cutout = function.name == CUTOUT_FUNCTION
        && parts
            .iter()
            .all(|part| function_span(part).is_some_and(|(name, _)| name == PART_CUTOUT_FUNCTION));
    Some(match (first, cutout) {
        (false, _) => State::Active,
        (true, true) => State::Suppressed,
        (true, false) => State::AssumedSuppressed,
    })
}

/// The cut that a multi-part feature states, where its pairs agree with the
/// slots of the embedded cutout.
fn cut(
    source: &Source<'_, '_, '_>,
    stored: &Stored,
    embedded: (&Cluster<'_>, &TypeTable),
    function: &Function<'_>,
    feature: u32,
    ir: &CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let (cluster, types) = embedded;
    let Function { object, name, end } = function;
    if name != CUTOUT_FUNCTION {
        return Err(format!("the operands of function {name} are not read"));
    }
    let profile = pair(stored, KEY_PROFILE)?.ok_or("no pair names a profile")?;
    let embedded_profiles = crate::sketches::extrusion_profiles(cluster, types, object, *end)?;
    let &[embedded_profile] = embedded_profiles.as_slice() else {
        return Err("the embedded cutout has several profiles".to_owned());
    };
    crate::sketches::profile_frame(source.cluster, source.types, profile)
        .zip(crate::sketches::profile_frame(
            cluster,
            types,
            embedded_profile,
        ))
        .filter(|(stated, embedded)| same_frame(stated, embedded))
        .ok_or("the profile and the profile of the embedded cutout have no common frame")?;
    for (key, after, what) in VALUE_KEYS {
        let stated = pair(stored, key)?
            .map(|id| number(source.cluster, source.types, id, what))
            .transpose()?;
        let slot = optional_double_slot(cluster, types, object, *end, after, what)?;
        let agrees = match (stated, slot) {
            (Some(stated), Some(slot)) => (stated - slot).abs() <= EPS_CODE,
            (stated, slot) => stated.is_none() && slot.is_none(),
        };
        if !agrees {
            return Err(format!(
                "the {what} of the feature and of the embedded cutout disagree"
            ));
        }
    }
    let sketch = crate::sketches::stated_sketch(ir, &feature_id(feature), profile, "cutout")?;
    let cutout = EmbeddedCutout {
        cluster,
        types,
        object,
        end: *end,
        profile_cluster: source.cluster,
        profile_types: source.types,
        profile,
        sketch: &sketch,
    };
    embedded_cutout(&cutout, feature, ir, losses)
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
    let embedded = stored.embedded.iter();
    named_options([
        (
            "multi-part-occurrence-objects",
            integers(stored.occurrences.iter().copied()),
        ),
        (
            "multi-part-embedded-features",
            integers(embedded.map(|key| key.feature)),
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
    ])
}

fn named_options<const N: usize>(options: [(&str, NativeOption); N]) -> NativeOptions {
    options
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
pub(super) fn project<'a>(
    ctx: &DecodeContext<'a>,
    source: &Source<'_, '_, 'a>,
    definition: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let Source {
        snapshot,
        cluster,
        types,
    } = *source;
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
    let mut stored_features = Vec::new();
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
            unstated: (missing > 0 || stored.is_none()).then_some(Unstated::Members),
            native_ref: None,
        });
        stored_features.push((object.id, stored));
    }
    state_group(
        cadmpeg_ir::identity_key!("multi-part-features"),
        features,
        definition,
        ir,
    );
    let listed: Vec<Listed> = stored_features
        .iter()
        .filter(|(_, stored)| stored.is_some())
        .map(|(object, _)| Listed {
            object: *object,
            kind: Kind::Other(CLASS.to_owned()),
            suppressed: None,
        })
        .collect();
    crate::sketches::project(ctx, cluster, types, &listed, ir, losses)?;
    let mut documents: BTreeMap<u32, Option<Embedded<'_>>> = BTreeMap::new();
    let mut unread_states = 0_usize;
    for (object, stored) in &stored_features {
        let mut function_name = None;
        let mut feature_state = None;
        let mut read_losses = Vec::new();
        let read = 'read: {
            let Some(stored) = stored else {
                break 'read Err("its items and operand pairs do not read".to_owned());
            };
            let &[key] = stored.embedded.as_slice() else {
                break 'read Err("it does not name one feature of the embedded document".to_owned());
            };
            let site = match embedded_site(source, key) {
                Ok(site) => site,
                Err(reason) => break 'read Err(reason),
            };
            let document = match documents.entry(site) {
                Entry::Occupied(entry) => entry.into_mut(),
                Entry::Vacant(entry) => entry.insert(embedded(ctx, snapshot, site)?),
            };
            let Some((document, inner)) = document.as_ref().and_then(|document| {
                Some((
                    document,
                    Cluster::parse(document.cluster.window(), &document.map)?,
                ))
            }) else {
                break 'read Err("the embedded document does not read".to_owned());
            };
            function(&inner, &document.types, key.feature).and_then(|function| {
                function_name = Some(function.name.clone());
                feature_state = state(&inner, &document.types, &function);
                let embedded = (&inner, &document.types);
                cut(
                    source,
                    stored,
                    embedded,
                    &function,
                    *object,
                    ir,
                    &mut read_losses,
                )
            })
        };
        let sketch = ir
            .design
            .sketches
            .iter()
            .find(|sketch| sketch.owner == feature_id(*object))
            .map(|sketch| sketch.id.clone());
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(*object))
        else {
            continue;
        };
        feature.suppressed = feature_state.map(|state| Dimension::Literal(state != State::Active));
        match feature_state {
            Some(State::AssumedSuppressed) => {
                losses.push(SolidEdgeLossCode::AssemblyFeatureStateAssumed.note(format!(
                    "multi-part feature object {object:#x} is read as suppressed because each \
                     part that its embedded feature creates is suppressed"
                )));
            }
            Some(State::Active | State::Suppressed) => {}
            None => unread_states += 1,
        }
        match read {
            Ok(operation) => {
                feature.definition.operation = operation;
                losses.append(&mut read_losses);
                losses.push(
                    SolidEdgeLossCode::AssemblyFeatureOperandsAssumed.note(format!(
                    "multi-part feature object {object:#x} is read as a cutout of the instances \
                     that it names; its operands are the slots of the cutout of the embedded \
                     document, with which its extent kind, side and profile side agree"
                )),
                );
                let unknown: Vec<String> = stored
                    .iter()
                    .flat_map(|stored| &stored.pairs)
                    .filter(|(key, _)| {
                        *key != KEY_PROFILE && VALUE_KEYS.iter().all(|(known, ..)| known != key)
                    })
                    .map(|(key, object)| format!("key {key} of object {object:#x}"))
                    .collect();
                if !unknown.is_empty() {
                    feature.unstated = Some(Unstated::Members);
                    losses.push(SolidEdgeLossCode::AssemblyFeatureUnread.note(format!(
                        "multi-part feature object {object:#x} has operand pairs that are not \
                         read: {}",
                        unknown.join(", ")
                    )));
                }
                let other = stored.as_ref().map_or(0, |stored| stored.other.len());
                if other > 0 {
                    feature.unstated = Some(Unstated::Members);
                    losses.push(SolidEdgeLossCode::AssemblyFeatureUnread.note(format!(
                        "multi-part feature object {object:#x} has {other} item(s) of an unknown \
                         form; its participants can be incomplete"
                    )));
                }
            }
            Err(reason) => {
                feature.unstated = Some(Unstated::Members);
                if let FeatureOperation::Native { native_options, .. } =
                    &mut feature.definition.operation
                {
                    if let Some(name) = function_name.and_then(NonBlankString::new) {
                        native_options.extend(named_options([(
                            "multi-part-function",
                            NativeOption::Text(Dimension::Literal(name)),
                        )]));
                    }
                    if let Some(Ok(mut selection)) = sketch.as_ref().map(profile_selection) {
                        selection.at = Anchor::Current;
                        native_options.extend(named_options([(
                            "profile",
                            NativeOption::OrderedSelection(selection),
                        )]));
                    }
                }
                losses.push(SolidEdgeLossCode::AssemblyFeatureUnread.note(format!(
                    "multi-part feature object {object:#x} stays native with the identifiers of \
                     its operands: {reason}"
                )));
            }
        }
    }
    if unread_states > 0 {
        losses.push(SolidEdgeLossCode::FeatureSuppressionUnread.note(format!(
            "the suppressed state of {unread_states} multi-part feature(s) is not read"
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests;
