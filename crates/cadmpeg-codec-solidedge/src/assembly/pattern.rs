// SPDX-License-Identifier: Apache-2.0
//! Assembly patterns (`docs/formats/solidedge.md` §9.14): the pattern of one
//! or more occurrences, stated as a component pattern of the assembly's design.
//!
//! A `CLSID_JAsmPattern` object names its seed occurrences and the object of
//! the layout, and lists its copies. The layout comes from the pattern-2d
//! object of a layout sketch as for a part pattern (`crate::patterns`). A
//! linked layout comes from the placements that the pattern object stores; the
//! link adds `assembly.pattern-source-unread`. A circular pattern states its count and
//! step as native options, and its layout as native. The instance indices
//! count from the seed. An instance whose index repeats an earlier one, or is the
//! seed's, is left out of the pattern and adds `assembly.pattern-unread`; the
//! occurrence of that copy stays an occurrence. A pattern that does not read
//! adds `assembly.pattern-unread`.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::container::{Container, OrderedKind};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::ContainerId;
use cadmpeg_ir::design::names::{CodecName, InstanceIndex};
use cadmpeg_ir::design::ops::assembly::{ComponentInstance, ComponentPattern};
use cadmpeg_ir::design::ops::shared::{PatternLayout, Spacing};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::scope::DesignScope;
use cadmpeg_ir::design::selection::{
    Anchor, Members, OccurrencePath, OrderedSelection, PathStep, PickContext, PickTarget, Picked,
    Picks, Selection, StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Angle;
use cadmpeg_ir::topology::Unstated;
use cadmpeg_ir::transform::Transform;

use crate::features::{charge_legacy_operands, feature_id, holds_assumed_class};
use crate::layout::{asm_pattern_occurrence, asm_pattern_occurrence_seed, assembly_reference};
use crate::loss::SolidEdgeLossCode;
use crate::patterns::{pattern_parameters, sketch_layout};
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{profile_frame, profile_members};

use object::{agrees, word, PatternObject, Turns};

mod object;

/// The class of an assembly pattern.
const PATTERN_CLASS: &str = "CLSID_JAsmPattern";
/// The class of one copy of an assembly pattern.
const COPY_CLASS: &str = "CLSID_JAsmPatternOcc";
/// The text that ends before the parameters of an assembly layout's
/// pattern-2d object (§9.14).
const PARAMETER_ANCHOR: &[u8] = b"JPattern2dGeomsFunction\0";
/// Bytes from the end of [`PARAMETER_ANCHOR`] to the offset `E` of §8.1.
const PARAMETER_BASE_AFTER_ANCHOR: usize = 84;
/// The class of the pattern parameters of a layout sketch.
const PATTERN_2D_CLASS: &str = "CLSID_JPattern2d";
/// The classes of a linked layout.
const LINK_CLASSES: [&str; 2] = ["CLSID_JMembassy", "JMembassy"];
/// The classes of a layout sketch's profile.
const PROFILE_CLASS: &str = "CLSID_JProfile";
/// Bytes of one item of a pattern's copy list (§9.14) besides the identifier's
/// decimal digits: the identifier, the mark and a zero byte.
const LIST_ITEM_FIXED: usize = 6;
/// Bytes after the copy list.
const LIST_TRAILER_LEN: usize = 12;
/// Bytes between the list count and the first item.
const LIST_GAP_LEN: usize = 1;
/// The bytes that can follow an identifier in a copy list.
const LIST_ITEM_MARKS: [u8; 2] = [0x10, 0x14];

fn note(message: String) -> LossNote {
    SolidEdgeLossCode::AssemblyPatternUnread.note(message)
}

/// The items of the copy list that starts with the count at `at`, when they
/// end where the trailer begins.
fn copy_list_at(bytes: &[u8], at: usize) -> Option<Vec<u32>> {
    let items = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let end = bytes.len().checked_sub(LIST_TRAILER_LEN)?;
    let mut next = at.checked_add(4)?.checked_add(LIST_GAP_LEN)?;
    // An item takes at least 7 bytes.
    if items == 0 || items > end.checked_sub(next)? / (LIST_ITEM_FIXED + 1) {
        return None;
    }
    let mut ids = Vec::new();
    for _ in 0..items {
        let id = View::u32_le_at(bytes, next)?;
        let text = id.to_string();
        let mark = next.checked_add(4)?;
        let text_at = mark.checked_add(1)?;
        let text_end = text_at.checked_add(text.len())?;
        if !LIST_ITEM_MARKS.contains(bytes.get(mark)?)
            || bytes.get(text_at..text_end)? != text.as_bytes()
            || *bytes.get(text_end)? != 0
        {
            return None;
        }
        ids.push(id);
        next = text_end.checked_add(1)?;
    }
    (next == end).then_some(ids)
}

/// The identifiers of the copies a pattern object lists, in stored order. The
/// count is the one position from which the items run to the trailer.
fn copy_list(bytes: &[u8]) -> Option<Vec<u32>> {
    let last = bytes
        .len()
        .checked_sub(LIST_TRAILER_LEN + LIST_GAP_LEN + 4 + LIST_ITEM_FIXED + 1)?;
    let mut found = None;
    for at in 0..=last {
        if let Some(ids) = copy_list_at(bytes, at) {
            if found.is_some() {
                return None;
            }
            found = Some(ids);
        }
    }
    found
}

fn seed_selection(seeds: &[OccurrenceId]) -> Result<OrderedSelection, String> {
    let picks = seeds
        .iter()
        .map(|seed| Picked {
            target: PickTarget::Component,
            context: Some(PickContext::Occurrence(OccurrencePath(vec![PathStep {
                occurrence: StepRef::Occurrence(seed.clone()),
                configuration: None,
            }]))),
            native: None,
            domain: None,
            witness: None,
            resolved: None,
            resolution: None,
        })
        .collect();
    Ok(Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(picks).map_err(|_| "the seed selection is invalid".to_owned())?,
        ),
        native: None,
    })
}

/// The profile of the layout sketch that holds the pattern-2d object `id`.
fn layout_profile(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<u32> {
    cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(PROFILE_CLASS))
        .map(|object| object.id)
        .find(|&profile| {
            profile_members(cluster, types, profile).is_some_and(|members| members.contains(&id))
        })
}

/// The offset `E` of the parameters of a layout's pattern-2d object. An object
/// without the anchor text takes the offset of a part pattern (§8.1), and its
/// counts and steps must be those of `pattern`.
fn parameter_base(object: &Object<'_>, pattern: &PatternObject) -> Result<usize, String> {
    if let Some(base) = object
        .bytes
        .windows(PARAMETER_ANCHOR.len())
        .position(|window| window == PARAMETER_ANCHOR)
        .and_then(|at| at.checked_add(PARAMETER_ANCHOR.len()))
        .and_then(|end| end.checked_add(PARAMETER_BASE_AFTER_ANCHOR))
    {
        return Ok(base);
    }
    let base = crate::patterns::parameter_base(object)?;
    let (counts, steps) = pattern_parameters(object, base)?;
    if counts != pattern.counts || steps.map(f64::to_bits) != pattern.steps.map(f64::to_bits) {
        return Err("the layout parameters are not those of the pattern object".to_owned());
    }
    Ok(base)
}

fn native_key(name: &str) -> Result<CodecName, String> {
    CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)
        .ok_or_else(|| format!("the option name {name} is invalid"))
}

/// The layout of an assembly pattern.
enum Layout {
    /// The layout of a sketch of this document.
    Sketch(PatternLayout),
    /// A circular layout behind a link.
    Linked(Turns),
}

impl Layout {
    fn is_circular(&self) -> bool {
        matches!(
            self,
            Self::Linked(_) | Self::Sketch(PatternLayout::Circular(_))
        )
    }
}

/// The class of the object `id`.
fn class_of<'t>(cluster: &Cluster<'_>, types: &'t TypeTable, id: u32) -> &'t str {
    cluster
        .object(id)
        .and_then(|object| types.class_name(object.form, object.flags))
        .unwrap_or("unknown")
}

/// Why the pattern with the linked layout object `id` does not read.
fn linked_reason(cluster: &Cluster<'_>, types: &TypeTable, id: u32, reason: &str) -> String {
    format!(
        "the layout object {id:#x} is a link of class {}, and {reason}",
        class_of(cluster, types, id)
    )
}

/// The layout of the pattern object `object` (§9.14), whose fields are
/// `pattern`.
fn pattern_layout(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    pattern: &PatternObject,
) -> Result<Layout, String> {
    let id = pattern.layout;
    let parameters = cluster
        .object(id)
        .ok_or_else(|| format!("the layout object {id:#x} is not in the cluster"))?;
    match types.class_name(parameters.form, parameters.flags) {
        Some(PATTERN_2D_CLASS) => {}
        Some(class) if LINK_CLASSES.contains(&class) => {
            return pattern
                .turns(object)
                .map(Layout::Linked)
                .map_err(|reason| linked_reason(cluster, types, id, &reason));
        }
        class => {
            return Err(format!(
                "the layout object {id:#x} of class {} states no known layout",
                class.unwrap_or("unknown")
            ));
        }
    }
    let profile = layout_profile(cluster, types, parameters.id)
        .ok_or_else(|| "no layout profile holds the pattern parameters".to_owned())?;
    let frame = profile_frame(cluster, types, profile)
        .ok_or_else(|| "the layout profile frame does not read".to_owned())?;
    let base = parameter_base(&parameters, pattern)?;
    sketch_layout(cluster, types, &frame, &parameters, base).map(Layout::Sketch)
}

/// The copy references that the copy object `copy` names, in the order of
/// `seeds`.
fn copy_references(copy: &Object<'_>, seeds: &[u32]) -> Result<Vec<u32>, String> {
    if seeds.len() == 1 {
        return Ok(vec![word(
            copy,
            asm_pattern_occurrence::REFERENCE,
            "reference",
        )?]);
    }
    let count = word(copy, asm_pattern_occurrence::SEED_COUNT, "seed count")?;
    if usize::try_from(count) != Ok(seeds.len()) {
        return Err("its seed count is not that of the pattern".to_owned());
    }
    let mut copies = BTreeMap::new();
    for index in 0..seeds.len() {
        let at = index
            .checked_mul(asm_pattern_occurrence_seed::LEN)
            .and_then(|bytes| bytes.checked_add(asm_pattern_occurrence::SEED))
            .ok_or_else(|| "an offset overflows".to_owned())?;
        let reference = at
            .checked_add(asm_pattern_occurrence_seed::REFERENCE)
            .ok_or_else(|| "an offset overflows".to_owned())?;
        copies.insert(word(copy, at, "seed")?, word(copy, reference, "reference")?);
    }
    seeds
        .iter()
        .map(|seed| {
            copies
                .get(seed)
                .copied()
                .ok_or_else(|| format!("it names no copy of the seed {seed:#x}"))
        })
        .collect()
}

/// One copy of a pattern.
struct PatternCopy {
    /// The copy of each seed.
    references: Vec<u32>,
    /// The stored index along the first run.
    first: u32,
    /// The instance coordinates, which count from the seed.
    coordinates: Vec<i32>,
}

/// `index` counted from the seed's index `seed`.
fn from_seed(index: u32, seed: u32, what: &str) -> Result<i32, String> {
    i64::from(index)
        .checked_sub(i64::from(seed))
        .and_then(|offset| i32::try_from(offset).ok())
        .ok_or_else(|| format!("the {what} index is too large"))
}

/// The copy that the object `id` states.
fn read_copy(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
    pattern: &PatternObject,
    circular: bool,
) -> Result<PatternCopy, String> {
    let copy = cluster
        .object(id)
        .filter(|found| types.class_name(found.form, found.flags) == Some(COPY_CLASS))
        .ok_or_else(|| format!("the copy {id:#x} is not a {COPY_CLASS}"))?;
    let references = copy_references(&copy, &pattern.seeds)?;
    let first = word(&copy, asm_pattern_occurrence::FIRST_INDEX, "first index")?;
    let second = word(&copy, asm_pattern_occurrence::SECOND_INDEX, "second index")?;
    let [first_seed, second_seed] = pattern.seed_index;
    let mut coordinates = vec![from_seed(first, first_seed, "first")?];
    if !circular {
        coordinates.push(from_seed(second, second_seed, "second")?);
    }
    Ok(PatternCopy {
        references,
        first,
        coordinates,
    })
}

/// The stored placement of the reference object `id`.
fn reference_placement(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Result<Transform, String> {
    super::read_occurrence(cluster, types, id)?.transform
}

/// Check that each reference of `copy` stands at its seed turned by the member
/// placement of the copy's index.
fn check_turn(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    pattern: &PatternObject,
    turns: &Turns,
    copy: &PatternCopy,
) -> Result<(), String> {
    let member = turns
        .member(copy.first, pattern.seed_index[0])
        .ok_or_else(|| format!("the pattern stores no placement for index {}", copy.first))?;
    for (&seed, &reference) in pattern.seeds.iter().zip(&copy.references) {
        let expected = member
            .compose(reference_placement(cluster, types, seed)?)
            .map_err(|_| "a placement is not finite".to_owned())?;
        if !agrees(&reference_placement(cluster, types, reference)?, &expected) {
            return Err(format!(
                "the copy {reference:#x} does not stand at its place in the pattern"
            ));
        }
    }
    Ok(())
}

/// The native layout of a circular pattern of `count` members `step` apart.
fn circular_layout(
    count: u32,
    step: Angle,
    native_options: &mut NativeOptions,
) -> Result<PatternLayout, String> {
    native_options.insert(
        native_key("count")?,
        NativeOption::Integer(Dimension::Literal(i64::from(count))),
    );
    native_options.insert(
        native_key("step")?,
        NativeOption::Angle(Dimension::Literal(step)),
    );
    Ok(PatternLayout::Native(
        NonBlankString::new("circular".to_owned())
            .ok_or_else(|| "the layout name is blank".to_owned())?,
    ))
}

/// The component pattern of the pattern object `object`.
fn read_pattern(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    occurrences: &BTreeMap<u32, OccurrenceId>,
    losses: &mut Vec<LossNote>,
) -> Result<Feature, String> {
    let pattern = PatternObject::read(object)?;
    let seeds = pattern
        .seeds
        .iter()
        .map(|seed| {
            occurrences
                .get(seed)
                .cloned()
                .ok_or_else(|| format!("the seed {seed:#x} is not a stated occurrence"))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let layout = pattern_layout(cluster, types, object, &pattern)?;
    let circular = layout.is_circular();
    let linked = matches!(layout, Layout::Linked(_));
    let listed = copy_list(object.bytes).ok_or_else(|| "the copy list does not read".to_owned())?;
    let copies: Vec<_> = listed
        .into_iter()
        .map(|id| (id, read_copy(cluster, types, id, &pattern, circular)))
        .collect();
    let mut native_options = NativeOptions::new();
    let layout = match layout {
        Layout::Sketch(PatternLayout::Circular(circle)) => {
            let Spacing::Pitch {
                count: Some(Dimension::Literal(count)),
                pitch: Some(Dimension::Literal(step)),
            } = circle.angular.spacing
            else {
                return Err("the circular layout states no literal count and step".to_owned());
            };
            circular_layout(count, step, &mut native_options)?
        }
        Layout::Sketch(layout) => layout,
        Layout::Linked(turns) => {
            for copy in copies.iter().filter_map(|(_, copy)| copy.as_ref().ok()) {
                check_turn(cluster, types, &pattern, &turns, copy)
                    .map_err(|reason| linked_reason(cluster, types, pattern.layout, &reason))?;
            }
            native_options.insert(
                native_key("seed_index")?,
                NativeOption::Integer(Dimension::Literal(i64::from(pattern.seed_index[0]))),
            );
            circular_layout(turns.count, turns.step, &mut native_options)?
        }
    };
    let mut instances = Vec::new();
    let mut indices = BTreeSet::new();
    let mut unstated = None;
    for (id, copy) in copies {
        let PatternCopy {
            references,
            coordinates,
            ..
        } = match copy {
            Ok(copy) => copy,
            Err(reason) => {
                losses.push(note(format!(
                    "copy {id:#x} does not read: {reason}; it is left out of the pattern"
                )));
                unstated = Some(Unstated::Members);
                continue;
            }
        };
        if coordinates.iter().all(|&coordinate| coordinate == 0)
            || !indices.insert(coordinates.clone())
        {
            losses.push(note(format!(
                "the copy {id:#x} repeats instance index {coordinates:?}; it is left out of the \
                 pattern"
            )));
            continue;
        }
        let stated: Result<Vec<_>, u32> = references
            .iter()
            .map(|reference| occurrences.get(reference).cloned().ok_or(*reference))
            .collect();
        let stated = match stated {
            Ok(stated) => stated,
            Err(reference) => {
                losses.push(note(format!(
                    "the copy {id:#x} names occurrence {reference:#x}, which is not stated; the \
                     copy is left out of the pattern"
                )));
                unstated = Some(Unstated::Members);
                continue;
            }
        };
        instances.push(ComponentInstance {
            index: InstanceIndex(coordinates),
            occurrences: stated,
        });
    }
    let seeds = seed_selection(&seeds)?;
    if linked {
        losses.push(SolidEdgeLossCode::AssemblyPatternSourceUnread.note(format!(
            "pattern object {:#x} takes its layout through the link object {:#x} of class {}, \
             whose source is not read; its count, step and copies are transferred",
            object.id,
            pattern.layout,
            class_of(cluster, types, pattern.layout)
        )));
    }
    Ok(Feature {
        id: feature_id(object.id),
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation: FeatureOperation::ComponentPattern(Box::new(ComponentPattern {
                seeds,
                layout,
                instances,
                native_options,
                source_settings: NativeOptions::new(),
            })),
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        unstated,
        native_ref: None,
    })
}

/// The role byte of a copy's reference (§9.2).
const COPY_ROLE: u8 = 0x40;
/// The class of an occurrence.
const REFERENCE_CLASS: &str = "CLSID_JAsmReference";

/// The reference objects that are not occurrences (§9.14): the references with
/// the copy role that no copy object, the first of its index in its pattern,
/// names.
pub(super) fn stale_references(cluster: &Cluster<'_>, types: &TypeTable) -> BTreeSet<u32> {
    let mut live = BTreeSet::new();
    let mut repeated = BTreeSet::new();
    // False once a copy list or a listed copy does not read: a reference that
    // no read copy names can then still be a copy's.
    let mut complete = true;
    for pattern in cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(PATTERN_CLASS))
    {
        let (Some(list), Ok(fields)) = (copy_list(pattern.bytes), PatternObject::read(&pattern))
        else {
            complete = false;
            continue;
        };
        // A circular pattern keys its copies by the first index alone, as
        // `read_pattern` does; a pattern whose layout does not read keys them
        // by both.
        let circular = pattern_layout(cluster, types, &pattern, &fields)
            .is_ok_and(|layout| layout.is_circular());
        let [first_seed, second_seed] = fields.seed_index;
        let seed_key = (first_seed, if circular { 0 } else { second_seed });
        let mut seen = BTreeSet::new();
        for id in list {
            let Some(copy) = cluster
                .object(id)
                .filter(|found| types.class_name(found.form, found.flags) == Some(COPY_CLASS))
            else {
                complete = false;
                continue;
            };
            let (Ok(references), Ok(first), Ok(second)) = (
                copy_references(&copy, &fields.seeds),
                word(&copy, asm_pattern_occurrence::FIRST_INDEX, "first index"),
                word(&copy, asm_pattern_occurrence::SECOND_INDEX, "second index"),
            ) else {
                complete = false;
                continue;
            };
            let key = (first, if circular { 0 } else { second });
            if key != seed_key && seen.insert(key) {
                live.extend(references);
            } else {
                repeated.extend(references);
            }
        }
    }
    cluster
        .objects()
        .filter(|object| {
            types.class_name(object.form, object.flags) == Some(REFERENCE_CLASS)
                && object.bytes.get(assembly_reference::ROLE) == Some(&COPY_ROLE)
                && !live.contains(&object.id)
                && (complete || repeated.contains(&object.id))
        })
        .map(|object| object.id)
        .collect()
}

/// State the patterns of the assembly on `root`. `occurrences` maps the
/// object of each stated occurrence to its identity.
pub(super) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    occurrences: &BTreeMap<u32, OccurrenceId>,
    root: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let mut features = Vec::new();
    let has_pattern = cluster
        .objects()
        .any(|object| types.class_name(object.form, object.flags) == Some(PATTERN_CLASS));
    if has_pattern && holds_assumed_class(cluster, types, |_| true) {
        charge_legacy_operands(losses);
    }
    for object in cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(PATTERN_CLASS))
    {
        match read_pattern(cluster, types, &object, occurrences, losses) {
            Ok(feature) => features.push(feature),
            Err(reason) => losses.push(note(format!(
                "pattern object {:#x} does not read: {reason}; it is not transferred",
                object.id
            ))),
        }
    }
    if features.is_empty() {
        return;
    }
    let id = ContainerId::from(cadmpeg_ir::ids::Identity::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "container"),
        cadmpeg_ir::identity_key!("assembly-patterns"),
    ));
    ir.design.containers.push(Container::Ordered {
        id: id.clone(),
        name: None,
        kind: OrderedKind::Timeline,
        members: features
            .iter()
            .map(|feature| Member::Feature(feature.id.clone()))
            .collect(),
        folders: Vec::new(),
        rollback: None,
        placement: None,
    });
    if let Some(scope) = ir
        .design
        .scopes
        .iter_mut()
        .find(|scope| &scope.definition == root)
    {
        scope.roots.push(id);
    } else {
        ir.design.scopes.push(DesignScope {
            definition: root.clone(),
            roots: vec![id],
            active_configuration: None,
            active_arrangements: BTreeSet::new(),
            occurrences: BTreeMap::new(),
            current: Vec::new(),
            unproduced: BTreeSet::new(),
            unstated: None,
        });
    }
    ir.design.features.extend(features);
}

#[cfg(test)]
mod tests;
