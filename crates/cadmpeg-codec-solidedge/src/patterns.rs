// SPDX-License-Identifier: Apache-2.0
//! Patterns and mirrors (`docs/formats/solidedge.md` §8), stated on the
//! feature's design operation.
//!
//! A `CLSID_JMGroup` feature whose parameters do not resolve, or hold a value
//! the specification does not state, stays unresolved and adds
//! `feature.pattern-unread`. A pattern states its instances as the pattern's
//! result only. The instances of a circular pattern turn counter-clockwise
//! about the profile normal, which is a positive step about the axis
//! direction. Stored lengths are metres and stored angles are radians; the
//! design states millimetres.

mod group_operands;

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::{kinds, AxisValue, Construction, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::InstanceIndex;
use cadmpeg_ir::design::ops::body::{
    InstanceChange, InstanceOverride, Pattern, PatternInstances, PatternSeeds,
};
use cadmpeg_ir::design::ops::shared::{
    CircularLayout, LinearLayout, LinearRun, MirrorLayout, PatternLayout, PatternRun, RunSides,
    Spacing,
};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OrderedSelection, PickTarget, Picked, Picks, Selection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use crate::construction;
use crate::extents::{model_point, named, real_at, slot, MM_PER_M, PART_CLASS};
use crate::features::part_groups::{mirror_group as mirror_group_of, MirrorGroup};
use crate::features::{feature_id, function_span, Kind, Listed, GROUP_CLASS};
use crate::layout::{
    arc_2d, fast_mirror_slots, fast_pattern_slots, group_mirror_slots, line_2d, mirror_group,
    pattern_group, pattern_group_older, pattern_occurrence, pattern_occurrence_older,
    smart_pattern_slots, user_pattern_slots,
};
use crate::loss::SolidEdgeLossCode;
use crate::proxy::counted_name_end;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{profile_frame, profile_members, sweep_list, PROFILE_AFTER_NAME_SHORT};

/// The function of the part that stores a pattern's profile (§8.1).
const FAST_PATTERN_FUNCTION: &str = "JMFastPatternFunction";
/// The function of a fast-mirror part.
const FAST_MIRROR_FUNCTION: &str = "JMFastMirrorFunction";
/// The functions that a group stores in its own object (§8.1), with their zero
/// bytes.
const SMART_PATTERN_FUNCTION: &[u8] = b"JMSmartPatternFunction\0";
const MIRROR_FUNCTION: &[u8] = b"JMMirrorCopyFunction\0";
const USER_PATTERN_FUNCTION: &[u8] = b"JMUserDefinedPatternFunction\0";
/// The first and the last word of a counted object list (§8.1).
const LIST_TAG: u32 = 0x8000_0010;
const LIST_MARK: u32 = 0x8000_0000;
/// The class of the pattern parameters.
const PATTERN_2D_CLASS: &str = "CLSID_JPattern2d";
/// The classes of the sketch geometry a pattern references.
const LINE_CLASS: &str = "CLSID_JLine2d";
const ARC_CLASS: &str = "CLSID_JArc2d";
/// Object offset of the word that precedes the mirror plane identifier for a
/// group of no seeds; the identifier stands at this offset plus 4 per seed
/// (§8.2).
const MIRROR_PLANE_BASE: usize = 325;
/// Object offset of the copy-list identifier of a mirror of no seeds; the
/// identifier stands at this offset plus 4 per seed (§8.2). In a smart
/// pattern, each occurrence after the second moves it further (§8.3).
pub(crate) const MIRROR_COPIES_BASE: usize = 106;
/// The class of a mirror plane and of a limiting plane.
pub(crate) const PLANE_CLASS: &str = "ReferencePlaneObject";

/// The class GUID `{0145EEC0-1602-11CE-B7EE-08003601E53B}` in stored byte
/// order, after whose last occurrence in a pattern object the parameters
/// stand (§8.1).
const PATTERN_GUID: [u8; 16] = [
    0xc0, 0xee, 0x45, 0x01, 0x02, 0x16, 0xce, 0x11, 0xb7, 0xee, 0x08, 0x00, 0x36, 0x01, 0xe5, 0x3b,
];
/// Bytes from the end of the GUID to each pattern parameter (§8.1).
const KIND_AFTER_GUID: usize = 14;
const FIRST_COUNT_AFTER_GUID: usize = 26;
const SECOND_COUNT_AFTER_GUID: usize = 30;
const FIRST_STEP_AFTER_GUID: usize = 34;
const SECOND_STEP_AFTER_GUID: usize = 42;
/// Bytes from the end of the GUID to the entry count of the occurrence table,
/// and to its first entry (§8.1).
const TABLE_COUNT_AFTER_GUID: usize = 74;
const TABLE_AFTER_GUID: usize = 78;
/// Bytes of one entry of the occurrence table.
const TABLE_ENTRY_LEN: usize = 12;
/// Bytes from the parameter offset of the older pattern object to its occurrence
/// table, and of one entry of that table.
const OLDER_TABLE_AFTER_BASE: usize = 70;
const OLDER_TABLE_ENTRY_LEN: usize = 8;
/// Bytes by which the parameters of the older pattern object come earlier (§8.1).
const OLDER_PARAMETER_SHIFT: usize = 8;
/// The pattern kinds (§8.1).
const KIND_RECTANGULAR: u32 = 1;
const KIND_CIRCULAR: u32 = 2;

/// The first two words of a reference triple (§8.1).
const REFERENCE_TAG: u32 = 0x10;
const REFERENCE_MARK: u32 = 0x8000_0000;
/// Bytes of one word, and of one reference triple.
const WORD: usize = 4;
const TRIPLE: usize = 12;
/// Bytes of one `f64`.
const REAL: usize = 8;

fn word(object: &Object<'_>, at: usize, what: &str) -> Result<u32, String> {
    View::u32_le_at(object.bytes, at)
        .ok_or_else(|| format!("the group object is too short for the {what}"))
}

/// The feature `id` names, listed before the group object `group`.
fn seed_of(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: u32,
    id: u32,
) -> Result<u32, String> {
    if listed
        .iter()
        .take_while(|entry| entry.object != group)
        .any(|entry| {
            entry.object == id && !matches!(entry.kind, Kind::Folder(_) | Kind::Unreadable)
        })
    {
        Ok(id)
    } else {
        let (_, class) = named(cluster, types, id, "seed")?;
        Err(format!(
            "the seed {id:#x} of class {class} is not a readable feature listed before the group"
        ))
    }
}

/// The identifiers of the counted object list whose header is at `at` (§8.1).
fn object_list(object: &Object<'_>, at: usize, what: &str) -> Result<Vec<u32>, String> {
    let word_at = |offset: usize| {
        at.checked_add(offset)
            .and_then(|at| View::u32_le_at(object.bytes, at))
    };
    if word_at(0) != Some(LIST_TAG) || word_at(2 * WORD) != Some(LIST_MARK) {
        return Err(format!("the object holds no {what} list"));
    }
    let (ids, _) = sweep_list(object.bytes, at)
        .ok_or_else(|| format!("the {what} list does not fit in the object"))?;
    if ids.is_empty() {
        return Err(format!("the {what} list is empty"));
    }
    Ok(ids)
}

/// The members of the user-defined pattern group `id` (§8.1). `None` for
/// another object.
fn user_pattern_members(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Option<Result<Vec<u32>, String>> {
    let group = cluster
        .object(id)
        .filter(|group| types.class_name(group.form, group.flags) == Some(GROUP_CLASS))?;
    let end = counted_name_end(group.bytes, USER_PATTERN_FUNCTION)?;
    let list = end.checked_add(user_pattern_slots::MEMBERS)?;
    Some(object_list(&group, list, "member"))
}

/// The listed features that the seed identifiers `ids` of the group `group`
/// name. A user-defined pattern group stands for its members, or for itself
/// where the navigator lists it and not each member (§8.1). Each such reading
/// adds a loss to `assumed`.
fn listed_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: u32,
    ids: &[u32],
    assumed: &mut Vec<LossNote>,
) -> Result<Vec<u32>, String> {
    let seed = |id: u32| seed_of(cluster, types, listed, group, id);
    let mut read = BTreeSet::new();
    let mut found = Vec::new();
    for &id in ids {
        if !read.insert(id) {
            return Err(format!("the seed {id:#x} is stored twice"));
        }
        let features = match user_pattern_members(cluster, types, id) {
            Some(members) => {
                let members = members.and_then(|members| {
                    members.into_iter().map(seed).collect::<Result<Vec<_>, _>>()
                });
                let (features, reading) = match members {
                    Ok(members) => (members, "its members"),
                    Err(reason) => (vec![seed(id).map_err(|_| reason)?], "the group itself"),
                };
                assumed.push(
                    SolidEdgeLossCode::FeaturePatternSeedGroupAssumed.note(format!(
                    "the user-defined pattern group {id:#x} in the seed list of feature object \
                     {group:#x} is read as {reading}"
                )),
                );
                features
            }
            None => vec![seed(id)?],
        };
        for feature in features {
            if !found.contains(&feature) {
                found.push(feature);
            }
        }
    }
    Ok(found)
}

fn seeds(ids: &[u32]) -> Result<PatternSeeds, String> {
    let picks = ids
        .iter()
        .map(|&id| Picked {
            target: PickTarget::FeatureResult(feature_id(id)),
            context: None,
            native: None,
            domain: None,
            witness: None,
            resolved: None,
            resolution: None,
        })
        .collect();
    let features: OrderedSelection = Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(picks).map_err(|_| "the seed selection is invalid".to_owned())?,
        ),
        native: None,
    };
    Ok(PatternSeeds::Features {
        features,
        method: None,
    })
}

/// The occurrences that the table of a pattern object states (§8.1).
struct Occurrences {
    /// The first and the second count.
    counts: [usize; 2],
    /// The grid position of each suppressed occurrence.
    suppressed: Vec<[usize; 2]>,
    source: OccurrenceSource,
}

/// What states the suppressed occurrences of a pattern object (§8.1).
#[derive(Clone, Copy)]
enum OccurrenceSource {
    /// The occurrence table.
    Table,
    /// The occurrence table of an older object, whose suppression word is an
    /// assumption.
    OlderTable,
    /// No table reads. All occurrences are made by assumption.
    Unread,
}

impl Occurrences {
    /// Whether each occurrence after the first is made, in table order.
    fn made(&self) -> impl Iterator<Item = bool> + '_ {
        let [first, second] = self.counts;
        (0..first)
            .flat_map(move |i| (0..second).map(move |j| [i, j]))
            .skip(1)
            .map(|at| !self.suppressed.contains(&at))
    }

    /// The overrides that leave the suppressed occurrences out of `layout`.
    fn skipped(&self, layout: &PatternLayout) -> Result<Vec<InstanceOverride>, String> {
        let two_runs = matches!(layout, PatternLayout::Linear(linear) if linear.second.is_some());
        let coordinate = |value: usize| {
            i32::try_from(value).map_err(|_| "an occurrence index is too large".to_owned())
        };
        self.suppressed
            .iter()
            .map(|&[i, j]| {
                let index = if two_runs {
                    vec![coordinate(i)?, coordinate(j)?]
                } else if j == 0 {
                    vec![coordinate(i)?]
                } else {
                    return Err("a pattern of one run states a second index".to_owned());
                };
                Ok(InstanceOverride {
                    index: InstanceIndex(index),
                    change: InstanceChange::Skipped,
                })
            })
            .collect()
    }
}

/// The occurrence table of the pattern object `object`, whose parameters stand
/// at the offset `base` (§8.1). The entries run over the second index first.
fn occurrence_table(object: &Object<'_>, base: usize) -> Result<Occurrences, String> {
    let unread = || "the occurrence table of the pattern object does not read".to_owned();
    let at = |offset: usize| base.checked_add(offset).ok_or_else(unread);
    let number = |offset: usize| {
        View::u32_le_at(object.bytes, at(offset)?)
            .and_then(|value| usize::try_from(value).ok())
            .ok_or_else(unread)
    };
    let counts = [
        number(FIRST_COUNT_AFTER_GUID)?,
        number(SECOND_COUNT_AFTER_GUID)?,
    ];
    let total = counts[0].checked_mul(counts[1]).ok_or_else(unread)?;
    if total == 0 || number(TABLE_COUNT_AFTER_GUID)? != total {
        return Err(unread());
    }
    let mut suppressed = Vec::new();
    let mut entry = at(TABLE_AFTER_GUID)?;
    for index in 0..total {
        let field = |offset: usize| entry.checked_add(offset).ok_or_else(unread);
        let half = |offset: usize| {
            View::u16_le_at(object.bytes, field(offset)?)
                .map(usize::from)
                .ok_or_else(unread)
        };
        let flag = |offset: usize| View::u32_le_at(object.bytes, field(offset)?).ok_or_else(unread);
        let position = [
            half(pattern_occurrence::FIRST_INDEX)?,
            half(pattern_occurrence::SECOND_INDEX)?,
        ];
        if position != [index / counts[1], index % counts[1]] {
            return Err(unread());
        }
        match (
            flag(pattern_occurrence::FIRST_FLAG)?,
            flag(pattern_occurrence::SECOND_FLAG)?,
        ) {
            (0, 0) => {}
            (1, 1) if index != 0 => suppressed.push(position),
            _ => return Err(unread()),
        }
        entry = field(TABLE_ENTRY_LEN)?;
    }
    Ok(Occurrences {
        counts,
        suppressed,
        source: OccurrenceSource::Table,
    })
}

/// The suppressed occurrences that the table of an older pattern object states
/// (§8.1). `None` where the entries do not run over the grid of `counts` or a
/// suppression word is not 0 or 1.
fn older_suppressed(
    object: &Object<'_>,
    base: usize,
    counts: [usize; 2],
) -> Option<Vec<[usize; 2]>> {
    let mut suppressed = Vec::new();
    let mut entry = base.checked_add(OLDER_TABLE_AFTER_BASE)?;
    let total = counts[0].checked_mul(counts[1])?;
    if total == 0 {
        return None;
    }
    for index in 0..total {
        let half = |offset: usize| {
            View::u16_le_at(object.bytes, entry.checked_add(offset)?).map(usize::from)
        };
        let position = [
            half(pattern_occurrence_older::FIRST_INDEX)?,
            half(pattern_occurrence_older::SECOND_INDEX)?,
        ];
        if position != [index / counts[1], index % counts[1]] {
            return None;
        }
        let flag = entry.checked_add(pattern_occurrence_older::FLAG)?;
        match View::u32_le_at(object.bytes, flag)? {
            0 => {}
            1 if index != 0 => suppressed.push(position),
            _ => return None,
        }
        entry = entry.checked_add(OLDER_TABLE_ENTRY_LEN)?;
    }
    Some(suppressed)
}

fn pattern(
    seeds: PatternSeeds,
    layout: PatternLayout,
    skipped: Vec<InstanceOverride>,
) -> FeatureOperation {
    FeatureOperation::Pattern(Box::new(Pattern {
        seeds,
        layout,
        instances: PatternInstances::Implicit(skipped),
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    }))
}

fn finite_point(at: Vector3) -> Result<FinitePoint3, String> {
    FinitePoint3::new(Point3::new(at.x, at.y, at.z))
        .ok_or_else(|| "a stored point is not finite".to_owned())
}

/// The reference triples of a pattern object that name a curve of `class`, as
/// the curve objects in stored order.
fn referenced<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    object: &Object<'_>,
    class: &str,
) -> Vec<Object<'a>> {
    let bytes = object.bytes;
    let mut found = Vec::new();
    let mut at = 0_usize;
    while at < bytes.len() {
        let word_at = |offset: usize| {
            at.checked_add(offset)
                .and_then(|next| View::u32_le_at(bytes, next))
        };
        let triple = (word_at(0), word_at(WORD)) == (Some(REFERENCE_TAG), Some(REFERENCE_MARK));
        let id = word_at(2 * WORD).filter(|_| triple);
        if let Some(curve) = id.and_then(|id| cluster.object(id)) {
            if types.class_name(curve.form, curve.flags) == Some(class) {
                found.push(curve);
            }
        }
        let step = if id.is_some() { TRIPLE } else { 1 };
        let Some(next) = at.checked_add(step) else {
            break;
        };
        at = next;
    }
    found
}

/// The unit model-space direction from the profile point `from` to `to`.
fn run_direction(
    frame: &FrameValue,
    from: [f64; 2],
    to: [f64; 2],
) -> Result<Construction<kinds::Direction>, String> {
    let start = model_point(frame, from[0] * MM_PER_M, from[1] * MM_PER_M);
    let end = model_point(frame, to[0] * MM_PER_M, to[1] * MM_PER_M);
    let resolved = UnitVector3::normalized(Vector3::new(
        end.x - start.x,
        end.y - start.y,
        end.z - start.z,
    ))
    .ok_or_else(|| "a pattern line has no direction".to_owned())?;
    Ok(Construction::<kinds::Direction> {
        resolved: Some(resolved),
        ..construction::empty()
    })
}

/// The profile coordinates stored at `at` and `at` + 8.
fn pair(object: &Object<'_>, at: usize, what: &str) -> Result<[f64; 2], String> {
    let second = at
        .checked_add(REAL)
        .ok_or_else(|| "an offset overflows".to_owned())?;
    Ok([real_at(object, at, what)?, real_at(object, second, what)?])
}

fn count(value: u32, what: &str) -> Result<Dimension<u32>, String> {
    if value == 0 {
        return Err(format!("the {what} count is zero"));
    }
    Ok(Dimension::Literal(value))
}

fn run<Q>(count: Dimension<u32>, pitch: Dimension<Q>) -> PatternRun<Q> {
    PatternRun {
        spacing: Spacing::Pitch {
            count: Some(count),
            pitch: Some(pitch),
        },
        sides: Some(RunSides::One),
        seed: None,
        increments: Vec::new(),
    }
}

fn linear_run(
    frame: &FrameValue,
    line: &Object<'_>,
    count: Dimension<u32>,
    metres: f64,
    what: &str,
) -> Result<LinearRun, String> {
    let from = pair(line, line_2d::X0, "pattern line")?;
    let to = pair(line, line_2d::X1, "pattern line")?;
    let pitch = metres * MM_PER_M;
    if !(pitch.is_finite() && pitch > 0.0) {
        return Err(format!("the {what} spacing {metres} is not positive"));
    }
    Ok(LinearRun {
        direction: run_direction(frame, from, to)?,
        run: run(
            count,
            Dimension::Literal(
                Length::new(pitch).ok_or_else(|| format!("the {what} spacing is not finite"))?,
            ),
        ),
    })
}

/// The offset of the seed identifier of a pattern group whose carrier is
/// `part`. The older group form stores both identifiers later (§8.1).
fn seed_offset(group: &Object<'_>, part: u32) -> usize {
    let names_part = |at| View::u32_le_at(group.bytes, at) == Some(part);
    if !names_part(pattern_group::FAST_PATTERN_PART)
        && names_part(pattern_group_older::FAST_PATTERN_PART)
    {
        pattern_group_older::SEED
    } else {
        pattern_group::SEED
    }
}

/// A group that repeats its seeds by a pattern profile (§8.1).
enum PatternGroup<'a> {
    /// The group, and the end of its function name.
    Smart(Object<'a>, usize),
    /// The group, its function part, and the end of the part's function name.
    Fast(Object<'a>, Object<'a>, usize),
}

impl PatternGroup<'_> {
    fn seeds(
        &self,
        cluster: &Cluster<'_>,
        types: &TypeTable,
        listed: &[Listed],
        assumed: &mut Vec<LossNote>,
    ) -> Result<Vec<u32>, String> {
        match self {
            Self::Smart(group, end) => {
                let list = end
                    .checked_add(smart_pattern_slots::SEEDS)
                    .ok_or_else(|| "the seed list offset overflows".to_owned())?;
                let ids = object_list(group, list, "seed")?;
                listed_seeds(cluster, types, listed, group.id, &ids, assumed)
            }
            Self::Fast(group, part, end) => {
                fast_pattern_seeds(cluster, types, listed, group, part, *end, assumed)
            }
        }
    }

    fn layout(
        &self,
        cluster: &Cluster<'_>,
        types: &TypeTable,
    ) -> Result<(PatternLayout, Occurrences), String> {
        let profile = match self {
            Self::Smart(group, end) => slot(group, *end, smart_pattern_slots::PROFILE)?,
            Self::Fast(_, part, end) => slot(part, *end, PROFILE_AFTER_NAME_SHORT)?,
        };
        profile_layout(cluster, types, profile)
    }
}

/// The pattern group that the navigator lists as `id`.
fn pattern_group_of<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    listed: &[Listed],
    id: u32,
) -> Option<PatternGroup<'a>> {
    if !listed
        .iter()
        .any(|entry| entry.object == id && entry.kind == Kind::Group)
    {
        return None;
    }
    let group = cluster.object(id)?;
    if let Some(end) = counted_name_end(group.bytes, SMART_PATTERN_FUNCTION) {
        return Some(PatternGroup::Smart(group, end));
    }
    let (part, end) = group_function_part(cluster, types, &group)?;
    function_span(&part)
        .is_some_and(|(function, _)| function == FAST_PATTERN_FUNCTION)
        .then_some(PatternGroup::Fast(group, part, end))
}

/// The fast-pattern group before the group object `group` whose function part
/// is `id`.
fn fast_pattern_of(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: u32,
    id: u32,
) -> Option<u32> {
    listed
        .iter()
        .take_while(|entry| entry.object != group)
        .map(|entry| entry.object)
        .find(|&source| {
            matches!(
                pattern_group_of(cluster, types, listed, source),
                Some(PatternGroup::Fast(_, part, _)) if part.id == id
            )
        })
}

/// The seeds of a fast pattern: the seed list of its function part, or the seed
/// that the group names where the part holds no list (§8.1).
fn fast_pattern_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
    assumed: &mut Vec<LossNote>,
) -> Result<Vec<u32>, String> {
    let named = word(group, seed_offset(group, part.id), "seed");
    let list = end
        .checked_add(fast_pattern_slots::SEEDS)
        .and_then(|at| object_list(part, at, "seed").ok());
    let Some(stored) = list else {
        return Ok(vec![seed_of(cluster, types, listed, group.id, named?)?]);
    };
    let named = named?;
    if !stored.contains(&named) {
        return Err(format!(
            "the seed list of the pattern part leaves out the seed {named:#x} of the group"
        ));
    }
    stated_seeds(cluster, types, listed, group.id, &stored, assumed)
}

/// The pattern of a group whose `JMFastPatternFunction` part is `part` (§8.1).
fn read_pattern(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let source = PatternGroup::Fast(*group, *part, end);
    let ids = source.seeds(cluster, types, listed, assumed)?;
    let (layout, occurrences) = source.layout(cluster, types)?;
    let reading = match occurrences.source {
        OccurrenceSource::Table => None,
        OccurrenceSource::OlderTable => Some(
            "the occurrences of its older pattern object; the word after the indices of an \
             occurrence is assumed to state its suppression",
        ),
        OccurrenceSource::Unread => Some(
            "all its occurrences; its older pattern object holds no occurrence table that reads",
        ),
    };
    if let Some(reading) = reading {
        assumed.push(
            SolidEdgeLossCode::FeaturePatternOccurrencesAssumed.note(format!(
                "the pattern of feature object {:#x} is read with {reading}",
                group.id
            )),
        );
    }
    let skipped = occurrences.skipped(&layout)?;
    Ok(pattern(seeds(&ids)?, layout, skipped))
}

/// The layout that the profile `profile` of a pattern states: its one
/// `CLSID_JPattern2d` member in the profile frame, and the occurrences that its
/// table states (§8.1).
fn profile_layout(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
) -> Result<(PatternLayout, Occurrences), String> {
    let frame = profile_frame(cluster, types, profile)
        .ok_or_else(|| "its profile frame does not read".to_owned())?;
    let members = profile_members(cluster, types, profile)
        .ok_or_else(|| "its profile member list does not read".to_owned())?;
    let mut parameters = members.into_iter().filter_map(|id| {
        cluster
            .object(id)
            .filter(|member| types.class_name(member.form, member.flags) == Some(PATTERN_2D_CLASS))
    });
    let (Some(object), None) = (parameters.next(), parameters.next()) else {
        return Err("its profile has no single pattern-2d member".to_owned());
    };
    let base = parameter_base(types, &object)?;
    let layout = sketch_layout(cluster, types, &frame, &object, base)?;
    let occurrences = match occurrence_table(&object, base) {
        Err(_) if types.assumed_class(object.form, object.flags).is_some() => {
            let count = |offset: usize, what: &str| {
                let at = base
                    .checked_add(offset)
                    .ok_or_else(|| "an offset overflows".to_owned())?;
                usize::try_from(word(&object, at, what)?)
                    .map_err(|_| format!("the {what} is too large"))
            };
            let counts = [
                count(FIRST_COUNT_AFTER_GUID, "first count")?,
                count(SECOND_COUNT_AFTER_GUID, "second count")?,
            ];
            let table = older_suppressed(&object, base, counts);
            Occurrences {
                counts,
                source: if table.is_some() {
                    OccurrenceSource::OlderTable
                } else {
                    OccurrenceSource::Unread
                },
                suppressed: table.unwrap_or_default(),
            }
        }
        read => read?,
    };
    Ok((layout, occurrences))
}

/// The operands of a smart pattern group that give its place in a predecessor
/// chain (§4.2).
pub(crate) struct SmartGroup {
    /// The offset after the function name.
    pub(crate) name_end: usize,
    /// The repeated parts and groups, in stored order.
    pub(crate) seeds: Vec<u32>,
    /// The occurrences that the group adds to its seeds.
    pub(crate) added: usize,
}

/// Read the group `group` as a smart pattern. `None` where its layout, its seed
/// list or its occurrence records do not read, or its records and its pattern
/// object disagree.
pub(crate) fn smart_group(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    group: &Object<'_>,
) -> Option<SmartGroup> {
    let name_end = counted_name_end(group.bytes, SMART_PATTERN_FUNCTION)?;
    let (_, occurrences) = PatternGroup::Smart(*group, name_end)
        .layout(cluster, types)
        .ok()?;
    let records = group_operands::occurrences(group)?;
    if !records.agree(&occurrences) {
        return None;
    }
    let list = name_end.checked_add(smart_pattern_slots::SEEDS)?;
    Some(SmartGroup {
        name_end,
        seeds: object_list(group, list, "seed").ok()?,
        added: records.made.iter().filter(|made| **made).count(),
    })
}

/// The pattern of a group that stores `JMSmartPatternFunction` in its own
/// object, whose function name ends at `end` (§8.1).
fn read_smart_pattern(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    end: usize,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let source = PatternGroup::Smart(*group, end);
    let ids = source.seeds(cluster, types, listed, assumed)?;
    let (layout, occurrences) = source.layout(cluster, types)?;
    match group_operands::occurrences(group) {
        Some(records) => {
            if !records.agree(&occurrences) {
                return Err(
                    "the occurrence records of the group and the table of the pattern object \
                     disagree"
                        .to_owned(),
                );
            }
        }
        None => assumed.push(
            SolidEdgeLossCode::FeaturePatternOccurrencesAssumed.note(format!(
                "the smart pattern of feature object {:#x} is read with the occurrences of its \
                 pattern object; its own occurrence records do not read",
                group.id
            )),
        ),
    }
    let skipped = occurrences.skipped(&layout)?;
    Ok(pattern(seeds(&ids)?, layout, skipped))
}

/// The offset `E` of the parameters of a part pattern's pattern-2d object: the
/// offset after the last occurrence of the parameter GUID, or the offset that
/// gives the older circular form the same field positions (§8.1).
fn parameter_base(types: &TypeTable, object: &Object<'_>) -> Result<usize, String> {
    let after = object
        .bytes
        .windows(PATTERN_GUID.len())
        .rposition(|window| window == PATTERN_GUID)
        .and_then(|at| at.checked_add(PATTERN_GUID.len()))
        .ok_or_else(|| "the pattern object holds no parameter GUID".to_owned())?;
    let kind_at = |base: usize| {
        base.checked_add(KIND_AFTER_GUID)
            .and_then(|at| View::u32_le_at(object.bytes, at))
    };
    let older = after.checked_sub(OLDER_PARAMETER_SHIFT).filter(|&base| {
        types.assumed_class(object.form, object.flags).is_some()
            && !matches!(kind_at(after), Some(KIND_RECTANGULAR | KIND_CIRCULAR))
            && kind_at(base) == Some(KIND_CIRCULAR)
    });
    Ok(older.unwrap_or(after))
}

/// The layout of the pattern-2d object `object` in the profile frame `frame`,
/// whose parameters stand at the offset `base` (§8.1).
pub(crate) fn sketch_layout(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    frame: &FrameValue,
    object: &Object<'_>,
    base: usize,
) -> Result<PatternLayout, String> {
    let after = |offset: usize| {
        base.checked_add(offset)
            .ok_or_else(|| "an offset overflows".to_owned())
    };
    let kind = word(object, after(KIND_AFTER_GUID)?, "pattern kind")?;
    let first_count = word(object, after(FIRST_COUNT_AFTER_GUID)?, "first count")?;
    let second_count = word(object, after(SECOND_COUNT_AFTER_GUID)?, "second count")?;
    let first_step = real_at(object, after(FIRST_STEP_AFTER_GUID)?, "first spacing")?;
    let second_step = real_at(object, after(SECOND_STEP_AFTER_GUID)?, "second spacing")?;
    match kind {
        KIND_RECTANGULAR => {
            let lines = referenced(cluster, types, object, LINE_CLASS);
            let [first, second, ..] = lines.as_slice() else {
                return Err("a rectangular pattern references fewer than two lines".to_owned());
            };
            // One row with no spacing has no second run.
            let second = if second_count == 1 && second_step == 0.0 {
                None
            } else {
                Some(linear_run(
                    frame,
                    second,
                    count(second_count, "second")?,
                    second_step,
                    "second",
                )?)
            };
            let layout = PatternLayout::Linear(LinearLayout {
                first: linear_run(
                    frame,
                    first,
                    count(first_count, "first")?,
                    first_step,
                    "first",
                )?,
                seed_only: second.as_ref().map(|_| Dimension::Literal(false)),
                second,
            });
            Ok(layout)
        }
        KIND_CIRCULAR => {
            let arcs = referenced(cluster, types, object, ARC_CLASS);
            let Some(arc) = arcs.first() else {
                return Err("a circular pattern references no arc".to_owned());
            };
            let [u, v] = pair(arc, arc_2d::CENTER_X, "pattern arc")?;
            let centre = model_point(frame, u * MM_PER_M, v * MM_PER_M);
            let axis = AxisValue {
                origin: finite_point(centre)?,
                direction: frame.z_axis,
            };
            let instances = count(first_count, "first")?;
            if first_step == 0.0 {
                return Err("the angle between instances is zero".to_owned());
            }
            let step = Angle::new(first_step)
                .ok_or_else(|| "the angle between instances is not finite".to_owned())?;
            let layout = PatternLayout::Circular(CircularLayout {
                axis: Construction::<kinds::Axis> {
                    resolved: Some(axis),
                    ..construction::empty()
                },
                angular: run(instances, Dimension::Literal(step)),
                radial: None,
                orientation: None,
            });
            Ok(layout)
        }
        other => Err(format!("the pattern kind {other} is not 1 or 2")),
    }
}

/// The seed count of a mirror group and the bytes of its seed list (§8.2).
fn mirror_seed_count(group: &Object<'_>) -> Result<(usize, usize), String> {
    let count = usize::try_from(word(group, mirror_group::SEED_COUNT, "seed count")?)
        .map_err(|_| "the seed count does not fit".to_owned())?;
    if count == 0 {
        return Err("the mirror has no seed".to_owned());
    }
    let bytes = count
        .checked_mul(WORD)
        .ok_or_else(|| "a seed offset overflows".to_owned())?;
    Ok((count, bytes))
}

/// A listed group and the feature copies of each occurrence that it adds.
type CopyingGroup = (u32, Vec<BTreeSet<u32>>);

/// The listed mirrors and smart patterns before the group object `group` that
/// made the feature copy `id` (§8.3).
fn copying_groups(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: u32,
    id: u32,
) -> Vec<CopyingGroup> {
    listed
        .iter()
        .take_while(|entry| entry.object != group)
        .filter(|entry| entry.kind == Kind::Group)
        .filter_map(|entry| {
            let source = cluster.object(entry.object)?;
            if group_function_part(cluster, types, &source).is_some() {
                return None;
            }
            let copies = group_operands::copies(cluster, types, listed, &source)?;
            copies
                .iter()
                .any(|parts| parts.contains(&id))
                .then_some((entry.object, copies))
        })
        .collect()
}

/// The features that the stored seeds of a mirror group name, in stored order
/// (§8.2). The copies that one earlier group made stand for that group when
/// all of them are seeds. The function part of an earlier fast pattern stands
/// for that pattern.
fn stated_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: u32,
    stored: &[u32],
    assumed: &mut Vec<LossNote>,
) -> Result<Vec<u32>, String> {
    let distinct = stored.iter().copied().collect::<BTreeSet<_>>();
    let features = listed
        .iter()
        .map(|entry| entry.object)
        .collect::<BTreeSet<_>>();
    let mut ids = Vec::new();
    let mut read = BTreeSet::new();
    let mut stated = BTreeSet::new();
    for &id in stored.iter().filter(|&&id| read.insert(id)) {
        let fast = if features.contains(&id) {
            None
        } else {
            fast_pattern_of(cluster, types, listed, group, id)
        };
        let sources = if features.contains(&id) || fast.is_some() {
            Vec::new()
        } else {
            copying_groups(cluster, types, listed, group, id)
        };
        let seed = match sources.as_slice() {
            [(source, copies)] => {
                if !copies.iter().all(|parts| parts.is_subset(&distinct)) {
                    return Err(format!(
                        "the seed {id:#x} is one of {} copies of the group {source:#x}, and the \
                         others are not all seeds",
                        copies.iter().map(BTreeSet::len).sum::<usize>()
                    ));
                }
                *source
            }
            _ => fast.unwrap_or(id),
        };
        if stated.insert(seed) {
            ids.push(seed);
        }
    }
    listed_seeds(cluster, types, listed, group, &ids, assumed)
}

/// The picked features of the mirror group `group`, for a group with a seed
/// that is a feature copy, and a statement of the source of each copied seed
/// (§8.2).
fn picked_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    stored: &[u32],
) -> Result<(Vec<u32>, String), String> {
    let mut copies = Vec::new();
    for &seed in stored {
        let Err(reason) = seed_of(cluster, types, listed, group.id, seed) else {
            continue;
        };
        let part = cluster
            .object(seed)
            .filter(|part| types.class_name(part.form, part.flags) == Some(PART_CLASS))
            .filter(|_| listed.iter().all(|entry| entry.object != seed))
            .ok_or(reason)?;
        if function_span(&part).is_some_and(|(function, _)| function == FAST_PATTERN_FUNCTION) {
            return Err(format!(
                "the seed {seed:#x} is the function part of a fast pattern and is no copy"
            ));
        }
        if !copies.contains(&seed) {
            copies.push(seed);
        }
    }
    if copies.is_empty() {
        return Err("no seed is a feature copy".to_owned());
    }
    let at = counted_name_end(group.bytes, MIRROR_FUNCTION)
        .ok_or_else(|| "the group stores no single mirror function name".to_owned())?
        .checked_add(group_mirror_slots::TAG)
        .ok_or_else(|| "the picked-feature list offset overflows".to_owned())?;
    let picks = object_list(group, at, "picked-feature")?
        .into_iter()
        .map(|id| seed_of(cluster, types, listed, group.id, id))
        .collect::<Result<Vec<_>, _>>()?;
    if let Some(seed) = stored
        .iter()
        .find(|seed| !copies.contains(seed) && !picks.contains(seed))
    {
        return Err(format!("the picked features leave out the seed {seed:#x}"));
    }
    let sources = picks
        .iter()
        .copied()
        .filter(|pick| !stored.contains(pick))
        .collect::<BTreeSet<_>>();
    let all_groups = sources.iter().all(|&id| {
        listed
            .iter()
            .any(|entry| entry.object == id && entry.kind == Kind::Group)
    });
    if sources.is_empty() || sources.len() > copies.len() || !all_groups {
        return Err(format!(
            "{} picked features that are not seeds do not state the source of {} feature copies",
            sources.len(),
            copies.len()
        ));
    }
    let mut stated = Vec::new();
    for copy in copies {
        let owners = copying_groups(cluster, types, listed, group.id, copy);
        let position = match owners.as_slice() {
            [] => None,
            [(owner, lists)] if sources.contains(owner) => lists
                .iter()
                .position(|parts| parts.contains(&copy))
                .and_then(|index| index.checked_add(1))
                .map(|position| (position, owner)),
            _ => {
                return Err(format!(
                    "the copy lists and the picked features name different sources for the \
                     seed {copy:#x}"
                ))
            }
        };
        stated.push(match position {
            Some((position, owner)) => {
                format!("the seed {copy:#x} is in copy {position} of the group {owner:#x}")
            }
            None => format!("the source of the seed {copy:#x} does not read"),
        });
    }
    Ok((picks, stated.join(", ")))
}

/// The seed features of a mirror group, in stored order, and the offset of
/// the plane identifier that follows them (§8.2). Where the stored seeds do
/// not read, the picked features stand for them.
fn mirror_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    assumed: &mut Vec<LossNote>,
) -> Result<(Vec<u32>, usize), String> {
    let (count, bytes) = mirror_seed_count(group)?;
    let overflow = || "a seed offset overflows".to_owned();
    let plane_at = MIRROR_PLANE_BASE.checked_add(bytes).ok_or_else(overflow)?;
    let mut stored = Vec::new();
    for index in 0..count {
        let at = index
            .checked_mul(WORD)
            .and_then(|offset| offset.checked_add(mirror_group::FIRST_SEED))
            .ok_or_else(overflow)?;
        stored.push(word(group, at, "seed")?);
    }
    let mut seed_groups = Vec::new();
    let ids = match stated_seeds(cluster, types, listed, group.id, &stored, &mut seed_groups) {
        Ok(ids) => {
            assumed.append(&mut seed_groups);
            ids
        }
        Err(reason) => {
            let (picks, copied) = picked_seeds(cluster, types, listed, group, &stored)
                .map_err(|picks| format!("{reason}; picked features: {picks}"))?;
            assumed.push(SolidEdgeLossCode::FeaturePatternSeedAssumed.note(format!(
                "the mirror feature object {:#x}: {copied}; the mirror is read as a mirror of \
                 its picked features, which can repeat more than the named copies",
                group.id
            )));
            picks
        }
    };
    Ok((ids, plane_at))
}

fn reflected(vector: Vector3, normal: Vector3) -> Vector3 {
    vector - normal.scale(2.0 * vector.dot(normal))
}

fn reflected_direction(direction: UnitVector3, normal: Vector3) -> Result<UnitVector3, String> {
    UnitVector3::normalized(reflected(*direction.as_raw(), normal))
        .ok_or_else(|| "a reflected direction is degenerate".to_owned())
}

/// The layout `layout` with its steps turned over by `plane` (§8.2). A linear
/// direction is reflected. A circular axis is reflected and the sense of its
/// rotation reversed.
fn turned_over(
    layout: PatternLayout,
    plane: &Construction<kinds::Plane>,
) -> Result<PatternLayout, String> {
    let plane = plane
        .resolved
        .as_ref()
        .ok_or_else(|| "the mirror plane has no value".to_owned())?;
    let normal = *plane.normal.as_raw();
    let turn = |run: &mut LinearRun| -> Result<(), String> {
        let direction = run
            .direction
            .resolved
            .ok_or_else(|| "a pattern direction has no value".to_owned())?;
        run.direction.resolved = Some(reflected_direction(direction, normal)?);
        Ok(())
    };
    match layout {
        PatternLayout::Linear(mut linear) => {
            turn(&mut linear.first)?;
            if let Some(second) = &mut linear.second {
                turn(second)?;
            }
            Ok(PatternLayout::Linear(linear))
        }
        PatternLayout::Circular(mut circular) => {
            let axis = circular
                .axis
                .resolved
                .ok_or_else(|| "the pattern axis has no value".to_owned())?;
            let at = axis.origin.get();
            let on = plane.origin.get();
            let offset = Vector3::new(at.x - on.x, at.y - on.y, at.z - on.z);
            let image = reflected(offset, normal);
            circular.axis.resolved = Some(AxisValue {
                origin: finite_point(Vector3::new(on.x + image.x, on.y + image.y, on.z + image.z))?,
                direction: reflected_direction(axis.direction, normal)?.negated(),
            });
            Ok(PatternLayout::Circular(circular))
        }
        _ => Err("the pattern layout has no steps to turn over".to_owned()),
    }
}

/// The operation of a mirror group of the features `ids` about `plane`. A
/// mirror of a smart pattern is the true mirror image of its copies. A mirror of
/// a fast pattern without the seeds of that pattern repeats those seeds by the
/// turned-over steps of the pattern, and does not mirror its copies (§8.2).
fn mirror_operation(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ids: &[u32],
    plane: Construction<kinds::Plane>,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    for &id in ids {
        let Some(source) = pattern_group_of(cluster, types, listed, id) else {
            continue;
        };
        if matches!(source, PatternGroup::Smart(..)) {
            continue;
        }
        // A pattern whose seeds do not read is unresolved itself.
        let Ok(repeated) = source.seeds(cluster, types, listed, &mut Vec::new()) else {
            continue;
        };
        let selected = repeated.iter().filter(|seed| ids.contains(seed)).count();
        if selected == repeated.len() {
            continue;
        }
        if selected != 0 || ids.len() != 1 {
            return Err(format!(
                "the mirror selects the pattern {id:#x} with {selected} of its {} seeds in a \
                 selection of {} features",
                repeated.len(),
                ids.len()
            ));
        }
        let (layout, occurrences) = source.layout(cluster, types)?;
        if matches!(layout, PatternLayout::Circular(_)) {
            assumed.push(SolidEdgeLossCode::FeatureMirrorLayoutAssumed.note(format!(
                "the mirror of the circular fast pattern {id:#x} alone is read as that pattern \
                 with its axis reflected and its rotation reversed, as for the steps of a \
                 rectangular fast pattern"
            )));
        }
        let turned = turned_over(layout, &plane)?;
        let skipped = occurrences.skipped(&turned)?;
        return Ok(pattern(seeds(&repeated)?, turned, skipped));
    }
    Ok(pattern(
        seeds(ids)?,
        PatternLayout::Mirror(MirrorLayout {
            plane,
            stitch_tolerance: None,
        }),
        Vec::new(),
    ))
}

/// The mirror of a group (§8.2).
fn read_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let (ids, plane_at) = mirror_seeds(cluster, types, listed, group, assumed)?;
    let (plane, class) = named(
        cluster,
        types,
        word(group, plane_at, "mirror plane")?,
        "mirror plane",
    )?;
    if class != PLANE_CLASS {
        return Err(format!("the mirror plane object is of class {class}"));
    }
    let plane = crate::reference_planes::plane(&plane)?;
    mirror_operation(cluster, types, listed, &ids, plane, assumed)
}

/// The mirror of a group that stores its seeds and plane after its own
/// function name (§4.2). A seed that is a folder stands for its members.
fn read_own_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    mirror: &MirrorGroup,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let mut ids = Vec::new();
    for &seed in &mirror.seeds {
        let members = listed.iter().find_map(|entry| match &entry.kind {
            Kind::Folder(Some(members)) if entry.object == seed => Some(members.as_slice()),
            _ => None,
        });
        for &id in members.unwrap_or(&[seed]) {
            ids.push(seed_of(cluster, types, listed, group.id, id)?);
        }
    }
    let (plane, class) = named(cluster, types, mirror.plane, "mirror plane")?;
    if class != PLANE_CLASS {
        return Err(format!("the mirror plane object is of class {class}"));
    }
    let plane = crate::reference_planes::plane(&plane)?;
    mirror_operation(cluster, types, listed, &ids, plane, assumed)
}

/// The fast-pattern or fast-mirror part of a group and the end of its name.
fn group_function_part<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    group: &Object<'_>,
) -> Option<(Object<'a>, usize)> {
    let id = crate::features::group_carrier(cluster, types, group)
        .or_else(|| View::u32_le_at(group.bytes, pattern_group::FAST_PATTERN_PART))?;
    let part = cluster.object(id)?;
    if types.class_name(part.form, part.flags) != Some(PART_CLASS) {
        return None;
    }
    let (function, end) = function_span(&part)?;
    matches!(
        function.as_str(),
        FAST_PATTERN_FUNCTION | FAST_MIRROR_FUNCTION
    )
    .then_some((part, end))
}

/// The seeds of a fast mirror: the seed that the group names, or the seed list
/// of the mirror part where the group slot names no listed feature (§8.2).
fn fast_mirror_seeds(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
    assumed: &mut Vec<LossNote>,
) -> Result<Vec<u32>, String> {
    word(group, pattern_group::SEED, "seed")
        .and_then(|id| seed_of(cluster, types, listed, group.id, id))
        .map(|seed| vec![seed])
        .or_else(|slot| {
            end.checked_add(fast_mirror_slots::SEEDS)
                .ok_or_else(|| "the seed list offset overflows".to_owned())
                .and_then(|at| object_list(part, at, "seed"))
                .and_then(|ids| listed_seeds(cluster, types, listed, group.id, &ids, assumed))
                .map_err(|list| format!("seed slot at 337: {slot}; function seed list: {list}"))
        })
}

fn read_fast_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
    assumed: &mut Vec<LossNote>,
) -> Result<FeatureOperation, String> {
    let ids = fast_mirror_seeds(cluster, types, listed, group, part, end, assumed)?;
    let plane_id = slot(part, end, fast_mirror_slots::PLANE)
        .map_err(|reason| format!("plane slot at name end + 68: {reason}"))?;
    let (plane, class) = named(cluster, types, plane_id, "plane slot at name end + 68")?;
    if class != PLANE_CLASS {
        return Err(format!(
            "the plane slot at name end + 68 names class {class}"
        ));
    }
    let plane = crate::reference_planes::plane(&plane)?;
    mirror_operation(cluster, types, listed, &ids, plane, assumed)
}

/// State the operation of each pattern and mirror group that reads. A group
/// that does not read keeps its unresolved operation and adds
/// `feature.pattern-unread`.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let feature_indices = ir
        .design
        .features
        .iter()
        .enumerate()
        .map(|(i, row)| (row.id.clone(), i))
        .collect::<std::collections::BTreeMap<_, _>>();
    for entry in listed.iter().filter(|entry| entry.kind == Kind::Group) {
        let Some(group) = cluster.object(entry.object) else {
            continue;
        };
        let own_mirror = types
            .has_legacy_feature_storage()
            .then(|| mirror_group_of(group.bytes))
            .flatten();
        let mut assumed = Vec::new();
        let (read, what) = if let Some(end) = counted_name_end(group.bytes, SMART_PATTERN_FUNCTION)
        {
            (
                read_smart_pattern(cluster, types, listed, &group, end, &mut assumed),
                "smart pattern",
            )
        } else {
            match group_function_part(cluster, types, &group) {
                Some((part, end))
                    if function_span(&part)
                        .is_some_and(|(function, _)| function == FAST_MIRROR_FUNCTION) =>
                {
                    (
                        read_fast_mirror(cluster, types, listed, &group, &part, end, &mut assumed),
                        "fast mirror",
                    )
                }
                Some((part, end)) => (
                    read_pattern(cluster, types, listed, &group, &part, end, &mut assumed),
                    "pattern",
                ),
                None => match &own_mirror {
                    Some(mirror) => (
                        read_own_mirror(cluster, types, listed, &group, mirror, &mut assumed),
                        "mirror",
                    ),
                    None => (
                        read_mirror(cluster, types, listed, &group, &mut assumed),
                        "mirror",
                    ),
                },
            }
        };
        match read {
            Ok(operation) => {
                losses.append(&mut assumed);
                if what == "fast mirror" {
                    losses.push(SolidEdgeLossCode::FeatureMirrorLayoutAssumed.note(
                        "the fast-mirror seeds and function plane are read as a mirror pattern",
                    ));
                }
                if what == "mirror" && own_mirror.is_some() {
                    losses.push(SolidEdgeLossCode::FeatureMirrorLayoutAssumed.note(
                        "the seeds and the plane after the function name of an older mirror group \
                         are read as a mirror pattern",
                    ));
                }
                let id = feature_id(entry.object);
                if let Some(feature) = feature_indices
                    .get(&id)
                    .and_then(|&i| ir.design.features.get_mut(i))
                {
                    feature.definition.operation = operation;
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeaturePatternUnread.note(format!(
                "the {what} feature object {:#x} does not read: {reason}; the feature stays \
                 unresolved",
                entry.object
            ))),
        }
    }
}

#[cfg(test)]
mod tests;
