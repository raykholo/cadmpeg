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

use std::collections::BTreeMap;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::{kinds, AxisValue, Construction, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::{Pattern, PatternInstances, PatternSeeds};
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
use crate::features::{counted_name, feature_id, function_span, Kind, Listed};
use crate::layout::{
    arc_2d, fast_mirror_slots, group_copy_set, group_operand_lists, line_2d, mirror_slots,
    pattern_group, smart_pattern_slots,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{profile_frame, profile_members, PROFILE_AFTER_NAME_SHORT};

/// The function of the part that stores a pattern's profile (§8.1).
const FAST_PATTERN_FUNCTION: &str = "JMFastPatternFunction";
/// The function of a fast-mirror part.
const FAST_MIRROR_FUNCTION: &str = "JMFastMirrorFunction";
/// The class of the pattern parameters.
const PATTERN_2D_CLASS: &str = "CLSID_JPattern2d";
/// The classes of the sketch geometry a pattern references.
const LINE_CLASS: &str = "CLSID_JLine2d";
const ARC_CLASS: &str = "CLSID_JArc2d";
/// The class of a pattern or mirror group and of a copy set.
const GROUP_CLASS: &str = "CLSID_JMGroup";
/// The function of a smart pattern group.
const SMART_PATTERN_FUNCTION: &str = "JMSmartPatternFunction";
/// Bytes from one occurrence word of a group to the next (§8.3).
const OCCURRENCE_STRIDE: usize = 20;
/// Bytes from the end of the seed list to the first copy-set identifier, from
/// one identifier to the next, and from the end of the copy sets to the
/// counted block that precedes the function name (§8.3).
const COPY_SET_AFTER_SEEDS: usize = 10;
const COPY_SET_STRIDE: usize = 13;
const BLOCK_AFTER_COPY_SETS: usize = 94;
/// Bytes from one picked-feature identifier to the next (§8.3).
const PICK_STRIDE: usize = 20;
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

fn pattern(seeds: PatternSeeds, layout: PatternLayout) -> FeatureOperation {
    FeatureOperation::Pattern(Box::new(Pattern {
        seeds,
        layout,
        instances: PatternInstances::Implicit(Vec::new()),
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

/// The pattern of a group whose `JMFastPatternFunction` part is `part` (§8.1).
fn read_pattern(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let seed = seed_of(
        cluster,
        types,
        listed,
        group.id,
        word(group, pattern_group::SEED, "seed")?,
    )?;
    let layout = profile_layout(cluster, types, slot(part, end, PROFILE_AFTER_NAME_SHORT)?)?;
    Ok(pattern(seeds(&[seed])?, layout))
}

/// The layout of the single pattern-2d member of the profile `profile` (§8.1).
fn profile_layout(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
) -> Result<PatternLayout, String> {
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
    let base = parameter_base(&object)?;
    sketch_layout(cluster, types, &frame, &object, base)
}

/// The offset `E` of the parameters of a part pattern's pattern-2d object: the
/// offset after the last occurrence of the parameter GUID (§8.1).
fn parameter_base(object: &Object<'_>) -> Result<usize, String> {
    object
        .bytes
        .windows(PATTERN_GUID.len())
        .rposition(|window| window == PATTERN_GUID)
        .and_then(|at| at.checked_add(PATTERN_GUID.len()))
        .ok_or_else(|| "the pattern object holds no parameter GUID".to_owned())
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
            let layout = PatternLayout::Linear(LinearLayout {
                first: linear_run(
                    frame,
                    first,
                    count(first_count, "first")?,
                    first_step,
                    "first",
                )?,
                second: Some(linear_run(
                    frame,
                    second,
                    count(second_count, "second")?,
                    second_step,
                    "second",
                )?),
                seed_only: Some(Dimension::Literal(false)),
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

/// The offset `base` + `index` · `stride`.
fn stepped(base: usize, index: usize, stride: usize) -> Result<usize, String> {
    index
        .checked_mul(stride)
        .and_then(|bytes| bytes.checked_add(base))
        .ok_or_else(|| "a group offset overflows".to_owned())
}

/// The operand lists of a mirror or smart pattern group (§8.3).
struct GroupOperands {
    seeds: Vec<u32>,
    /// The copy set of each occurrence, in stored order.
    copy_sets: Vec<u32>,
    function: String,
    /// The object offset after the function name.
    end: usize,
}

fn group_operands(group: &Object<'_>) -> Result<GroupOperands, String> {
    let mut occurrences = 0_usize;
    let terminator = loop {
        let at = stepped(
            group_operand_lists::FIRST_OCCURRENCE,
            occurrences,
            OCCURRENCE_STRIDE,
        )?;
        match word(group, at, "occurrence list")? {
            0 => break at,
            1 => {
                occurrences = occurrences
                    .checked_add(1)
                    .ok_or_else(|| "a group offset overflows".to_owned())?;
            }
            other => return Err(format!("the occurrence word {other} is not 0 or 1")),
        }
    };
    if occurrences == 0 {
        return Err("the group has no occurrence".to_owned());
    }
    let count_at = stepped(terminator, 1, WORD)?;
    let count = usize::try_from(word(group, count_at, "seed count")?)
        .map_err(|_| "the seed count does not fit".to_owned())?;
    if count == 0 {
        return Err("the group has no seed".to_owned());
    }
    let first_seed = stepped(count_at, 1, WORD)?;
    let mut seeds = Vec::new();
    for index in 0..count {
        seeds.push(word(group, stepped(first_seed, index, WORD)?, "seed")?);
    }
    let after_seeds = stepped(first_seed, count, WORD)?;
    let first_copy_set = stepped(after_seeds, 1, COPY_SET_AFTER_SEEDS)?;
    let mut copy_sets = Vec::new();
    for index in 0..occurrences {
        let at = stepped(first_copy_set, index, COPY_SET_STRIDE)?;
        copy_sets.push(word(group, at, "copy set")?);
    }
    let block = stepped(
        stepped(after_seeds, occurrences, COPY_SET_STRIDE)?,
        1,
        BLOCK_AFTER_COPY_SETS,
    )?;
    let (function, end) = counted_name(group.bytes, block)
        .ok_or_else(|| "the group function name does not read".to_owned())?;
    Ok(GroupOperands {
        seeds,
        copy_sets,
        function,
        end,
    })
}

/// The one-based position in `group` of the occurrence whose copy set holds
/// only the part `copy` (§8.3).
fn copy_position(cluster: &Cluster<'_>, types: &TypeTable, group: u32, copy: u32) -> Option<usize> {
    let operands = group_operands(&cluster.object(group)?).ok()?;
    let index = operands.copy_sets.iter().position(|&id| {
        cluster.object(id).is_some_and(|set| {
            types.class_name(set.form, set.flags) == Some(GROUP_CLASS)
                && View::u32_le_at(set.bytes, group_copy_set::MEMBER_COUNT) == Some(1)
                && View::u32_le_at(set.bytes, group_copy_set::MEMBER) == Some(copy)
        })
    })?;
    index.checked_add(1)
}

/// The features a mirror or smart pattern group repeats, and the assumption
/// that states a seed outside the feature list. Such a seed is a copy that an
/// earlier group makes, and the picked features name that group. The pick
/// count stands `count_after` bytes past the function name and the first pick
/// `first_after` bytes past it (§8.3).
fn repeated_features(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    operands: &GroupOperands,
    [count_after, first_after]: [usize; 2],
) -> Result<(Vec<u32>, Option<String>), String> {
    let seeds = &operands.seeds;
    let mut copies = Vec::new();
    for &seed in seeds {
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
                "the seed {seed:#x} is the function part of a fast pattern and names no copy"
            ));
        }
        copies.push(seed);
    }
    if copies.is_empty() {
        return Ok((seeds.clone(), None));
    }
    let mut picks = Vec::new();
    for index in 0..slot(group, operands.end, count_after)? {
        let index = usize::try_from(index).map_err(|_| "a pick index does not fit".to_owned())?;
        let pick = slot(
            group,
            operands.end,
            stepped(first_after, index, PICK_STRIDE)?,
        )?;
        picks.push(
            seed_of(cluster, types, listed, group.id, pick)
                .map_err(|reason| format!("picked feature: {reason}"))?,
        );
    }
    if let Some(seed) = seeds
        .iter()
        .find(|seed| !copies.contains(seed) && !picks.contains(seed))
    {
        return Err(format!(
            "the picked features do not name the seed {seed:#x}"
        ));
    }
    let sources: Vec<u32> = picks
        .iter()
        .copied()
        .filter(|pick| !seeds.contains(pick))
        .collect();
    let is_group = |id: u32| {
        listed
            .iter()
            .any(|entry| entry.object == id && entry.kind == Kind::Group)
    };
    if sources.is_empty() || sources.len() > copies.len() || !sources.iter().all(|&id| is_group(id))
    {
        return Err(format!(
            "{} seeds outside the feature list have no single reading in {} picked features that \
             are not seeds",
            copies.len(),
            sources.len()
        ));
    }
    let mut stated = Vec::new();
    for &copy in &copies {
        let mut owners = listed
            .iter()
            .take_while(|entry| entry.object != group.id)
            .filter(|entry| entry.kind == Kind::Group)
            .filter_map(|entry| {
                Some((
                    entry.object,
                    copy_position(cluster, types, entry.object, copy)?,
                ))
            });
        stated.push(match (owners.next(), owners.next()) {
            (Some((owner, position)), None) if sources.contains(&owner) => {
                format!("seed {copy:#x} is copy {position} of group {owner:#x}")
            }
            (None, _) => format!("the copy position of seed {copy:#x} does not read"),
            _ => {
                return Err(format!(
                    "the copy sets and the picked features name different groups for the seed \
                     {copy:#x}"
                ))
            }
        });
    }
    Ok((picks, Some(stated.join(", "))))
}

/// The mirror or smart pattern of a group, and the assumption that states its
/// seeds (§8.1, §8.2).
fn read_group(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
) -> Result<(FeatureOperation, Option<String>), String> {
    let operands = group_operands(group)?;
    let smart = operands.function == SMART_PATTERN_FUNCTION;
    let (features, assumed) = repeated_features(
        cluster,
        types,
        listed,
        group,
        &operands,
        if smart {
            [
                smart_pattern_slots::PICK_COUNT,
                smart_pattern_slots::FIRST_PICK,
            ]
        } else {
            [mirror_slots::PICK_COUNT, mirror_slots::FIRST_PICK]
        },
    )?;
    let layout = if smart {
        profile_layout(
            cluster,
            types,
            slot(group, operands.end, smart_pattern_slots::PROFILE)?,
        )?
    } else {
        let id = slot(group, operands.end, mirror_slots::PLANE)?;
        let (plane, class) = named(cluster, types, id, "mirror plane")?;
        if class != PLANE_CLASS {
            return Err(format!("the mirror plane object is of class {class}"));
        }
        PatternLayout::Mirror(MirrorLayout {
            plane: crate::reference_planes::plane(&plane)?,
            stitch_tolerance: None,
        })
    };
    Ok((pattern(seeds(&features)?, layout), assumed))
}

/// The fast-pattern or fast-mirror part of a group and the end of its name.
fn group_function_part<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    group: &Object<'_>,
) -> Option<(Object<'a>, usize)> {
    let id = View::u32_le_at(group.bytes, pattern_group::FAST_PATTERN_PART)?;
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

fn read_fast_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    group: &Object<'_>,
    part: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let seed = seed_of(
        cluster,
        types,
        listed,
        group.id,
        word(group, pattern_group::SEED, "seed slot at 337")?,
    )
    .map_err(|reason| format!("seed slot at 337: {reason}"))?;
    let plane_id = slot(part, end, fast_mirror_slots::PLANE)
        .map_err(|reason| format!("plane slot at name end + 68: {reason}"))?;
    let (plane, class) = named(cluster, types, plane_id, "plane slot at name end + 68")?;
    if class != PLANE_CLASS {
        return Err(format!(
            "the plane slot at name end + 68 names class {class}"
        ));
    }
    Ok(pattern(
        seeds(&[seed])?,
        PatternLayout::Mirror(MirrorLayout {
            plane: crate::reference_planes::plane(&plane)?,
            stitch_tolerance: None,
        }),
    ))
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
        let (read, what) = match group_function_part(cluster, types, &group) {
            Some((part, end))
                if function_span(&part)
                    .is_some_and(|(function, _)| function == FAST_MIRROR_FUNCTION) =>
            {
                (
                    read_fast_mirror(cluster, types, listed, &group, &part, end)
                        .map(|operation| (operation, None)),
                    "fast mirror",
                )
            }
            Some((part, end)) => (
                read_pattern(cluster, types, listed, &group, &part, end)
                    .map(|operation| (operation, None)),
                "pattern",
            ),
            None => (read_group(cluster, types, listed, &group), "group"),
        };
        match read {
            Ok((operation, assumed)) => {
                if let Some(seeds) = assumed {
                    losses.push(SolidEdgeLossCode::FeaturePatternSeedAssumed.note(format!(
                        "feature object {:#x}: {seeds}; the feature is assumed to repeat the \
                         result of each picked group, and the source repeats only the named \
                         copies",
                        entry.object
                    )));
                }
                if what == "fast mirror" {
                    losses.push(SolidEdgeLossCode::FeatureMirrorLayoutAssumed.note(
                        "the fast-mirror group seed and function plane are read as a mirror pattern",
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
