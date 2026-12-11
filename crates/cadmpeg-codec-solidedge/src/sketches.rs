// SPDX-License-Identifier: Apache-2.0
//! Sketches (`docs/formats/solidedge.md` §5): the profile a feature consumes,
//! stated as one planar design sketch on the stored frame with its lines,
//! circles, arcs, hole positions and geometric relations.
//!
//! A profile that does not read is a loss and the rest of the document still
//! projects. Stored lengths are metres; the design states millimetres.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::{kinds, Construction, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::evaluation::EvaluationStatus;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, SketchConstraintId, SketchEntityId, SketchId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::sketch::{
    DefiningRole, EntityDefinition, EntityRole, Operand, Planar, PlanarCurve, RadialMeasure,
    Sketch, SketchConstraint, SketchEntity, SketchPlane, SketchRelation, SketchSolve,
};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length, PositiveLength};
use cadmpeg_ir::units::{FinitePoint2, FinitePoint3, UnitVector3};

mod early;

use crate::construction;
use crate::extents::profile_selection;
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::layout::{
    arc_2d, circle_2d, hole_2d, line_2d, profile, profile_2d, profile_list_header,
    sketch_dimension, sketch_dimension_radius, sketch_hole_radius, sketch_relation,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{reference_list, Cluster, Object, TypeTable, REFERENCE_ENTRY};

/// The class of a feature stored as a part function.
const PART_CLASS: &str = "CLSID_JMPart";
/// The class of a sketch profile.
const PROFILE_CLASS: &str = "CLSID_JProfile";
/// The class of the profile of a pattern (§5.3).
const PATTERN_PROFILE_CLASS: &str = "CLSID_JPatternProfile";
/// The class of the member list of a profile.
const PROFILE_2D_CLASS: &str = "CLSID_JProfile2d";
/// The member classes that are curves, and the class that joins curves.
const LINE_CLASS: &str = "CLSID_JLine2d";
const CIRCLE_CLASS: &str = "CLSID_JCircle2d";
const ARC_CLASS: &str = "CLSID_JArc2d";
const KEYPOINT_CLASS: &str = "CLSID_JKeyPoint2d";
/// The class of a hole position of a profile (§7.2), stated as a sketch point.
pub(crate) const HOLE_2D_CLASS: &str = "CLSID_JHole2d";

/// Bytes from the end of a function name to the profile identifier of the
/// functions that consume a profile of a sketch (§5.3).
pub(crate) const PROFILE_AFTER_NAME: usize = 72;
/// The same offset for a hole, a flange and a fast pattern.
pub(crate) const PROFILE_AFTER_NAME_SHORT: usize = 68;
/// The same offset for a helical protrusion.
pub(crate) const PROFILE_AFTER_NAME_HELIX: usize = 128;
/// Bytes of the header that precedes each list of profile identifiers of a
/// swept protrusion: a flag word, the entry count, and a flag word (§5.3).
const SWEEP_LIST_HEADER: usize = profile_list_header::LEN;

/// The profile identifiers of a swept protrusion: the trace curves, which are
/// the path and then its guide curves, and the section profiles.
#[derive(Debug, PartialEq, Eq)]
pub(crate) struct SweepProfiles {
    pub(crate) traces: Vec<u32>,
    pub(crate) sections: Vec<u32>,
}

/// The profile lists of a swept protrusion whose function name ends at `end`
/// (§5.3). `None` where the stored block is too short to hold them.
pub(crate) fn sweep_profiles(object: &Object<'_>, end: usize) -> Option<SweepProfiles> {
    let header = end
        .checked_add(PROFILE_AFTER_NAME)?
        .checked_sub(SWEEP_LIST_HEADER)?;
    let (traces, next) = reference_list(object.bytes, header)?;
    let (sections, _) = reference_list(object.bytes, next)?;
    Some(SweepProfiles { traces, sections })
}

pub(crate) fn extrusion_profiles(object: &Object<'_>, end: usize) -> Option<(Vec<u32>, usize)> {
    let header = end
        .checked_add(PROFILE_AFTER_NAME)?
        .checked_sub(SWEEP_LIST_HEADER)?;
    let first = || View::u32_le_at(object.bytes, end.checked_add(PROFILE_AFTER_NAME)?);
    if View::u32_le_at(
        object.bytes,
        header.checked_add(profile_list_header::MARKER)?,
    )? != profile_list_header::MARKER_VALUE
        || View::u32_le_at(
            object.bytes,
            header.checked_add(profile_list_header::REFERENCES)?,
        )? != profile_list_header::REFERENCES_VALUE
    {
        let count = View::u32_le_at(
            object.bytes,
            end.checked_add(crate::layout::extrude_profiles::COUNT)?,
        )?;
        let shift = match count {
            0 | 1 => 0,
            2 | 4 => (count as usize - 1).checked_mul(REFERENCE_ENTRY)?,
            _ => return None,
        };
        return Some((vec![first()?], shift));
    }
    let (mut ids, _) = reference_list(object.bytes, header)?;
    if ids.is_empty() {
        ids.push(View::u32_le_at(
            object.bytes,
            end.checked_add(PROFILE_AFTER_NAME)?,
        )?);
    }
    let shift = ids.len().checked_sub(1)?.checked_mul(REFERENCE_ENTRY)?;
    Some((ids, shift))
}

/// The function of a swept protrusion, whose profiles are two lists (§5.3).
pub(crate) const SWEEP_FUNCTION: &str = "JMMultiSweepProtrusionFunction";

/// The function of a lofted protrusion.
pub(crate) const LOFT_FUNCTION: &str = "JMLoftedProtrusionFunction";
/// Bytes between the section profile identifiers of a lofted protrusion
/// (§5.3). The first section is at [`PROFILE_AFTER_NAME`].
pub(crate) const LOFT_SECTION_STRIDE: usize = 20;
/// Bytes from the end of a function name to the guide count of a lofted
/// protrusion with no section: the count is stored
/// `LOFT_GUIDE_COUNT_BASE + LOFT_SECTION_STRIDE * n` bytes after the name for
/// `n` sections (§5.3).
pub(crate) const LOFT_GUIDE_COUNT_BASE: usize = 440;
/// Bytes from the guide count to the first guide profile identifier.
const LOFT_GUIDE_FIRST: usize = 8;

/// Millimetres per metre.
const MM_PER_M: f64 = 1000.0;
/// A stored frame axis has unit length within this distance.
const EPS_AXIS_UNIT: f64 = 1e-6;
/// The stored axes of a frame have a dot product within this bound.
const EPS_AXIS_ORTHO: f64 = 1e-6;
/// Bytes of one `f64`.
const REAL: usize = 8;
/// A member identifier that names no object (§5.1).
const NO_MEMBER: u32 = 0xFFFF_FFFF;
/// Bytes of one member identifier.
const WORD: usize = 4;

/// The offsets after a function name at which the profile identifiers of
/// `function` are stored, empty for a function that stores no profile.
fn profile_offsets(function: &str) -> &'static [usize] {
    match function {
        "JMProtrusionFunction"
        | "JMCutoutFunction"
        | "JMRevolvedProtrusionFunction"
        | "JMRevolvedCutoutFunction"
        | "JMExtrudedSurfaceAssocFunc"
        | "JMBaseTabFunction" => &[PROFILE_AFTER_NAME],
        "JMHelixProtrusionFunction" => &[PROFILE_AFTER_NAME_HELIX],
        "JMHoleFunction"
        | "JMFlangeFunction"
        | "JMFastPatternFunction"
        | "JMBaseContourFlangeFunction"
        | "JMContourFlangeFunction" => &[PROFILE_AFTER_NAME_SHORT],
        _ => &[],
    }
}

pub(crate) fn sketch_id(profile: u32) -> SketchId {
    SketchId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch"),
        profile,
    )
}

/// The sketch of profile object `profile` where the feature `owner` owns it.
/// The error names `what` as the profile that is not a stated sketch.
pub(crate) fn stated_sketch(
    ir: &CadIr,
    owner: &FeatureId,
    profile: u32,
    what: &str,
) -> Result<SketchId, String> {
    let id = sketch_id(profile);
    if ir
        .design
        .sketches
        .iter()
        .any(|sketch| sketch.id == id && &sketch.owner == owner)
    {
        Ok(id)
    } else {
        Err(format!("the {what} profile is not a stated sketch"))
    }
}

fn entity_id(member: u32) -> SketchEntityId {
    scoped_entity_id(member, None)
}

fn scoped_entity_id(member: u32, profile: Option<u32>) -> SketchEntityId {
    let key = profile.map_or_else(
        || cadmpeg_ir::ids::IdentityKey::from(member),
        |profile| cadmpeg_ir::ids::IdentityKey::from(profile).dash(member),
    );
    SketchEntityId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_entity"),
        key,
    )
}

/// Three consecutive `f64` at `at`.
fn vector(bytes: &[u8], at: usize) -> Option<Vector3> {
    Some(Vector3::new(
        View::f64_le_at(bytes, at)?,
        View::f64_le_at(bytes, at.checked_add(REAL)?)?,
        View::f64_le_at(bytes, at.checked_add(REAL.checked_mul(2)?)?)?,
    ))
}

/// The frame a profile object states, in millimetres. `None` where a value is
/// not finite, an axis is not a unit vector, or the axes are not orthogonal.
fn frame(bytes: &[u8]) -> Option<FrameValue> {
    let origin = vector(bytes, profile::ORIGIN)?;
    let normal = vector(bytes, profile::NORMAL)?;
    let x_axis = vector(bytes, profile::X_AXIS)?;
    let unit = |axis: Vector3| (axis.norm() - 1.0).abs() <= EPS_AXIS_UNIT;
    if !unit(normal) || !unit(x_axis) || normal.dot(x_axis).abs() > EPS_AXIS_ORTHO {
        return None;
    }
    let z_axis = UnitVector3::normalized(normal)?;
    let x_axis = UnitVector3::normalized(x_axis)?;
    let y_axis = UnitVector3::normalized(Vector3::from(z_axis).cross(Vector3::from(x_axis)))?;
    Some(FrameValue {
        origin: FinitePoint3::new(Point3::new(
            origin.x * MM_PER_M,
            origin.y * MM_PER_M,
            origin.z * MM_PER_M,
        ))?,
        x_axis,
        y_axis,
        z_axis,
    })
}

/// A profile point in millimetres.
fn point(bytes: &[u8], at: usize) -> Option<FinitePoint2> {
    FinitePoint2::new(Point2 {
        u: View::f64_le_at(bytes, at)? * MM_PER_M,
        v: View::f64_le_at(bytes, at.checked_add(REAL)?)? * MM_PER_M,
    })
}

fn line(bytes: &[u8]) -> Option<PlanarCurve> {
    Some(PlanarCurve::Line {
        start: point(bytes, line_2d::X0)?,
        end: point(bytes, line_2d::X1)?,
    })
}

fn circle(bytes: &[u8]) -> Option<PlanarCurve> {
    Some(PlanarCurve::Circle {
        center: point(bytes, circle_2d::CENTER_X)?,
        radius: PositiveLength::new(View::f64_le_at(bytes, circle_2d::RADIUS)? * MM_PER_M)?,
    })
}

fn hole_position(bytes: &[u8]) -> Option<PlanarCurve> {
    Some(PlanarCurve::Point(point(bytes, hole_2d::X)?))
}

fn arc(bytes: &[u8]) -> Option<PlanarCurve> {
    Some(PlanarCurve::Arc {
        center: point(bytes, arc_2d::CENTER_X)?,
        radius: PositiveLength::new(View::f64_le_at(bytes, arc_2d::RADIUS)? * MM_PER_M)?,
        start: Angle::new(View::f64_le_at(bytes, arc_2d::START_ANGLE)?)?,
        end: Angle::new(View::f64_le_at(bytes, arc_2d::END_ANGLE)?)?,
    })
}

/// What a member of a profile states.
enum Member {
    /// A curve.
    Curve(PlanarCurve),
    /// A keypoint, which states no coordinate.
    Keypoint,
    /// A constraint, a dimension or another item that is not read.
    Other,
    /// A curve member whose values do not read, or a member the cluster does
    /// not hold.
    Unread,
}

fn member(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Member {
    let Some(object) = cluster.object(id) else {
        return Member::Unread;
    };
    let Some(class) = types.class_name(object.form, object.flags) else {
        return Member::Unread;
    };
    let read = match class {
        LINE_CLASS | "Line Object" => line(object.bytes),
        CIRCLE_CLASS | "Circle Object" => circle(object.bytes),
        ARC_CLASS | "Arc Object" => arc(object.bytes),
        HOLE_2D_CLASS | "Hole2d Object" => hole_position(object.bytes),
        KEYPOINT_CLASS => return Member::Keypoint,
        "CLSID_JBspCurve2d" => return Member::Unread,
        _ => return Member::Other,
    };
    read.map_or(Member::Unread, Member::Curve)
}

type AuxiliaryEntity = (SketchEntityId, PlanarCurve, Vec<EntityRole<Planar>>);

/// A profile read from the cluster.
struct Profile {
    frame: FrameValue,
    /// The curves with the identifier of their member.
    curves: Vec<(u32, PlanarCurve)>,
    /// Members that are keypoints, constraints, dimensions or other items.
    unstated: Vec<String>,
    relations: Vec<(u32, SketchRelation<Planar>)>,
    points: Vec<AuxiliaryEntity>,
    assumed_members: usize,
    /// Members that name a curve whose values do not read.
    unread: usize,
}

/// Read profile `id`. The error is the reason it does not read.
#[cfg(test)]
fn read_profile(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Result<Profile, String> {
    read_profile_with_frames(cluster, types, id, &BTreeMap::new())
}

fn read_profile_with_frames(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
    pattern_frames: &BTreeMap<u32, FrameValue>,
) -> Result<Profile, String> {
    let object = cluster
        .object(id)
        .ok_or_else(|| "the cluster holds no such object".to_owned())?;
    let (frame, mut ids) = if types.class_name(object.form, object.flags)
        == Some("Pattern Profile Object")
    {
        let frame = pattern_frames
            .get(&id)
            .cloned()
            .ok_or_else(|| "the cached curves have no common profile frame".to_owned())?;
        let ids = early::members(&object)
            .ok_or_else(|| "the cached member list does not read".to_owned())?;
        (frame, ids)
    } else {
        match types.class_name(object.form, object.flags) {
            Some(PROFILE_CLASS | "Profile Object") => {}
            Some(class) => return Err(format!("the object is of class {class}, not a profile")),
            None => return Err("the object has no class".to_owned()),
        }
        let frame = frame(object.bytes).ok_or_else(|| "its frame does not read".to_owned())?;
        let members_id = [
            profile::PROFILE_2D,
            crate::layout::early_profile_members::MEMBERS,
        ]
        .into_iter()
        .take(
            if types.class_name(object.form, object.flags) == Some("Profile Object") {
                2
            } else {
                1
            },
        )
        .filter_map(|at| View::u32_le_at(object.bytes, at))
        .find(|id| {
            cluster.object(*id).is_some_and(|list| {
                matches!(
                    types.class_name(list.form, list.flags),
                    Some(PROFILE_2D_CLASS | "Profile2d Object")
                )
            })
        })
        .ok_or_else(|| "the profile has no readable member-list reference".to_owned())?;
        let list = cluster
            .object(members_id)
            .filter(|list| {
                matches!(
                    types.class_name(list.form, list.flags),
                    Some(PROFILE_2D_CLASS | "Profile2d Object")
                )
            })
            .ok_or_else(|| "its member list is not a profile-2d object".to_owned())?;
        let ids = member_ids(&list).ok_or_else(|| "its member list does not read".to_owned())?;
        (frame, ids)
    };
    let mut referenced = BTreeSet::new();
    for id in &ids {
        let Some(object) = cluster.object(*id) else {
            continue;
        };
        let offsets: &[usize] = match types.class_name(object.form, object.flags) {
            Some(KEYPOINT_CLASS) => &[sketch_relation::FIRST, sketch_relation::SECOND],
            Some("CLSID_JFix2d" | "CLSID_JHoriz2d" | "CLSID_JVert2d") => &[sketch_relation::FIRST],
            _ => &[],
        };
        for at in offsets {
            if let Some(target) = View::u32_le_at(object.bytes, *at) {
                if matches!(member(cluster, types, target), Member::Curve(_)) {
                    referenced.insert(target);
                }
            }
        }
    }
    let mut assumed_members = 0;
    let mut ids_for_relations: BTreeSet<u32> = ids.iter().copied().collect();
    for target in referenced {
        if ids_for_relations.insert(target) {
            ids.push(target);
            assumed_members += 1;
        }
    }
    let mut profile = Profile {
        frame,
        curves: Vec::new(),
        unstated: Vec::new(),
        relations: Vec::new(),
        points: Vec::new(),
        assumed_members,
        unread: 0,
    };
    let mut seen = BTreeSet::new();
    for member_id in ids {
        if member_id == NO_MEMBER {
            continue;
        }
        if !seen.insert(member_id) {
            // A member listed twice states its curve once.
            profile.unread += 1;
            continue;
        }
        match member(cluster, types, member_id) {
            Member::Curve(curve) => profile.curves.push((member_id, curve)),
            Member::Keypoint | Member::Other => {
                if let Some(relation) = read_relation(
                    cluster,
                    types,
                    member_id,
                    &ids_for_relations,
                    &mut profile.points,
                ) {
                    profile.relations.push((member_id, relation));
                } else {
                    let class = cluster
                        .object(member_id)
                        .and_then(|o| types.class_name(o.form, o.flags))
                        .unwrap_or("unknown");
                    let detail = cluster
                        .object(member_id)
                        .and_then(|object| match class {
                            "CLSID_JDim" => View::u16_le_at(object.bytes, sketch_dimension::KIND)
                                .map(|kind| format!(" measurement kind {kind}")),
                            KEYPOINT_CLASS => {
                                View::u32_le_at(object.bytes, sketch_relation::SELECTOR)
                                    .map(|selector| format!(" endpoint selector {selector}"))
                            }
                            _ => None,
                        })
                        .unwrap_or_default();
                    profile.unstated.push(format!(
                        "{class} object {member_id:#x}{detail}: kind or operands unread"
                    ));
                }
            }
            Member::Unread => profile.unread += 1,
        }
    }
    Ok(profile)
}

fn read_relation(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
    members: &BTreeSet<u32>,
    points: &mut Vec<AuxiliaryEntity>,
) -> Option<SketchRelation<Planar>> {
    let object = cluster.object(id)?;
    let class = types.class_name(object.form, object.flags)?;
    if class == "CLSID_JDim" {
        return read_dimension(object.bytes, cluster, types, members, points);
    }
    let a = View::u32_le_at(object.bytes, sketch_relation::FIRST)?;
    if !members.contains(&a) {
        return None;
    }
    let Member::Curve(curve) = member(cluster, types, a) else {
        return None;
    };
    let operand = Operand::Entity(entity_id(a));
    match class {
        "CLSID_JFix2d" => Some(SketchRelation::Fixed { of: operand }),
        "CLSID_JHoriz2d" if matches!(curve, PlanarCurve::Line { .. }) => {
            Some(SketchRelation::Horizontal {
                a: operand,
                b: None,
            })
        }
        "CLSID_JVert2d" if matches!(curve, PlanarCurve::Line { .. }) => {
            Some(SketchRelation::Vertical {
                a: operand,
                b: None,
            })
        }
        "CLSID_JPerpendicular2d" => {
            let b = View::u32_le_at(object.bytes, sketch_relation::SECOND)?;
            if !members.contains(&b)
                || !matches!(curve, PlanarCurve::Line { .. })
                || !matches!(
                    member(cluster, types, b),
                    Member::Curve(PlanarCurve::Line { .. })
                )
            {
                return None;
            }
            Some(SketchRelation::Perpendicular {
                a: operand,
                b: Operand::Entity(entity_id(b)),
            })
        }
        KEYPOINT_CLASS => {
            let b = View::u32_le_at(object.bytes, sketch_relation::SECOND)?;
            let selector = View::u32_le_at(object.bytes, sketch_relation::SELECTOR)?;
            if !members.contains(&b) || !matches!(selector, 1 | 2) {
                return None;
            }
            let Member::Curve(other) = member(cluster, types, b) else {
                return None;
            };
            if !matches!(
                (&curve, selector),
                (PlanarCurve::Line { .. }, 1) | (PlanarCurve::Arc { .. }, 2)
            ) {
                return None;
            }
            if selector == 2 && !matches!(other, PlanarCurve::Line { .. }) {
                return None;
            }
            let end = endpoint(&curve, false)?;
            let start = endpoint(&other, true)?;
            let first = id.checked_mul(2)?;
            let second = first.checked_add(1)?;
            points.push((
                endpoint_id(first),
                PlanarCurve::Point(end),
                vec![EntityRole {
                    of: entity_id(a),
                    role: DefiningRole::End,
                }],
            ));
            points.push((
                endpoint_id(second),
                PlanarCurve::Point(start),
                vec![EntityRole {
                    of: entity_id(b),
                    role: DefiningRole::Start,
                }],
            ));
            Some(SketchRelation::Coincident {
                a: Operand::Entity(endpoint_id(first)),
                b: Operand::Entity(endpoint_id(second)),
            })
        }
        _ => None,
    }
}

fn endpoint(curve: &PlanarCurve, first: bool) -> Option<FinitePoint2> {
    match curve {
        PlanarCurve::Line { start, end } => Some(if first { *start } else { *end }),
        PlanarCurve::Arc {
            center,
            radius,
            start,
            end,
        } => {
            let angle = if first { start.get() } else { end.get() };
            let center = center.get();
            FinitePoint2::new(Point2 {
                u: center.u + radius.get() * angle.cos(),
                v: center.v + radius.get() * angle.sin(),
            })
        }
        _ => None,
    }
}

fn read_dimension(
    bytes: &[u8],
    cluster: &Cluster<'_>,
    types: &TypeTable,
    members: &BTreeSet<u32>,
    points: &mut Vec<AuxiliaryEntity>,
) -> Option<SketchRelation<Planar>> {
    if View::u16_le_at(bytes, sketch_dimension_radius::KIND)? == 260 {
        if View::u32_le_at(bytes, sketch_dimension_radius::MARKER)?
            != sketch_dimension_radius::MARKER_VALUE
        {
            return None;
        }
        let target = View::u32_le_at(bytes, sketch_dimension_radius::TARGET)?;
        if !members.contains(&target) {
            return None;
        }
        let object = cluster.object(target)?;
        if types.class_name(object.form, object.flags) != Some(HOLE_2D_CLASS) {
            return None;
        }
        let center = point(object.bytes, hole_2d::X)?;
        let radius = PositiveLength::new(
            View::f64_le_at(object.bytes, sketch_hole_radius::RADIUS)? * MM_PER_M,
        )?;
        let value = Dimension::Literal(Length::new(
            View::f64_le_at(bytes, sketch_dimension_radius::VALUE)? * MM_PER_M,
        )?);
        let circle = SketchEntityId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_hole_circle"),
            target,
        );
        if !points.iter().any(|(id, _, _)| id == &circle) {
            points.push((
                circle.clone(),
                PlanarCurve::Circle { center, radius },
                Vec::new(),
            ));
        }
        return Some(SketchRelation::Radial {
            of: circle,
            measure: RadialMeasure::Radius,
            value,
        });
    }
    if View::u32_le_at(bytes, sketch_dimension::MARKER)? != sketch_dimension::MARKER_VALUE {
        return None;
    }
    let target = View::u32_le_at(bytes, sketch_dimension::TARGET)?;
    if !members.contains(&target) {
        return None;
    }
    let Member::Curve(curve) = member(cluster, types, target) else {
        return None;
    };
    let stored = View::f64_le_at(bytes, sketch_dimension::VALUE)?;
    let value = Dimension::Literal(Length::new(stored * MM_PER_M)?);
    match (View::u16_le_at(bytes, sketch_dimension::KIND)?, curve) {
        (257, PlanarCurve::Line { .. }) => Some(SketchRelation::Length {
            of: vec![entity_id(target)],
            value,
        }),
        (261, PlanarCurve::Circle { .. } | PlanarCurve::Arc { .. }) => {
            Some(SketchRelation::Radial {
                of: entity_id(target),
                measure: RadialMeasure::Diameter,
                value,
            })
        }
        _ => None,
    }
}

fn endpoint_id(id: u32) -> SketchEntityId {
    SketchEntityId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_endpoint"),
        id,
    )
}

/// The member identifiers of a profile-2d object.
fn member_ids(list: &Object<'_>) -> Option<Vec<u32>> {
    let bytes = list.bytes;
    let count = usize::try_from(View::u32_le_at(bytes, profile_2d::MEMBER_COUNT)?).ok()?;
    if count > bytes.len().checked_sub(profile_2d::FIRST_MEMBER)? / WORD {
        return None;
    }
    let mut ids = Vec::new();
    for index in 0..count {
        let at = profile_2d::FIRST_MEMBER.checked_add(index.checked_mul(WORD)?)?;
        ids.push(View::u32_le_at(bytes, at)?);
    }
    Some(ids)
}

/// The member identifiers of profile `id`, in stored order. `None` where the
/// profile or its member list does not read.
pub(crate) fn profile_members(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Option<Vec<u32>> {
    let object = cluster.object(id)?;
    let class = types.class_name(object.form, object.flags)?;
    if class == "Pattern Profile Object" {
        return early::members(&object);
    }
    if !matches!(
        class,
        PROFILE_CLASS | PATTERN_PROFILE_CLASS | "Profile Object"
    ) {
        return None;
    }
    let list = [
        profile::PROFILE_2D,
        crate::layout::early_profile_members::MEMBERS,
    ]
    .into_iter()
    .take(if class == "Profile Object" { 2 } else { 1 })
    .filter_map(|at| View::u32_le_at(object.bytes, at))
    .filter_map(|id| cluster.object(id))
    .find(|list| {
        matches!(
            types.class_name(list.form, list.flags),
            Some(PROFILE_2D_CLASS | "Profile2d Object")
        )
    })?;
    member_ids(&list)
}

/// The frame of profile `id`, which is a profile or a pattern profile.
pub(crate) fn profile_frame(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Option<FrameValue> {
    let object = cluster.object(id)?;
    if types.class_name(object.form, object.flags) == Some("Pattern Profile Object") {
        return early::pattern_frames(cluster, types).get(&id).cloned();
    }
    if !matches!(
        types.class_name(object.form, object.flags),
        Some(PROFILE_CLASS | PATTERN_PROFILE_CLASS | "Profile Object")
    ) {
        return None;
    }
    frame(object.bytes)
}

/// The section profile identifiers of a lofted feature whose function name
/// ends at `end`, in loft order (§5.3). The list holds the first slot, then
/// each following slot while it names a profile object. An error stands for
/// a stored block that is too short to hold the first slot.
pub(crate) fn loft_section_words(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Vec<Result<u32, ()>> {
    let word_at = |index: usize| {
        index
            .checked_mul(LOFT_SECTION_STRIDE)
            .and_then(|step| step.checked_add(PROFILE_AFTER_NAME))
            .and_then(|after| end.checked_add(after))
            .and_then(|at| View::u32_le_at(object.bytes, at))
    };
    let names_profile = |id: u32| {
        cluster.object(id).is_some_and(|target| {
            matches!(
                types.class_name(target.form, target.flags),
                Some(
                    PROFILE_CLASS
                        | PATTERN_PROFILE_CLASS
                        | "Profile Object"
                        | "Pattern Profile Object"
                )
            )
        })
    };
    let Some(first) = word_at(0) else {
        return vec![Err(())];
    };
    let mut words = vec![Ok(first)];
    if names_profile(first) {
        let mut index = 1;
        while let Some(id) = word_at(index).filter(|id| names_profile(*id)) {
            words.push(Ok(id));
            index += 1;
        }
    }
    words
}

/// The guide profile identifiers of a lofted feature with `sections`
/// sections whose function name ends at `end` (§5.3). A block that is too
/// short to hold the guide count stores no guide. An error stands for a
/// guide slot that the block cannot hold.
pub(crate) fn loft_guide_words(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    sections: usize,
) -> Vec<Result<u32, ()>> {
    let count_at = sections
        .checked_mul(LOFT_SECTION_STRIDE)
        .and_then(|span| span.checked_add(LOFT_GUIDE_COUNT_BASE))
        .and_then(|after| end.checked_add(after));
    let Some(count) = count_at.and_then(|at| View::u32_le_at(object.bytes, at)) else {
        return Vec::new();
    };
    let mut words = Vec::new();
    let mut index = 0_usize;
    while u32::try_from(index).is_ok_and(|done| done < count) {
        let word = count_at
            .and_then(|at| at.checked_add(LOFT_GUIDE_FIRST))
            .and_then(|first| {
                index
                    .checked_mul(LOFT_SECTION_STRIDE)
                    .and_then(|step| first.checked_add(step))
            })
            .and_then(|at| View::u32_le_at(object.bytes, at))
            .filter(|id| {
                types.class_name(object.form, object.flags) == Some("PartObject")
                    || cluster.object(*id).is_some_and(|target| {
                        matches!(
                            types.class_name(target.form, target.flags),
                            Some(
                                PROFILE_CLASS
                                    | PATTERN_PROFILE_CLASS
                                    | "Profile Object"
                                    | "Pattern Profile Object"
                            )
                        )
                    })
            })
            .ok_or(());
        let stop = word.is_err();
        words.push(word);
        if stop {
            break;
        }
        index += 1;
    }
    words
}

/// The profile identifiers a feature object stores, in offset order. An
/// error stands for a stored block that is too short to hold one. Empty where
/// the object's function stores no profile.
fn profile_words(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
) -> Vec<Result<u32, ()>> {
    let Some((function, end)) = operand_span(object, types) else {
        return Vec::new();
    };
    if function == "JMBaseTabFunction"
        && types.class_name(object.form, object.flags) == Some("PartObject")
    {
        return vec![end
            .checked_add(crate::layout::early_base_tab_operands::PROFILE)
            .and_then(|at| View::u32_le_at(object.bytes, at))
            .ok_or(())];
    }
    if types.class_name(object.form, object.flags) != Some("PartObject")
        && matches!(
            function.as_str(),
            "JMProtrusionFunction" | "JMCutoutFunction"
        )
    {
        return extrusion_profiles(object, end)
            .map(|(ids, _)| ids.into_iter().map(Ok).collect())
            .unwrap_or_else(|| {
                vec![end
                    .checked_add(PROFILE_AFTER_NAME)
                    .and_then(|at| View::u32_le_at(object.bytes, at))
                    .ok_or(())]
            });
    }
    if function == SWEEP_FUNCTION {
        return match sweep_profiles(object, end) {
            Some(lists) => lists
                .traces
                .into_iter()
                .chain(lists.sections)
                .map(Ok)
                .collect(),
            None => vec![Err(())],
        };
    }
    if function == LOFT_FUNCTION {
        let mut words = loft_section_words(cluster, types, object, end);
        let sections = words.iter().filter(|word| word.is_ok()).count();
        if sections >= 2 {
            words.extend(loft_guide_words(cluster, types, object, end, sections));
        }
        return words;
    }
    profile_offsets(&function)
        .iter()
        .map(|after| {
            end.checked_add(*after)
                .and_then(|at| View::u32_le_at(object.bytes, at))
                .ok_or(())
        })
        .collect()
}

/// State the profile of each listed feature as a design sketch owned by that
/// feature. A profile that does not read adds `sketch.unread`; constraints
/// and dimensions that remain unread add `sketch.relations-unread` with their classes.
pub(crate) fn project(
    ctx: &DecodeContext<'_>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let pattern_frames = early::pattern_frames(cluster, types);
    let mut claimed = BTreeSet::new();
    let mut sketches = Vec::new();
    let mut entities = Vec::new();
    let mut constraints = Vec::new();
    for entry in listed {
        let standalone = matches!(&entry.kind, Kind::Other(class) if class == PROFILE_CLASS);
        if !standalone && !matches!(&entry.kind, Kind::Function(Some(_))) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let stored_profiles = if standalone {
            vec![Ok(entry.object)]
        } else if matches!(
            types.class_name(object.form, object.flags),
            Some(PART_CLASS | "PartObject" | "Construction object")
        ) {
            profile_words(cluster, types, &object)
        } else {
            continue;
        };
        for stored in stored_profiles {
            let Ok(profile_id) = stored else {
                losses.push(SolidEdgeLossCode::SketchUnread.note(format!(
                    "feature object {:#x} stores no profile identifier; no sketch is stated",
                    entry.object
                )));
                continue;
            };
            if matches!(&entry.kind, Kind::Function(Some(function)) if function == SWEEP_FUNCTION)
                && cluster.object(profile_id).is_some_and(|object| {
                    types.class_name(object.form, object.flags) == Some("CLSID_JMTopologyProxy")
                        && crate::proxy::edge_lines(object.bytes).is_some()
                })
            {
                continue;
            }
            if !claimed.insert(profile_id) {
                losses.push(SolidEdgeLossCode::SketchUnread.note(format!(
                    "profile object {profile_id:#x} is named by more than one feature; the sketch is \
                     stated once"
                )));
                continue;
            }
            let profile =
                match read_profile_with_frames(cluster, types, profile_id, &pattern_frames) {
                    Ok(profile) => profile,
                    Err(reason) => {
                        losses.push(SolidEdgeLossCode::SketchUnread.note(format!(
                        "profile object {profile_id:#x} of feature object {:#x} does not read: \
                         {reason}; no sketch is stated",
                        entry.object
                    )));
                        continue;
                    }
                };
            let cached = cluster.object(profile_id).is_some_and(|object| {
                types.class_name(object.form, object.flags) == Some("Pattern Profile Object")
            });
            if cached {
                losses.push(SolidEdgeLossCode::FeatureEarlyPatternFrameAssumed.note(
                    "an early pattern profile uses the frame of the first ordinary profile owning its cached curve members; the frame association is assumed (DR-1271)"
                ));
            }
            if profile.unread > 0 {
                losses.push(SolidEdgeLossCode::SketchUnread.note(format!(
                    "profile object {profile_id:#x} has {} curve member(s) that do not read; they \
                     are not stated",
                    profile.unread
                )));
            }
            if profile.assumed_members > 0 {
                losses.push(SolidEdgeLossCode::SketchOperandMembershipAssumed.note(format!(
                    "profile object {profile_id:#x}: {} curve operand(s) referenced by its relations are absent from its member list; they are read as curves of this profile",
                    profile.assumed_members
                )));
            }
            if !profile.unstated.is_empty() {
                losses.push(SolidEdgeLossCode::SketchRelationsUnread.note(format!(
                    "{} unread keypoints, constraints, dimensions or other profile members: {}",
                    profile.unstated.len(),
                    profile.unstated.join("; ")
                )));
            }
            ctx.charge_entities(1, "project Solid Edge sketch")?;
            let id = sketch_id(profile_id);
            if standalone {
                losses.push(SolidEdgeLossCode::SketchTimelineAssumed.note(
                    "a listed profile is read as a sketch operation owned by its timeline feature",
                ));
                if let Some(feature) = ir
                    .design
                    .features
                    .iter_mut()
                    .find(|f| f.id == feature_id(entry.object))
                {
                    feature.definition.operation = FeatureOperation::Sketch(id.clone());
                }
            }
            if cluster
                .object(profile_id)
                .and_then(|p| View::u32_le_at(p.bytes, profile::PROFILE_2D))
                != profile_id.checked_add(1)
            {
                losses.push(SolidEdgeLossCode::SketchMemberReferenceAssumed.note(
                    "the nonconsecutive profile-2d reference is read as the profile member list",
                ));
            }
            let mut native_options = BTreeMap::new();
            if cached {
                if let Some(generator) = early::generator(cluster, types, profile_id) {
                    let key =
                        CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "generator-group")
                            .ok_or_else(|| {
                                CodecError::malformed("the sketch option name does not read")
                            })?;
                    native_options.insert(
                        key,
                        NativeOption::Integer(Dimension::Literal(i64::from(generator))),
                    );
                }
            }
            sketches.push(Sketch {
                id: id.clone(),
                owner: feature_id(entry.object),
                name: None,
                plane: SketchPlane::Placed(Box::new(Construction::<kinds::Frame> {
                    resolved: Some(profile.frame),
                    ..construction::empty()
                })),
                solve: SketchSolve {
                    state: None,
                    status: EvaluationStatus::Current,
                },
                native_options,
                source_settings: BTreeMap::new(),
                native_ref: None,
            });
            for (member_id, relation) in profile.relations {
                ctx.charge_entities(1, "project Solid Edge sketch constraint")?;
                constraints.push(SketchConstraint {
                    id: SketchConstraintId::compose(
                        &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_constraint"),
                        member_id,
                    ),
                    sketch: id.clone(),
                    relation,
                    name: None,
                    active: None,
                    native_options: BTreeMap::new(),
                    source_settings: BTreeMap::new(),
                    native_ref: None,
                });
            }
            let curves = profile.curves.into_iter().map(|(id, curve)| {
                (
                    scoped_entity_id(id, cached.then_some(profile_id)),
                    curve,
                    Vec::new(),
                )
            });
            let points = profile.points;
            for (member_id, curve, roles) in curves.chain(points) {
                ctx.charge_entities(1, "project Solid Edge sketch entity")?;
                entities.push(SketchEntity::<Planar> {
                    id: member_id,
                    sketch: id.clone(),
                    definition: EntityDefinition::Free(curve),
                    roles,
                    construction: None,
                    centerline: None,
                    native: None,
                    native_options: BTreeMap::new(),
                    source_settings: BTreeMap::new(),
                    native_ref: None,
                });
            }
        }
    }
    sketches.sort_by(|a, b| a.id.cmp(&b.id));
    entities.sort_by(|a, b| a.id.cmp(&b.id));
    ir.design.sketch_constraints.extend(constraints);
    ir.design.sketches.extend(sketches);
    ir.design.sketch_entities.extend(entities);
    Ok(())
}

/// Name the sketches of each feature that no reader typed. A design sketch
/// is owned by a feature that holds or names it, so a feature that stays
/// `Unresolved` or `Native` states its sketches as whole-sketch selections in
/// the native options `profile`, `profile_2`, and so on. The operation keeps
/// its family and source settings.
pub(crate) fn name_untyped_profiles(listed: &[Listed], ir: &mut CadIr) {
    let design = &mut ir.design;
    for entry in listed {
        let Kind::Function(Some(_)) = &entry.kind else {
            continue;
        };
        let id = feature_id(entry.object);
        let sketches: Vec<SketchId> = design
            .sketches
            .iter()
            .filter(|sketch| sketch.owner == id)
            .map(|sketch| sketch.id.clone())
            .collect();
        if sketches.is_empty() {
            continue;
        }
        let Some(feature) = design.features.iter_mut().find(|f| f.id == id) else {
            continue;
        };
        let options = match &mut feature.definition.operation {
            FeatureOperation::Unresolved { native_options, .. }
            | FeatureOperation::Native { native_options, .. } => native_options,
            _ => continue,
        };
        if options.keys().any(|key| key.as_str().ends_with(":profile")) {
            continue;
        }
        for (index, sketch) in sketches.iter().enumerate() {
            let name = if index == 0 {
                "profile".to_owned()
            } else {
                format!("profile_{}", index + 1)
            };
            let (Some(key), Ok(selection)) = (
                CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), &name),
                profile_selection(sketch),
            ) else {
                continue;
            };
            options.insert(key, NativeOption::OrderedSelection(selection));
        }
    }
}

#[cfg(test)]
mod tests;
