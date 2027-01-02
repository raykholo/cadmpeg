// SPDX-License-Identifier: Apache-2.0
//! Transfers the ranges of open distance, angle, and free-width mates onto the
//! free coordinates of a solved joint.
//!
//! A mate's range transfers to a coordinate only when that single free
//! coordinate changes the mate's measured quantity at a constant nonzero rate
//! while every other free coordinate leaves it unchanged. Multiple mates on one
//! coordinate intersect their ranges. Mates that do not satisfy these
//! conditions remain open so `mechanism/mate.open` continues to report them.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::{PI, TAU};

use cadmpeg_ir::design::construction::{FrameAxis, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::Feature;
use cadmpeg_ir::design::ops::shared::{
    Alignment, AxisLimits, Bounds, DriveAxis, Joint, JointMotion,
};
use cadmpeg_ir::math::portable::Portable;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::queries::joint_sides::JointSides;
use cadmpeg_ir::scalar::{Angle, Length, UnitVector3};
use cadmpeg_ir::CadIr;

use crate::freedom::Freed;

use super::{resolved_bounds, Element, Face, Mate, Side, PARALLEL, TOUCHING};

/// Values smaller in magnitude than this are treated as zero when writing
/// joint-coordinate bounds so floating-point noise does not leave `-0.0` or
/// `1e-16` on a boundary that lies at the assembled pose.
const ZERO_SNAP: f64 = 1e-12;

/// An open mate whose range can be evaluated against a solved joint.
#[derive(Debug, Clone)]
pub(super) enum RangeMate {
    /// A distance mate with resolved bounds `[min, max]` in millimetres.
    Distance {
        sides: [Side; 2],
        bounds: [Option<f64>; 2],
    },
    /// An angle mate with resolved bounds `[min, max]` in radians.
    Angle {
        ways: [UnitVector3; 2],
        alignment: Option<Alignment>,
        bounds: [Option<f64>; 2],
    },
    /// A free width mate whose tab on side 1 may shift along `normal` within
    /// `bounds` (millimetres) relative to the walls on side 0.
    WidthFree {
        normal: UnitVector3,
        elements: Vec<Element>,
        bounds: [f64; 2],
    },
}

type AccumulatedLimits = BTreeMap<DriveAxis, [Option<f64>; 2]>;
type FreeAxes = Vec<(FrameAxis, UnitVector3)>;

/// Transfers any open limited mates of `pair_mates` onto `freed`, returning
/// the indices (into `mates`) of the mates whose limits were transferred.
///
/// `moving_side_of` returns which side (`0` or `1`) of a mate moves with the
/// second connector of `freed` (connector 0 is held fixed; connector 1 moves
/// along/about the axes of `freed.frame`).
pub(super) fn apply_limits(
    freed: &mut Freed,
    mates: &[Mate<'_>],
    pair_mates: &[usize],
    mut moving_side_of: impl FnMut(&Mate<'_>) -> usize,
) -> Vec<usize> {
    let entries: Vec<(usize, &RangeMate, usize)> = pair_mates
        .iter()
        .filter_map(|&mate_index| {
            let mate = &mates[mate_index];
            let range = mate.range.as_ref()?;
            Some((mate_index, range, moving_side_of(mate)))
        })
        .collect();
    if entries.is_empty() {
        return Vec::new();
    }

    let locked = locked_axes(&freed.limits);
    let candidates = candidate_frames(freed, &entries);
    let mut best_frame = None;
    let mut best_accumulated = AccumulatedLimits::new();
    let mut best_transferred = Vec::new();

    for frame in candidates {
        let (accumulated, transferred) =
            evaluate_on_frame(&freed.motion, &frame, &locked, &entries);
        if transferred.len() > best_transferred.len() {
            best_frame = Some(frame);
            best_accumulated = accumulated;
            best_transferred = transferred;
        }
    }

    if !best_accumulated.is_empty() {
        if let Some(frame) = best_frame {
            freed.frame = frame;
        }
        for freedom in DriveAxis::ALL {
            let Some([lo, hi]) = best_accumulated.get(&freedom).copied() else {
                continue;
            };
            if let Some(limit) = build_axis_limits(freedom, [lo, hi]) {
                if !freed
                    .limits
                    .iter()
                    .any(|existing| existing.freedom() == freedom)
                {
                    freed.limits.push(limit);
                }
            }
        }
    }

    best_transferred
}

fn evaluate_on_frame(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    entries: &[(usize, &RangeMate, usize)],
) -> (AccumulatedLimits, Vec<usize>) {
    let mut accumulated = AccumulatedLimits::new();
    let mut transferred = Vec::new();
    for &(mate_index, range, moving_side) in entries {
        let Some((axis, bounds)) = measure_range(motion, frame, locked, range, moving_side) else {
            continue;
        };
        if !intersect(&mut accumulated, axis, bounds) {
            continue;
        }
        transferred.push(mate_index);
    }
    (accumulated, transferred)
}

/// Candidate frames to evaluate for `freed`. Non-planar joints keep their
/// solved frame; `Planar` joints also consider in-plane `(x, y)` orientations
/// aligned to each distinct in-plane mate direction so limits transfer
/// independently of feature order.
fn candidate_frames(freed: &Freed, entries: &[(usize, &RangeMate, usize)]) -> Vec<FrameValue> {
    let mut frames = vec![freed.frame.clone()];
    if !matches!(freed.motion, JointMotion::Planar { axis: FrameAxis::Z }) {
        return frames;
    }
    let z = freed.frame.z_axis;
    for &(_, range, moving_side) in entries {
        let Some(target) = range_translation_direction(range, moving_side) else {
            continue;
        };
        if target.as_raw().dot(*z.as_raw()).abs() > PARALLEL {
            continue;
        }
        let Some(projected) = UnitVector3::normalized(z.perpendicular_part(*target.as_raw()))
        else {
            continue;
        };
        let duplicate = frames.iter().any(|existing| {
            existing.x_axis.as_raw().cross(*projected.as_raw()).norm() <= PARALLEL
                || existing.y_axis.as_raw().cross(*projected.as_raw()).norm() <= PARALLEL
        });
        if duplicate {
            continue;
        }
        if let Some(rotated) = FrameValue::from_axes(freed.frame.origin, z, projected) {
            frames.push(rotated);
        }
    }
    frames
}

/// Primary translation direction measured by a range mate, if any.
fn range_translation_direction(range: &RangeMate, moving_side: usize) -> Option<UnitVector3> {
    match range {
        RangeMate::Distance { sides, .. } => match (sides[0].element, sides[1].element) {
            (Element::Plane(_, normal), _) | (_, Element::Plane(_, normal)) => Some(normal),
            _ => {
                let fixed_side = sides[1 - moving_side];
                let moving = sides[moving_side];
                let point_of = |side: Side| match side.element {
                    Element::Line(point, _) | Element::Point(point) => Some(point),
                    Element::Plane(..) | Element::Direction(_) => None,
                };
                let raw = point_of(moving)?.vector_from(point_of(fixed_side)?);
                let line_dir = fixed_side
                    .element
                    .direction()
                    .or_else(|| moving.element.direction());
                let w0 = line_dir.map_or(raw, |along| along.perpendicular_part(raw));
                UnitVector3::normalized(w0)
            }
        },
        RangeMate::WidthFree { normal, .. } => Some(*normal),
        RangeMate::Angle { .. } => None,
    }
}

/// Axes already locked to `[0, 0]` on `freed` (such as a `Planar` joint whose
/// rotation is held by a parallel mate).
fn locked_axes(limits: &[AxisLimits]) -> BTreeSet<DriveAxis> {
    let mut locked = BTreeSet::new();
    for limit in limits {
        let zero = match limit {
            AxisLimits::Rotation {
                limits: Some(bounds),
                ..
            } => matches!(
                (&bounds.min, &bounds.max),
                (
                    Some(Dimension::Literal(lo)),
                    Some(Dimension::Literal(hi)),
                ) if lo.get() == 0.0 && hi.get() == 0.0
            ),
            AxisLimits::Translation {
                limits: Some(bounds),
                ..
            } => matches!(
                (&bounds.min, &bounds.max),
                (
                    Some(Dimension::Literal(lo)),
                    Some(Dimension::Literal(hi)),
                ) if lo.get() == 0.0 && hi.get() == 0.0
            ),
            _ => false,
        };
        if zero {
            locked.insert(limit.freedom());
        }
    }
    locked
}

/// Evaluates `range` against `(motion, frame)`, returning the single free
/// coordinate that measures the range at constant rate and the mapped
/// `[min, max]` coordinate bounds.
fn measure_range(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    range: &RangeMate,
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    match range {
        RangeMate::Distance { sides, bounds } => {
            measure_distance(motion, frame, locked, *sides, *bounds, moving_side)
        }
        RangeMate::Angle {
            ways,
            alignment,
            bounds,
        } => measure_angle(
            motion,
            frame,
            locked,
            *ways,
            alignment.as_ref(),
            *bounds,
            moving_side,
        ),
        RangeMate::WidthFree {
            normal,
            elements,
            bounds,
        } => measure_width_free(
            motion,
            frame,
            locked,
            *normal,
            elements,
            *bounds,
            moving_side,
        ),
    }
}

/// Free translations and rotations of `motion`, paired with their unit axes in
/// `frame`.
fn free_coordinates(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
) -> (FreeAxes, FreeAxes) {
    let mut translations = Vec::new();
    let mut rotations = Vec::new();
    for freedom in DriveAxis::ALL {
        if motion.leaves(freedom) != Some(true) || locked.contains(&freedom) {
            continue;
        }
        match freedom {
            DriveAxis::Translation { axis } => {
                translations.push((axis, frame_axis_unit(frame, axis)));
            }
            DriveAxis::Rotation { axis } => {
                rotations.push((axis, frame_axis_unit(frame, axis)));
            }
        }
    }
    (translations, rotations)
}

fn frame_axis_unit(frame: &FrameValue, axis: FrameAxis) -> UnitVector3 {
    match axis {
        FrameAxis::X => frame.x_axis,
        FrameAxis::Y => frame.y_axis,
        FrameAxis::Z => frame.z_axis,
    }
}

fn measure_distance(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    sides: [Side; 2],
    bounds: [Option<f64>; 2],
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    let [min, max] = bounds;
    if min.is_none() && max.is_none() {
        return None;
    }
    if matches!((min, max), (Some(lo), Some(hi)) if lo > hi + TOUCHING) {
        return None;
    }

    if matches!(sides[0].element, Element::Plane(..))
        || matches!(sides[1].element, Element::Plane(..))
    {
        return measure_plane_distance(motion, frame, locked, sides, bounds, moving_side);
    }

    measure_non_plane_distance(motion, frame, locked, sides, bounds, moving_side)
}

fn measure_plane_distance(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    sides: [Side; 2],
    [min, max]: [Option<f64>; 2],
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    let (plane_side, plane_origin, plane_normal, other) = match (sides[0].element, sides[1].element)
    {
        (Element::Plane(origin, normal), _) => (0, origin, normal, sides[1]),
        (_, Element::Plane(origin, normal)) => (1, origin, normal, sides[0]),
        _ => return None,
    };

    let ((Element::Plane(other_point, _) | Element::Point(other_point), Face::Bare)
    | (Element::Line(other_point, _), Face::Bare | Face::Unstated)) = (other.element, other.face)
    else {
        return None;
    };

    let s0 = other_point
        .vector_from(plane_origin)
        .dot(*plane_normal.as_raw());
    let signed_range = min.is_some_and(|v| v < -TOUCHING) || max.is_some_and(|v| v < -TOUCHING);
    let sense = if signed_range || s0 >= -TOUCHING {
        1.0
    } else {
        -1.0
    };
    let d0 = sense * s0;

    if min.is_some_and(|lo| d0 < lo - TOUCHING) || max.is_some_and(|hi| d0 > hi + TOUCHING) {
        return None;
    }

    let origin = frame.origin.get();
    let (translations, rotations) = free_coordinates(motion, frame, locked);
    for (_, rot_axis) in &rotations {
        if rot_axis.as_raw().cross(*plane_normal.as_raw()).norm() <= PARALLEL {
            continue;
        }
        // A rotation whose axis is not parallel to the plane normal changes
        // the distance unless the plane is fixed and the moving element itself
        // is invariant under that rotation (lies on the rotation axis).
        if plane_side == moving_side {
            return None;
        }
        if !element_invariant_under_rotation(other.element, origin, *rot_axis) {
            return None;
        }
    }

    let sign = if moving_side == plane_side {
        -sense
    } else {
        sense
    };
    let (axis, rate) = sole_linear_translation(&translations, |u| {
        sign * u.as_raw().dot(*plane_normal.as_raw())
    })?;
    let mapped = map_linear_bounds(d0, rate, [min, max])?;
    Some((DriveAxis::Translation { axis }, mapped))
}

fn measure_non_plane_distance(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    sides: [Side; 2],
    [min, max]: [Option<f64>; 2],
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    // Without a plane normal, unsigned distance reflects at zero; require a
    // non-negative minimum so the range stays on the constant-rate branch.
    let lo = min?;
    if lo < -TOUCHING || max.is_some_and(|hi| hi < -TOUCHING) {
        return None;
    }

    let fixed_side = sides[1 - moving_side];
    let moving = sides[moving_side];
    let point_of = |side: Side| match (side.element, side.face) {
        (Element::Line(point, _), Face::Bare | Face::Unstated)
        | (Element::Point(point), Face::Bare) => Some(point),
        _ => None,
    };
    let p_fix = point_of(fixed_side)?;
    let p_mov = point_of(moving)?;
    let line_dir = fixed_side
        .element
        .direction()
        .or_else(|| moving.element.direction());
    let raw = p_mov.vector_from(p_fix);
    let w0 = line_dir.map_or(raw, |along| along.perpendicular_part(raw));
    let d0 = w0.norm();
    if d0 <= TOUCHING {
        return None;
    }
    if d0 < lo - TOUCHING || max.is_some_and(|hi| d0 > hi + TOUCHING) {
        return None;
    }
    let w_hat = UnitVector3::normalized(w0)?;

    let origin = frame.origin.get();
    let (translations, rotations) = free_coordinates(motion, frame, locked);
    for (_, rot_axis) in &rotations {
        if !element_invariant_under_rotation(moving.element, origin, *rot_axis) {
            return None;
        }
    }

    // Every free translation must have zero component perpendicular to `w_hat`
    // (otherwise it introduces quadratic/nonlinear coupling into `|w(q)|`).
    let mut active = None;
    for &(axis, u) in &translations {
        let u_eff = line_dir.map_or(*u.as_raw(), |along| along.perpendicular_part(*u.as_raw()));
        let perp = u_eff.cross(*w_hat.as_raw()).norm();
        if perp > PARALLEL {
            return None;
        }
        let rate = u_eff.dot(*w_hat.as_raw());
        if rate.abs() > PARALLEL {
            if active.is_some() {
                return None;
            }
            active = Some((axis, rate));
        }
    }
    let (axis, rate) = active?;
    let mapped = map_linear_bounds(d0, rate, [min, max])?;
    Some((DriveAxis::Translation { axis }, mapped))
}

fn measure_width_free(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    normal: UnitVector3,
    elements: &[Element],
    [lo, hi]: [f64; 2],
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    if lo > hi + TOUCHING || lo > TOUCHING || hi < -TOUCHING {
        return None;
    }
    let origin = frame.origin.get();
    let (translations, rotations) = free_coordinates(motion, frame, locked);
    for (_, rot_axis) in &rotations {
        if rot_axis.as_raw().cross(*normal.as_raw()).norm() <= PARALLEL {
            continue;
        }
        if moving_side == 0 {
            return None;
        }
        if !elements
            .iter()
            .all(|&element| element_invariant_under_rotation(element, origin, *rot_axis))
        {
            return None;
        }
    }
    let sign = if moving_side == 1 { 1.0 } else { -1.0 };
    let (axis, rate) =
        sole_linear_translation(&translations, |u| sign * u.as_raw().dot(*normal.as_raw()))?;
    let mapped = map_linear_bounds(0.0, rate, [Some(lo), Some(hi)])?;
    Some((DriveAxis::Translation { axis }, mapped))
}

fn measure_angle(
    motion: &JointMotion,
    frame: &FrameValue,
    locked: &BTreeSet<DriveAxis>,
    ways: [UnitVector3; 2],
    alignment: Option<&Alignment>,
    [min, max]: [Option<f64>; 2],
    moving_side: usize,
) -> Option<(DriveAxis, [Option<f64>; 2])> {
    if min.is_none() && max.is_none() {
        return None;
    }
    if matches!((min, max), (Some(lo), Some(hi)) if lo > hi + PARALLEL) {
        return None;
    }

    let (_, rotations) = free_coordinates(motion, frame, locked);
    let [(rot_axis, u)] = rotations.as_slice() else {
        return None;
    };

    // Constant rate d(angle)/d(theta) = +/-1 requires both directions to lie
    // in the plane normal to the rotation axis.
    if ways[0].as_raw().dot(*u.as_raw()).abs() > PARALLEL
        || ways[1].as_raw().dot(*u.as_raw()).abs() > PARALLEL
    {
        return None;
    }

    let a = UnitVector3::normalized(u.perpendicular_part(*ways[1 - moving_side].as_raw()))?;
    let b = UnitVector3::normalized(u.perpendicular_part(*ways[moving_side].as_raw()))?;
    let neg_b = UnitVector3::normalized(b.as_raw().scale(-1.0))?;

    let candidates: &[UnitVector3] = match alignment {
        Some(Alignment::Aligned) => std::slice::from_ref(&b),
        Some(Alignment::Opposed) => std::slice::from_ref(&neg_b),
        None | Some(Alignment::Nearest | Alignment::Native(_)) => &[b, neg_b],
    };

    let in_bounds = |val: f64| {
        min.is_none_or(|lo| val >= lo - PARALLEL) && max.is_none_or(|hi| val <= hi + PARALLEL)
    };
    let signed_range = min.is_some_and(|v| v < -PARALLEL) || max.is_some_and(|v| v < -PARALLEL);

    for &b_eff in candidates {
        let sin = a.as_raw().cross(*b_eff.as_raw()).dot(*u.as_raw());
        let cos = a.as_raw().dot(*b_eff.as_raw());
        let phi0 = sin.portable_atan2(cos);
        if let Some((a0, rate)) = select_angle_branch(phi0, signed_range, in_bounds) {
            let mapped = map_linear_bounds(a0, rate, [min, max])?;
            return Some((DriveAxis::Rotation { axis: *rot_axis }, mapped));
        }
    }

    None
}

/// Chooses `(a0, rate)` with `rate` in `{+1, -1}` such that the mate's angle
/// varies as `a(theta) = a0 + rate * theta` around `theta = 0` and holds at
/// `theta = 0`.
fn select_angle_branch(
    phi0: f64,
    signed_range: bool,
    in_bounds: impl Fn(f64) -> bool,
) -> Option<(f64, f64)> {
    if signed_range {
        if in_bounds(phi0) {
            return Some((phi0, 1.0));
        }
        if in_bounds(-phi0) {
            return Some((-phi0, -1.0));
        }
        return None;
    }
    let a_abs = phi0.abs();
    if in_bounds(a_abs) {
        let rate = if phi0 < -PARALLEL && (PI + phi0) > PARALLEL {
            -1.0
        } else {
            1.0
        };
        return Some((a_abs, rate));
    }
    // Check ranges that wrap past pi into [0, 2*pi).
    let phi_pos = phi0.rem_euclid(TAU);
    if in_bounds(phi_pos) {
        return Some((phi_pos, 1.0));
    }
    let phi_neg = (-phi0).rem_euclid(TAU);
    if in_bounds(phi_neg) {
        return Some((phi_neg, -1.0));
    }
    None
}

/// Whether `element` is left completely unchanged by rotation about the line
/// through `origin` along `axis`.
fn element_invariant_under_rotation(element: Element, origin: Point3, axis: UnitVector3) -> bool {
    match element {
        Element::Point(point) => {
            axis.perpendicular_part(point.vector_from(origin)).norm() <= TOUCHING
        }
        Element::Line(point, dir) => {
            axis.as_raw().cross(*dir.as_raw()).norm() <= PARALLEL
                && axis.perpendicular_part(point.vector_from(origin)).norm() <= TOUCHING
        }
        Element::Plane(_, normal) => axis.as_raw().cross(*normal.as_raw()).norm() <= PARALLEL,
        Element::Direction(dir) => axis.as_raw().cross(*dir.as_raw()).norm() <= PARALLEL,
    }
}

/// Finds the unique free translation whose linear rate exceeds `PARALLEL`.
fn sole_linear_translation(
    translations: &[(FrameAxis, UnitVector3)],
    rate_of: impl Fn(UnitVector3) -> f64,
) -> Option<(FrameAxis, f64)> {
    let mut found = None;
    for &(axis, u) in translations {
        let rate = rate_of(u);
        if rate.abs() > PARALLEL {
            if found.is_some() {
                return None;
            }
            found = Some((axis, rate));
        }
    }
    found
}

/// Maps `[min, max]` of `m(q) = m0 + rate * q` onto bounds on `q`.
fn map_linear_bounds(m0: f64, rate: f64, [min, max]: [Option<f64>; 2]) -> Option<[Option<f64>; 2]> {
    if !m0.is_finite() || !rate.is_finite() || rate.abs() <= PARALLEL {
        return None;
    }
    let convert = |bound: Option<f64>| -> Option<Option<f64>> {
        match bound {
            None => Some(None),
            Some(val) => {
                let q = (val - m0) / rate;
                q.is_finite().then_some(Some(q))
            }
        }
    };
    let q_min = convert(min)?;
    let q_max = convert(max)?;
    let [mut lo, mut hi] = if rate > 0.0 {
        [q_min, q_max]
    } else {
        [q_max, q_min]
    };
    if let (Some(l), Some(h)) = (lo, hi) {
        if l > h {
            let mid = 0.5 * (l + h);
            lo = Some(mid);
            hi = Some(mid);
        }
    }
    Some([lo, hi])
}

/// Intersects `bounds` into `accumulated[axis]`. Returns `false` and leaves
/// `accumulated` unchanged if the intersection is empty beyond tolerance.
fn intersect(
    accumulated: &mut BTreeMap<DriveAxis, [Option<f64>; 2]>,
    axis: DriveAxis,
    [new_lo, new_hi]: [Option<f64>; 2],
) -> bool {
    let [cur_lo, cur_hi] = accumulated.get(&axis).copied().unwrap_or([None, None]);
    let mut lo = match (cur_lo, new_lo) {
        (Some(a), Some(b)) => Some(a.max(b)),
        (a, b) => a.or(b),
    };
    let mut hi = match (cur_hi, new_hi) {
        (Some(a), Some(b)) => Some(a.min(b)),
        (a, b) => a.or(b),
    };
    let tol = if axis.is_rotation() {
        PARALLEL
    } else {
        TOUCHING
    };
    if let (Some(l), Some(h)) = (lo, hi) {
        if l > h + tol {
            return false;
        }
        if l > h {
            let mid = 0.5 * (l + h);
            lo = Some(mid);
            hi = Some(mid);
        }
    }
    if lo.is_none() && hi.is_none() {
        return false;
    }
    accumulated.insert(axis, [lo, hi]);
    true
}

fn snap_zero(value: f64) -> f64 {
    if value.abs() < ZERO_SNAP {
        0.0
    } else {
        value
    }
}

fn build_bound<Q>(bound: Option<f64>, wrap: impl Fn(f64) -> Option<Q>) -> Result<Option<Q>, ()> {
    bound
        .map(|value| wrap(snap_zero(value)).ok_or(()))
        .transpose()
}

/// A motion joint already present in the document (either stated directly or
/// synthesized by an earlier completion pass).
pub(super) struct ExistingMotion<'ir> {
    pub(super) parts: [Option<usize>; 2],
    pub(super) feature: &'ir Feature,
    pub(super) joint: &'ir Joint,
    pub(super) motion: &'ir JointMotion,
    pub(super) limits: &'ir [AxisLimits],
    pub(super) frame: FrameValue,
}

/// Whether `existing` already enforces the coordinate bounds required by
/// `range` along its sole constant-rate coordinate.
pub(super) fn satisfied_by_existing(
    ir: &CadIr,
    sides: &JointSides<'_>,
    existing: &ExistingMotion<'_>,
    range: &RangeMate,
    moving_side: usize,
) -> bool {
    let locked = locked_axes(existing.limits);
    let Some((axis, [req_lo, req_hi])) = measure_range(
        existing.motion,
        &existing.frame,
        &locked,
        range,
        moving_side,
    ) else {
        return false;
    };
    let Some(q0) = sides.coordinate(existing.feature, existing.joint, axis) else {
        return false;
    };
    let Some([ex_lo, ex_hi]) = existing_axis_bounds(ir, existing.limits, axis) else {
        return false;
    };
    let tol = if axis.is_rotation() {
        PARALLEL
    } else {
        TOUCHING
    };
    if matches!((ex_lo, ex_hi), (Some(lo), Some(hi)) if lo > hi + tol) {
        return false;
    }
    let lo_ok = req_lo.is_none_or(|req| ex_lo.is_some_and(|ex| ex >= req + q0 - tol));
    let hi_ok = req_hi.is_none_or(|req| ex_hi.is_some_and(|ex| ex <= req + q0 + tol));
    lo_ok && hi_ok
}

fn existing_axis_bounds(
    ir: &CadIr,
    limits: &[AxisLimits],
    freedom: DriveAxis,
) -> Option<[Option<f64>; 2]> {
    for limit in limits {
        if limit.freedom() != freedom {
            continue;
        }
        return match limit {
            AxisLimits::Translation {
                limits: Some(bounds),
                ..
            } => resolved_bounds(bounds, |dim| {
                Some(ir.dimension_value(dim).ok().flatten()?.get())
            }),
            AxisLimits::Rotation {
                limits: Some(bounds),
                ..
            } => resolved_bounds(bounds, |dim| {
                Some(ir.dimension_value(dim).ok().flatten()?.get())
            }),
            _ => None,
        };
    }
    None
}

fn build_axis_limits(freedom: DriveAxis, [lo, hi]: [Option<f64>; 2]) -> Option<AxisLimits> {
    match freedom {
        DriveAxis::Translation { axis } => {
            let min = build_bound(lo, Length::new).ok()?;
            let max = build_bound(hi, Length::new).ok()?;
            let bounds = Bounds::literal(min, max).ok()??;
            Some(AxisLimits::Translation {
                axis,
                limits: Some(bounds),
                rest: None,
            })
        }
        DriveAxis::Rotation { axis } => {
            let min = build_bound(lo, Angle::new).ok()?;
            let max = build_bound(hi, Angle::new).ok()?;
            let bounds = Bounds::literal(min, max).ok()??;
            Some(AxisLimits::Rotation {
                axis,
                limits: Some(bounds),
                rest: None,
            })
        }
    }
}
