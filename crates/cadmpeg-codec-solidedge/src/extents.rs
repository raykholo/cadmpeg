// SPDX-License-Identifier: Apache-2.0
//! Extrude and revolve extents (`docs/formats/solidedge.md` §6): the extent
//! kind, side, depth, axis and angle of a protrusion, a cutout and a revolved
//! protrusion, stated on the feature's design operation.
//!
//! A feature whose slots do not resolve, or hold a value the specification
//! does not state, stays unresolved and adds `feature.extent-unread`. Stored
//! lengths are metres; the design states millimetres.

use std::collections::BTreeMap;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::{kinds, AxisValue, Construction, FrameValue, PlaneValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, SketchId};
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection, ExtrudeOrigin, Revolve};
use cadmpeg_ir::design::options::{BodyForm, Boolean, BooleanOp, SolidOutput, SymmetricMeasure};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OrderedSelection, PickTarget, Picked, Picks, Selection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use crate::construction;
use crate::features::{feature_id, function_span, Kind, Listed};
use crate::layout::{double_value, from_to_extent, keypoint_extent, ref_axis, reference_plane};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

/// The class of a feature stored as a part function.
pub(crate) const PART_CLASS: &str = "CLSID_JMPart";
/// The class of a stored number.
pub(crate) const DOUBLE_CLASS: &str = "Double Value Object";
/// The class of a stored dimension.
pub(crate) const DIMENSION_CLASS: &str = "CLSID_JDim";
/// The class of a stored revolve axis.
const AXIS_CLASS: &str = "CLSID_JMRefAxis";

/// Bytes from the end of a function name to each parameter slot (§6.1).
pub(crate) const KIND_AFTER_NAME: usize = 100;
pub(crate) const SIDE_AFTER_NAME: usize = 128;
/// The extent kind and side of a hole (§7.2).
pub(crate) const KIND_AFTER_NAME_HOLE: usize = 208;
pub(crate) const SIDE_AFTER_NAME_HOLE: usize = 236;
const DEPTH_AFTER_NAME: usize = 184;
const AXIS_AFTER_NAME: usize = 184;
const ANGLE_AFTER_NAME: usize = 212;

/// The extent-kind values (§6.2).
pub(crate) const KIND_FINITE: f64 = 13.0;
const KIND_THROUGH_NEXT: f64 = 14.0;
const KIND_KEYPOINT: f64 = 72.0;
const KIND_FROM_TO: f64 = 15.0;
pub(crate) const KIND_THROUGH_ALL: f64 = 16.0;
/// The side values (§6.2).
pub(crate) const SIDE_AGAINST: f64 = 1.0;
pub(crate) const SIDE_ALONG: f64 = 2.0;
const SIDE_BOTH: f64 = 3.0;
const SIDE_CUT_BOTH: f64 = 6.0;

/// A stored enumeration value equals its code within this distance.
pub(crate) const EPS_CODE: f64 = 1e-9;
/// A stored axis direction has unit length within this distance.
const EPS_AXIS_UNIT: f64 = 1e-6;
/// A profile point lies on the axis when its sense value is within this
/// bound, in square millimetres.
const EPS_ON_AXIS: f64 = 1e-9;
/// A sweep angle exceeds a full turn by no more than this, in radians.
const EPS_FULL_TURN: f64 = 1e-9;
/// Millimetres per metre.
pub(crate) const MM_PER_M: f64 = 1000.0;
/// Bytes of one `f64`.
const REAL: usize = 8;

/// What a feature function extends.
#[derive(Clone, Copy)]
enum Shape {
    /// An extruded protrusion (`cut` false) or cutout (`cut` true).
    Extrude { cut: bool },
    /// A revolved protrusion.
    Revolve,
}

fn shape(function: &str) -> Option<Shape> {
    Some(match function {
        "JMProtrusionFunction" => Shape::Extrude { cut: false },
        "JMCutoutFunction" => Shape::Extrude { cut: true },
        "JMRevolvedProtrusionFunction" => Shape::Revolve,
        _ => return None,
    })
}

/// The sketch a feature owns: its identifier, frame, the model-space end
/// points of its lines and its circular curves, in millimetres.
pub(crate) struct Profile {
    pub(crate) id: SketchId,
    frame: FrameValue,
    points: Vec<Vector3>,
    arcs: Vec<ModelArc>,
}

impl Profile {
    /// Sample points of the profile curves: the line ends, the arc ends and
    /// the four quadrant points of each circle.
    pub(crate) fn samples(&self) -> Vec<Vector3> {
        let mut samples = self.points.clone();
        for arc in &self.arcs {
            let at = |t: f64| {
                let (cos, sin) = (t.cos(), t.sin());
                Vector3::new(
                    arc.centre.x + arc.u.x * cos + arc.v.x * sin,
                    arc.centre.y + arc.u.y * cos + arc.v.y * sin,
                    arc.centre.z + arc.u.z * cos + arc.v.z * sin,
                )
            };
            if arc.sweep >= std::f64::consts::TAU {
                for quarter in 0..4 {
                    samples.push(at(f64::from(quarter) * std::f64::consts::FRAC_PI_2));
                }
            } else {
                samples.push(at(arc.start));
                samples.push(at(arc.start + arc.sweep));
            }
        }
        samples
    }
}

/// A circle or arc in model space: the points `centre + u cos t + v sin t`
/// for `t` from `start` through `sweep` radians.
struct ModelArc {
    centre: Vector3,
    u: Vector3,
    v: Vector3,
    start: f64,
    sweep: f64,
}

pub(crate) fn is(value: f64, code: f64) -> bool {
    (value - code).abs() <= EPS_CODE
}

/// The `u32` identifier stored `after` bytes past the function name ending at
/// `end`.
pub(crate) fn slot(object: &Object<'_>, end: usize, after: usize) -> Result<u32, String> {
    end.checked_add(after)
        .and_then(|at| View::u32_le_at(object.bytes, at))
        .ok_or_else(|| format!("the feature block has no slot {after} bytes after its name"))
}

/// The object `id` names and its class.
pub(crate) fn named<'a>(
    cluster: &Cluster<'a>,
    types: &'a TypeTable,
    id: u32,
    what: &str,
) -> Result<(Object<'a>, &'a str), String> {
    if id == 0 {
        return Err(format!("the {what} slot names no object"));
    }
    let object = cluster
        .object(id)
        .ok_or_else(|| format!("the {what} object {id:#x} is not in the cluster"))?;
    let class = types
        .class_name(object.form, object.flags)
        .ok_or_else(|| format!("the {what} object {id:#x} has no class"))?;
    Ok((object, class))
}

pub(crate) fn real_at(object: &Object<'_>, at: usize, what: &str) -> Result<f64, String> {
    View::f64_le_at(object.bytes, at)
        .filter(|value| value.is_finite())
        .ok_or_else(|| format!("the {what} object does not hold a finite value"))
}

/// The value of a `CLSID_JDim` (§7.1).
pub(crate) fn dimension_value(object: &Object<'_>, what: &str) -> Result<f64, String> {
    crate::dimension::value(object.bytes)
        .ok_or_else(|| format!("the {what} object is not a readable dimension"))
}

/// The value of a `Double Value Object`.
pub(crate) fn double_slot(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    after: usize,
    what: &str,
) -> Result<f64, String> {
    let id = slot(object, end, after)?;
    let (found, class) = named(cluster, types, id, what)?;
    if class != DOUBLE_CLASS {
        return Err(format!("the {what} object is of class {class}"));
    }
    real_at(&found, double_value::VALUE, what)
}

/// The value of a `CLSID_JDim` or a `Double Value Object`.
pub(crate) fn measure_slot(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    after: usize,
    what: &str,
) -> Result<f64, String> {
    let id = slot(object, end, after)?;
    let (found, class) = named(cluster, types, id, what)?;
    match class {
        DOUBLE_CLASS => real_at(&found, double_value::VALUE, what),
        DIMENSION_CLASS => dimension_value(&found, what),
        other => Err(format!("the {what} object is of class {other}")),
    }
}

/// A sweep boolean: a protrusion joins, a cutout cuts.
pub(crate) fn output(cut: bool) -> SolidOutput {
    SolidOutput {
        body: Some(BodyForm::Solid),
        boolean: Some(Boolean::Apply {
            op: if cut { BooleanOp::Cut } else { BooleanOp::Join },
            targets: None,
        }),
    }
}

pub(crate) fn profile_selection(sketch: &SketchId) -> Result<OrderedSelection, String> {
    profile_selections(std::slice::from_ref(sketch))
}

fn profile_selections(sketches: &[SketchId]) -> Result<OrderedSelection, String> {
    let picks = sketches
        .iter()
        .map(|sketch| Picked {
            target: PickTarget::Sketch(sketch.clone()),
            context: None,
            native: None,
            domain: None,
            witness: None,
            resolved: None,
        })
        .collect();
    Ok(Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(picks).map_err(|_| "the profile selection is invalid".to_owned())?,
        ),
        native: None,
    })
}

fn length(metres: f64) -> Result<Dimension<Length>, String> {
    Length::new(metres * MM_PER_M)
        .map(Dimension::Literal)
        .ok_or_else(|| "a stored length is not finite".to_owned())
}

fn limiting_reference(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Result<Limit<Length>, String> {
    let (object, class) = named(cluster, types, id, "limiting plane")?;
    if class == "CLSID_JMTopologyProxy" {
        if let Some(plane) = crate::proxy::plane_value(object.bytes) {
            return Ok(Limit::ToPlane(Construction {
                resolved: Some(plane),
                ..construction::empty()
            }));
        }
        if crate::proxy::geometry_at(object.bytes).is_some() {
            return Err("the limiting proxy has no finite plane".to_owned());
        }
        let pick = Picked {
            target: PickTarget::Native { within: None },
            native: Some(NativeName {
                codec: cadmpeg_ir::codec_id!("solidedge"),
                value: NativeNameValue::Integers(vec![i64::from(id)]),
            }),
            context: None,
            domain: None,
            witness: None,
            resolved: None,
        };
        return Ok(Limit::ToGeometry {
            target: Selection {
                at: Anchor::Input,
                picks: Picks::Named(
                    Members::new(vec![pick])
                        .map_err(|_| "the limiting proxy selection is invalid".to_owned())?,
                ),
                native: None,
            },
            offset: None,
            extend: None,
            far: None,
        });
    }
    if class != "ReferencePlaneObject" {
        return Err(format!("the limiting plane object is of class {class}"));
    }
    let point = vector(&object, reference_plane::POINT)?;
    let normal = vector(&object, reference_plane::NORMAL)?;
    if (normal.norm() - 1.0).abs() > EPS_AXIS_UNIT {
        return Err("the limiting plane normal is not a unit vector".to_owned());
    }
    let basis = if normal.x.abs() < 0.5 {
        Vector3::new(1.0, 0.0, 0.0)
    } else {
        Vector3::new(0.0, 1.0, 0.0)
    };
    Ok(Limit::ToPlane(Construction {
        resolved: Some(PlaneValue {
            origin: FinitePoint3::new(Point3::new(
                point.x * MM_PER_M,
                point.y * MM_PER_M,
                point.z * MM_PER_M,
            ))
            .ok_or_else(|| "the limiting plane point is not finite".to_owned())?,
            normal: UnitVector3::normalized(normal)
                .ok_or_else(|| "the limiting plane normal is degenerate".to_owned())?,
            x_axis: UnitVector3::normalized(normal.cross(basis))
                .ok_or_else(|| "the limiting plane frame is degenerate".to_owned())?,
        }),
        ..construction::empty()
    }))
}

fn extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    cut: bool,
    profile: &Profile,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(cluster, types, object, end, KIND_AFTER_NAME, "extent kind")?;
    let side = double_slot(cluster, types, object, end, SIDE_AFTER_NAME, "side")?;
    let both = is(side, SIDE_BOTH)
        || (cut
            && (is(kind, KIND_THROUGH_ALL) || is(kind, KIND_THROUGH_NEXT))
            && is(side, SIDE_CUT_BOTH));
    let against = is(side, SIDE_AGAINST);
    if !both && !against && !is(side, SIDE_ALONG) {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let span = if is(kind, KIND_FROM_TO) {
        let mut limits = Vec::new();
        for after in [
            from_to_extent::FACE,
            from_to_extent::FIRST_PLANE,
            from_to_extent::SECOND_PLANE,
        ] {
            let id = slot(object, end, after).map_err(|reason| format!("kind 15: {reason}"))?;
            if id != 0 {
                limits.push(limiting_reference(cluster, types, id)?);
            }
        }
        let [start, end]: [Limit<Length>; 2] = limits
            .try_into()
            .map_err(|_| "kind 15 does not name two readable limits".to_owned())?;
        Span::Between {
            start: Box::new(start),
            end: Box::new(end),
        }
    } else if is(kind, KIND_KEYPOINT) {
        let id = slot(object, end, DEPTH_AFTER_NAME)?;
        let (extent, class) = named(cluster, types, id, "keypoint extent")?;
        if class != "CLSID_JMKeyPointExtent" {
            return Err(format!("the keypoint extent object is of class {class}"));
        }
        let target = View::u32_le_at(extent.bytes, keypoint_extent::TARGET)
            .ok_or_else(|| "the keypoint extent has no target".to_owned())?;
        let (target, class) = named(cluster, types, target, "keypoint target")?;
        if !matches!(class, "CLSID_JMTopologyProxy" | "CLSID_JExtRefObject") {
            return Err(format!("the keypoint target object is of class {class}"));
        }
        let vertex_class = [
            0x72, 0xc7, 0xd4, 0x1d, 0x15, 0x3a, 0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b,
            0x41, 0x02,
        ];
        let at = target
            .bytes
            .windows(vertex_class.len())
            .position(|bytes| bytes == vertex_class)
            .ok_or_else(|| "the keypoint target is not a vertex".to_owned())?;
        let point = crate::proxy::vertex_point(&target.bytes[at..])
            .ok_or_else(|| "the keypoint target has no finite vertex".to_owned())?;
        let origin = profile.frame.origin.get();
        let distance = Vector3::new(point.x - origin.x, point.y - origin.y, point.z - origin.z)
            .dot(Vector3::from(profile.frame.z_axis))
            .abs();
        if distance <= 0.0 {
            return Err("the keypoint lies in the profile plane".to_owned());
        }
        if both {
            Span::Symmetric {
                amount: Some(length(distance / MM_PER_M)?),
                measure: Some(SymmetricMeasure::PerSide),
            }
        } else {
            Span::Between {
                start: Box::new(Limit::AtOrigin),
                end: Box::new(Limit::ToPoint(Construction::<kinds::Point> {
                    resolved: Some(
                        FinitePoint3::new(Point3::new(point.x, point.y, point.z))
                            .ok_or_else(|| "the keypoint is not finite".to_owned())?,
                    ),
                    ..construction::empty()
                })),
            }
        }
    } else if is(kind, KIND_FINITE) {
        let depth = measure_slot(cluster, types, object, end, DEPTH_AFTER_NAME, "depth")?;
        if depth <= 0.0 {
            return Err(format!("the depth {depth} is not positive"));
        }
        let amount = length(depth)?;
        if both {
            // The stored depth is the total extent of both sides.
            Span::Symmetric {
                amount: Some(amount),
                measure: Some(SymmetricMeasure::Total),
            }
        } else {
            Span::Between {
                start: Box::new(Limit::AtOrigin),
                end: Box::new(Limit::Amount(amount)),
            }
        }
    } else if is(kind, KIND_THROUGH_ALL) || is(kind, KIND_THROUGH_NEXT) {
        let limit = || {
            if is(kind, KIND_THROUGH_ALL) {
                Limit::ThroughAll
            } else {
                Limit::Next
            }
        };
        Span::Between {
            start: Box::new(if both { limit() } else { Limit::AtOrigin }),
            end: Box::new(limit()),
        }
    } else {
        return Err(format!(
            "the extent kind {kind} is not 13, 14, 15, 16 or 72"
        ));
    };
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile: profile_selection(&profile.id)?,
        loops: None,
        direction: Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(against)),
        }),
        origin: Some(ExtrudeOrigin::ProfilePlane),
        span: Some(span),
        draft: None,
        fit: None,
        outside: None,
        sheet_cut: None,
        output: output(cut),
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

/// Three consecutive `f64` of an axis object, in metres.
fn vector(object: &Object<'_>, at: usize) -> Result<Vector3, String> {
    let at_index = |index: usize| {
        at.checked_add(index.checked_mul(REAL)?)
            .and_then(|at| View::f64_le_at(object.bytes, at))
            .filter(|value| value.is_finite())
    };
    match (at_index(0), at_index(1), at_index(2)) {
        (Some(x), Some(y), Some(z)) => Ok(Vector3::new(x, y, z)),
        _ => Err("the axis object does not hold finite values".to_owned()),
    }
}

fn axis(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<AxisValue, String> {
    axis_at(cluster, types, object, end, AXIS_AFTER_NAME)
}

/// The axis of the `CLSID_JMRefAxis` object stored `after` bytes past the
/// function name ending at `end` (§6.4), in millimetres.
pub(crate) fn axis_at(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    after: usize,
) -> Result<AxisValue, String> {
    let id = slot(object, end, after)?;
    let (found, class) = named(cluster, types, id, "axis")?;
    if class != AXIS_CLASS {
        return Err(format!("the axis object is of class {class}"));
    }
    if found.bytes.get(ref_axis::MARKER).copied() != Some(ref_axis::MARKER_VALUE) {
        return Err("the axis object does not carry the axis marker".to_owned());
    }
    let point = vector(&found, ref_axis::POINT)?;
    let direction = vector(&found, ref_axis::DIRECTION)?;
    if (direction.norm() - 1.0).abs() > EPS_AXIS_UNIT {
        return Err("the axis direction is not a unit vector".to_owned());
    }
    Ok(AxisValue {
        origin: FinitePoint3::new(Point3::new(
            point.x * MM_PER_M,
            point.y * MM_PER_M,
            point.z * MM_PER_M,
        ))
        .ok_or_else(|| "the axis point is not finite".to_owned())?,
        direction: UnitVector3::normalized(direction)
            .ok_or_else(|| "the axis direction is not a unit vector".to_owned())?,
    })
}

/// The sign of the rotation about `axis` that moves the profile towards its
/// normal `A`. A profile point `p` off the axis moves in direction
/// `D x (p - c)` under a positive rotation about `D` through `c`, so the
/// sign is that of `A . (D x (p - c))`. Along an arc that value is
/// `k0 + k1 cos t + k2 sin t`, so its ends and the two extremes inside its
/// span bound it. `Err` where the profile has no point off the axis or points
/// on both sides of it.
fn towards_normal(axis: &AxisValue, profile: &Profile) -> Result<f64, String> {
    let normal = Vector3::from(profile.frame.z_axis);
    let direction = Vector3::from(axis.direction);
    let centre = axis.origin.get();
    let (mut positive, mut negative) = (false, false);
    let mut classify = |sense: f64| {
        if sense > EPS_ON_AXIS {
            positive = true;
        } else if sense < -EPS_ON_AXIS {
            negative = true;
        }
    };
    let side = |vector: Vector3| normal.dot(direction.cross(vector));
    for point in &profile.points {
        classify(side(Vector3::new(
            point.x - centre.x,
            point.y - centre.y,
            point.z - centre.z,
        )));
    }
    for arc in &profile.arcs {
        let k0 = side(Vector3::new(
            arc.centre.x - centre.x,
            arc.centre.y - centre.y,
            arc.centre.z - centre.z,
        ));
        let (k1, k2) = (side(arc.u), side(arc.v));
        let at = |t: f64| k0 + k1 * t.cos() + k2 * t.sin();
        classify(at(arc.start));
        classify(at(arc.start + arc.sweep));
        let peak = k2.atan2(k1);
        for extreme in [peak, peak + std::f64::consts::PI] {
            if (extreme - arc.start).rem_euclid(std::f64::consts::TAU) <= arc.sweep {
                classify(at(extreme));
            }
        }
    }
    match (positive, negative) {
        (true, false) => Ok(1.0),
        (false, true) => Ok(-1.0),
        (true, true) => Err("the profile lies on both sides of the axis".to_owned()),
        (false, false) => Err("the profile has no point off the axis".to_owned()),
    }
}

fn revolve(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    profile: &Profile,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(cluster, types, object, end, KIND_AFTER_NAME, "extent kind")?;
    if !is(kind, KIND_FINITE) {
        return Err(format!("the extent kind {kind} of a revolve is not 13"));
    }
    let side = double_slot(cluster, types, object, end, SIDE_AFTER_NAME, "side")?;
    let axis = axis(cluster, types, object, end)?;
    let angle = measure_slot(cluster, types, object, end, ANGLE_AFTER_NAME, "angle")?;
    if angle <= 0.0 || angle > std::f64::consts::TAU + EPS_FULL_TURN {
        return Err(format!("the sweep angle {angle} is not in (0, 2*pi]"));
    }
    let span = if is(side, SIDE_BOTH) {
        // The stored angle is the total sweep of both sides.
        Span::Symmetric {
            amount: Some(Dimension::Literal(
                Angle::new(angle).ok_or_else(|| "the sweep angle is not finite".to_owned())?,
            )),
            measure: Some(SymmetricMeasure::Total),
        }
    } else {
        let sign = if is(side, SIDE_ALONG) {
            towards_normal(&axis, profile)?
        } else if is(side, SIDE_AGAINST) {
            -towards_normal(&axis, profile)?
        } else {
            return Err(format!("the side value {side} is not 1, 2 or 3"));
        };
        Span::Between {
            start: Box::new(Limit::AtOrigin),
            end: Box::new(Limit::Amount(Dimension::Literal(
                Angle::new(sign * angle)
                    .ok_or_else(|| "the sweep angle is not finite".to_owned())?,
            ))),
        }
    };
    Ok(FeatureOperation::Revolve(Box::new(Revolve {
        profile: profile_selection(&profile.id)?,
        loops: None,
        axis: Some(Construction::<kinds::Axis> {
            resolved: Some(axis),
            ..construction::empty()
        }),
        span: Some(span),
        fit: None,
        output: output(false),
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

/// The model-space point of profile coordinates (`u`, `v`), in millimetres.
pub(crate) fn model_point(frame: &FrameValue, u: f64, v: f64) -> Vector3 {
    let origin = frame.origin.get();
    let x = Vector3::from(frame.x_axis);
    let y = Vector3::from(frame.y_axis);
    Vector3::new(
        origin.x + u * x.x + v * y.x,
        origin.y + u * x.y + v * y.y,
        origin.z + u * x.z + v * y.z,
    )
}

/// The sketch `owner` owns, with sample points of its curves.
pub(crate) fn profile_of(ir: &CadIr, owner: &FeatureId) -> Option<Profile> {
    let sketch = ir.design.sketches.iter().find(|s| &s.owner == owner)?;
    let cadmpeg_ir::design::ops::sketch::SketchPlane::Placed(plane) = &sketch.plane else {
        return None;
    };
    let frame = plane.resolved.clone()?;
    let mut points = Vec::new();
    let mut arcs = Vec::new();
    let (x, y) = (Vector3::from(frame.x_axis), Vector3::from(frame.y_axis));
    let scaled = |axis: Vector3, r: f64| Vector3::new(axis.x * r, axis.y * r, axis.z * r);
    for entity in ir
        .design
        .sketch_entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id)
    {
        let EntityDefinition::Free(curve) = &entity.definition else {
            continue;
        };
        let mut at = |u: f64, v: f64| points.push(model_point(&frame, u, v));
        match curve {
            PlanarCurve::Line { start, end } => {
                at(start.get().u, start.get().v);
                at(end.get().u, end.get().v);
            }
            PlanarCurve::Circle { center, radius } => {
                let (c, r) = (center.get(), radius.get());
                arcs.push(ModelArc {
                    centre: model_point(&frame, c.u, c.v),
                    u: scaled(x, r),
                    v: scaled(y, r),
                    start: 0.0,
                    sweep: std::f64::consts::TAU,
                });
            }
            PlanarCurve::Arc {
                center,
                radius,
                start,
                end,
            } => {
                let (c, r) = (center.get(), radius.get());
                arcs.push(ModelArc {
                    centre: model_point(&frame, c.u, c.v),
                    u: scaled(x, r),
                    v: scaled(y, r),
                    start: start.get(),
                    sweep: (end.get() - start.get()).rem_euclid(std::f64::consts::TAU),
                });
            }
            _ => {}
        }
    }
    Some(Profile {
        id: sketch.id.clone(),
        frame,
        points,
        arcs,
    })
}

/// State the extent of each extrude and revolve feature whose profile is a
/// stated sketch. A feature that does not read keeps its unresolved operation
/// and adds `feature.extent-unread`.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        let Some(shape) = shape(function) else {
            continue;
        };
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        if types.class_name(object.form, object.flags) != Some(PART_CLASS) {
            continue;
        }
        let Some((_, end)) = function_span(&object) else {
            continue;
        };
        let id = feature_id(entry.object);
        let Some(profile) = profile_of(ir, &id) else {
            continue;
        };
        let read = match shape {
            Shape::Extrude { cut } => (|| {
                let (ids, shift) = crate::sketches::extrude_profiles(&object, end)
                    .ok_or_else(|| "the counted profile list does not read".to_owned())?;
                let mut sketches = Vec::new();
                for stored in ids {
                    let sketch_id = crate::sketches::sketch_id(stored);
                    let sketch = ir
                        .design
                        .sketches
                        .iter()
                        .find(|sketch| sketch.id == sketch_id && sketch.owner == id)
                        .ok_or_else(|| "a stored profile is not a stated sketch".to_owned())?;
                    let cadmpeg_ir::design::ops::sketch::SketchPlane::Placed(plane) = &sketch.plane
                    else {
                        return Err("a stored profile has no placed frame".to_owned());
                    };
                    if plane.resolved.as_ref() != Some(&profile.frame) {
                        return Err("the stored profiles have different frames".to_owned());
                    }
                    sketches.push(sketch_id);
                }
                let shifted = end
                    .checked_add(shift)
                    .ok_or_else(|| "the parameter offset overflows".to_owned())?;
                let mut operation = extrude(cluster, types, &object, shifted, cut, &profile)?;
                if let FeatureOperation::Extrude(extrude) = &mut operation {
                    extrude.profile = profile_selections(&sketches)?;
                }
                Ok(operation)
            })(),
            Shape::Revolve => revolve(cluster, types, &object, end, &profile),
        };
        match read {
            Ok(operation) => {
                if let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) {
                    feature.definition.operation = operation;
                    if matches!(shape, Shape::Extrude { .. })
                        && crate::sketches::extrude_profiles(&object, end)
                            .is_some_and(|(ids, _)| ids.len() > 1)
                    {
                        losses.push(SolidEdgeLossCode::FeatureProfileListAssumed.note(
                            "the counted coplanar profiles are read as one extrude selection with parameters after the list",
                        ));
                    }
                    if matches!(shape, Shape::Extrude { .. })
                        && double_slot(
                            cluster,
                            types,
                            &object,
                            end,
                            KIND_AFTER_NAME
                                + crate::sketches::extrude_profiles(&object, end)
                                    .map_or(0, |(_, shift)| shift),
                            "extent kind",
                        )
                        .is_ok_and(|kind| is(kind, KIND_KEYPOINT))
                    {
                        losses.push(SolidEdgeLossCode::FeatureKeypointExtentAssumed.note(
                            "extent kind 72 ends at the stored vertex; side 3 uses its normal distance on each side",
                        ));
                    }
                    if matches!(shape, Shape::Extrude { .. })
                        && double_slot(
                            cluster,
                            types,
                            &object,
                            end,
                            KIND_AFTER_NAME
                                + crate::sketches::extrude_profiles(&object, end)
                                    .map_or(0, |(_, shift)| shift),
                            "extent kind",
                        )
                        .is_ok_and(|kind| is(kind, KIND_FROM_TO))
                    {
                        losses.push(SolidEdgeLossCode::FeatureFromToExtentAssumed.note(
                            "extent kind 15 uses its two references in slot order as the start and end limits; a proxy without geometry retains its native target",
                        ));
                    }
                    if matches!(shape, Shape::Extrude { cut: true })
                        && double_slot(
                            cluster,
                            types,
                            &object,
                            end,
                            SIDE_AFTER_NAME
                                + crate::sketches::extrude_profiles(&object, end)
                                    .map_or(0, |(_, shift)| shift),
                            "side",
                        )
                        .is_ok_and(|side| is(side, SIDE_CUT_BOTH))
                    {
                        losses.push(SolidEdgeLossCode::FeatureExtentSideAssumed.note(
                            "cutout side 6 for extent kind 14 or 16 is read as both sides of the profile plane",
                        ));
                    }
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeatureExtentUnread.note(format!(
                "the extent of feature object {:#x} ({function}) does not read: {reason}; the \
                 feature stays unresolved",
                entry.object
            ))),
        }
    }
}

#[cfg(test)]
mod tests;
