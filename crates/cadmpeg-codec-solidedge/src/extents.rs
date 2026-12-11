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
use cadmpeg_ir::design::construction::{kinds, AxisValue, Construction, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, SketchId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection, ExtrudeOrigin, Revolve};
use cadmpeg_ir::design::options::{
    BodyForm, Boolean, BooleanOp, NativeOption, SolidOutput, SymmetricMeasure, Targets,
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
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::layout::{double_value, extrude_planes, ref_axis};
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
pub(crate) const KIND_THROUGH_NEXT: f64 = 14.0;
const KIND_FROM_TO: f64 = 15.0;
pub(crate) const KIND_THROUGH_ALL: f64 = 16.0;
const KIND_FULL_REVOLUTION: f64 = 17.0;
/// The side values (§6.2).
pub(crate) const SIDE_AGAINST: f64 = 1.0;
pub(crate) const SIDE_ALONG: f64 = 2.0;
pub(crate) const SIDE_BOTH: f64 = 3.0;
const SIDE_CUT_BOTH: f64 = 6.0;

/// A stored enumeration value equals its code within this distance.
pub(crate) const EPS_CODE: f64 = 1e-9;
/// A stored axis direction has unit length within this distance.
const EPS_AXIS_UNIT: f64 = 1e-6;
const EPS_LIMIT_PARALLEL: f64 = 1e-6;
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
    Extrude { cut: bool, sheet: bool },
    /// A revolved protrusion.
    Revolve { cut: bool },
}

fn shape(function: &str) -> Option<Shape> {
    Some(match function {
        "JMProtrusionFunction" => Shape::Extrude {
            cut: false,
            sheet: false,
        },
        "JMCutoutFunction" => Shape::Extrude {
            cut: true,
            sheet: false,
        },
        "JMExtrudedSurfaceAssocFunc" => Shape::Extrude {
            cut: false,
            sheet: true,
        },
        "JMRevolvedProtrusionFunction" => Shape::Revolve { cut: false },
        "JMRevolvedCutoutFunction" => Shape::Revolve { cut: true },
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
        "JDim Object" => crate::dimension::early_value(found.bytes)
            .ok_or_else(|| format!("the {what} object is not a readable early dimension")),
        other => Err(format!("the {what} object is of class {other}")),
    }
}

/// A sweep boolean: a protrusion joins, a cutout cuts. The document does
/// not name the bodies the boolean applies to, so its targets are unread.
pub(crate) fn output(cut: bool) -> SolidOutput {
    SolidOutput {
        body: Some(BodyForm::Solid),
        boolean: Some(Boolean::Apply {
            op: if cut { BooleanOp::Cut } else { BooleanOp::Join },
            targets: Some(Targets::Selected(Selection {
                at: Anchor::Input,
                picks: Picks::Unread,
                native: None,
            })),
        }),
    }
}

pub(crate) fn profile_selection(sketch: &SketchId) -> Result<OrderedSelection, String> {
    profiles_selection(std::slice::from_ref(sketch))
}

fn profiles_selection(sketches: &[SketchId]) -> Result<OrderedSelection, String> {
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

fn cutout_side_assumed(cut: bool, kind: f64, side: f64) -> bool {
    cut && is(kind, KIND_THROUGH_ALL) && is(side, SIDE_CUT_BOTH)
}

#[cfg(test)]
fn extrude_slot_shift(object: &Object<'_>, end: usize, _cut: bool) -> Result<usize, String> {
    crate::sketches::extrusion_profiles(object, end)
        .map(|(_, shift)| shift)
        .ok_or_else(|| "the extent profile lists do not read".to_owned())
}

fn keypoint_depth(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    side: f64,
) -> Result<f64, String> {
    if !is(side, SIDE_ALONG) && !is(side, SIDE_BOTH) {
        return Err("the extent kind 72 side is not 2 or 3".to_owned());
    }
    let (target, class) = named(
        cluster,
        types,
        slot(object, end, DEPTH_AFTER_NAME)?,
        "keypoint extent",
    )?;
    if class != "CLSID_JMKeyPointExtent" {
        return Err(format!("the keypoint extent object is of class {class}"));
    }
    let depth = real_at(
        &target,
        crate::layout::keypoint_extent::DISTANCE,
        "keypoint extent",
    )?;
    Ok(if is(side, SIDE_BOTH) {
        depth * 2.0
    } else {
        depth
    })
}

fn extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    cut: bool,
    profile: OrderedSelection,
    normal: Vector3,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(cluster, types, object, end, KIND_AFTER_NAME, "extent kind")?;
    if is(kind, KIND_FROM_TO) {
        return plane_limited_extrude(cluster, types, object, end, cut, profile, normal)
            .map_err(|reason| format!("the kind 15 limiting planes do not read: {reason}"));
    }
    let side = double_slot(cluster, types, object, end, SIDE_AFTER_NAME, "side")?;
    let both = is(side, SIDE_BOTH) || cutout_side_assumed(cut, kind, side);
    let against = is(side, SIDE_AGAINST);
    if !both && !against && !is(side, SIDE_ALONG) {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let span = if is(kind, KIND_FINITE) || is(kind, 72.0) {
        let depth = if is(kind, 72.0) {
            keypoint_depth(cluster, types, object, end, side)?
        } else {
            measure_slot(cluster, types, object, end, DEPTH_AFTER_NAME, "depth").or_else(
                |reason| {
                    let (found, class) = named(
                        cluster,
                        types,
                        slot(object, end, DEPTH_AFTER_NAME)?,
                        "depth",
                    )?;
                    if class == DIMENSION_CLASS {
                        crate::dimension::assumed_value(found.bytes).ok_or(reason)
                    } else {
                        Err(reason)
                    }
                },
            )?
        };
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
        return Err(format!("the extent kind {kind} is not 13, 14 or 16"));
    };
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile,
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

fn early_extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    cut: bool,
    sheet: bool,
    profile: &Profile,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(cluster, types, object, end, KIND_AFTER_NAME, "extent kind")?;
    if is(kind, KIND_FROM_TO) {
        return Err(
            "the extent runs between two limiting planes (kind 15); the planes are \
                    not read"
                .to_owned(),
        );
    }
    let side = double_slot(cluster, types, object, end, SIDE_AFTER_NAME, "side")?;
    let both = is(side, SIDE_BOTH);
    let against = is(side, SIDE_AGAINST);
    let side_unread = cut
        && is(kind, KIND_THROUGH_ALL)
        && is(side, 6.0)
        && types.class_name(object.form, object.flags) == Some("PartObject");
    if !both && !against && !is(side, SIDE_ALONG) && !side_unread {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let span = if side_unread {
        None
    } else {
        Some(if is(kind, KIND_FINITE) {
            let depth = measure_slot(
                cluster,
                types,
                object,
                end,
                if sheet { 156 } else { DEPTH_AFTER_NAME },
                "depth",
            )?;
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
            return Err(format!("the extent kind {kind} is not 13, 14 or 16"));
        })
    };
    let mut native_options = BTreeMap::new();
    if side_unread {
        for (name, value) in [("side", 6), ("extent-kind", 16)] {
            let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)
                .ok_or_else(|| "the cutout option name does not read".to_owned())?;
            native_options.insert(key, NativeOption::Integer(Dimension::Literal(value)));
        }
    }
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile: profile_selection(&profile.id)?,
        loops: None,
        direction: Some(ExtrudeDirection::ProfileNormal {
            reversed: (!side_unread).then_some(Dimension::Literal(against)),
        }),
        origin: Some(ExtrudeOrigin::ProfilePlane),
        span,
        draft: None,
        fit: None,
        outside: None,
        sheet_cut: None,
        output: if sheet {
            SolidOutput {
                body: Some(BodyForm::Sheet),
                boolean: None,
            }
        } else {
            output(cut)
        },
        native_options,
        source_settings: BTreeMap::new(),
    })))
}

fn plane_limited_extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    cut: bool,
    profile: OrderedSelection,
    normal: Vector3,
) -> Result<FeatureOperation, String> {
    let plane = |after, what| {
        let (object, class) = named(cluster, types, slot(object, end, after)?, what)?;
        if class != "ReferencePlaneObject" {
            return Err(format!("the {what} object is of class {class}"));
        }
        construction::reference_plane(&object)
    };
    let start = plane(extrude_planes::FIRST, "start plane")?;
    let finish = plane(extrude_planes::SECOND, "end plane")?;
    let first = start
        .resolved
        .as_ref()
        .ok_or_else(|| "the start plane has no frame".to_owned())?;
    let last = finish
        .resolved
        .as_ref()
        .ok_or_else(|| "the end plane has no frame".to_owned())?;
    let parallel = |axis| (normal.dot(Vector3::from(axis)).abs() - 1.0).abs() <= EPS_LIMIT_PARALLEL;
    let a = first.origin.get();
    let b = last.origin.get();
    let distance = normal.dot(Vector3::new(b.x - a.x, b.y - a.y, b.z - a.z));
    let (start_limit, end_limit, reversed) =
        if parallel(first.normal) && parallel(last.normal) && distance != 0.0 {
            (
                Limit::ToPlane(start),
                Limit::ToPlane(finish),
                distance < 0.0,
            )
        } else {
            let geometry =
                |plane: &cadmpeg_ir::design::construction::PlaneValue| -> Result<Limit, String> {
                    use cadmpeg_ir::design::selection::Witness;
                    use cadmpeg_ir::geometry::{analytic::PlaneSurface, InlineSurface};
                    let p = plane.origin.get();
                    let surface = PlaneSurface::try_new(
                        Point3::new(p.x, p.y, p.z),
                        Vector3::from(plane.normal),
                        Vector3::from(plane.x_axis),
                    )
                    .map_err(str::to_owned)?;
                    let target = Selection {
                        at: Anchor::Input,
                        picks: Picks::Named(
                            Members::new(vec![Picked {
                                target: PickTarget::Native { within: None },
                                context: None,
                                native: None,
                                domain: None,
                                resolved: None,
                                witness: Some(Witness {
                                    surface: Some(InlineSurface::Plane(surface)),
                                    ..Witness::default()
                                }),
                            }])
                            .map_err(str::to_owned)?,
                        ),
                        native: None,
                    };
                    Ok(Limit::ToGeometry {
                        target,
                        offset: None,
                        extend: None,
                        far: None,
                    })
                };
            let first_limit = geometry(first)?;
            let last_limit = geometry(last)?;
            if distance < 0.0 {
                (last_limit, first_limit, false)
            } else {
                (first_limit, last_limit, false)
            }
        };
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile,
        loops: None,
        direction: Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(reversed)),
        }),
        origin: Some(ExtrudeOrigin::ProfilePlane),
        span: Some(Span::Between {
            start: Box::new(start_limit),
            end: Box::new(end_limit),
        }),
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
    if !matches!(class, AXIS_CLASS | "ReferenceAxisObject") {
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
    profile: Option<&Profile>,
    cut: bool,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(cluster, types, object, end, KIND_AFTER_NAME, "extent kind")?;
    let full = types.class_name(object.form, object.flags) == Some("PartObject")
        && is(kind, KIND_FULL_REVOLUTION);
    if !is(kind, KIND_FINITE) && !full {
        return Err(format!(
            "the extent kind {kind} of a revolve is not 13 or an early full revolution"
        ));
    }
    let side = double_slot(cluster, types, object, end, SIDE_AFTER_NAME, "side")?;
    let axis = axis(cluster, types, object, end)?;
    let angle = if full {
        std::f64::consts::TAU
    } else {
        measure_slot(cluster, types, object, end, ANGLE_AFTER_NAME, "angle")?
    };
    if angle <= 0.0 || angle > std::f64::consts::TAU + EPS_FULL_TURN {
        return Err(format!("the sweep angle {angle} is not in (0, 2*pi]"));
    }
    let sense_unread = profile.is_none()
        && !is(side, SIDE_BOTH)
        && (angle - std::f64::consts::TAU).abs() > EPS_FULL_TURN;
    if !is(side, SIDE_ALONG) && !is(side, SIDE_AGAINST) && !is(side, SIDE_BOTH) {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let mut native_options = BTreeMap::new();
    if profile.is_none() {
        for (name, value) in [
            (
                "profile-object",
                i64::from(slot(object, end, crate::sketches::PROFILE_AFTER_NAME)?),
            ),
            ("side", side.round() as i64),
        ] {
            let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name)
                .ok_or_else(|| "the revolve option name does not read".to_owned())?;
            native_options.insert(key, NativeOption::Integer(Dimension::Literal(value)));
        }
    }
    if sense_unread {
        let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "sweep-angle")
            .ok_or_else(|| "the revolve angle option name does not read".to_owned())?;
        native_options.insert(
            key,
            NativeOption::Angle(Dimension::Literal(
                Angle::new(angle).ok_or_else(|| "the sweep angle is not finite".to_owned())?,
            )),
        );
    }
    let span = if sense_unread {
        None
    } else {
        Some(if is(side, SIDE_BOTH) {
            // The stored angle is the total sweep of both sides.
            Span::Symmetric {
                amount: Some(Dimension::Literal(
                    Angle::new(angle).ok_or_else(|| "the sweep angle is not finite".to_owned())?,
                )),
                measure: Some(SymmetricMeasure::Total),
            }
        } else {
            let sign = if is(side, SIDE_ALONG) {
                profile.map_or(Ok(1.0), |profile| towards_normal(&axis, profile))?
            } else if is(side, SIDE_AGAINST) {
                -profile.map_or(Ok(1.0), |profile| towards_normal(&axis, profile))?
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
        })
    };
    Ok(FeatureOperation::Revolve(Box::new(Revolve {
        profile: match profile {
            Some(profile) => profile_selection(&profile.id)?,
            None => Selection {
                at: Anchor::Input,
                picks: Picks::Unread,
                native: None,
            },
        },
        loops: None,
        axis: Some(Construction::<kinds::Axis> {
            resolved: Some(axis),
            ..construction::empty()
        }),
        span,
        fit: None,
        output: output(cut),
        native_options,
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

pub(crate) fn extent_condition(reason: &str) -> &'static str {
    if reason.contains("profile lists")
        || reason.contains("path profile")
        || reason.contains("section profile")
    {
        "extent profile list is incomplete"
    } else if reason.contains("different planes") {
        "extent profiles have different planes"
    } else if reason.contains("start-end") {
        "extent start-end code is unsupported"
    } else if reason.contains("hand value") {
        "extent hand code is unsupported"
    } else if reason.contains("pitch times") {
        "extent height differs from pitch times revolutions"
    } else if reason.contains("height, pitch") {
        "extent height, pitch or revolutions is not positive"
    } else if reason.contains("not in the cluster") {
        "extent object is absent from the cluster"
    } else if reason.contains("not a readable dimension") {
        "extent dimension layout is unreadable"
    } else if reason.contains("side value") {
        "extent side code is unsupported"
    } else if reason.contains("extent kind") {
        "extent kind code is unsupported"
    } else if reason.contains("limiting planes") {
        "extent kind 15 limiting planes are unread"
    } else if reason.contains("names no object") {
        "extent slot names no object"
    } else if reason.contains("no slot") {
        "extent slot is truncated"
    } else if reason.contains("no class") || reason.contains("of class") {
        "extent object class is unsupported"
    } else if reason.contains("depth") {
        "extent depth is not positive"
    } else if reason.contains("sweep angle") {
        "extent sweep angle is outside its domain"
    } else if reason.contains("profile") {
        "extent profile cannot determine rotation sense"
    } else if reason.contains("axis") {
        "extent axis is invalid"
    } else {
        "extent scalar is not finite"
    }
}

fn extrusion_profiles(
    ir: &CadIr,
    owner: &FeatureId,
    object: &Object<'_>,
    end: usize,
) -> Result<(OrderedSelection, usize), String> {
    let (ids, shift) = crate::sketches::extrusion_profiles(object, end)
        .ok_or_else(|| "the extrusion profile lists do not read".to_owned())?;
    let mut sketches = Vec::new();
    let mut plane = None;
    for id in ids {
        let id = crate::sketches::sketch_id(id);
        let sketch = ir
            .design
            .sketches
            .iter()
            .find(|s| s.owner == *owner && s.id == id)
            .ok_or_else(|| "an extrusion profile is not a stated sketch".to_owned())?;
        if plane.is_some_and(|plane| plane != &sketch.plane) {
            return Err("the extrusion profiles have different planes".to_owned());
        }
        plane = Some(&sketch.plane);
        sketches.push(id);
    }
    let shifted = end
        .checked_add(shift)
        .ok_or_else(|| "the extrusion parameter offset overflows".to_owned())?;
    Ok((profiles_selection(&sketches)?, shifted))
}

/// State the extent of each extrude and revolve feature whose profile is a
/// stated sketch. A feature that does not read keeps its unresolved operation
/// and adds `feature.extent-unread`.
/// The object of the first listed feature that can make or change a body:
/// a function or a pattern group. Sketches, planes and folders precede it.
fn first_feature(listed: &[Listed]) -> Option<u32> {
    listed
        .iter()
        .find(|entry| match &entry.kind {
            Kind::Function(Some(name))
                if matches!(
                    name.as_str(),
                    "JMSketch3DFeatureRecompute" | "SEDerivedCurveAssocFunction"
                ) =>
            {
                false
            }
            Kind::Function(_) | Kind::Group => true,
            _ => false,
        })
        .map(|entry| entry.object)
}

/// A protrusion that no feature precedes creates the part's first body.
fn create_body(operation: &mut FeatureOperation) {
    let output = match operation {
        FeatureOperation::Extrude(extrude) => &mut extrude.output,
        FeatureOperation::Revolve(revolve) => &mut revolve.output,
        _ => return,
    };
    if matches!(
        output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Join,
            ..
        })
    ) {
        output.boolean = Some(Boolean::NewBody);
    }
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let first = first_feature(listed);
    for entry in listed {
        let base = first == Some(entry.object);
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        let Some(shape) = shape(function) else {
            continue;
        };
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        if !matches!(
            types.class_name(object.form, object.flags),
            Some(PART_CLASS | "PartObject" | "Construction object")
        ) {
            continue;
        }
        let Some((_, end)) = operand_span(&object, types) else {
            continue;
        };
        let id = feature_id(entry.object);
        let profile = profile_of(ir, &id);
        let multiple = matches!(shape, Shape::Extrude { .. })
            && types.class_name(object.form, object.flags) != Some("PartObject")
            && crate::sketches::extrusion_profiles(&object, end)
                .is_some_and(|(_, shift)| shift > 0);
        let plane_limited = matches!(shape, Shape::Extrude { .. })
            && types.class_name(object.form, object.flags) != Some("PartObject")
            && crate::sketches::extrusion_profiles(&object, end)
                .and_then(|(_, shift)| end.checked_add(shift))
                .is_some_and(|shifted| {
                    double_slot(
                        cluster,
                        types,
                        &object,
                        shifted,
                        KIND_AFTER_NAME,
                        "extent kind",
                    )
                    .is_ok_and(|kind| is(kind, KIND_FROM_TO))
                });
        let read = match shape {
            Shape::Extrude { cut, sheet } => {
                let Some(profile) = &profile else { continue };
                if types.class_name(object.form, object.flags) == Some("PartObject") || sheet {
                    early_extrude(cluster, types, &object, end, cut, sheet, profile)
                } else {
                    extrusion_profiles(ir, &id, &object, end).and_then(|(selection, shifted)| {
                        extrude(
                            cluster,
                            types,
                            &object,
                            shifted,
                            cut,
                            selection,
                            Vector3::from(profile.frame.z_axis),
                        )
                    })
                }
            }
            Shape::Revolve { cut } => {
                if profile.is_none()
                    && types.class_name(object.form, object.flags) != Some("PartObject")
                {
                    continue;
                }
                revolve(cluster, types, &object, end, profile.as_ref(), cut)
            }
        };
        match read {
            Ok(mut operation) => {
                if base {
                    create_body(&mut operation);
                }

                let end = match shape {
                    Shape::Extrude { .. }
                        if types.class_name(object.form, object.flags) != Some("PartObject") =>
                    {
                        end + crate::sketches::extrusion_profiles(&object, end)
                            .map(|(_, shift)| shift)
                            .unwrap_or(0)
                    }
                    _ => end,
                };
                if matches!(shape, Shape::Extrude { .. })
                    && types.class_name(object.form, object.flags) != Some("PartObject")
                    && double_slot(cluster, types, &object, end, KIND_AFTER_NAME, "extent kind")
                        .is_ok_and(|kind| is(kind, 72.0))
                {
                    losses.push(SolidEdgeLossCode::FeatureExtentKeypointAssumed
                        .note("keypoint extent sides 2 and 3 use the stored distance; side 3 uses it on each side"));
                }
                if matches!(shape, Shape::Extrude { cut: true, .. })
                    && types.class_name(object.form, object.flags) != Some("PartObject")
                    && double_slot(cluster, types, &object, end, KIND_AFTER_NAME, "extent kind")
                        .is_ok_and(|kind| is(kind, KIND_THROUGH_ALL))
                    && double_slot(cluster, types, &object, end, SIDE_AFTER_NAME, "side")
                        .is_ok_and(|side| is(side, SIDE_CUT_BOTH))
                {
                    losses.push(
                        SolidEdgeLossCode::FeatureExtentSideAssumed
                            .note("cutout side code 6 is read as through all on both sides"),
                    );
                }
                if matches!(shape, Shape::Extrude { .. })
                    && types.class_name(object.form, object.flags) != Some("PartObject")
                    && double_slot(cluster, types, &object, end, KIND_AFTER_NAME, "extent kind")
                        .is_ok_and(|kind| is(kind, KIND_FINITE))
                    && slot(&object, end, DEPTH_AFTER_NAME)
                        .ok()
                        .and_then(|id| cluster.object(id))
                        .filter(|found| {
                            types.class_name(found.form, found.flags) == Some(DIMENSION_CLASS)
                        })
                        .is_some_and(|found| crate::dimension::assumed_value(found.bytes).is_some())
                {
                    losses.push(
                        SolidEdgeLossCode::FeatureExtentDimensionAssumed
                            .note("the short dimension scalar is read as the extent measure"),
                    );
                }
                if plane_limited {
                    losses.push(SolidEdgeLossCode::FeaturePlaneLimitsAssumed.note(
                        "the two limiting plane slots state the start and end of the extrusion",
                    ));
                }
                if multiple {
                    losses.push(SolidEdgeLossCode::FeatureMultiProfileAssumed.note(
                        "the listed coplanar profiles share the extrusion extent and direction",
                    ));
                }
                if let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) {
                    let sense_unread = matches!(&operation, FeatureOperation::Revolve(revolve) if revolve.span.is_none());
                    if matches!(&operation, FeatureOperation::Extrude(extrude) if extrude.span.is_none())
                    {
                        losses.push(SolidEdgeLossCode::FeatureExtrudeSideUnread.note(
                            "an early through-all cutout stores side code 6; its oriented span and reversal are unstated; native options retain the side and extent-kind codes (DR-1262)",
                        ));
                    }
                    if matches!(&operation, FeatureOperation::Extrude(_))
                        && types.class_name(object.form, object.flags) == Some("PartObject")
                        && slot(&object, end, crate::sketches::PROFILE_AFTER_NAME)
                            .ok()
                            .and_then(|id| cluster.object(id))
                            .is_some_and(|profile| {
                                types.class_name(profile.form, profile.flags)
                                    == Some("Pattern Profile Object")
                            })
                    {
                        losses.push(SolidEdgeLossCode::FeatureEarlyExtrudeBodyAssumed.note(format!(
                            "early cached-profile extrusion {:#x} retains its profile placement and extent reading; correspondence of the profile walls and finite depth with the final body is unconfirmed (DR-1271)", entry.object
                        )));
                    }
                    feature.definition.operation = operation;
                    if sense_unread {
                        losses.push(SolidEdgeLossCode::FeatureRevolveSenseUnread.note(
                            "an early partial revolution has no readable profile frame; native options retain its sweep angle and side code; its oriented span is unstated",
                        ));
                    }
                    if profile.is_none() {
                        losses.push(SolidEdgeLossCode::FeatureRevolveProfileUnread.note(
                            "an early revolution states its axis with an unread profile selection; native options retain its profile object and side code",
                        ));
                    }
                }
            }
            Err(reason) => {
                losses.push(SolidEdgeLossCode::FeatureExtentUnread.note(extent_condition(&reason)))
            }
        }
    }
}

#[cfg(test)]
mod tests;
