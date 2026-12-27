// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::scalar::Length;
use serde_json::Value;

use super::history::{History, OffsetPlane, Staged};
use super::operation::Operation;
use super::refusal::{Cause, Reading, Refusal};
use super::{features, sketch, topology, Mapping, Report};
use crate::loss::OnshapeLossCode;

mod construction;
mod references;
pub(super) use references::Target;

/// The references of one construction plane, or why they are not read.
pub(super) type References = Reading<std::rc::Rc<Vec<references::Reference>>>;

const MATRIX_PERPENDICULAR_TOLERANCE: f64 = 64.0 * f64::EPSILON;
const MATRIX_ROTATION_TOLERANCE: f64 = 64.0 * f64::EPSILON;

pub(super) fn map(
    feature: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
    history: &History,
    staged: &mut Staged,
    report: &mut Report,
) -> Reading<Operation> {
    if let Some(reason) = unsupported(feature)? {
        return Err(Refusal::form(reason));
    }
    if features::value(feature, "cplaneType") != Some("OFFSET") {
        staged.plane = if names_helix(feature) {
            let plane = helix_plane(feature, inputs, history).ok().flatten();
            if plane.is_none() {
                let references = references::read(feature, ordinal, inputs, history);
                inputs
                    .plane_references
                    .borrow_mut()
                    .insert(ordinal, references.map(std::rc::Rc::new));
            }
            plane
        } else {
            constructed(feature, ordinal, inputs, history, report)?
        };
        return Ok(Operation::StoredGeometry);
    }
    let source = json!({"parameters":[{
        "parameterId":"sketchPlane", "queries":features::queries(feature,"entities")?
    }]});
    let distance = features::quantity(features::parameter(feature, "offset")?, false, history)?;
    let distance = if features::enabled(feature, "oppositeDirection")? {
        -distance
    } else {
        distance
    };
    let flipped = features::enabled(feature, "flipNormal")?;
    if flipped && distance != 0.0 {
        return Err(Refusal::form(FLIPPED_OFFSET_UNPROVEN));
    }
    let native = super::text(feature, "featureId")?;
    let face_supported = std::cell::Cell::new(false);
    let sense_assumed = std::cell::Cell::new(false);
    let frame = sketch::frame(
        &source,
        &|face| {
            let state = inputs.load(ordinal, feature)?;
            let support = state.face_frame(face)?;
            let stored = inputs
                .plane_sketch_attachment(native)?
                .ok_or_else(|| Refusal::form(FACE_ORIENTATION_UNPROVEN))?;
            face_supported.set(true);
            let frame = face_support(&support, &stored, distance)?;
            if flipped {
                opposes_outward_normal(&frame, &support, state.face_sense(face))?;
            }
            Ok(frame)
        },
        &|native| {
            sense_assumed.set(history.sense_assumed(native));
            Ok(history.plane(native)?.json())
        },
    )?;
    if flipped && !face_supported.get() {
        return Err(Refusal::form(FLIPPED_SUPPORT_UNPROVEN));
    }
    let support = sketch::SketchFrame::from_json(&frame)?;
    if sense_assumed.get() && distance != 0.0 {
        let proved = attachment(native, inputs)?
            .is_some_and(|stored| construction::coplanar(&support.offset(distance), &stored));
        if !proved {
            return Err(Refusal::form(OFFSET_SIDE_UNPROVEN));
        }
    }
    let plane = OffsetPlane {
        support,
        distance: Length::new(distance).ok_or("the plane offset is not finite")?,
        assumed: match (face_supported.get(), flipped) {
            (true, true) => Some(Assumed::FlippedFace),
            (true, false) => Some(Assumed::FaceAxis),
            (false, _) if !sense_assumed.get() => None,
            (false, _) if distance == 0.0 => Some(Assumed::Frame),
            (false, _) => Some(Assumed::SupportAxis),
        },
        reversed: flipped,
    };
    staged.plane = Some(plane);
    Ok(Operation::OffsetPlane)
}

/// The part of a plane frame that the stored data does not prove.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Assumed {
    /// The in-plane axis of an offset plane on a face, from a sketch on the plane.
    FaceAxis,
    /// The normal and in-plane axis of a `flipNormal` plane on a face.
    FlippedFace,
    /// The in-plane axis of a plane at a helix end, from a sketch on the plane.
    HelixAxis,
    /// The in-plane axis of a plane on references, from a sketch on the plane.
    ConstructedAxis,
    /// The in-plane origin and axis of an offset plane with a proved side, from a support
    /// plane of assumed frame.
    SupportAxis,
    /// The normal sense and the in-plane origin and axis.
    Frame,
}

impl Assumed {
    /// The loss that names the assumption.
    pub(super) fn loss(self) -> (OnshapeLossCode, &'static str) {
        match self {
            Self::FaceAxis => (OnshapeLossCode::PlaneAxisAssumed, FACE_AXIS_ASSUMED),
            Self::FlippedFace => (OnshapeLossCode::PlaneAxisAssumed, FLIPPED_FACE_ASSUMED),
            Self::HelixAxis => (OnshapeLossCode::PlaneAxisAssumed, HELIX_END_AXIS_ASSUMED),
            Self::ConstructedAxis => (OnshapeLossCode::PlaneAxisAssumed, CONSTRUCTED_AXIS_ASSUMED),
            Self::SupportAxis => (OnshapeLossCode::PlaneAxisAssumed, SUPPORT_AXIS_ASSUMED),
            Self::Frame => (OnshapeLossCode::PlaneFrameAssumed, FRAME_ASSUMED),
        }
    }
}

/// The stored frame of the first sketch on the plane feature `native`, in millimetres.
fn attachment(native: &str, inputs: &topology::Inputs<'_>) -> Mapping<Option<sketch::SketchFrame>> {
    inputs
        .plane_sketch_attachment(native)?
        .map(|stored| sketch::SketchFrame::from_json(&sketch::stored_attachment(&stored)?))
        .transpose()
}

/// Whether a reference of the plane is the curve or an end of a helix feature.
fn names_helix(feature: &Value) -> bool {
    features::queries(feature, "entities")
        .unwrap_or_default()
        .iter()
        .flat_map(|query| super::query::resolved_leaves(query).unwrap_or_default())
        .filter_map(|leaf| leaf.get("operationId").and_then(Value::as_array).cloned())
        .flatten()
        .any(|operation| {
            operation
                .as_str()
                .is_some_and(|operation| operation.ends_with(".opHelix"))
        })
}

/// The plane that the selected references determine. A sketch on the plane stores its frame,
/// which decides the normal sense and the bisector of two inclined planes. Where the stored
/// data does not determine the plane, the loss names the missing fact.
fn constructed(
    feature: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
    history: &History,
    report: &mut Report,
) -> Reading<Option<OffsetPlane>> {
    let native = super::text(feature, "featureId")?;
    let kind = features::value(feature, "cplaneType").unwrap_or("<missing>");
    let references = references::read(feature, ordinal, inputs, history).map(std::rc::Rc::new);
    inputs
        .plane_references
        .borrow_mut()
        .insert(ordinal, references.clone());
    // The design operation names a reference that is not read.
    let Ok(references) = references else {
        return Ok(None);
    };
    let stored = attachment(native, inputs);
    let solved = construction::planes(kind, &references);
    let plane = match (solved, stored) {
        (Err(construction::Unsolved::Unmatched), _) => return Ok(None),
        (Ok(_), Err(reason)) => Err(reason),
        (Ok(planes), Ok(Some(stored))) => planes
            .iter()
            .any(|plane| construction::coplanar(plane, &stored))
            .then_some((stored, Assumed::ConstructedAxis))
            .ok_or_else(|| ATTACHMENT_CONTRADICTS.to_owned()),
        (Ok(planes), Ok(None)) => match planes.as_slice() {
            [plane] => Ok((*plane, Assumed::Frame)),
            _ => Err(BISECTOR_UNPROVEN.to_owned()),
        },
        (Err(construction::Unsolved::Unread(_)), Ok(Some(stored))) => {
            Ok((stored, Assumed::ConstructedAxis))
        }
        (Err(construction::Unsolved::Unread(reason)), _) => Err(reason),
        (Err(construction::Unsolved::Degenerate(reason)), _) => Err(reason.to_owned()),
    };
    match plane {
        Ok((support, assumed)) => Ok(Some(OffsetPlane {
            support,
            distance: Length::new(0.0).ok_or("the plane distance is not finite")?,
            assumed: Some(assumed),
            reversed: false,
        })),
        Err(reason) => {
            report.push_coded(
                super::text(feature, "name").unwrap_or(native),
                OnshapeLossCode::PlaneFrameUnresolved,
                format!("cplaneType {kind}: {reason}; the datum has no plane value"),
            );
            Ok(None)
        }
    }
}

/// The plane perpendicular to the curve of an earlier helix at its end vertex, which a sketch
/// on the plane stores. The stored sketch frame must contain the computed end point and
/// stand normal to the computed tangent, so the helix frame is proven before the plane is
/// stated.
fn helix_plane(
    feature: &Value,
    inputs: &topology::Inputs<'_>,
    history: &History,
) -> Reading<Option<OffsetPlane>> {
    let mut native: Option<String> = None;
    for query in features::queries(feature, "entities")? {
        for leaf in super::query::resolved_leaves(query)? {
            if leaf.get("entityType").and_then(Value::as_str) == Some("VERTEX")
                && leaf.get("dummyParameter").and_then(Value::as_f64) != Some(1.0)
            {
                return Ok(None);
            }
            let operations = leaf.get("operationId").and_then(Value::as_array);
            let Some([operation]) = operations.map(Vec::as_slice) else {
                return Ok(None);
            };
            let Some(helix) = operation
                .as_str()
                .and_then(|id| id.strip_suffix(".opHelix"))
            else {
                return Ok(None);
            };
            if native.get_or_insert_with(|| helix.to_owned()) != helix {
                return Ok(None);
            }
        }
    }
    let Some((ordinal, helix)) = native.and_then(|native| inputs.feature_record(&native)) else {
        return Ok(None);
    };
    let own = super::text(feature, "featureId")?;
    if super::suppression(helix)? || features::value(helix, "axisType").is_some() {
        return Ok(None);
    }
    for key in [
        "endRadToggle",
        "roundUpPitch",
        "roundUpTurns",
        "oppositeOrigin",
    ] {
        if features::enabled(helix, key)? {
            return Ok(None);
        }
    }
    let right = match features::value(helix, "handedness") {
        Some("CW") => true,
        Some("CCW") => false,
        _ => return Ok(None),
    };
    if features::value(helix, "helixType") != Some("TURNS") {
        return Ok(None);
    }
    let angle = match features::parameter(helix, "startAngle") {
        Ok(angle) => features::quantity(angle, true, history)?,
        Err(_) => 0.0,
    };
    let turns = features::parameter(helix, "revolutions")?;
    let turns = turns
        .get("expression")
        .and_then(Value::as_str)
        .and_then(|text| {
            super::expression::evaluate(text, super::expression::Dimension::Scalar, history).ok()
        })
        .map(|evaluated| evaluated.value)
        .or_else(|| super::expression::stored(turns, super::expression::Dimension::Scalar))
        .ok_or("the helix revolutions have no value")?;
    let face = super::helix::on_face(
        helix,
        ordinal,
        inputs,
        features::enabled(helix, "oppositeDirection")?,
    )?;
    let (end, tangent) = face.turned(angle).end(turns, right)?;
    let Some(stored) = inputs.plane_sketch_attachment(own)? else {
        return Ok(None);
    };
    let frame = sketch::SketchFrame::from_json(&sketch::stored_attachment(&stored)?)?;
    let dot = |a: [f64; 3], b: [f64; 3]| a.into_iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    if 1.0 - dot(frame.normal, tangent).abs() > HELIX_TANGENT_TOLERANCE
        || dot(topology::sub(frame.origin, end), frame.normal).abs() > HELIX_PLANE_TOLERANCE_MM
    {
        return Ok(None);
    }
    Ok(Some(OffsetPlane {
        support: frame,
        distance: Length::new(0.0).ok_or("the plane distance is not finite")?,
        assumed: Some(Assumed::HelixAxis),
        reversed: false,
    }))
}

/// The stored curve of a helix is a fitted spline, so its end tangent differs from the
/// analytic tangent by the fitting error. The bound is on one minus the absolute cosine.
const HELIX_TANGENT_TOLERANCE: f64 = 1e-6;
const HELIX_PLANE_TOLERANCE_MM: f64 = 1e-3;
const SUPPORT_NORMAL_TOLERANCE: f64 = 1e-9;
const SUPPORT_OFFSET_TOLERANCE_MM: f64 = 1e-6;

/// The support frame of an offset plane on a planar face. The stored normal of a sketch on
/// the offset plane is the support normal when the plane lies at the signed offset along it
/// from the face. The sketch's stored x axis can be rotated in the plane, so it is only the
/// assumed in-plane axis of the support.
fn face_support(support: &Value, stored: &Value, distance: f64) -> Reading<Value> {
    let unproven = || Refusal::form(FACE_ORIENTATION_UNPROVEN);
    let frame = sketch::stored_attachment(stored)?;
    let read = |row: &Value, key: &str| {
        topology::vector(row.get(key).ok_or("an attachment datum is missing")?, 1.0)
    };
    let (origin, normal) = (read(&frame, "origin")?, read(&frame, "normal")?);
    let (face_origin, face_normal) = (read(support, "origin")?, read(support, "normal")?);
    let dot = |a: [f64; 3], b: [f64; 3]| a.into_iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    if (dot(normal, face_normal).abs() - 1.0).abs() > SUPPORT_NORMAL_TOLERANCE {
        return Err(unproven());
    }
    let along = dot(topology::sub(origin, face_origin), normal);
    if (along - distance).abs() > SUPPORT_OFFSET_TOLERANCE_MM {
        return Err(unproven());
    }
    Ok(json!({
        "origin": topology::point(face_origin),
        "normal": topology::point(normal),
        "u_axis": frame.get("u_axis").ok_or("the stored sketch x axis is missing")?,
    }))
}

/// Requires the plane normal of a `flipNormal` plane to be opposite to the outward normal
/// of its support face. `sense` is the stored face orientation.
fn opposes_outward_normal(plane: &Value, support: &Value, sense: Option<bool>) -> Reading<()> {
    let unproven = || Refusal::form(FLIPPED_NORMAL_UNPROVEN);
    let normal =
        |row: &Value| topology::vector(row.get("normal").ok_or("a plane normal is missing")?, 1.0);
    let (plane, surface) = (normal(plane)?, normal(support)?);
    let sign = if sense.ok_or_else(unproven)? {
        1.0
    } else {
        -1.0
    };
    let along: f64 = plane.into_iter().zip(surface).map(|(a, b)| a * b).sum();
    if (along * sign + 1.0).abs() > SUPPORT_NORMAL_TOLERANCE {
        return Err(unproven());
    }
    Ok(())
}

const HELIX_END_AXIS_ASSUMED: &str = "the in-plane axis of a plane at a helix end is taken from the stored x axis of a sketch on the plane (ONSHAPE-009)";

const FACE_AXIS_ASSUMED: &str = "the in-plane axis of an offset plane on a planar face is taken from the stored x axis of a sketch on the plane (ONSHAPE-009)";

const CONSTRUCTED_AXIS_ASSUMED: &str = "the normal sense and the in-plane origin and axis of a construction plane on selected references are taken from the stored frame of a sketch on the plane (ONSHAPE-009)";

const SUPPORT_AXIS_ASSUMED: &str = "the in-plane origin and axis of the offset plane are those of its support plane, which no stored frame states (ONSHAPE-046)";

const FRAME_ASSUMED: &str = "no sketch on the construction plane stores a frame, so the normal sense and the in-plane origin and axis are assumed from the order and directions of the selected references (ONSHAPE-046)";

const OFFSET_SIDE_UNPROVEN: &str = "the support plane has an assumed normal sense, and no sketch on the offset plane stores a frame that proves the offset side (ONSHAPE-046)";
const BISECTOR_UNPROVEN: &str = "two inclined planes have two bisector planes, and no sketch on the plane stores a frame that selects one (ONSHAPE-046)";
const ATTACHMENT_CONTRADICTS: &str =
    "the stored frame of a sketch on the plane is not on the plane that the selected references determine";

const FLIPPED_FACE_ASSUMED: &str = "a flipNormal plane on a planar face takes its normal and in-plane axis from the stored attachment of a sketch on the plane: the normal is read as opposite to the outward face normal (ONSHAPE-008, ONSHAPE-040) and the in-plane axis is assumed (ONSHAPE-009)";

const FLIPPED_OFFSET_UNPROVEN: &str =
    "the offset side of a flipNormal plane with a non-zero offset is unproven (ONSHAPE-008)";
const FLIPPED_SUPPORT_UNPROVEN: &str =
    "the frame of a flipNormal plane without a planar face support is unproven (ONSHAPE-008)";
const FLIPPED_NORMAL_UNPROVEN: &str =
    "the flipNormal attachment normal is not opposite to the outward face normal (ONSHAPE-008)";

const FACE_ORIENTATION_UNPROVEN: &str = "the offset support face orientation and in-plane axis need a stored attachment proof (ONSHAPE-009)";

fn unsupported(feature: &Value) -> Reading<Option<String>> {
    if !matches!(
        features::value(feature, "cplaneType"),
        Some("OFFSET" | "PLANE_POINT" | "LINE_POINT" | "THREE_POINT" | "MID_PLANE" | "CURVE_POINT")
    ) {
        let kind = features::value(feature, "cplaneType").unwrap_or("<missing>");
        return Ok(Some(format!(
            "cplaneType {kind}: the definition inputs and oriented in-plane frame are unresolved"
        )));
    }
    if features::enabled(feature, "flipAlignment")? {
        return Ok(Some(
            "flipAlignment changes the stored u_axis (ONSHAPE-008)".to_owned(),
        ));
    }
    if features::enabled(feature, "flipNormal")?
        && features::value(feature, "cplaneType") != Some("OFFSET")
    {
        return Ok(Some(
            "flipNormal reverses the constructed normal (ONSHAPE-008)".to_owned(),
        ));
    }
    Ok(None)
}

pub(super) fn loss_code(feature: &Value, cause: &Cause) -> OnshapeLossCode {
    if unsupported(feature).ok().flatten().is_some()
        || features::enabled(feature, "flipNormal").unwrap_or(false)
        || *cause == Cause::Form
    {
        OnshapeLossCode::PlaneNotSupported
    } else {
        OnshapeLossCode::HistoryNotSupported
    }
}

pub(super) fn built_in(feature: &Value) -> bool {
    let Ok(queries) = features::queries(feature, "entities") else {
        return false;
    };
    sketch::built_in_frame(&json!({"parameters":[{"parameterId":"sketchPlane","queries":queries}]}))
}

pub(super) fn sketch_plane(row: &Value) -> Mapping<Value> {
    let [xx, yx, nx, ox, xy, yy, ny, oy, xz, yz, nz, oz, zx, zy, zz, one] =
        super::rows(row, "sketchMatrix")?
    else {
        return Err("the sketch attachment matrix needs sixteen entries".into());
    };
    let scalar = |value: &Value| {
        value
            .as_f64()
            .filter(|n| n.is_finite())
            .ok_or("the sketch attachment matrix needs finite numbers")
    };
    if [scalar(zx)?, scalar(zy)?, scalar(zz)?, scalar(one)?] != [0.0, 0.0, 0.0, 1.0] {
        return Err("the sketch attachment matrix has an invalid homogeneous row".into());
    }
    let x = [scalar(xx)?, scalar(xy)?, scalar(xz)?];
    let y = [scalar(yx)?, scalar(yy)?, scalar(yz)?];
    let normal = [scalar(nx)?, scalar(ny)?, scalar(nz)?];
    let expected_y = topology::cross(normal, x);
    if x.into_iter()
        .zip(normal)
        .map(|(a, b)| a * b)
        .sum::<f64>()
        .abs()
        > MATRIX_PERPENDICULAR_TOLERANCE
        || y.into_iter()
            .zip(expected_y)
            .any(|(a, b)| (a - b).abs() > MATRIX_ROTATION_TOLERANCE)
        || [x, y, normal].into_iter().any(|axis| {
            (axis.into_iter().map(|n| n * n).sum::<f64>() - 1.0).abs() > MATRIX_ROTATION_TOLERANCE
        })
    {
        return Err("the sketch attachment matrix needs an orthonormal rotation".into());
    }
    Ok(
        json!({"origin":topology::point([scalar(ox)?,scalar(oy)?,scalar(oz)?]),
        "normal":topology::point(normal),"x":topology::point(x)}),
    )
}

#[cfg(test)]
mod tests;
