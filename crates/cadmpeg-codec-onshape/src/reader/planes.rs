// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::topology::parallel;
use cadmpeg_ir::transform::Transform;
use serde_json::Value;

use super::history::{History, OffsetPlane, Staged};
use super::intersection::ROUNDOFF;
use super::operation::Operation;
use super::refusal::{Cause, Reading, Refusal};
use super::{features, sketch, topology, Mapping, Report};
use crate::loss::OnshapeLossCode;

pub(super) mod construction;
mod references;
pub(super) use references::Target;

/// The references of one construction plane, or why they are not read.
pub(super) type References = Reading<std::rc::Rc<Vec<references::Reference>>>;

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
            let plane = helix_plane(feature, ordinal, inputs, history)
                .ok()
                .flatten();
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
    let support = sketch::plane_frame(
        features::queries(feature, "entities")?,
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
            Ok(history.plane(native)?)
        },
    )?;
    if flipped && !face_supported.get() {
        return Err(Refusal::form(FLIPPED_SUPPORT_UNPROVEN));
    }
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
    let angle = if kind == "LINE_ANGLE" {
        features::quantity(features::parameter(feature, "angle")?, true, history)?
    } else {
        0.0
    };
    let solved = construction::planes(kind, &references, angle);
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
            _ if kind == "LINE_ANGLE" => Err(ANGLE_SENSE_UNPROVEN.to_owned()),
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

/// The end of a helix that a `CURVE_POINT` plane selects: the end vertex and the
/// curve, each in its own query.
pub(super) struct HelixEnd<'a> {
    pub(super) native: String,
    pub(super) vertex: String,
    pub(super) edge: String,
    pub(super) ordinal: usize,
    pub(super) record: &'a Value,
}

/// The helix end that `feature` selects, or `None` where it selects something else.
pub(super) fn helix_end<'a>(
    feature: &Value,
    ordinal: usize,
    inputs: &'a topology::Inputs<'_>,
) -> Reading<Option<HelixEnd<'a>>> {
    let (mut native, mut vertex, mut edge) = (None::<String>, None, None);
    for query in features::queries(feature, "entities")? {
        let leaves = super::query::resolved_leaves(query)?;
        let [leaf] = leaves.as_slice() else {
            return Ok(None);
        };
        let Some([operation]) = leaf
            .get("operationId")
            .and_then(Value::as_array)
            .map(Vec::as_slice)
        else {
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
        let [id] = super::rows(query, "deterministicIds")? else {
            return Err("a helix selection needs one deterministic id".into());
        };
        let id = id.as_str().ok_or("a helix selection id is not a string")?;
        let slot = match leaf.get("entityType").and_then(Value::as_str) {
            Some("VERTEX") if leaf.get("dummyParameter").and_then(Value::as_f64) == Some(1.0) => {
                &mut vertex
            }
            Some("EDGE") => &mut edge,
            _ => return Ok(None),
        };
        if slot.replace(id.to_owned()).is_some() {
            return Ok(None);
        }
    }
    let (Some(native), Some(vertex), Some(edge)) = (native, vertex, edge) else {
        return Ok(None);
    };
    let (helix, record) = inputs
        .feature_record(&native)
        .filter(|(at, record)| {
            *at < ordinal
                && record.get("featureType").and_then(Value::as_str) == Some("helix")
                && super::suppression(record) == Ok(false)
        })
        .ok_or("the selected helix is not an earlier active feature")?;
    Ok(Some(HelixEnd {
        native,
        vertex,
        edge,
        ordinal: helix,
        record,
    }))
}

/// The plane perpendicular to the curve of an earlier helix at its end vertex, which a sketch
/// on the plane stores. The stored sketch frame must contain the computed end point and
/// stand normal to the computed tangent, so the helix frame is proven before the plane is
/// stated.
fn helix_plane(
    feature: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
    history: &History,
) -> Reading<Option<OffsetPlane>> {
    let Some(HelixEnd {
        ordinal, record, ..
    }) = helix_end(feature, ordinal, inputs)?
    else {
        return Ok(None);
    };
    let helix = super::helix::read(record, ordinal, inputs, &|key| {
        super::design::evaluated(record, key, history)
            .ok_or_else(|| format!("the helix {key} has no value").into())
    })?;
    let (end, tangent) = helix.end()?;
    let Some(stored) = inputs.plane_sketch_attachment(super::text(feature, "featureId")?)? else {
        return Ok(None);
    };
    let frame = sketch::SketchFrame::from_json(&sketch::stored_attachment(&stored)?)?;
    let square_at_end = sketch::point_normal(frame.origin, frame.normal)
        .zip(sketch::point_normal(end, tangent))
        .and_then(|(plane, end)| parallel::planes(plane, end, HELIX_TANGENT_SINE))
        .is_some_and(|(_, apart)| apart.abs() <= HELIX_PLANE_TOLERANCE_MM);
    if !square_at_end {
        return Ok(None);
    }
    Ok(Some(OffsetPlane {
        support: frame,
        distance: Length::new(0.0).ok_or("the plane distance is not finite")?,
        assumed: Some(Assumed::HelixAxis),
        reversed: false,
    }))
}

const HELIX_TANGENT_SINE: f64 = 1.414_213_208_819_660_2e-3;
const HELIX_PLANE_TOLERANCE_MM: f64 = 1e-3;

fn face_support(support: &Value, stored: &Value, distance: f64) -> Reading<sketch::SketchFrame> {
    let stored = sketch::stored_attachment(stored)?;
    if !sketch::on_support(&stored, support, distance)? {
        return Err(Refusal::form(FACE_ORIENTATION_UNPROVEN));
    }
    Ok(sketch::SketchFrame {
        origin: topology::vector(&support["origin"], 1.0)?,
        ..sketch::SketchFrame::from_json(&stored)?
    })
}

/// Requires the plane normal of a `flipNormal` plane to be opposite to the outward normal
/// of its support face. `sense` is the stored face orientation.
fn opposes_outward_normal(
    plane: &sketch::SketchFrame,
    support: &Value,
    sense: Option<bool>,
) -> Reading<()> {
    let unproven = || Refusal::form(FLIPPED_NORMAL_UNPROVEN);
    let surface = topology::vector(
        support.get("normal").ok_or("a plane normal is missing")?,
        1.0,
    )?;
    let sign = if sense.ok_or_else(unproven)? {
        1.0
    } else {
        -1.0
    };
    let along: f64 = plane
        .normal
        .into_iter()
        .zip(surface)
        .map(|(a, b)| a * b)
        .sum();
    let across = topology::cross(plane.normal, surface);
    let sine = across.into_iter().map(|v| v * v).sum::<f64>().sqrt();
    if along * sign >= 0.0 || sine > super::sketch::SUPPORT_NORMAL_SINE {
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
const ANGLE_SENSE_UNPROVEN: &str = "two planes through the line make the angle with the selected plane, and no sketch on the plane stores a frame that selects one (ONSHAPE-046)";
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
        Some(
            "OFFSET"
                | "PLANE_POINT"
                | "LINE_ANGLE"
                | "LINE_POINT"
                | "THREE_POINT"
                | "MID_PLANE"
                | "CURVE_POINT"
        )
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
    features::queries(feature, "entities").is_ok_and(sketch::names_default_plane)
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
    let x = [scalar(xx)?, scalar(xy)?, scalar(xz)?];
    let y = [scalar(yx)?, scalar(yy)?, scalar(yz)?];
    let normal = [scalar(nx)?, scalar(ny)?, scalar(nz)?];
    let origin = [scalar(ox)?, scalar(oy)?, scalar(oz)?];
    let [first, second, third] =
        std::array::from_fn(|row| [x[row], y[row], normal[row], origin[row]]);
    let last = [scalar(zx)?, scalar(zy)?, scalar(zz)?, scalar(one)?];
    Transform::from_matrix([first, second, third, last])
        .ok_or("the sketch attachment matrix has an invalid homogeneous row")?
        .nearest_rigid(ROUNDOFF)
        .ok_or("the sketch attachment matrix needs an orthonormal rotation")?;
    Ok(json!({"origin":topology::point(origin),
        "normal":topology::point(normal),"x":topology::point(x)}))
}
