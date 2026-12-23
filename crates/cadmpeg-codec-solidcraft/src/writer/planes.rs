// SPDX-License-Identifier: Apache-2.0
//! Lower a neutral plane construction to a `SolidCraft` `PlaneRef`.
//!
//! A plane with no inputs keeps the resolved frame as a custom plane. A
//! single whole-plane coincident or offset input on a principal plane, a datum
//! or a planar face stays live. The face reference carries a lineage anchor
//! anchored at the face point so the datum frame matches the emitted origin.
//! An unread offset parent is recovered when the resolved frame is that offset
//! of one principal plane and the offset's number agrees. [`derived`] lowers a
//! datum plane that several inputs fix. A datum plane with a resolved frame and
//! literal values is written fixed, and the export report states the cut, when
//! its inputs have no live form (several inputs, or one source-only pick) or
//! give another plane than the resolved one. Anything else is refused. A
//! parameterized plane is never frozen into a custom frame.

mod derived;

use std::collections::BTreeMap;

use cadmpeg_core::{json, CodecError};
use cadmpeg_ir::design::construction::{
    kinds, AnyConstruction, Construction, ConstructionInput, ConstructionKind, FrameValue,
    InputReference, PlaneValue, Relation, ScalarDimension, Subject,
};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::parameter::ParameterValue;
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picked, Picks, PrincipalEntity};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};
use serde_json::Value;

use super::lower::{Lineage, PlaneFrame};

const FRAME_AGREEMENT: f64 = 1.0e-6;

pub(super) fn has_native_options<K: ConstructionKind>(value: &Construction<K>) -> bool {
    value
        .mode
        .as_ref()
        .is_some_and(|mode| !mode.native_options.is_empty())
}

pub(super) fn fixed<K: ConstructionKind>(value: &Construction<K>) -> bool {
    value.inputs.is_empty()
        && value.after.is_empty()
        && value.solution.is_none()
        && !has_native_options(value)
}

pub(super) struct LoweredPlane {
    pub plane: Value,
    pub frame: PlaneFrame,
    /// Why the x axis of a plane that follows its parents does not follow them.
    pub x_axis: Option<String>,
    /// The definition of the construction axis that the plane turns about. It
    /// precedes the plane under the identifier that the caller reserved.
    pub axis: Option<Value>,
}

impl LoweredPlane {
    fn new(plane: Value, frame: PlaneFrame) -> Self {
        Self {
            plane,
            frame,
            x_axis: None,
            axis: None,
        }
    }
}

/// A datum plane, with the reason where it is written fixed.
pub(super) struct DatumPlane {
    pub lowered: LoweredPlane,
    pub frozen: Option<String>,
}

/// A plane that has no live form, and whether its inputs give another plane
/// than its resolved one.
struct Refusal {
    error: CodecError,
    apart: bool,
}

impl From<CodecError> for Refusal {
    fn from(error: CodecError) -> Self {
        Self {
            error,
            apart: false,
        }
    }
}

fn apart(message: &str) -> Refusal {
    Refusal {
        error: refuse(message),
        apart: true,
    }
}

#[derive(Clone, Copy)]
pub(super) struct PlaneOwnership<'a> {
    pub non_root_component: bool,
    pub body_components: &'a BTreeMap<String, u64>,
}

pub(super) fn construction_plane_ref(
    ir: &CadIr,
    plane: &Construction<kinds::Plane>,
    lineage: &Lineage,
    ownership: PlaneOwnership<'_>,
) -> Result<LoweredPlane, CodecError> {
    plane_ref(ir, plane, lineage, Some(ownership)).map_err(|refusal| refusal.error)
}

/// What a datum plane feature is lowered in.
#[derive(Clone, Copy)]
pub(super) struct DatumSite<'a> {
    pub ir: &'a CadIr,
    pub lineage: &'a Lineage,
    pub ownership: PlaneOwnership<'a>,
    pub components: &'a BTreeMap<ProductDefinitionId, u64>,
    /// The identifier of a construction axis that the plane adds.
    pub axis_id: u64,
}

/// The plane of a datum feature: live where `SolidCraft` has the form and the
/// parents give the resolved plane, else fixed.
pub(super) fn datum_plane(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
) -> Result<DatumPlane, CodecError> {
    let live = if plane.inputs.len() > 1 {
        derived::plane_ref(site, plane)
    } else {
        plane_ref(site.ir, plane, site.lineage, Some(site.ownership))
    };
    match live {
        Ok(lowered) => Ok(DatumPlane {
            lowered,
            frozen: None,
        }),
        Err(Refusal {
            error: CodecError::NotImplemented(reason),
            apart,
        }) => match frozen_plane(plane, apart) {
            Some(lowered) => Ok(DatumPlane {
                lowered,
                frozen: Some(reason),
            }),
            None => Err(CodecError::NotImplemented(reason)),
        },
        Err(refusal) => Err(refusal.error),
    }
}

/// The resolved frame of a datum plane that has no live form, as a custom
/// plane. `None` for a plane that must stay a refusal.
fn frozen_plane(plane: &Construction<kinds::Plane>, apart: bool) -> Option<LoweredPlane> {
    if has_native_options(plane)
        || !plane.after.is_empty()
        || plane.solution.is_some()
        || !literal(&plane.inputs)
    {
        return None;
    }
    let source_only = matches!(plane.inputs.as_slice(), [input] if picks_source_only(input));
    if plane.inputs.len() < 2 && !source_only && !apart {
        return None;
    }
    let resolved = plane.resolved.as_ref()?;
    Some(LoweredPlane::new(
        custom_plane(resolved),
        frame_of(resolved),
    ))
}

/// Whether no input, at any depth, binds a parameter.
fn literal(inputs: &[ConstructionInput]) -> bool {
    inputs.iter().all(|input| {
        let value = matches!(
            input.value,
            None | Some(
                ScalarDimension::Length(Dimension::Literal(_))
                    | ScalarDimension::Angle(Dimension::Literal(_))
                    | ScalarDimension::Ratio(Dimension::Literal(_))
            )
        );
        value
            && match &input.reference {
                Some(InputReference::Built(built)) => match built.as_ref() {
                    AnyConstruction::Point(built) => literal(&built.inputs),
                    AnyConstruction::Direction(built) => literal(&built.inputs),
                    AnyConstruction::Axis(built) => literal(&built.inputs),
                    AnyConstruction::Plane(built) => literal(&built.inputs),
                    AnyConstruction::Frame(built) => literal(&built.inputs),
                    AnyConstruction::Curve(built) => literal(&built.inputs),
                },
                Some(InputReference::Picks(_)) | None => true,
            }
    })
}

/// Whether the input picks one entity that only the source can name.
fn picks_source_only(input: &ConstructionInput) -> bool {
    let Some(InputReference::Picks(selection)) = &input.reference else {
        return false;
    };
    let Picks::Named(picks) = &selection.picks else {
        return false;
    };
    matches!(picks.as_slice(), [pick] if matches!(pick.target, PickTarget::Native { .. }))
}

pub(super) fn mirror_plane_ref(
    ir: &CadIr,
    plane: &Construction<kinds::Plane>,
    lineage: &Lineage,
) -> Result<Value, CodecError> {
    Ok(plane_ref(ir, plane, lineage, None)
        .map_err(|refusal| refusal.error)?
        .plane)
}

fn plane_ref(
    ir: &CadIr,
    plane: &Construction<kinds::Plane>,
    lineage: &Lineage,
    ownership: Option<PlaneOwnership<'_>>,
) -> Result<LoweredPlane, Refusal> {
    plain(plane)?;
    if plane.inputs.is_empty() {
        let resolved = plane
            .resolved
            .as_ref()
            .ok_or_else(|| refuse("is unresolved"))?;
        return Ok(LoweredPlane::new(
            custom_plane(resolved),
            frame_of(resolved),
        ));
    }
    let [input] = plane.inputs.as_slice() else {
        return Err(refuse("has unsupported inputs").into());
    };
    live_plane(ir, plane, input, lineage, ownership, None)
}

fn plain(plane: &Construction<kinds::Plane>) -> Result<(), CodecError> {
    if has_native_options(plane) {
        return Err(refuse("has unsupported native options"));
    }
    if !plane.after.is_empty() {
        return Err(refuse("has unsupported steps after its inputs"));
    }
    Ok(())
}

/// The distance expression of an offset input.
fn offset_distance(
    length: &Dimension<Length>,
    reversed: bool,
    lineage: &Lineage,
) -> Result<String, CodecError> {
    let distance = super::expr::dimension(Some(length), &lineage.parameters, Length::get, " mm")?;
    Ok(if reversed {
        format!("-({distance})")
    } else {
        distance
    })
}

/// The origin and the x axis that a plane takes on a face, in place of the
/// face point and a derived axis.
#[derive(Clone, Copy)]
struct Placement {
    origin: [f64; 3],
    x_axis: [f64; 3],
}

fn placement(resolved: &PlaneValue) -> Placement {
    let frame = frame_of(resolved);
    Placement {
        origin: frame.origin,
        x_axis: frame.x_axis,
    }
}

fn live_plane(
    ir: &CadIr,
    plane: &Construction<kinds::Plane>,
    input: &ConstructionInput,
    lineage: &Lineage,
    ownership: Option<PlaneOwnership<'_>>,
    on_face: Option<Placement>,
) -> Result<LoweredPlane, Refusal> {
    let Some(role) = &input.role else {
        return Err(refuse("input has no role").into());
    };
    if role.subject != Subject::Whole {
        return Err(refuse("input does not constrain the whole plane").into());
    }
    let reversed = input.reversed == Some(true);
    let (mut json_plane, mut frame) = match &role.relation {
        Relation::Coincident => {
            if input.value.is_some() {
                return Err(refuse("coincident input carries a value").into());
            }
            let on_face = on_face.or_else(|| plane.resolved.as_ref().map(placement));
            let base = base_plane(ir, plane, input, lineage, ownership, None, on_face)?;
            let mut frame = base.frame;
            let json_plane = if reversed {
                frame.normal = neg(frame.normal);
                json!({"type": "flipped", "base": base.plane})
            } else {
                base.plane
            };
            (json_plane, frame)
        }
        Relation::Offset => {
            let Some(ScalarDimension::Length(length)) = &input.value else {
                return Err(refuse("offset input has no length").into());
            };
            let distance = offset_distance(length, reversed, lineage)?;
            let signed = signed_offset(ir, length, reversed, plane.resolved.is_some())?;
            let base = base_plane(ir, plane, input, lineage, ownership, Some(signed), on_face)?;
            if let Some(resolved) = &plane.resolved {
                let placement = dot(
                    sub(frame_of(resolved).origin, base.frame.origin),
                    base.frame.normal,
                );
                if !placement.is_finite() || (placement - signed).abs() > FRAME_AGREEMENT {
                    return Err(apart("resolved origin is not on the emitted plane"));
                }
            }
            (
                json!({"type": "offset", "base": base.plane, "distance": distance}),
                PlaneFrame {
                    origin: std::array::from_fn(|axis| {
                        base.frame.origin[axis] + base.frame.normal[axis] * signed
                    }),
                    x_axis: base.frame.x_axis,
                    normal: base.frame.normal,
                },
            )
        }
        _ => return Err(refuse("has an unsupported relation").into()),
    };
    if let Some(resolved) = &plane.resolved {
        let resolved_frame = frame_of(resolved);
        let along = dot(sub(resolved_frame.origin, frame.origin), frame.normal);
        if !along.is_finite() || along.abs() > FRAME_AGREEMENT {
            return Err(apart("resolved origin is not on the emitted plane"));
        }
        let alignment = dot(resolved_frame.normal, frame.normal);
        if alignment <= -1.0 + FRAME_AGREEMENT {
            json_plane = json!({"type": "flipped", "base": json_plane});
            frame.normal = neg(frame.normal);
        } else if alignment < 1.0 - FRAME_AGREEMENT {
            return Err(apart("resolved normal does not match the emitted plane"));
        }
    }
    Ok(LoweredPlane::new(json_plane, frame))
}

struct BasePlane {
    plane: Value,
    frame: PlaneFrame,
}

fn base_plane(
    ir: &CadIr,
    plane: &Construction<kinds::Plane>,
    input: &ConstructionInput,
    lineage: &Lineage,
    ownership: Option<PlaneOwnership<'_>>,
    offset: Option<f64>,
    on_face: Option<Placement>,
) -> Result<BasePlane, Refusal> {
    let Some(InputReference::Picks(selection)) = &input.reference else {
        return Err(refuse("does not reference a pick").into());
    };
    if selection.at != Anchor::Input {
        return Err(refuse("reference is not an input pick").into());
    }
    let Picks::Named(picks) = &selection.picks else {
        if !matches!(selection.picks, Picks::Unread) || selection.native.is_some() {
            return Err(refuse("reference is not a named pick").into());
        }
        let entity = offset
            .and_then(|signed| recover_principal_offset(plane, signed))
            .ok_or_else(|| refuse("reference is not a named pick"))?;
        return Ok(origin_plane(entity)?);
    };
    let [pick] = picks.as_slice() else {
        return Err(refuse("reference is not one pick").into());
    };
    if pick.context.is_some() || pick.domain.is_some() {
        return Err(refuse("reference pick has unsupported fields").into());
    }
    match &pick.target {
        PickTarget::Principal {
            entity,
            container: None,
        } => Ok(origin_plane(*entity)?),
        PickTarget::Datum {
            feature,
            part: None,
        } => {
            let id = lineage
                .datum_planes
                .get(feature)
                .copied()
                .ok_or_else(|| refuse("references a datum plane that has not been written"))?;
            let frame = lineage
                .datum_plane_frames
                .get(feature)
                .copied()
                .ok_or_else(|| refuse("references a datum plane with no frame"))?;
            Ok(BasePlane {
                plane: json!({"type": "construction", "feature": id}),
                frame,
            })
        }
        PickTarget::Entity(_) if offset.is_some() || ownership.is_some() => face_base(
            ir,
            lineage,
            pick,
            ownership.ok_or_else(|| refuse("mirror cannot use a face offset"))?,
            on_face,
        ),
        PickTarget::Native { .. } => Err(source_only(pick).into()),
        _ => Err(refuse("does not reference a principal or datum plane").into()),
    }
}

/// The refusal of a pick that names nothing in the model. It says what kind
/// of pick is missing, as far as the witness tells.
fn source_only(pick: &Picked) -> CodecError {
    let kind = pick.witness.as_ref().map_or("entity", |witness| {
        if witness.surface.is_some() {
            "face"
        } else if witness.endpoints.is_some() || !witness.curves.is_empty() {
            "edge"
        } else if witness.point.is_some() {
            "point"
        } else {
            "entity"
        }
    });
    refuse(&format!(
        "follows a source {kind} that no stated pick names in the model"
    ))
}

fn face_base(
    ir: &CadIr,
    lineage: &Lineage,
    pick: &Picked,
    ownership: PlaneOwnership<'_>,
    on_face: Option<Placement>,
) -> Result<BasePlane, Refusal> {
    if ownership.non_root_component {
        return Err(refuse("on a face in a non-root component is unsupported").into());
    }
    if on_face.is_some() && pick.witness.is_none() {
        return Err(apart("follows a face pick that states no position"));
    }
    let face = super::references::resolve_face(ir, lineage, pick, None)?;
    if ownership.body_components.contains_key(&face.body) {
        return Err(refuse("references a face of a body in a non-root component").into());
    }
    let normal =
        UnitVector3::normalized(Vector3::new(face.normal[0], face.normal[1], face.normal[2]))
            .ok_or_else(|| refuse("does not reference a principal or datum plane"))?;
    let x_axis = match on_face {
        None => normal.derived_reference(),
        Some(placement) if dot(placement.x_axis, face.normal).abs() <= FRAME_AGREEMENT => {
            let [x, y, z] = placement.x_axis;
            UnitVector3::normalized(Vector3::new(x, y, z))
                .ok_or_else(|| refuse("has a degenerate x axis"))?
        }
        Some(_) => return Err(apart("resolved x axis does not lie in the face")),
    };
    let point = on_face.map_or(face.point, |placement| {
        let along = dot(sub(placement.origin, face.point), face.normal);
        std::array::from_fn(|axis| placement.origin[axis] - face.normal[axis] * along)
    });
    let y_axis = UnitVector3::normalized(Vector3::from(normal).cross(Vector3::from(x_axis)))
        .ok_or_else(|| refuse("does not reference a principal or datum plane"))?;
    let origin = FinitePoint3::new(Point3::new(point[0], point[1], point[2]))
        .ok_or_else(|| refuse("does not reference a principal or datum plane"))?;
    let frame = FrameValue {
        origin,
        x_axis,
        y_axis,
        z_axis: normal,
    };
    let plane = super::references::face_plane_ref(&face, &frame)?;
    let x_axis = Vector3::from(x_axis);
    Ok(BasePlane {
        plane,
        frame: PlaneFrame {
            origin: point,
            x_axis: [x_axis.x, x_axis.y, x_axis.z],
            normal: face.normal,
        },
    })
}

fn recover_principal_offset(
    plane: &Construction<kinds::Plane>,
    signed: f64,
) -> Option<PrincipalEntity> {
    let resolved = frame_of(plane.resolved.as_ref()?);
    let origin = resolved.origin;
    let normal = resolved.normal;
    [
        (PrincipalEntity::XyPlane, [0.0, 0.0, 1.0]),
        (PrincipalEntity::XzPlane, [0.0, 1.0, 0.0]),
        (PrincipalEntity::YzPlane, [1.0, 0.0, 0.0]),
    ]
    .into_iter()
    .find(|(_, axis)| {
        let alignment = dot(normal, *axis);
        let along = dot(origin, *axis);
        let off = origin
            .iter()
            .zip(*axis)
            .map(|(coordinate, component)| coordinate - component * along)
            .map(|residual| residual * residual)
            .sum::<f64>()
            .sqrt();
        alignment > 1.0 - FRAME_AGREEMENT
            && off < FRAME_AGREEMENT
            && (along - signed).abs() < FRAME_AGREEMENT
    })
    .map(|(entity, _)| entity)
}

fn evaluated<T: Copy>(
    ir: &CadIr,
    dimension: &Dimension<T>,
    literal: impl Fn(T) -> f64,
) -> Option<f64> {
    match dimension {
        Dimension::Literal(value) => Some(literal(*value)),
        Dimension::Parameter(id) | Dimension::Negated(id) => {
            let parameter = ir.design.parameters.iter().find(|row| &row.id == id)?;
            let scope = ir
                .design
                .scopes
                .iter()
                .find(|row| row.definition == parameter.scope)?;
            let configured = ir
                .configured_parameters(&scope.definition, scope.active_configuration.as_ref())
                .ok()?;
            let ParameterValue::Number(number) = configured.get(id)?.value.as_ref()? else {
                return None;
            };
            Some(if matches!(dimension, Dimension::Negated(_)) {
                -number.get()
            } else {
                number.get()
            })
        }
    }
}

fn dot(left: [f64; 3], right: [f64; 3]) -> f64 {
    left.iter().zip(right).map(|(a, b)| a * b).sum()
}

fn origin_plane(entity: PrincipalEntity) -> Result<BasePlane, CodecError> {
    let (name, x_axis, normal) = match entity {
        PrincipalEntity::XyPlane => ("XY", [1.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
        PrincipalEntity::XzPlane => ("XZ", [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        PrincipalEntity::YzPlane => ("YZ", [0.0, 1.0, 0.0], [1.0, 0.0, 0.0]),
        _ => return Err(refuse("does not reference a principal plane")),
    };
    Ok(BasePlane {
        plane: json!({"type": "origin", "name": name}),
        frame: PlaneFrame {
            origin: [0.0, 0.0, 0.0],
            x_axis,
            normal,
        },
    })
}

fn signed_offset(
    ir: &CadIr,
    distance: &Dimension<Length>,
    reversed: bool,
    resolved: bool,
) -> Result<f64, CodecError> {
    let Some(value) = evaluated(ir, distance, Length::get) else {
        return Err(refuse(if resolved {
            "offset distance is unresolved"
        } else {
            "offset has no resolved frame"
        }));
    };
    if !value.is_finite() {
        return Err(refuse("has a non-finite offset"));
    }
    Ok(if reversed { -value } else { value })
}

fn frame_of(plane: &PlaneValue) -> PlaneFrame {
    let origin = plane.origin.get();
    let x_axis = cadmpeg_ir::math::Vector3::from(plane.x_axis);
    let normal = cadmpeg_ir::math::Vector3::from(plane.normal);
    PlaneFrame {
        origin: [origin.x, origin.y, origin.z],
        x_axis: [x_axis.x, x_axis.y, x_axis.z],
        normal: [normal.x, normal.y, normal.z],
    }
}

fn sub(left: [f64; 3], right: [f64; 3]) -> [f64; 3] {
    std::array::from_fn(|axis| left[axis] - right[axis])
}

fn cross(left: [f64; 3], right: [f64; 3]) -> [f64; 3] {
    [
        left[1] * right[2] - left[2] * right[1],
        left[2] * right[0] - left[0] * right[2],
        left[0] * right[1] - left[1] * right[0],
    ]
}

fn neg(axis: [f64; 3]) -> [f64; 3] {
    axis.map(|coordinate| -coordinate)
}

fn custom_plane(plane: &PlaneValue) -> Value {
    let origin = plane.origin.get();
    let x = cadmpeg_ir::math::Vector3::from(plane.x_axis);
    let normal = cadmpeg_ir::math::Vector3::from(plane.normal);
    let y = normal.cross(x);
    json!({
        "type": "custom",
        "plane": {
            "origin": [origin.x, origin.y, origin.z],
            "x_dir": [x.x, x.y, x.z],
            "y_dir": [y.x, y.y, y.z]
        }
    })
}

fn refuse(message: &str) -> CodecError {
    CodecError::NotImplemented(format!("SolidCraft datum plane {message}"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use cadmpeg_ir::design::configuration::{
        Arrangement, ArrangementKind, Overrides, ParameterOverride,
    };
    use cadmpeg_ir::design::construction::{InputRole, SourceMode};
    use cadmpeg_ir::design::names::NativeNameValue;
    use cadmpeg_ir::design::options::NativeOption;
    use cadmpeg_ir::scalar::FiniteReal;
    use cadmpeg_test_support::design;

    #[test]
    fn plane_offset_uses_the_active_arrangement_even_without_a_configuration() {
        let mut ir = design::cube();
        let distance = design::push_length::<Length>(&mut ir, "Plane", "height", 10.0);
        let Dimension::Parameter(id) = &distance else {
            panic!()
        };
        let mut overrides = Overrides::default();
        overrides.parameters.insert(
            id.clone(),
            ParameterOverride {
                expression: None,
                value: Some(ParameterValue::Number(FiniteReal::new(25.0).unwrap())),
            },
        );
        let arrangement = Arrangement {
            id: "test:plane:arrangement#raised".try_into().unwrap(),
            scope: ir.design.scopes[0].definition.clone(),
            kind: Some(ArrangementKind::Positional),
            configuration: None,
            overrides,
            name: None,
            appearances: vec![],
            moves: vec![],
            nested: vec![],
            unstated: None,
            native_ref: None,
        };
        ir.design.scopes[0]
            .active_arrangements
            .insert(arrangement.id.clone());
        ir.design.arrangements.push(arrangement);
        assert_eq!(evaluated(&ir, &distance, Length::get), Some(25.0));
        assert_eq!(
            evaluated(&ir, &Dimension::Negated(id.clone()), Length::get),
            Some(-25.0)
        );
        ir.design.arrangements[0]
            .overrides
            .parameters
            .get_mut(id)
            .unwrap()
            .value = None;
        assert_eq!(evaluated(&ir, &distance, Length::get), None);
    }

    #[test]
    fn mirror_keeps_the_named_plane_and_refuses_unsupported_inputs_even_with_a_frame() {
        let ir = design::cube();
        let lineage = Lineage::default();
        let mut selection = design::picked(PickTarget::Principal {
            entity: PrincipalEntity::XyPlane,
            container: None,
        });
        selection.native = Some(vec!["group".to_owned()].try_into().unwrap());
        let mut plane = Construction {
            inputs: vec![ConstructionInput {
                reference: Some(InputReference::Picks(selection)),
                role: Some(InputRole {
                    subject: Subject::Whole,
                    relation: Relation::Coincident,
                }),
                reversed: None,
                value: None,
            }],
            after: vec![],
            solution: None,
            mode: Some(SourceMode {
                codec: cadmpeg_ir::codec_id!("test"),
                method: NativeNameValue::Integers(vec![1]),
                native_options: BTreeMap::new(),
                source_settings: [(
                    cadmpeg_ir::codec_name!("test:display"),
                    NativeOption::Bool(Dimension::Literal(true)),
                )]
                .into(),
            }),
            resolved: Some(PlaneValue {
                origin: design::frame(UnitVector3::Z_AXIS).origin,
                normal: UnitVector3::Z_AXIS,
                x_axis: UnitVector3::X_AXIS,
            }),
            resolved_in: BTreeMap::new(),
        };
        assert_eq!(
            mirror_plane_ref(&ir, &plane, &lineage).unwrap(),
            json!({"type":"origin","name":"XY"})
        );
        let mode = plane.mode.as_mut().unwrap();
        mode.native_options = std::mem::take(&mut mode.source_settings);
        assert!(mirror_plane_ref(&ir, &plane, &lineage).is_err());
        plane.mode = None;
        plane.inputs[0].reference = None;
        assert!(mirror_plane_ref(&ir, &plane, &lineage).is_err());
    }
}
