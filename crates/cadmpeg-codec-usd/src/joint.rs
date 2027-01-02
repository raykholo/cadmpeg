// SPDX-License-Identifier: Apache-2.0
//! Maps USD joint records to design joints and their connector frames.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::{
    AxisLimits, Bounds, Coupling, DriveAxis, Joint, JointConnector, JointDrive, JointKind,
    JointMotion, JointOffset,
};
use cadmpeg_ir::design::selection::{
    Anchor, OccurrencePath, OrderedSelection, PickTarget, Picked, Selection,
};
use cadmpeg_ir::design::units::Quantity;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length, UnitVector3};
use cadmpeg_ir::transform::Transform;

/// The origin and unit direction of `about` in `frame`.
pub(crate) fn frame_axis(frame: &Transform, about: FrameAxis) -> Option<(Point3, Vector3)> {
    let origin = frame.translation().get();
    let basis = match about {
        FrameAxis::X => Vector3::new(1.0, 0.0, 0.0),
        FrameAxis::Y => Vector3::new(0.0, 1.0, 0.0),
        FrameAxis::Z => Vector3::new(0.0, 0.0, 1.0),
    };
    let along = Vector3::from(UnitVector3::normalized(frame.apply_vector(basis)?.get())?);
    Some((Point3::new(origin.x, origin.y, origin.z), along))
}

pub(crate) fn source_axis(letter: char) -> FrameAxis {
    match letter {
        'X' => FrameAxis::X,
        'Y' => FrameAxis::Y,
        _ => FrameAxis::Z,
    }
}

/// The step of a frame that slides by `length` millimetres along `axis`.
pub(crate) fn slid(axis: FrameAxis, length: f64) -> Option<Transform> {
    let mut rows = Transform::identity().affine_rows();
    let row = match axis {
        FrameAxis::X => 0,
        FrameAxis::Y => 1,
        FrameAxis::Z => 2,
    };
    rows[row][3] = length;
    Transform::affine(rows)
}

pub(crate) const fn instance(freedom: DriveAxis) -> &'static str {
    match freedom {
        DriveAxis::Translation { axis } => match axis {
            FrameAxis::X => "transX",
            FrameAxis::Y => "transY",
            FrameAxis::Z => "transZ",
        },
        DriveAxis::Rotation { axis } => match axis {
            FrameAxis::X => "rotX",
            FrameAxis::Y => "rotY",
            FrameAxis::Z => "rotZ",
        },
    }
}

pub(crate) fn drive_axis(name: &str) -> Option<DriveAxis> {
    Some(match name {
        "transX" => DriveAxis::Translation { axis: FrameAxis::X },
        "transY" => DriveAxis::Translation { axis: FrameAxis::Y },
        "transZ" => DriveAxis::Translation { axis: FrameAxis::Z },
        "rotX" => DriveAxis::Rotation { axis: FrameAxis::X },
        "rotY" => DriveAxis::Rotation { axis: FrameAxis::Y },
        "rotZ" => DriveAxis::Rotation { axis: FrameAxis::Z },
        _ => return None,
    })
}

pub(crate) fn alignment(axis: FrameAxis) -> Transform {
    const O: FiniteReal = FiniteReal::ZERO;
    const I: FiniteReal = FiniteReal::ONE;
    match axis {
        FrameAxis::X => Transform::from_finite_rows([[O, O, I, O], [I, O, O, O], [O, I, O, O]]),
        FrameAxis::Y => Transform::from_finite_rows([[O, I, O, O], [O, O, I, O], [I, O, O, O]]),
        FrameAxis::Z => Transform::identity(),
    }
}

/// A half turn about an axis normal to `axis`.
pub(crate) fn half_turn(axis: FrameAxis) -> Transform {
    const O: FiniteReal = FiniteReal::ZERO;
    const I: FiniteReal = FiniteReal::ONE;
    const N: FiniteReal = FiniteReal::NEG_ONE;
    match axis {
        FrameAxis::X => Transform::from_finite_rows([[N, O, O, O], [O, I, O, O], [O, O, N, O]]),
        FrameAxis::Y | FrameAxis::Z => {
            Transform::from_finite_rows([[I, O, O, O], [O, N, O, O], [O, O, N, O]])
        }
    }
}

/// The travel of a pinion at the place of its rack, in millimetres per radian,
/// that rounding gives where the two axes meet or are parallel.
const ON_THE_AXIS: f64 = 1e-3;

/// Where a rack is beside its pinion.
///
/// `PhysX` turns the ratio of a rack-and-pinion joint around where the pinion,
/// at the place of the slide, moves against the axis of the slide.
pub(crate) struct Beside {
    /// The travel along the slide of a point of the pinion at the place of the
    /// slide, in millimetres per radian.
    pub(crate) travel: f64,
    /// The direction across both axes in which that travel grows. Its length is
    /// the sine of the angle between them.
    pub(crate) across: Vector3,
}

impl Beside {
    /// Each line is a point and a direction, that of the hinge first.
    pub(crate) fn of(hinge: (Point3, Vector3), slide: (Point3, Vector3)) -> Self {
        let arm = slide.0.vector_from(hinge.0);
        Self {
            travel: hinge.1.cross(arm).dot(slide.1),
            across: slide.1.cross(hinge.1),
        }
    }

    /// Whether `PhysX` turns the ratio around.
    pub(crate) fn turns_back(&self) -> bool {
        self.travel < -ON_THE_AXIS
    }
}

pub(crate) struct Side {
    pub(crate) body: Option<OccurrencePath>,
    pub(crate) frame: Transform,
}

fn connector(side: Side) -> JointConnector {
    JointConnector::on_component(side.body, Anchor::Current, side.frame)
}

fn bounds<Q: Copy + PartialOrd>(
    values: [Option<f64>; 2],
    value: impl Fn(f64) -> Option<Q>,
) -> Option<Bounds<Q>> {
    let [min, max] = values.map(|bound| bound.and_then(&value));
    Bounds::literal(min, max).ok().flatten()
}

pub(crate) struct DriveFactors {
    pub(crate) position: f64,
    pub(crate) response: f64,
    pub(crate) limit: f64,
}

impl DriveFactors {
    pub(crate) fn for_axis(axis: DriveAxis, millimetres: f64, kilograms: f64) -> Self {
        let radians = cadmpeg_ir::design::units::UnitSymbol::Deg.canonical().0;
        let [position, response, limit] = match axis {
            DriveAxis::Rotation { .. } => [
                Quantity::of(0, 0, 1, 0),
                Quantity::of(2, 1, -1, 0),
                Quantity::of(2, 1, 0, 0),
            ],
            DriveAxis::Translation { .. } => [
                Quantity::of(1, 0, 0, 0),
                Quantity::of(0, 1, 0, 0),
                Quantity::of(1, 1, 0, 0),
            ],
        }
        .map(|q| q.factor(millimetres, kilograms, radians, 1.0));
        Self {
            position,
            response,
            limit,
        }
    }
}

pub(crate) fn real_option_factor(name: &str, millimetres: f64, kilograms: f64) -> Option<f64> {
    let quantity = match name {
        "physics:breakForce" => Quantity::of(1, 1, 0, 0),
        "physics:breakTorque" => Quantity::of(2, 1, 0, 0),
        "physics:coneAngle0Limit" | "physics:coneAngle1Limit" => Quantity::of(0, 0, 1, 0),
        _ => return None,
    };
    Some(quantity.factor(
        millimetres,
        kilograms,
        cadmpeg_ir::design::units::UnitSymbol::Deg.canonical().0,
        1.0,
    ))
}

pub(crate) fn to_scene(ir_value: f64, factor: f64) -> Option<f64> {
    let scene = ir_value / factor;
    scene.is_finite().then_some(scene)
}

fn axis_limits(freedom: DriveAxis, limits: [Option<f64>; 2], scale: f64) -> Option<AxisLimits> {
    let scaled = |factor: f64| limits.map(|bound| bound.map(|v| v * factor));
    match freedom {
        DriveAxis::Rotation { axis } => bounds(
            scaled(cadmpeg_ir::design::units::UnitSymbol::Deg.canonical().0),
            Angle::new,
        )
        .map(|limits| AxisLimits::Rotation {
            axis,
            limits: Some(limits),
            rest: None,
        }),
        DriveAxis::Translation { axis } => {
            bounds(scaled(scale), Length::new).map(|limits| AxisLimits::Translation {
                axis,
                limits: Some(limits),
                rest: None,
            })
        }
    }
}

fn picked_feature(feature: FeatureId, axis: Option<DriveAxis>) -> Option<Picked> {
    let mut pick = Picked::new(PickTarget::Feature(feature));
    if let Some(axis) = axis {
        let name = cadmpeg_core::text::NonBlankString::new(instance(axis).to_owned())?;
        pick.native = Some(cadmpeg_ir::design::names::NativeName::text(
            cadmpeg_ir::codec_id!("usd"),
            name,
        ));
    }
    Some(pick)
}

/// One resolved member of a USD coupling: its joint feature and optional
/// freedom when targeting a step of a collapsed multi-DOF chain.
pub(crate) type CoupledMember = (FeatureId, Option<DriveAxis>);

fn coupled(members: [CoupledMember; 2]) -> Option<OrderedSelection> {
    let [(first, first_axis), (second, second_axis)] = members;
    let same = first == second;
    if same && (first_axis.is_none() || first_axis == second_axis) {
        return None;
    }
    let picks = vec![
        picked_feature(first, same.then_some(first_axis).flatten())?,
        picked_feature(second, same.then_some(second_axis).flatten())?,
    ];
    Selection::named(Anchor::Current, picks).ok()
}

fn motion(motion: JointMotion, limits: Vec<AxisLimits>, drives: Vec<JointDrive>) -> JointKind {
    JointKind::Motion {
        motion,
        axes: None,
        offset: JointOffset::new(),
        limits,
        drives,
    }
}

pub(crate) fn from_source(
    data: &crate::schema::physics::JointData,
    scale: f64,
    sides: [Side; 2],
    drives: Vec<JointDrive>,
    members: &dyn Fn(&str) -> Option<CoupledMember>,
) -> Option<Joint> {
    use crate::schema::physics::JointType;
    let axis = source_axis(data.axis);
    let world = sides.iter().any(|side| side.body.is_none());
    let kind = match data.kind {
        JointType::Fixed => motion(JointMotion::Rigid, Vec::new(), drives),
        JointType::Revolute => motion(
            JointMotion::Revolute { axis },
            axis_limits(DriveAxis::Rotation { axis }, data.limit.range(), scale)
                .into_iter()
                .collect(),
            drives,
        ),
        JointType::Prismatic => motion(
            JointMotion::Slider { axis },
            axis_limits(DriveAxis::Translation { axis }, data.limit.range(), scale)
                .into_iter()
                .collect(),
            drives,
        ),
        JointType::Spherical => motion(JointMotion::Ball, Vec::new(), drives),
        JointType::Distance => JointKind::Distance {
            distance: None,
            limits: bounds(data.distance.range(), |bound| Length::new(bound * scale)),
        },
        JointType::Generic => {
            let stated = |freedom| data.limits.get(instance(freedom));
            let free = |freedom| !stated(freedom).is_some_and(crate::schema::physics::Limit::locks);
            let kind = JointMotion::leaving(free).unwrap_or(JointMotion::Native(
                cadmpeg_core::nonblank_const!("usd:PhysicsJoint"),
            ));
            let native = matches!(kind, JointMotion::Native(_));
            let limits = DriveAxis::ALL
                .into_iter()
                .filter_map(|freedom| {
                    let range = if free(freedom) {
                        stated(freedom)?.range()
                    } else if native {
                        [Some(0.0); 2]
                    } else {
                        return None;
                    };
                    axis_limits(freedom, range, scale)
                })
                .collect();
            motion(kind, limits, drives)
        }
        JointType::Gear | JointType::RackPinion => {
            let targets: Vec<&str> = data.coupled.iter().flatten().map(String::as_str).collect();
            let resolved: Option<Vec<CoupledMember>> =
                targets.iter().map(|path| members(path)).collect();
            let joints = resolved
                .and_then(|list| <[CoupledMember; 2]>::try_from(list).ok())
                .and_then(coupled);
            if joints.is_none() && (world || !targets.is_empty()) {
                return None;
            }
            let ratio = data
                .ratio
                .and_then(|ratio| {
                    let value = if data.kind == JointType::Gear {
                        -ratio
                    } else {
                        ratio.to_radians() / scale
                    };
                    FiniteReal::new(cadmpeg_ir::math::normalize_zero(value))
                })
                .map(Dimension::Literal);
            let coupling = if data.kind == JointType::Gear {
                Coupling::Gear {
                    ratio,
                    radii: [None, None],
                }
            } else {
                Coupling::RackPinion {
                    ratio,
                    pitch_radius: None,
                }
            };
            JointKind::Coupling { coupling, joints }
        }
    };
    let [first, second] = sides;
    Some(Joint::new([connector(first), connector(second)], kind))
}

pub(crate) fn linear_coupling(
    sides: [Side; 2],
    joints: [FeatureId; 2],
    axes: [DriveAxis; 2],
    ratio: FiniteReal,
    offset: FiniteReal,
) -> Option<Joint> {
    let [first_joint, second_joint] = joints;
    let selection = coupled([(first_joint, Some(axes[0])), (second_joint, Some(axes[1]))])?;
    let [first, second] = sides;
    Some(Joint::new(
        [connector(first), connector(second)],
        JointKind::Coupling {
            coupling: Coupling::Linear {
                axes,
                ratio,
                offset,
            },
            joints: Some(selection),
        },
    ))
}
