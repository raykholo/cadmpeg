// SPDX-License-Identifier: Apache-2.0
//! The parameters that the offsets, angle, limits, and rest of a joint bind.
//!
//! The owner records of a joint scope name its alignment lanes in a stored
//! order; the parameters of its limits and rest name their lane by role
//! (f3d.md §3.1). A dimension whose parameter holds another value than the
//! joint states keeps its literal. One loss names the joints with an additional
//! owner whose parameter no limit or rest binds.

use std::collections::HashMap;

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::ops::shared::{AxisLimits, Bounds, JointKind, JointMotion, JointOffset};
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterOwner};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length};

use crate::design::assembly::placement_ordered_as_built_scope;
use crate::design_v11::body::same_sign;
use crate::design_v11::parameters::OwnerPlace;
use crate::design_v11::pattern::has_role;
use crate::loss::F3dLossCode;
use crate::records::feature::assembly::{DesignAssemblyAlignment, DesignAssemblyLimitKind};
use crate::records::feature::scope::DesignParameterScope;

#[cfg(test)]
mod tests;

/// A lane of the alignment of a joint scope.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Lane {
    X,
    Y,
    Z,
    Angle,
}

impl Lane {
    /// The stored roles that name the lane.
    fn roles(self) -> &'static [&'static str] {
        match self {
            Self::X => &["alignOffsetX", "OffsetX"],
            Self::Y => &["alignOffsetY", "OffsetY"],
            Self::Z => &["alignOffsetZ", "OffsetZ", "alignOffset"],
            Self::Angle => &["alignAngle", "AngleZ"],
        }
    }

    /// Whether the stored role of `parameter` names another lane.
    fn conflicts(self, parameter: &DesignParameter) -> bool {
        [Self::X, Self::Y, Self::Z, Self::Angle]
            .into_iter()
            .filter(|lane| *lane != self)
            .flat_map(Self::roles)
            .any(|role| has_role(parameter, role))
    }
}

/// The parameters of a joint feature that its own scope lists, each with the
/// index of its owner record.
struct Held<'a>(Vec<(u32, &'a DesignParameter)>);

impl<'a> Held<'a> {
    /// The one parameter of `quantity` for which `at` holds.
    fn one(
        &self,
        quantity: Quantity,
        at: impl Fn(u32, &DesignParameter) -> bool,
    ) -> Option<&'a DesignParameter> {
        let kind = Some(ValueKind::Quantity(quantity));
        let mut found = self
            .0
            .iter()
            .filter(|(owner, parameter)| parameter.kind == kind && at(*owner, parameter));
        let (_, parameter) = found.next()?;
        found.next().is_none().then_some(*parameter)
    }
}

/// Bind the literal dimensions of each motion joint of `features` to those of
/// `parameters`, the parameters of the design scope of `features`, that own
/// them. A joint with an additional owner that binds none of its limits is
/// charged.
pub(in crate::design_v11) fn bind(
    features: &mut [Feature],
    parameters: &[&DesignParameter],
    scopes: &[DesignParameterScope],
    places: &HashMap<String, OwnerPlace>,
    losses: &mut Vec<LossNote>,
) {
    let is_motion = |feature: &Feature| {
        matches!(
            &feature.definition.operation,
            FeatureOperation::Joint(joint) if matches!(joint.kind, JointKind::Motion { .. })
        )
    };
    if !features.iter().any(is_motion) {
        return;
    }
    let scopes = scopes
        .iter()
        .map(|scope| (scope.id.as_str(), scope))
        .collect::<HashMap<_, _>>();
    let mut owned = HashMap::<&FeatureId, Vec<&DesignParameter>>::new();
    for parameter in parameters {
        if let Some(ParameterOwner::Feature(feature)) = &parameter.owner {
            owned.entry(feature).or_default().push(parameter);
        }
    }
    let mut native = Vec::new();
    for feature in features {
        let FeatureOperation::Joint(joint) = &mut feature.definition.operation else {
            continue;
        };
        let JointKind::Motion {
            motion,
            offset,
            limits,
            ..
        } = &mut joint.kind
        else {
            continue;
        };
        let Some(scope) = feature
            .native_ref
            .as_ref()
            .and_then(|id| scopes.get(id.as_str()))
        else {
            continue;
        };
        let (Some(alignment), Some(stream)) = (
            scope.assembly_alignment(),
            crate::ids::native_stream(&scope.id),
        ) else {
            continue;
        };
        let held = Held(
            owned
                .get(&feature.id)
                .into_iter()
                .flatten()
                .filter_map(|parameter| {
                    let place = places.get(parameter.native_ref.as_ref()?.as_str())?;
                    (place.list.0 == stream && place.list.1 == scope.record_index)
                        .then_some((place.owner_index, *parameter))
                })
                .collect(),
        );
        bind_offset(offset, scope, alignment, &held);
        bind_limits(motion, limits, alignment, &held);
        let bound = bound_limits(limits);
        let binds = |owner: u32| {
            held.0
                .iter()
                .any(|(index, parameter)| *index == owner && bound.contains(&&parameter.id))
        };
        let unbound = alignment
            .additional_owner_run
            .iter()
            .flat_map(|run| &run.references)
            .any(|owner| !binds(owner.value));
        if unbound {
            native.push(feature.id.to_string());
        }
    }
    if !native.is_empty() {
        losses.push(F3dLossCode::AssemblyAdditionalOwnerMotionAssumed.note(format!(
            "{} Fusion joint feature(s) have an additional parameter owner that no limit or rest of the joint binds; the joint record supplies the motion, and the role of that owner is not read into it: {}",
            native.len(),
            native.join(", ")
        )));
    }
}

/// The parameters that the limits and the rests of `limits` bind.
fn bound_limits(limits: &[AxisLimits]) -> Vec<&ParameterId> {
    fn bound<'a, T>(
        limits: Option<&'a Bounds<T>>,
        rest: Option<&'a Dimension<T>>,
    ) -> impl Iterator<Item = &'a ParameterId> {
        limits
            .into_iter()
            .flat_map(|bounds| [bounds.min.as_ref(), bounds.max.as_ref()])
            .chain([rest])
            .flatten()
            .filter_map(|dimension| match dimension {
                Dimension::Parameter(id) => Some(id),
                Dimension::Literal(_) | Dimension::Negated(_) => None,
            })
    }
    limits
        .iter()
        .flat_map(|entry| match entry {
            AxisLimits::Rotation { limits, rest, .. } => {
                bound(limits.as_ref(), rest.as_ref()).collect::<Vec<_>>()
            }
            AxisLimits::Translation { limits, rest, .. } => {
                bound(limits.as_ref(), rest.as_ref()).collect()
            }
        })
        .collect()
}

/// Bind the offsets and the angle to the parameters of the alignment owners.
fn bind_offset(
    offset: &mut JointOffset,
    scope: &DesignParameterScope,
    alignment: &DesignAssemblyAlignment,
    held: &Held<'_>,
) {
    let lanes: &[Lane] = match alignment.owners.len() {
        4 if placement_ordered_as_built_scope(scope) => &[Lane::X, Lane::Y, Lane::Z, Lane::Angle],
        4 => &[Lane::Angle, Lane::X, Lane::Y, Lane::Z],
        2 => &[Lane::Angle, Lane::Z],
        _ => return,
    };
    for (lane, owner) in lanes.iter().zip(&alignment.owners) {
        let quantity = match lane {
            Lane::Angle => Quantity::ANGLE,
            Lane::X | Lane::Y | Lane::Z => Quantity::LENGTH,
        };
        let parameter = held
            .one(quantity, |index, _| index == owner.value)
            .filter(|parameter| !lane.conflicts(parameter));
        match lane {
            Lane::X => state(&mut offset.x, Length::get, parameter),
            Lane::Y => state(&mut offset.y, Length::get, parameter),
            Lane::Z => state(&mut offset.z, Length::get, parameter),
            Lane::Angle => state(&mut offset.angle, Angle::get, parameter),
        }
    }
}

/// Bind the limits and the rest of the one rotation and of the one translation
/// of `motion`. The roles of the parameters name no axis, so two rotations or
/// two translations keep their literals.
fn bind_limits(
    motion: &JointMotion,
    limits: &mut [AxisLimits],
    alignment: &DesignAssemblyAlignment,
    held: &Held<'_>,
) {
    let (rotation, translation): (Option<FrameAxis>, Option<FrameAxis>) = match motion {
        JointMotion::Revolute { axis } | JointMotion::Planar { axis } => (Some(*axis), None),
        JointMotion::Slider { axis } => (None, Some(*axis)),
        JointMotion::Cylindrical { axis } => (Some(*axis), Some(*axis)),
        JointMotion::PinSlot { axis, slide } => (Some(*axis), Some(*slide)),
        JointMotion::Rigid | JointMotion::Ball | JointMotion::Native(_) => (None, None),
    };
    let listed = |kind: DesignAssemblyLimitKind| {
        alignment
            .limits()
            .filter(|limits| limits.kind == kind)
            .map(|limits| limits.owner_record_indices)
    };
    let find = |quantity: Quantity, role: &str, record: Option<u32>| {
        held.one(quantity, |owner, parameter| match record {
            Some(record) => owner == record,
            None => {
                has_role(parameter, role)
                    && !alignment.owners.iter().any(|lane| lane.value == owner)
            }
        })
    };
    for entry in limits {
        match entry {
            AxisLimits::Rotation { axis, limits, rest } if rotation == Some(*axis) => {
                let records = listed(DesignAssemblyLimitKind::Angular);
                let find = |role, bound: Option<usize>| {
                    let record = bound.and_then(|bound| Some(records?[bound]));
                    find(Quantity::ANGLE, role, record)
                };
                if let Some(Bounds { min, max }) = limits {
                    state(min, Angle::get, find("RotateMinimum", Some(0)));
                    state(max, Angle::get, find("RotateMaximum", Some(1)));
                }
                state(rest, Angle::get, find("RotateRest", None));
            }
            AxisLimits::Translation { axis, limits, rest } if translation == Some(*axis) => {
                let records = listed(DesignAssemblyLimitKind::Linear);
                let find = |role, bound: Option<usize>| {
                    let record = bound.and_then(|bound| Some(records?[bound]));
                    find(Quantity::LENGTH, role, record)
                };
                if let Some(Bounds { min, max }) = limits {
                    state(min, Length::get, find("SlideMinimum", Some(0)));
                    state(max, Length::get, find("SlideMaximum", Some(1)));
                }
                state(rest, Length::get, find("SlideRest", None));
            }
            AxisLimits::Rotation { .. } | AxisLimits::Translation { .. } => {}
        }
    }
}

/// Bind a literal `dimension` to `parameter` where the parameter holds its
/// value.
fn state<T: Copy>(
    dimension: &mut Option<Dimension<T>>,
    value: impl Fn(T) -> f64,
    parameter: Option<&DesignParameter>,
) {
    if let Some(Dimension::Literal(literal)) = dimension {
        let literal = *literal;
        *dimension = Some(same_sign(parameter, literal, value(literal)));
    }
}
