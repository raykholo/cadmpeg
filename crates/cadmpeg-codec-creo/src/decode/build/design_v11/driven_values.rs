// SPDX-License-Identifier: Apache-2.0
//! Feature values that follow the parameter of their model dimension.
//!
//! A relation states a parameter `d<id>` for the `dim_array` element `<id>`.
//! The element's `feat_id` and `dim_type` say which value of which feature it
//! stores. Where they name one element, the feature's value binds that
//! parameter in place of its number. The two elements of a chamfer state its
//! two values in element order. The stored values only refute the join.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::ops::dressup::{ChamferSize, FilletSet, FilletSize};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::options::Thickness;
use cadmpeg_ir::design::parameter::ParameterValue;
use cadmpeg_ir::document::CadIr;

use crate::container::ContainerScan;
use crate::feature::dimensions::{
    ANGULAR_DIMENSION_TYPE, CHAMFER_DISTANCE_DIMENSION_KIND, ROUND_DIMENSION_KIND,
    SHELL_WALL_DIMENSION_KIND,
};

/// Relative agreement a feature's number needs with its parameter's value.
const VALUE_AGREEMENT: f64 = 1e-9;

/// Binds each round radius, chamfer distance or angle, shell thickness and
/// revolve angle to the parameter of the one `dim_array` element that states
/// it, and returns the features with such a value.
pub(super) fn apply(scan: &ContainerScan, ir: &mut CadIr) -> Vec<FeatureId> {
    let mut bound = Vec::new();
    let Some(relations) = &scan.features.relations else {
        return bound;
    };
    let elements = &relations.model_dimensions;
    let design = &mut ir.design;
    for (slot, element) in elements {
        let Some(number) = element.feature_id else {
            continue;
        };
        // `relations` gives the parameter of a `dim_array` element this identity.
        let Ok(id) = ParameterId::try_from(format!("creo:relsym:dimension#{slot}")) else {
            continue;
        };
        let Some(ParameterValue::Number(value)) = design
            .parameters
            .iter()
            .find(|parameter| parameter.id == id)
            .and_then(|parameter| parameter.value.as_ref())
        else {
            continue;
        };
        let value = value.get();
        let owner = format!("creo:model:feature#{number}");
        let Some(feature) = design
            .features
            .iter_mut()
            .find(|feature| feature.id.as_str() == owner)
        else {
            continue;
        };
        let owned = || {
            elements
                .iter()
                .filter(move |(_, other)| other.feature_id == Some(number))
        };
        // The one element of its type among the feature's elements.
        let only_of_type = |kind: u32| {
            element.dim_type == kind
                && owned().filter(|(_, other)| other.dim_type == kind).count() == 1
        };
        // The only element of the feature.
        let only = |kind: u32| element.dim_type == kind && owned().count() == 1;
        let mut bound_here = false;
        match &mut feature.definition.operation {
            FeatureOperation::Fillet(fillet) if only_of_type(ROUND_DIMENSION_KIND) => {
                if let [FilletSet::Edges { section, .. }] = fillet.sets.as_mut_slice() {
                    if let Some(FilletSize::Radius(radius)) = &mut section.size {
                        bound_here |= follow(radius, |radius| radius.get(), value, id);
                    }
                }
            }
            FeatureOperation::Chamfer(chamfer) if only(CHAMFER_DISTANCE_DIMENSION_KIND) => {
                if let [set] = chamfer.sets.as_mut_slice() {
                    if let Some(ChamferSize::Distance(distance)) = &mut set.size {
                        bound_here |= follow(distance, |distance| distance.get(), value, id);
                    }
                }
            }
            // The two elements of a pair state its values in element order.
            FeatureOperation::Chamfer(chamfer) if owned().count() == 2 => {
                let leads = owned().next().is_some_and(|(other, _)| other == slot);
                let [set] = chamfer.sets.as_mut_slice() else {
                    continue;
                };
                match (&mut set.size, element.dim_type, leads) {
                    (
                        Some(
                            ChamferSize::Distances {
                                first: Some(length),
                                ..
                            }
                            | ChamferSize::DistanceAngle {
                                distance: Some(length),
                                ..
                            },
                        ),
                        CHAMFER_DISTANCE_DIMENSION_KIND,
                        true,
                    )
                    | (
                        Some(ChamferSize::Distances {
                            second: Some(length),
                            ..
                        }),
                        CHAMFER_DISTANCE_DIMENSION_KIND,
                        false,
                    ) => bound_here |= follow(length, |length| length.get(), value, id),
                    (
                        Some(ChamferSize::DistanceAngle {
                            angle: Some(angle), ..
                        }),
                        ANGULAR_DIMENSION_TYPE,
                        false,
                    ) => bound_here |= follow(angle, |angle| angle.get(), value, id),
                    _ => {}
                }
            }
            FeatureOperation::Shell(shell) if only(SHELL_WALL_DIMENSION_KIND) => {
                if let Some(Thickness::OneSide {
                    value: Some(thickness),
                    ..
                }) = &mut shell.thickness
                {
                    bound_here |= follow(thickness, |thickness| thickness.get(), value, id);
                }
            }
            // The angle is this element only where the feature's rows select
            // the angle mode.
            FeatureOperation::Revolve(revolve)
                if only_of_type(ANGULAR_DIMENSION_TYPE) && selects_angle(scan, number) =>
            {
                if let Some(Span::Between { end, .. }) = &mut revolve.span {
                    if let Limit::Amount(angle) = end.as_mut() {
                        bound_here |= follow(angle, |angle| angle.get(), value, id);
                    }
                }
            }
            _ => {}
        }
        if bound_here && !bound.contains(&feature.id) {
            bound.push(feature.id.clone());
        }
    }
    bound
}

fn selects_angle(scan: &ContainerScan, feature_id: u32) -> bool {
    scan.features
        .revolution_extents
        .iter()
        .any(|extent| extent.feature_id == feature_id)
        || crate::feature::rows::partial_revolution_degrees(
            &scan.features.rows,
            &scan.features.dimensions,
            feature_id,
        )
        .is_some()
}

/// Replaces a number that equals the parameter's value with the parameter.
fn follow<T>(
    dimension: &mut Dimension<T>,
    number: impl Fn(&T) -> f64,
    value: f64,
    id: ParameterId,
) -> bool {
    let Dimension::Literal(literal) = dimension else {
        return false;
    };
    let literal = number(literal);
    let agrees = (literal - value).abs() <= VALUE_AGREEMENT * literal.abs().max(value.abs());
    if agrees {
        *dimension = Dimension::Parameter(id);
    }
    agrees
}

#[cfg(test)]
mod tests;
