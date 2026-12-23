// SPDX-License-Identifier: Apache-2.0
//! Curve features.

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{ConstructionInput, FrameValue, InputReference};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, OperationFamily};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::RadialDimension;
use cadmpeg_ir::design::ops::surface::{
    CurveDefinition, CurveFeature, EquationCoordinates, SplineCurve, SplinePoint,
};
use cadmpeg_ir::design::ops::swept::{Helix, HelixLaw, HelixShape, HelixStart};
use cadmpeg_ir::design::options::{Hand, NativeOptions};
use cadmpeg_ir::design::selection::{DatumPart, PickTarget};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{Angle, PositiveLength};
use cadmpeg_ir::units::UnitVector3;

use crate::decode::operation::{self, CoordinateFrame, DatumCurvePoint, HelixAxis};

use super::{selections, unresolved, Projected, Stated};

fn curve(definition: CurveDefinition, native_options: NativeOptions) -> FeatureOperation {
    FeatureOperation::Curve(Box::new(CurveFeature {
        definition,
        native_options,
        source_settings: NativeOptions::new(),
    }))
}

pub(super) fn intersection(options: NativeOptions) -> Projected {
    Projected::whole(curve(
        CurveDefinition::Intersection {
            first: selections::unread(),
            second: selections::unread(),
        },
        options,
    ))
}

/// A spline through the stored points of a datum curve. A point that the
/// curve's reference list takes from an earlier datum point feature picks it.
/// The stored end derivatives have no stored constraint, so no tangent is
/// stated.
pub(super) fn through_points(
    points: &[DatumCurvePoint],
    holder: &FeatureId,
    stated: &Stated<'_>,
    options: NativeOptions,
) -> Projected {
    let points = points
        .iter()
        .map(|point| {
            let picks = point
                .datum
                .as_ref()
                .filter(|(feature, _)| stated.names.precedes(feature, holder))
                .and_then(|(feature, index)| {
                    selections::named(vec![selections::picked(PickTarget::Datum {
                        feature: feature.clone(),
                        part: Some(DatumPart::Point(*index)),
                    })])
                });
            let resolved = Some(point.position);
            SplinePoint {
                point: match picks {
                    Some(picks) => cadmpeg_ir::design::construction::Construction::new(
                        vec![ConstructionInput {
                            role: None,
                            reference: Some(InputReference::Picks(picks)),
                            value: None,
                            reversed: None,
                        }],
                        resolved,
                    ),
                    None => selections::unread_construction(resolved),
                },
                tangent: None,
                tension: None,
            }
        })
        .collect();
    Projected::whole(curve(
        CurveDefinition::Spline(SplineCurve {
            points,
            closed: None,
            support: None,
        }),
        options,
    ))
}

/// A curve from an equation. The kind of its coordinates is not read; the
/// record of its relation stands for them.
pub(super) fn equation(
    frame: Option<&CoordinateFrame>,
    relation: Option<&str>,
    options: NativeOptions,
) -> Projected {
    match relation.and_then(NonBlankString::new) {
        Some(relation) => Projected::whole(curve(
            CurveDefinition::Equation {
                frame: selections::unread_construction(frame.map(CoordinateFrame::value)),
                coordinates: EquationCoordinates::Native(relation),
            },
            options,
        )),
        None => unresolved(OperationFamily::Curve, options),
    }
}

/// The frame whose z axis is the direction in which a helix advances and from
/// whose x axis its start angle is measured.
fn frame(axis: &HelixAxis) -> Option<FrameValue> {
    let HelixAxis::Placed {
        origin,
        direction,
        reference,
        pitch,
        ..
    } = axis
    else {
        return None;
    };
    let sense = if pitch.get() < 0.0 { -1.0 } else { 1.0 };
    let z_axis = UnitVector3::normalized(Vector3::from(*direction).scale(sense))?;
    let x_axis = UnitVector3::normalized(Vector3::from(*reference))?;
    let y_axis = UnitVector3::normalized(Vector3::from(z_axis).cross(Vector3::from(x_axis)))?;
    Some(FrameValue {
        origin: *origin,
        x_axis,
        y_axis,
        z_axis,
    })
}

/// A helix a relation states by its rise and its turns over one unit of the
/// relation's parameter.
pub(super) fn helix(value: &operation::Helix, options: NativeOptions) -> Projected {
    let (radius, rise) = match &value.axis {
        HelixAxis::Placed { radius, pitch, .. } => (*radius, pitch.get() * value.revolutions.get()),
        HelixAxis::Native { radius, rise, .. } => (*radius, rise.get()),
    };
    let falls = rise < 0.0;
    let height = PositiveLength::new(rise.abs());
    let angle = if falls {
        Angle::new(-value.start_angle.get())
    } else {
        Some(value.start_angle)
    };
    let hand = if value.clockwise == falls {
        Hand::Right
    } else {
        Hand::Left
    };
    let helix = Helix {
        placement: selections::unread_construction(frame(&value.axis)),
        start: Some(HelixStart::Radius {
            radius: Some(RadialDimension::Radius(Dimension::Literal(radius))),
            angle: angle.map(Dimension::Literal),
        }),
        shape: HelixShape::Helix {
            law: Some(HelixLaw::HeightTurns {
                height: height.map(Dimension::Literal),
                turns: Some(Dimension::Literal(value.revolutions)),
            }),
            taper: None,
        },
        hand: Some(Dimension::Literal(hand)),
    };
    Projected {
        operation: curve(CurveDefinition::Helix(helix), options),
        partial: height.is_none() || angle.is_none(),
    }
}
