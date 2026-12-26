// SPDX-License-Identifier: Apache-2.0
//! Extrudes, revolves, path sweeps, and blends.
//!
//! A resolved travel is stated against the sketch's frame where possible,
//! and as a model-space vector when that frame is unread.

use cadmpeg_ir::design::construction::AxisValue;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::{
    Extrude, ExtrudeDirection, ExtrudeOrigin, Loft, LoftShape, Revolve, Section, SectionForm,
    SpineLimits, Sweep, SweepControls, SweepSection,
};
use cadmpeg_ir::design::options::{
    BodyForm, Boolean, BooleanOp, NativeOptions, SolidOutput, SymmetricMeasure, Targets,
};
use cadmpeg_ir::design::selection::{Anchor, OrderedSelection, PickTarget, Picked};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{Angle, Length, NonZeroLength};
use cadmpeg_ir::units::UnitVector3;

use crate::decode::operation::{self, Effect, ExtrudeExtent, Travel};

use super::{selections, Projected, Stated};

const PARALLEL: f64 = 1e-9;

fn output(effect: Effect, solid: Option<bool>) -> SolidOutput {
    let apply = |op| Boolean::Apply {
        op,
        targets: Some(Targets::unread(Anchor::Input)),
    };
    SolidOutput {
        body: solid.map(|solid| {
            if solid {
                BodyForm::Solid
            } else {
                BodyForm::Sheet
            }
        }),
        boolean: match effect {
            Effect::NewBody => Some(Boolean::NewBody),
            Effect::Join => Some(apply(BooleanOp::Join)),
            Effect::Cut => Some(apply(BooleanOp::Cut)),
            Effect::Unread => None,
        },
    }
}

pub(super) fn amount(value: NonZeroLength) -> Option<Dimension<Length>> {
    Length::new(value.get()).map(Dimension::Literal)
}

fn span(value: ExtrudeExtent) -> Option<Span<Length>> {
    Some(match value {
        ExtrudeExtent::OneSided(length) => Span::one_side(Limit::Amount(amount(length)?)),
        ExtrudeExtent::TwoSided { first, second } => Span::between(
            Limit::Amount(amount(second)?),
            Limit::Amount(amount(first)?),
        ),
        ExtrudeExtent::Symmetric(total) => Span::symmetric(amount(total)?, SymmetricMeasure::Total),
    })
}

fn direction(value: Travel, holder: &FeatureId, stated: &Stated<'_>) -> Option<ExtrudeDirection> {
    let Travel::Vector(vector) = value else {
        return None;
    };
    let travel = UnitVector3::normalized_nonzero(vector.into())?;
    match stated.profile_frame(holder) {
        Some(frame) => {
            let cosine = Vector3::from(travel).dot(Vector3::from(frame.z_axis));
            ((cosine.abs() - 1.0).abs() <= PARALLEL).then_some(ExtrudeDirection::ProfileNormal {
                reversed: Some(Dimension::Literal(cosine < 0.0)),
            })
        }
        None => Some(ExtrudeDirection::Along {
            direction: Box::new(selections::unread_construction(Some(travel))),
            lengths_along_normal: None,
        }),
    }
}

pub(super) fn extrude(
    value: &operation::Extrude,
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    let direction = direction(value.travel, holder, stated);
    let span = value.extent.and_then(span);
    let origin = value
        .measured_from_section
        .then_some(ExtrudeOrigin::ProfilePlane);
    let output = output(value.effect, value.solid);
    Projected {
        partial: direction.is_none()
            || span.is_none()
            || origin.is_none()
            || output.body.is_none()
            || output.boolean.is_none(),
        operation: FeatureOperation::Extrude(Box::new(Extrude {
            profile: selections::profile(&value.profile, holder, stated),
            loops: None,
            direction,
            origin,
            span,
            draft: None,
            fit: None,
            outside: None,
            sheet_cut: None,
            output,
            native_options,
            source_settings: NativeOptions::new(),
        })),
    }
}

pub(super) fn revolve(
    value: &operation::Revolve,
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    let axis = value.axis.and_then(|axis| {
        Some(selections::unread_construction(Some(AxisValue {
            origin: axis.origin,
            direction: UnitVector3::normalized_nonzero(axis.direction.into())?,
        })))
    });
    let span = value.angle.and_then(|angle| {
        Some(Span::one_side(Limit::Amount(Dimension::Literal(
            Angle::new(angle.get())?,
        ))))
    });
    let output = output(value.effect, value.solid);
    Projected {
        partial: axis.is_none()
            || span.is_none()
            || output.body.is_none()
            || output.boolean.is_none(),
        operation: FeatureOperation::Revolve(Box::new(Revolve {
            profile: selections::profile(&value.profile, holder, stated),
            loops: None,
            axis,
            span,
            fit: None,
            output,
            native_options,
            source_settings: NativeOptions::new(),
        })),
    }
}

/// The picks of a path that the holder's own section or an earlier feature
/// draws.
fn path(
    value: &operation::SweepPath,
    holder: &FeatureId,
    stated: &Stated<'_>,
) -> Option<OrderedSelection> {
    let owner = stated.owners.owner(&value.sketch)?;
    if owner != holder && !stated.names.precedes(owner, holder) {
        return None;
    }
    selections::named(match &value.curves {
        Some(curves) => curves
            .iter()
            .map(|curve| Picked::new(PickTarget::SketchEntity(curve.clone())))
            .collect(),
        None => vec![Picked::new(PickTarget::Sketch(value.sketch.clone()))],
    })
}

pub(super) fn sweep(
    value: &operation::Sweep,
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    Projected {
        partial: true,
        operation: FeatureOperation::Sweep(Box::new(Sweep {
            section: SweepSection::Profile(selections::profile(&value.profile, holder, stated)),
            path: value
                .path
                .as_ref()
                .and_then(|value| path(value, holder, stated))
                .unwrap_or_else(selections::unread),
            controls: SweepControls {
                orientation: None,
                twist: None,
                scaling: None,
            },
            guides: Vec::new(),
            extent: None,
            placement: None,
            limits: SpineLimits {
                start: None,
                end: None,
            },
            transition: None,
            output: output(value.effect, value.solid),
            native_options,
            source_settings: NativeOptions::new(),
        })),
    }
}

pub(super) fn blend(
    value: &operation::Blend,
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    let sections = value
        .sections
        .iter()
        .map(|sketch| {
            let picks = (stated.owners.owner(sketch) == Some(holder))
                .then(|| vec![Picked::new(PickTarget::Sketch(sketch.clone()))])
                .and_then(selections::named);
            Section {
                form: SectionForm::Profile(picks.unwrap_or_else(selections::unread)),
                flip: None,
                seam: None,
                condition: None,
                trim_support: None,
                spine_point: None,
            }
        })
        .collect();
    Projected {
        partial: true,
        operation: FeatureOperation::Loft(Box::new(Loft {
            start: None,
            sections,
            end: None,
            cross: Vec::new(),
            spine: None,
            guides: Vec::new(),
            correspondence: None,
            shape: LoftShape {
                style: None,
                max_degree: None,
                rebuild: None,
                ruled: None,
                closed: None,
                relimit: None,
                merge_tangent_faces: None,
                smoothing: None,
                section_law: None,
            },
            output: output(value.effect, value.solid),
            native_options,
            source_settings: NativeOptions::new(),
        })),
    }
}
