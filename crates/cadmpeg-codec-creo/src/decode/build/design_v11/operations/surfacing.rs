// SPDX-License-Identifier: Apache-2.0
//! Fills.

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::surface::{Patch, PatchBounds};
use cadmpeg_ir::design::options::{NativeOptions, SheetOutput};

use crate::decode::operation::{FlangeCorner, FlangeCornerRelief, FlangeSpan, Profile};

use super::{selections, Projected, Stated};

pub(super) fn fill(
    holder: &FeatureId,
    stated: &Stated<'_>,
    native_options: NativeOptions,
) -> Projected {
    Projected::whole(FeatureOperation::Patch(Box::new(Patch {
        bounds: PatchBounds::Profile(selections::profile(&Profile::Unread, holder, stated)),
        passing: None,
        planar: None,
        simplified: None,
        output: SheetOutput {
            solid: None,
            boolean: None,
        },
        native_options,
        source_settings: NativeOptions::new(),
    })))
}

/// Project the flat-wall profile, thickness and side; retain the signed source
/// value of the thickness.
pub(super) fn wall(
    profile: &Profile,
    thickness: Option<cadmpeg_ir::scalar::NonZeroLength>,
    side: Option<cadmpeg_ir::design::ops::sheet_metal::NormalSide>,
    holder: &FeatureId,
    stated: &Stated<'_>,
    mut native_options: NativeOptions,
) -> Result<Projected, cadmpeg_core::CodecError> {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::ops::sheet_metal::{SheetMetal, SheetMetalKind};
    use cadmpeg_ir::design::options::NativeOption;
    use cadmpeg_ir::scalar::PositiveLength;
    if let Some(signed) = thickness.and_then(|value| cadmpeg_ir::scalar::Length::new(value.get())) {
        native_options.insert(
            super::options::key("signed_thickness")?,
            NativeOption::Length(Dimension::Literal(signed)),
        );
    }
    Ok(Projected {
        operation: FeatureOperation::SheetMetal(Box::new(SheetMetal {
            kind: SheetMetalKind::Wall {
                profile: selections::profile(profile, holder, stated),
                thickness: thickness
                    .and_then(|value| PositiveLength::new(value.get().abs()))
                    .map(Dimension::Literal),
                side,
                rule: None,
            },
            native_options,
            source_settings: NativeOptions::new(),
        })),
        partial: true,
    })
}

/// Project the flange's read dimensions with an unread attachment. The native
/// options retain the direction in which the set-backs are ordered and the
/// corner sizes, which the operation has no field for.
pub(super) fn flange(
    angle: Option<cadmpeg_ir::scalar::Angle>,
    height: Option<(
        cadmpeg_ir::scalar::PositiveLength,
        cadmpeg_ir::design::ops::sheet_metal::HeightDatum,
    )>,
    radius: Option<cadmpeg_ir::scalar::PositiveLength>,
    width: Option<FlangeSpan>,
    corner: Option<FlangeCorner>,
    mut native_options: NativeOptions,
) -> Result<Projected, cadmpeg_core::CodecError> {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::ops::sheet_metal::{
        BendSpec, Flange, FlangeHeight, FlangeWidth, RadiusSide, SheetMetal, SheetMetalKind,
    };
    use cadmpeg_ir::design::options::NativeOption;
    if let Some(FlangeSpan::Setbacks { direction, .. }) = width {
        native_options.insert(
            super::options::key("setback_direction")?,
            NativeOption::Vector(direction.into()),
        );
    }
    if let Some(FlangeCorner { gap, relief }) = corner {
        let relief = relief.map(|relief| match relief {
            FlangeCornerRelief::Round { diameter } => ("corner_relief_diameter", diameter),
            FlangeCornerRelief::Square { width } => ("corner_relief_width", width),
        });
        for (name, size) in std::iter::once(("corner_gap", gap)).chain(relief) {
            native_options.insert(
                super::options::key(name)?,
                NativeOption::Length(Dimension::Literal(size.into())),
            );
        }
    }
    let radius = radius.map(|value| Dimension::Literal(value.into()));
    Ok(Projected {
        operation: FeatureOperation::SheetMetal(Box::new(SheetMetal {
            kind: SheetMetalKind::Flange(Flange {
                edges: selections::unread(),
                height: height.map(|(value, _)| FlangeHeight::Distance(Dimension::Literal(value))),
                angle: angle.map(Dimension::Literal),
                width: width.map(|width| match width {
                    FlangeSpan::Full => FlangeWidth::Full,
                    FlangeSpan::Setbacks { first, second, .. } => FlangeWidth::FromEnds {
                        first: Some(Dimension::Literal(first)),
                        second: Some(Dimension::Literal(second)),
                    },
                }),
                bend: BendSpec {
                    radius_side: radius.is_some().then_some(RadiusSide::Inside),
                    radius,
                    relief: None,
                },
                rule: None,
                height_datum: height.map(|(_, datum)| datum),
                position: None,
                outline: None,
            }),
            native_options,
            source_settings: NativeOptions::new(),
        })),
        partial: true,
    })
}
