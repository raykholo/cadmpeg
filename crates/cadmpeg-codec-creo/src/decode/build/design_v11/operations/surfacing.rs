// SPDX-License-Identifier: Apache-2.0
//! Fills.

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::surface::{Patch, PatchBounds};
use cadmpeg_ir::design::options::{NativeOptions, SheetOutput};

use crate::decode::operation::Profile;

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

/// Project the flange's read dimensions with an unread attachment.
pub(super) fn flange(
    angle: Option<cadmpeg_ir::scalar::Angle>,
    height: Option<(
        cadmpeg_ir::scalar::PositiveLength,
        cadmpeg_ir::design::ops::sheet_metal::HeightDatum,
    )>,
    radius: Option<cadmpeg_ir::scalar::PositiveLength>,
    native_options: NativeOptions,
) -> Projected {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::ops::sheet_metal::{
        BendSpec, Flange, FlangeHeight, RadiusSide, SheetMetal, SheetMetalKind,
    };
    let radius = radius.map(|value| Dimension::Literal(value.into()));
    Projected {
        operation: FeatureOperation::SheetMetal(Box::new(SheetMetal {
            kind: SheetMetalKind::Flange(Flange {
                edges: selections::unread(),
                height: height.map(|(value, _)| FlangeHeight::Distance(Dimension::Literal(value))),
                angle: angle.map(Dimension::Literal),
                width: None,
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
    }
}
