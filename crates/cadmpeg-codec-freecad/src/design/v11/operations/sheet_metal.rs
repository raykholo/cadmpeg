// SPDX-License-Identifier: Apache-2.0
//! Sheet-metal walls, corner reliefs, and flat patterns stated from the records
//! their properties stored.

use std::collections::BTreeMap;

use cadmpeg_ir::design::ops::sheet_metal::{
    BendSpec, CornerRelief, Flange, FlangeHeight, FlangeWidth, RadiusSide, Relief, ReliefShape,
    SheetMetal, SheetMetalKind,
};

use crate::design::bend_wall::{ReadWall, ReliefLabel};
use crate::design::corner_relief::{ReadCut, ReliefForm};
use crate::design::unfold::ReadFlat;

use super::{Dimension, FeatureOperation, LossNote, NativeOption, NativeOptions, Stating};

/// The flange of `read`, and whether a stored operand is not in it.
pub(super) fn wall(
    read: &ReadWall,
    stating: &Stating<'_>,
    losses: &mut Vec<LossNote>,
) -> (FeatureOperation, bool) {
    let mut dropped = Vec::new();
    let mut native_options = NativeOptions::new();
    if let Some(k_factor) = read.k_factor {
        native_options.insert(
            cadmpeg_ir::codec_name!("fcstd:kfactor"),
            NativeOption::Real(stating.dimension("kfactor", k_factor, k_factor.get())),
        );
        dropped.push("K-factor");
    }
    if let Some(corner) = read.corner {
        native_options.insert(
            cadmpeg_ir::codec_name!("fcstd:AutoMiter"),
            NativeOption::Bool(Dimension::Literal(true)),
        );
        for (name, value) in [
            (cadmpeg_ir::codec_name!("fcstd:minGap"), corner.min_gap),
            (
                cadmpeg_ir::codec_name!("fcstd:maxExtendDist"),
                corner.max_extend,
            ),
        ] {
            native_options.insert(
                name,
                NativeOption::Length(Dimension::Literal(
                    cadmpeg_ir::scalar::Length::from_assigned_real(value),
                )),
            );
        }
        dropped.push("automatic miter of the walls at a common corner");
    }
    if read.relief.is_none() {
        dropped.push("bend relief");
    }
    stating.note(&dropped, losses);

    let gap1 = stating.dimension("gap1", read.gaps.gap1, read.gaps.gap1.get());
    let gap2 = stating.dimension("gap2", read.gaps.gap2, read.gaps.gap2.get());
    let width = if read.gaps.is_zero() {
        FlangeWidth::Full
    } else if read.gaps.swapped {
        FlangeWidth::FromEnds {
            first: Some(gap2),
            second: Some(gap1),
        }
    } else {
        FlangeWidth::FromEnds {
            first: Some(gap1),
            second: Some(gap2),
        }
    };
    let relief = read.relief.map(|relief| Relief {
        shape: Some(ReliefShape::Native(match relief.shape {
            ReliefLabel::Rectangle => cadmpeg_core::nonblank_literal!("fcstd:Rectangle"),
            ReliefLabel::Round => cadmpeg_core::nonblank_literal!("fcstd:Round"),
        })),
        width: Some(stating.dimension("reliefw", relief.width, relief.width.get())),
        width_ratio: None,
        depth: Some(stating.dimension("reliefd", relief.depth, relief.depth.get())),
    });
    let flange = Flange {
        edges: stating.ordered_selection(&read.edges),
        height: Some(FlangeHeight::Distance(stating.dimension(
            "length",
            read.length,
            read.length.get(),
        ))),
        angle: Some(stating.dimension("angle", read.angle, read.angle.get())),
        width: Some(width),
        bend: BendSpec {
            radius: Some(stating.dimension("radius", read.radius.into(), read.radius.get())),
            radius_side: Some(RadiusSide::Inside),
            relief,
        },
        rule: None,
        height_datum: Some(read.datum),
        position: Some(read.position),
        outline: None,
    };
    let operation = FeatureOperation::SheetMetal(Box::new(SheetMetal {
        kind: SheetMetalKind::Flange(flange),
        native_options,
        source_settings: BTreeMap::new(),
    }));
    (operation, false)
}

/// The corner relief of `read`, and whether a stored operand is not in it.
pub(super) fn corner_relief(
    read: &ReadCut,
    stating: &Stating<'_>,
    losses: &mut Vec<LossNote>,
) -> (FeatureOperation, bool) {
    let mut dropped = vec!["K-factor"];
    if stating.is_driven("Size") {
        dropped.push("expression of the relief size");
    }
    stating.note(&dropped, losses);
    let measure = Some(Dimension::Literal(read.measure));
    let operation = FeatureOperation::SheetMetal(Box::new(SheetMetal {
        kind: SheetMetalKind::CornerRelief {
            corners: vec![read
                .edges
                .each_ref()
                .map(|edge| stating.ordered_selection(edge))],
            relief: match read.form {
                ReliefForm::Round => CornerRelief::Round { diameter: measure },
                ReliefForm::Square => CornerRelief::Square { width: measure },
            },
        },
        native_options: NativeOptions::from([
            (
                cadmpeg_ir::codec_name!("fcstd:kfactor"),
                NativeOption::Real(stating.dimension(
                    "kfactor",
                    read.k_factor,
                    read.k_factor.get(),
                )),
            ),
            (
                cadmpeg_ir::codec_name!("fcstd:Size"),
                NativeOption::Length(stating.dimension("Size", read.size.into(), read.size.get())),
            ),
        ]),
        source_settings: BTreeMap::new(),
    }));
    (operation, false)
}

/// The flat pattern of `read`, and whether a stored operand is not in it.
pub(super) fn flat_pattern(
    read: &ReadFlat,
    stating: &Stating<'_>,
    losses: &mut Vec<LossNote>,
) -> (FeatureOperation, bool) {
    let mut dropped = vec!["K-factor"];
    if read.sketches {
        dropped.push("sketch of the flat pattern");
    }
    stating.note(&dropped, losses);
    let operation = FeatureOperation::SheetMetal(Box::new(SheetMetal {
        kind: SheetMetalKind::FlatPattern {
            fixed: Some(stating.ordered_selection(&read.face)),
        },
        native_options: NativeOptions::from([(
            cadmpeg_ir::codec_name!("fcstd:KFactor"),
            NativeOption::Real(stating.dimension("KFactor", read.k_factor, read.k_factor.get())),
        )]),
        source_settings: BTreeMap::new(),
    }));
    (operation, false)
}
