// SPDX-License-Identifier: Apache-2.0
//! Lofted flanges (`docs/formats/solidedge.md` §15.9): a
//! `JMLoftedFlangeAssocFunc` feature states a loft of a thin wall between its
//! two open section profiles.
//!
//! A feature without two stated sections or a positive thickness stays
//! unresolved and adds `sheet-metal.lofted-flange-unread`. Stored lengths are
//! metres; the design states millimetres.

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::ops::swept::{Loft, LoftShape, Section, SectionForm};
use cadmpeg_ir::design::options::{
    BodyForm, CornerRound, NativeOption, NativeOptions, SolidOutput, Thickness, ThinWall, WallSide,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use super::{code_of, features_of, millimetres, option_key, positive};
use crate::extents::{double_slot, output, profile_selection};
use crate::features::{feature_id, Listed};
use crate::layout::lofted_flange_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{
    loft_section_words, profile_frame, profile_side_curves, stated_sketch, LOFTED_FLANGE_FUNCTION,
};

/// The thickness side codes (§15.9).
const SIDE_LEFT: i64 = 1;
const SIDE_RIGHT: i64 = 2;
/// Consecutive section lines meet within this distance, in millimetres.
const EPS_ENDPOINT: f64 = 1e-6;

/// The normal of a section and the vector from its first to its last point.
struct Run {
    normal: Vector3,
    chord: Vector3,
}

/// The run of section `profile`: an open chain of lines, each of which starts
/// where the line before it ends.
fn run(cluster: &Cluster<'_>, types: &TypeTable, profile: u32) -> Result<Run, String> {
    let (curves, unread) = profile_side_curves(cluster, types, profile)?;
    let frame = profile_frame(cluster, types, profile).ok_or("a section has no frame")?;
    if unread {
        return Err("a member of a section does not read".to_owned());
    }
    let mut chain: Option<[(f64, f64); 2]> = None;
    for (_, curve) in &curves {
        let PlanarCurve::Line { start, end } = curve else {
            return Err("a section holds a member that is not a line".to_owned());
        };
        let (start, end) = (start.get(), end.get());
        let first = match chain {
            None => (start.u, start.v),
            Some([first, last]) => {
                if (start.u - last.0).hypot(start.v - last.1) > EPS_ENDPOINT {
                    return Err("the lines of a section are not stored head to tail".to_owned());
                }
                first
            }
        };
        chain = Some([first, (end.u, end.v)]);
    }
    let [first, last] = chain.ok_or("a section has no line")?;
    let (u, v) = (last.0 - first.0, last.1 - first.1);
    if u.hypot(v) <= EPS_ENDPOINT {
        return Err("a section is closed".to_owned());
    }
    Ok(Run {
        normal: Vector3::from(frame.z_axis),
        chord: Vector3::from(frame.x_axis).scale(u) + Vector3::from(frame.y_axis).scale(v),
    })
}

/// Whether left and right name one side of the wall in both sections. The
/// error is the reason they do not.
fn one_sided(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    first: u32,
    second: u32,
) -> Result<(), String> {
    let (first, second) = (run(cluster, types, first)?, run(cluster, types, second)?);
    if first.normal.dot(second.normal) <= 0.0 || first.chord.dot(second.chord) <= 0.0 {
        return Err("the sections do not run in one direction".to_owned());
    }
    Ok(())
}

fn section(ir: &CadIr, owner: &FeatureId, profile: u32) -> Result<Section, String> {
    let sketch = stated_sketch(ir, owner, profile, "section")?;
    Ok(Section {
        form: SectionForm::Profile(profile_selection(&sketch)?),
        flip: None,
        seam: None,
        condition: None,
        trim_support: None,
        spine_point: None,
    })
}

/// The loft of a lofted flange, and the reason for each field that it does
/// not state.
fn loft(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    ir: &CadIr,
    owner: &FeatureId,
    object: &Object<'_>,
    end: usize,
) -> Result<(FeatureOperation, Vec<String>), String> {
    let profiles = loft_section_words(cluster, types, object, end)
        .into_iter()
        .collect::<Result<Vec<_>, ()>>()
        .map_err(|()| "the feature block holds no section slot".to_owned())?;
    let count = end
        .checked_add(slots::SECTION_COUNT)
        .and_then(|at| View::u32_le_at(object.bytes, at));
    let (&[first, second], Some(slots::SECTION_COUNT_VALUE)) = (profiles.as_slice(), count) else {
        return Err("the feature does not name two section profiles".to_owned());
    };
    let sections = vec![section(ir, owner, first)?, section(ir, owner, second)?];
    let real = |after, what| double_slot(cluster, types, object, end, after, what);
    let thickness = positive(real(slots::THICKNESS, "thickness")?)
        .ok_or_else(|| "the thickness is not positive".to_owned())?;
    let mut unread = Vec::new();
    let mut native_options = NativeOptions::new();
    let mut keep = |name: &str, option: NativeOption| {
        if let Some(key) = option_key(name) {
            native_options.insert(key, option);
        }
    };
    let one_sided = one_sided(cluster, types, first, second);
    let mut side = None;
    match real(slots::SIDE, "thickness side").map(|value| (value, code_of(value))) {
        Ok((_, Some(code @ (SIDE_LEFT | SIDE_RIGHT)))) => {
            if one_sided.is_ok() {
                side = Some(if code == SIDE_LEFT {
                    WallSide::Left
                } else {
                    WallSide::Right
                });
            } else {
                keep(
                    "thickness_side",
                    NativeOption::Integer(Dimension::Literal(code)),
                );
            }
        }
        Ok((value, _)) => unread.push(format!("the thickness side {value} is not 1 or 2")),
        Err(reason) => unread.push(reason),
    }
    let mut corner_round = None;
    match real(slots::RADIUS, "bend radius") {
        Ok(metres) => match (positive(metres), millimetres(metres)) {
            (Some(radius), _) if one_sided.is_ok() => {
                corner_round = Some(CornerRound::Round(radius));
            }
            (Some(_), Some(radius)) => keep(
                "inside_bend_radius",
                NativeOption::Length(Dimension::Literal(radius)),
            ),
            _ => unread.push(format!("the bend radius {metres} is not positive")),
        },
        Err(reason) => unread.push(reason),
    }
    if let Err(reason) = one_sided {
        unread.push(format!(
            "{reason}; the thickness side and the bend radius stay native options"
        ));
    }
    match real(slots::NEUTRAL_FACTOR, "neutral factor").map(FiniteReal::new) {
        Ok(Some(factor)) => keep(
            "neutral_factor",
            NativeOption::Real(Dimension::Literal(factor)),
        ),
        Ok(None) => unread.push("the neutral factor is not finite".to_owned()),
        Err(reason) => unread.push(reason),
    }
    match real(slots::OPTION_CODE, "option code").map(|value| (value, code_of(value))) {
        Ok((_, Some(code))) => keep(
            "option_code",
            NativeOption::Integer(Dimension::Literal(code)),
        ),
        Ok((value, None)) => unread.push(format!("the option code {value} is not a code")),
        Err(reason) => unread.push(reason),
    }
    let wall = ThinWall {
        corner_round,
        ..ThinWall::new(Thickness::OneSide {
            value: Some(thickness),
            side,
        })
    };
    let operation = FeatureOperation::Loft(Box::new(Loft {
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
        output: SolidOutput {
            body: Some(BodyForm::Thin(wall)),
            ..output(false)
        },
        native_options,
        source_settings: NativeOptions::new(),
    }));
    Ok((operation, unread))
}

/// State each lofted flange. A field that does not read adds
/// `sheet-metal.lofted-flange-unread` and marks the feature incomplete.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (entry, object, end) in features_of(cluster, types, listed, LOFTED_FLANGE_FUNCTION) {
        let id = feature_id(entry);
        let mut unread = |reason: &str| {
            losses.push(
                SolidEdgeLossCode::SheetMetalLoftedFlangeUnread.note(format!(
                    "the lofted flange of feature object {entry:#x}: {reason}"
                )),
            );
        };
        let read = loft(cluster, types, ir, &id, &object, end);
        let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) else {
            continue;
        };
        match read {
            Ok((operation, reasons)) => {
                feature.definition.operation = operation;
                if !reasons.is_empty() {
                    feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                }
                for reason in &reasons {
                    unread(reason);
                }
                unread(
                    "a loft has no field for the neutral factor and the option code; the values \
                     that read stay native options, and the loft states no unfold data",
                );
                losses.push(
                    SolidEdgeLossCode::SheetMetalLoftedFlangeAssumed.note(format!(
                    "the lofted flange of feature object {entry:#x} is assumed to be a loft of a \
                     thin wall: the side code uses the left and right of an open profile, and the \
                     bend radius is the inside radius at each corner of both sections"
                )),
                );
            }
            Err(reason) => {
                feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                unread(&format!("{reason}; the feature stays unresolved"));
            }
        }
    }
}

#[cfg(test)]
mod tests;
