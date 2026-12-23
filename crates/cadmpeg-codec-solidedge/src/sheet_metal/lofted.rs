// SPDX-License-Identifier: Apache-2.0
//! Lofted flanges (`docs/formats/solidedge.md` §15.8): a
//! `JMLoftedFlangeAssocFunc` feature states a loft of a thin wall between its
//! two open section profiles.
//!
//! A feature without two stated sections or a positive thickness stays
//! unresolved and adds `sheet-metal.lofted-flange-unread`. A value that reads
//! and has no field in the loft is a native option and adds
//! `sheet-metal.lofted-flange-not-transferred`. Stored lengths are metres; the
//! design states millimetres.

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
use crate::extents::{double_slot, output, profile_selection, slot};
use crate::features::{feature_id, Listed};
use crate::layout::lofted_flange_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{
    loft_section_words, profile_frame, profile_side_curves, stated_sketch, LOFTED_FLANGE_FUNCTION,
};

/// The thickness side codes (§15.8).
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
/// where the line before it ends. The line with the lowest object key is the
/// first one, so the walk of §6.2 has the stored direction.
fn run(cluster: &Cluster<'_>, types: &TypeTable, profile: u32) -> Result<Run, String> {
    let (curves, unread) = profile_side_curves(cluster, types, profile)?;
    let frame = profile_frame(cluster, types, profile).ok_or("a section has no frame")?;
    if unread {
        return Err("a member of a section does not read".to_owned());
    }
    let first_key = curves.first().map(|(key, _)| *key);
    if curves.iter().map(|(key, _)| *key).min() != first_key {
        return Err("the first line of a section does not have the lowest object key".to_owned());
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

/// What a lofted flange states.
struct Read {
    operation: FeatureOperation,
    /// The reason for each field that does not read.
    unread: Vec<String>,
    /// The reason why the side and the radius that read are native options.
    side_native: Option<String>,
    /// The names of the values that read and have no field in a loft.
    not_transferred: Vec<&'static str>,
    /// Whether the feature names a vertex map between its sections.
    vertex_map: bool,
}

fn loft(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    ir: &CadIr,
    owner: &FeatureId,
    object: &Object<'_>,
    end: usize,
) -> Result<Read, String> {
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
    let mut side_kept = false;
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
                side_kept = true;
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
            (Some(_), Some(radius)) => {
                side_kept = true;
                keep(
                    "inside_bend_radius",
                    NativeOption::Length(Dimension::Literal(radius)),
                );
            }
            _ => unread.push(format!("the bend radius {metres} is not positive")),
        },
        Err(reason) => unread.push(reason),
    }
    let mut not_transferred = Vec::new();
    match real(slots::NEUTRAL_FACTOR, "neutral factor").map(FiniteReal::new) {
        Ok(Some(factor)) => {
            not_transferred.push("neutral factor");
            keep(
                "neutral_factor",
                NativeOption::Real(Dimension::Literal(factor)),
            );
        }
        Ok(None) => unread.push("the neutral factor is not finite".to_owned()),
        Err(reason) => unread.push(reason),
    }
    match real(slots::OPTION_CODE, "option code").map(|value| (value, code_of(value))) {
        Ok((_, Some(code))) => {
            not_transferred.push("option code");
            keep(
                "option_code",
                NativeOption::Integer(Dimension::Literal(code)),
            );
        }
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
    Ok(Read {
        operation,
        unread,
        side_native: one_sided.err().filter(|_| side_kept),
        not_transferred,
        vertex_map: slot(object, end, slots::VERTEX_MAP).is_ok_and(|id| id != 0),
    })
}

/// State each lofted flange. A field that does not read adds
/// `sheet-metal.lofted-flange-unread`. That field, and a side or a radius that
/// stays a native option, mark the feature incomplete.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (entry, object, end) in features_of(cluster, types, listed, LOFTED_FLANGE_FUNCTION) {
        let id = feature_id(entry);
        let read = loft(cluster, types, ir, &id, &object, end);
        let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) else {
            continue;
        };
        let mut charge = |code: SolidEdgeLossCode, reason: &str| {
            losses.push(code.note(format!(
                "the lofted flange of feature object {entry:#x}: {reason}"
            )));
        };
        let read = match read {
            Ok(read) => read,
            Err(reason) => {
                feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                charge(
                    SolidEdgeLossCode::SheetMetalLoftedFlangeUnread,
                    &format!("{reason}; the feature stays unresolved"),
                );
                continue;
            }
        };
        feature.definition.operation = read.operation;
        if !read.unread.is_empty() || read.side_native.is_some() {
            feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
        }
        for reason in &read.unread {
            charge(SolidEdgeLossCode::SheetMetalLoftedFlangeUnread, reason);
        }
        if let Some(reason) = &read.side_native {
            charge(
                SolidEdgeLossCode::SheetMetalLoftedFlangeNotTransferred,
                &format!(
                    "{reason}; the thickness side and the bend radius that read stay native options"
                ),
            );
        }
        if !read.not_transferred.is_empty() {
            charge(
                SolidEdgeLossCode::SheetMetalLoftedFlangeNotTransferred,
                &format!(
                    "a loft has no field for the {}; each value stays a native option, and the \
                     loft states no unfold data",
                    read.not_transferred.join(" and the ")
                ),
            );
        }
        if read.vertex_map {
            charge(
                SolidEdgeLossCode::SheetMetalLoftedFlangeNotTransferred,
                "its vertex map is not read; the loft states no correspondence of its sections",
            );
        }
        charge(
            SolidEdgeLossCode::SheetMetalLoftedFlangeAssumed,
            "the feature is assumed to be a loft of a thin wall; a stated side uses the left and \
             right of an open profile, and a stated radius is the inside radius at each corner of \
             both sections",
        );
    }
}

#[cfg(test)]
mod tests;
