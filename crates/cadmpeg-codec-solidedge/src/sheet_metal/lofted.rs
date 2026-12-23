// SPDX-License-Identifier: Apache-2.0
//! Lofted flanges (`docs/formats/solidedge.md` §15.8): a
//! `JMLoftedFlangeAssocFunc` feature states a thin-walled loft through its open
//! section profiles, with the sheet thickness on one side and the inside bend
//! radius at the corners.
//!
//! A feature with fewer than two stated sections, or without a readable
//! thickness, stays unresolved and adds `sheet-metal.lofted-flange-unread`.
//! Stored lengths are metres; the design states millimetres.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::ops::swept::{Loft, LoftShape, Section, SectionForm};
use cadmpeg_ir::design::options::{
    BodyForm, CornerRound, NativeOption, NativeOptions, Thickness, ThinWall, WallSide,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, Length, PositiveLength};

use super::contour::side::{thickness_side, walk_chord, ProfileSide};
use super::{code_of, features_of, option_key, positive};
use crate::extents::{double_slot, is, output, profile_selection, MM_PER_M};
use crate::features::{feature_id, Listed};
use crate::layout::lofted_flange_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{
    loft_section_words, profile_frame, profile_side_curves, stated_sketch, LOFTED_FLANGE_FUNCTION,
    LOFT_SECTION_STRIDE,
};

/// The fewest sections a lofted flange has.
const MIN_SECTIONS: usize = 2;
/// The thickness side values: the left and the right of the profile walk.
const LEFT_OF_WALK: f64 = 1.0;
const RIGHT_OF_WALK: f64 = 2.0;
/// The smallest cosine that states two directions as not square to each other.
const EPS_COSINE: f64 = 1e-9;

/// The assumption about a loft that runs against its first sketch normal.
const AGAINST_NORMAL: &str = "a later section does not lie on the side to which the first sketch \
                              normal points, and the side is read against that normal";

/// The position and the directions of a section in model space.
struct Heading {
    /// A point of the sketch plane.
    origin: Vector3,
    /// The sketch normal.
    normal: Vector3,
    /// From the start to the end of the walk.
    walk: Vector3,
}

/// Whether the angle between `a` and `b` is less than a right angle.
fn same_way(a: Vector3, b: Vector3) -> bool {
    a.dot(b) > EPS_COSINE * a.norm() * b.norm()
}

/// A lofted flange feature.
struct Flange<'c, 'a> {
    cluster: &'c Cluster<'a>,
    types: &'c TypeTable,
    object: Object<'a>,
    /// The end of the function name.
    end: usize,
    /// The section profile identifiers, in loft order.
    profiles: Vec<u32>,
}

impl Flange<'_, '_> {
    /// The value of the slot `base` bytes after the section list start.
    fn value(&self, base: usize, what: &str) -> Result<f64, String> {
        let after = self
            .profiles
            .len()
            .checked_mul(LOFT_SECTION_STRIDE)
            .and_then(|span| span.checked_add(base))
            .ok_or_else(|| format!("the {what} offset overflows"))?;
        double_slot(
            self.cluster,
            self.types,
            &self.object,
            self.end,
            after,
            what,
        )
    }

    /// The side of the first sketch curve of each section on which the wall
    /// lies, for a wall on the `left` of the walk. `Err` where a section is
    /// not one open chain of lines and arcs.
    fn wall_sides(&self, ir: &CadIr, left: bool) -> Result<Vec<ProfileSide>, String> {
        self.profiles
            .iter()
            .map(|&profile| thickness_side(ir, self.cluster, self.types, profile, left))
            .collect()
    }

    /// The sketch normal and the walk direction of the section `profile`.
    fn heading(&self, profile: u32) -> Result<Heading, String> {
        let frame = profile_frame(self.cluster, self.types, profile)
            .ok_or_else(|| "a section frame does not read".to_owned())?;
        let (u, v) = walk_chord(self.cluster, self.types, profile)?;
        let (x, y) = (Vector3::from(frame.x_axis), Vector3::from(frame.y_axis));
        let origin = frame.origin.get();
        Ok(Heading {
            origin: Vector3::new(origin.x, origin.y, origin.z),
            normal: Vector3::from(frame.z_axis),
            walk: Vector3::new(x.x * u + y.x * v, x.y * u + y.y * v, x.z * u + y.z * v),
        })
    }

    /// Check that side values mean one side of the sheet on each section: the
    /// sketch normals and the walks point the same way as those of the first
    /// section. The result states whether each later section lies on the side to
    /// which the first normal points.
    fn runs_along_normal(&self) -> Result<bool, String> {
        let headings = self
            .profiles
            .iter()
            .map(|&profile| self.heading(profile))
            .collect::<Result<Vec<_>, _>>()?;
        let Some((first, rest)) = headings.split_first() else {
            return Err("the feature has no section".to_owned());
        };
        if !rest.iter().all(|next| same_way(first.normal, next.normal)) {
            return Err(
                "the section sketch normals do not point the same way, and one neutral side \
                 does not state the wall for both; the side value is a native option"
                    .to_owned(),
            );
        }
        if !rest.iter().all(|next| same_way(first.walk, next.walk)) {
            return Err("the walks along the sections do not run the same way".to_owned());
        }
        Ok(rest
            .iter()
            .all(|next| same_way(first.normal, next.origin - first.origin)))
    }

    /// The wall side that each section states, relative to the first curve of
    /// its sketch. The sections must agree, in their labels and in model space.
    /// Each assumption of the reading is added to `assumed`.
    fn side(&self, ir: &CadIr, assumed: &mut Vec<&'static str>) -> Result<WallSide, String> {
        let stored = self.value(slots::THICKNESS_SIDE, "thickness side")?;
        let left = if is(stored, LEFT_OF_WALK) {
            true
        } else if is(stored, RIGHT_OF_WALK) {
            false
        } else {
            return Err(format!("the thickness side {stored} is not stated"));
        };
        let mut sides = self.wall_sides(ir, left)?;
        let along = self.runs_along_normal()?;
        let first = sides
            .pop()
            .ok_or_else(|| "the feature has no section".to_owned())?;
        if sides.iter().any(|next| next.side != first.side) {
            return Err(
                "the first curves of the section sketches run in opposite directions along the \
                 walk"
                    .to_owned(),
            );
        }
        assumed.extend(
            sides
                .iter()
                .chain([&first])
                .find_map(ProfileSide::section_assumption),
        );
        assumed.extend((!along).then_some(AGAINST_NORMAL));
        Ok(first.side)
    }

    /// The inside bend radius.
    fn radius(&self) -> Result<PositiveLength, String> {
        let metres = self.value(slots::RADIUS, "bend radius")?;
        PositiveLength::new(metres * MM_PER_M)
            .ok_or_else(|| format!("the bend radius {metres} is not positive"))
    }

    /// Whether each section is one open chain of lines.
    fn open_line_chains(&self, ir: &CadIr) -> bool {
        self.wall_sides(ir, true).is_ok()
            && self.profiles.iter().all(|&profile| {
                profile_side_curves(self.cluster, self.types, profile).is_ok_and(|(curves, _)| {
                    curves
                        .iter()
                        .all(|(_, curve)| matches!(curve, PlanarCurve::Line { .. }))
                })
            })
    }

    /// The sections and the thickness, without which the feature has no
    /// operation.
    fn required(&self, ir: &CadIr) -> Result<(Vec<Section>, Dimension<PositiveLength>), String> {
        if self.profiles.len() < MIN_SECTIONS {
            return Err(format!(
                "the feature names {} section profile(s)",
                self.profiles.len()
            ));
        }
        let owner = feature_id(self.object.id);
        let mut sections = Vec::new();
        for &profile in &self.profiles {
            let sketch = stated_sketch(ir, &owner, profile, "section")?;
            sections.push(Section {
                form: SectionForm::Profile(profile_selection(&sketch)?),
                flip: None,
                seam: None,
                condition: None,
                trim_support: None,
                spine_point: None,
            });
        }
        let metres = self.value(slots::THICKNESS, "thickness")?;
        let thickness =
            positive(metres).ok_or_else(|| format!("the thickness {metres} is not positive"))?;
        Ok((sections, thickness))
    }

    /// The operation of the flange. A field that does not read adds its reason
    /// to `unread`, and each assumption about the wall side is added to `assumed`.
    fn operation(
        &self,
        ir: &CadIr,
        unread: &mut Vec<String>,
        assumed: &mut Vec<&'static str>,
    ) -> Result<Loft, String> {
        let (sections, thickness) = self.required(ir)?;
        let mut native_options = NativeOptions::new();
        let mut keep = |name: &str, option: NativeOption| {
            if let Some(key) = option_key(name) {
                native_options.insert(key, option);
            }
        };
        let side = self
            .side(ir, assumed)
            .map_err(|reason| unread.push(format!("the thickness side: {reason}")))
            .ok();
        if side.is_none() {
            if let Some(stored) = self
                .value(slots::THICKNESS_SIDE, "thickness side")
                .ok()
                .and_then(code_of)
            {
                keep(
                    "thickness_side",
                    NativeOption::Integer(Dimension::Literal(stored)),
                );
            }
        }
        let corner_round = match self.radius() {
            Ok(radius) if self.open_line_chains(ir) => {
                Some(CornerRound::Round(Dimension::Literal(radius)))
            }
            Ok(radius) => {
                if let Some(radius) = Length::new(radius.get()) {
                    keep(
                        "inside_bend_radius",
                        NativeOption::Length(Dimension::Literal(radius)),
                    );
                }
                unread.push(
                    "a section is not one open chain of lines, so the bend radius stays a \
                     native option"
                        .to_owned(),
                );
                None
            }
            Err(reason) => {
                unread.push(reason);
                None
            }
        };
        match self
            .value(slots::NEUTRAL_FACTOR, "neutral factor")
            .and_then(|stored| {
                FiniteReal::new(stored).ok_or_else(|| "the neutral factor is not finite".to_owned())
            }) {
            Ok(factor) => keep(
                "neutral_factor",
                NativeOption::Real(Dimension::Literal(factor)),
            ),
            Err(reason) => unread.push(reason),
        }
        match self
            .value(slots::OPTION_CODE, "option code")
            .and_then(|stored| {
                code_of(stored)
                    .ok_or_else(|| format!("the option code {stored} is not a whole number"))
            }) {
            Ok(stored) => keep(
                "lofted_flange_option_code",
                NativeOption::Integer(Dimension::Literal(stored)),
            ),
            Err(reason) => unread.push(reason),
        }
        let mut output = output(false);
        output.body = Some(BodyForm::Thin(ThinWall {
            thickness: Thickness::OneSide {
                value: Some(thickness),
                side,
            },
            start: None,
            ends: None,
            corner_round,
        }));
        Ok(Loft {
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
            output,
            native_options,
            source_settings: NativeOptions::new(),
        })
    }
}

/// State each lofted flange whose sections are stated sketches.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (entry, object, end) in features_of(cluster, types, listed, LOFTED_FLANGE_FUNCTION) {
        let profiles = loft_section_words(cluster, types, &object, end)
            .into_iter()
            .collect::<Result<Vec<_>, _>>()
            .unwrap_or_default();
        let flange = Flange {
            cluster,
            types,
            object,
            end,
            profiles,
        };
        let mut unread = Vec::new();
        let mut assumed = Vec::new();
        let loft = match flange.operation(ir, &mut unread, &mut assumed) {
            Ok(loft) => loft,
            Err(reason) => {
                losses.push(
                    SolidEdgeLossCode::SheetMetalLoftedFlangeUnread.note(format!(
                        "the lofted flange of feature object {entry:#x} does not read: {reason}; \
                         the feature stays unresolved"
                    )),
                );
                continue;
            }
        };
        let id = feature_id(entry);
        if let Some(feature) = ir.design.features.iter_mut().find(|row| row.id == id) {
            feature.definition.operation = FeatureOperation::Loft(Box::new(loft));
            if !unread.is_empty() {
                feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
            }
        }
        for reason in assumed {
            losses.push(
                SolidEdgeLossCode::SheetMetalLoftedFlangeAssumed.note(format!(
                    "the wall side of the lofted flange of feature object {entry:#x} is \
                     assumed: {reason}"
                )),
            );
        }
        losses.push(
            SolidEdgeLossCode::SheetMetalLoftedFlangeNotTransferred.note(format!(
                "the neutral factor and the option code of the lofted flange of feature object \
                 {entry:#x} are native options; a loft has no field for them"
            )),
        );
        for reason in unread {
            losses.push(
                SolidEdgeLossCode::SheetMetalLoftedFlangeUnread.note(format!(
                    "the lofted flange of feature object {entry:#x} does not state a field: \
                     {reason}"
                )),
            );
        }
    }
}

#[cfg(test)]
mod tests;
