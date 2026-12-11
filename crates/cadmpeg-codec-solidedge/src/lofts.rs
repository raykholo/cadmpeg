// SPDX-License-Identifier: Apache-2.0
//! Lofted protrusions (`docs/formats/solidedge.md` §5.3): a
//! `JMLoftedProtrusionFunction` feature names its section profiles in loft
//! order, stated as a loft through the section sketches.
//!
//! The guide curves and the closed option follow §5.3. A feature with fewer
//! than two stated sections stays unresolved and adds
//! `feature.extent-unread`.

use std::collections::BTreeMap;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, SketchId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::swept::{Guide, Loft, LoftShape, Section, SectionForm};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{Anchor, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::extents::{double_slot, is, output, profile_selection, PART_CLASS};
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::{
    loft_guide_words, loft_section_words, sketch_id, stated_sketch, LOFT_FUNCTION,
    LOFT_SECTION_STRIDE,
};

/// The fewest sections a loft has.
const MIN_SECTIONS: usize = 2;
/// Bytes from the end of the function name to the two extent slots of a loft
/// with no section; each section adds [`LOFT_SECTION_STRIDE`] (§5.3).
const FIRST_EXTENT_AFTER_NAME_BASE: usize = 140;
const SECOND_EXTENT_AFTER_NAME_BASE: usize = 224;
/// The extent values of an open and of a closed loft (§5.3).
const EXTENT_OPEN: f64 = 44.0;
const EXTENT_CLOSED: f64 = 47.0;

/// Whether the two extent slots of a loft with `sections` sections state a
/// closed loft; `None` where a slot is empty or the slots disagree.
fn closed(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    sections: usize,
) -> Option<bool> {
    let span = sections.checked_mul(LOFT_SECTION_STRIDE)?;
    let value = |base: usize| {
        double_slot(
            cluster,
            types,
            object,
            end,
            base.checked_add(span)?,
            "loft extent",
        )
        .ok()
    };
    let first = value(FIRST_EXTENT_AFTER_NAME_BASE)?;
    let second = value(SECOND_EXTENT_AFTER_NAME_BASE)?;
    if is(first, EXTENT_CLOSED) && is(second, EXTENT_CLOSED) {
        Some(true)
    } else if is(first, EXTENT_OPEN) && is(second, EXTENT_OPEN) {
        Some(false)
    } else {
        None
    }
}

fn guide_sketch(
    ir: &CadIr,
    owner: &FeatureId,
    profile: u32,
    early: bool,
) -> Result<SketchId, String> {
    let id = sketch_id(profile);
    if early && ir.design.sketches.iter().any(|sketch| sketch.id == id) {
        return Ok(id);
    }
    stated_sketch(ir, owner, profile, "guide")
}

fn loft(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    ir: &CadIr,
    owner: &FeatureId,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let mut sections = Vec::new();
    for word in loft_section_words(cluster, types, object, end) {
        let profile = word.map_err(|()| "the feature block holds no section slot".to_owned())?;
        let sketch = stated_sketch(ir, owner, profile, "section")?;
        sections.push(Section {
            form: SectionForm::Profile(profile_selection(&sketch)?),
            flip: None,
            seam: None,
            condition: None,
            trim_support: None,
            spine_point: None,
        });
    }
    if sections.len() < MIN_SECTIONS {
        return Err(format!(
            "the feature names {} section profile(s)",
            sections.len()
        ));
    }
    let early = types.class_name(object.form, object.flags) == Some("PartObject");
    let mut native_options = BTreeMap::new();
    let mut guides = Vec::new();
    for word in loft_guide_words(cluster, types, object, end, sections.len()) {
        let profile = word.map_err(|()| "a guide slot names no profile".to_owned())?;
        let path = match guide_sketch(ir, owner, profile, early) {
            Ok(sketch) => profile_selection(&sketch)?,
            Err(_) if early => {
                let key = CodecName::new(
                    &cadmpeg_ir::codec_id!("solidedge"),
                    &format!("guide-object-{}", guides.len()),
                )
                .ok_or_else(|| "the loft guide option name does not read".to_owned())?;
                native_options.insert(
                    key,
                    NativeOption::Integer(Dimension::Literal(i64::from(profile))),
                );
                Selection {
                    at: Anchor::Input,
                    picks: Picks::Unread,
                    native: None,
                }
            }
            Err(reason) => return Err(reason),
        };
        guides.push(Guide {
            path,
            tangency: None,
            influence: None,
        });
    }
    let closed = closed(cluster, types, object, end, sections.len()).map(Dimension::Literal);
    Ok(FeatureOperation::Loft(Box::new(Loft {
        start: None,
        sections,
        end: None,
        cross: Vec::new(),
        spine: None,
        guides,
        correspondence: None,
        shape: LoftShape {
            style: None,
            max_degree: None,
            rebuild: None,
            ruled: None,
            closed,
            relimit: None,
            merge_tangent_faces: None,
            smoothing: None,
            section_law: None,
        },
        output: output(false),
        native_options,
        source_settings: BTreeMap::new(),
    })))
}

/// State the loft of each lofted protrusion whose sections are stated
/// sketches. A feature that does not read keeps its unresolved operation and
/// adds `feature.extent-unread`.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        if function != LOFT_FUNCTION {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        if !matches!(
            types.class_name(object.form, object.flags),
            Some(PART_CLASS | "PartObject")
        ) {
            continue;
        }
        let Some((_, end)) = operand_span(&object, types) else {
            continue;
        };
        let id = feature_id(entry.object);
        match loft(cluster, types, ir, &id, &object, end) {
            Ok(operation) => {
                if let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) {
                    if matches!(&operation, FeatureOperation::Loft(loft) if !loft.native_options.is_empty())
                    {
                        losses.push(SolidEdgeLossCode::FeatureLoftGuideUnread.note(
                            "an early loft retains unread guide selections and their object identifiers in native options (DR-1271)"
                        ));
                    }
                    if types.class_name(object.form, object.flags) == Some("PartObject") {
                        losses.push(SolidEdgeLossCode::FeatureEarlyLoftBodyAssumed.note(format!(
                            "early loft {:#x} retains its section profiles and planes; correspondence with body faces, loft face counts and end-face areas is unconfirmed (DR-1271)", entry.object
                        )));
                    }
                    feature.definition.operation = operation;
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeatureExtentUnread.note(format!(
                "the loft of feature object {:#x} ({function}) does not read: {reason}; the \
                 feature stays unresolved",
                entry.object
            ))),
        }
    }
}

#[cfg(test)]
mod tests;
