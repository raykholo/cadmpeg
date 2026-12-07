// SPDX-License-Identifier: Apache-2.0
//! Sheet-metal operand checks on the current design types.

use super::Projected;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;

fn operation(
    value: &FeatureOperation,
    sketches: &[crate::sketch::read::ReadSketch],
    features: &[Feature],
) -> Option<Projected<FeatureOperation>> {
    let FeatureOperation::SheetMetal(value) = value else {
        return None;
    };
    let checked = match &value.kind {
        SheetMetalKind::AttachedPlate {
            profile,
            attachment,
            ..
        } => {
            let profile_resolved = matches!(&profile.picks, cadmpeg_ir::design::selection::Picks::Named(items)
                if items.as_slice().iter().any(|item| matches!(&item.target, cadmpeg_ir::design::selection::PickTarget::Sketch(id) if sketches.iter().any(|sketch| &sketch.id == id && !sketch.profiles.is_empty()))));
            if profile_resolved {
                attachments::edges(attachment, features).map(|_| ())
            } else {
                Err("the attached plate closed sketch profile is unresolved")
            }
        }
        SheetMetalKind::AttachedBend {
            plate, attachment, ..
        } => (|| {
            let source = features
                .iter()
                .find(|feature| &feature.id == plate)
                .ok_or("the attached bend plate is absent")?;
            if !matches!(&source.definition.operation, FeatureOperation::SheetMetal(value)
                    if matches!(value.kind, SheetMetalKind::AttachedPlate { .. }))
            {
                return Err("the attached bend plate has a different kind");
            }
            operation(&source.definition.operation, sketches, features)
                .ok_or("the attached bend plate is unresolved")??;
            attachments::edges(attachment, features)?;
            Ok(())
        })(),
        SheetMetalKind::UnchangedCorner { bend } => (|| {
            let source = features
                .iter()
                .find(|feature| &feature.id == bend)
                .ok_or("the unchanged corner bend is absent")?;
            if !matches!(&source.definition.operation, FeatureOperation::SheetMetal(value)
                    if matches!(value.kind, SheetMetalKind::AttachedBend { .. }))
            {
                return Err("the unchanged corner bend is unresolved");
            }
            operation(&source.definition.operation, sketches, features)
                .ok_or("the unchanged corner bend is unresolved")??;
            Ok(())
        })(),
        _ => Ok(()),
    };
    Some(checked.map(|()| FeatureOperation::SheetMetal(value.clone())))
}

mod attachments;
#[cfg(test)]
mod tests;
