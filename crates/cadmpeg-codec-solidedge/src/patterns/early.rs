// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{MirrorLayout, PatternLayout};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use super::{pattern, read_pattern_seed, seed_of, seeds};
use crate::construction;
use crate::extents::{named, slot};
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::layout::early_mirror_operands as mirror;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

fn read_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let seed = seed_of(
        cluster,
        types,
        listed,
        object.id,
        slot(object, end, mirror::SEED)?,
    )?;
    let (plane, class) = named(
        cluster,
        types,
        slot(object, end, mirror::PLANE)?,
        "mirror plane",
    )?;
    if class != "ReferencePlaneObject" {
        return Err(format!("the mirror plane object is of class {class}"));
    }
    Ok(pattern(
        seeds(&[seed])?,
        PatternLayout::Mirror(MirrorLayout {
            plane: construction::reference_plane(&plane)?,
            stitch_tolerance: None,
        }),
    ))
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Function(Some(name)) = &entry.kind else {
            continue;
        };
        let mirror = matches!(
            name.as_str(),
            "JMMirrorCopyFunction" | "JMFastMirrorFunction"
        );
        if !mirror
            && !matches!(
                name.as_str(),
                "JMSmartPatternFunction" | "JMFastPatternFunction"
            )
        {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = operand_span(&object, types) else {
            continue;
        };
        let operation = if mirror {
            read_mirror(cluster, types, listed, &object, end)
        } else {
            slot(&object, end, mirror::SEED)
                .and_then(|id| seed_of(cluster, types, listed, object.id, id))
                .and_then(|seed| read_pattern_seed(cluster, types, seed, &object, end))
        };
        match operation {
            Ok(operation) => {
                if let Some(feature) = ir.design.features.iter_mut().find(|feature| feature.id == feature_id(entry.object)) {
                    feature.definition.operation = operation;
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeaturePatternUnread.note(format!(
                "the early pattern operands do not read: {reason}; the feature retains its previous operation"
            ))),
        }
    }
}

#[cfg(test)]
mod tests;
