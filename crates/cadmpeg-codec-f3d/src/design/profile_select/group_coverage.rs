// SPDX-License-Identifier: Apache-2.0
//! The completeness of a selection-group profile against a counted region
//! selection.

use crate::design::profiles::{PlanarProfileRef, SketchProfileRegion};
use crate::design::sketches::Sketch;
use crate::ids::native_stream;
use crate::records::sketch_geometry::SketchCurveIdentity;
use crate::records::topology::sketch_profile::DesignSketchProfileRegionSelection;
use cadmpeg_ir::design::ids::SketchEntityId;
use std::collections::HashSet;

/// Whether `picked` holds the boundary of every selected region of
/// `selection`.
///
/// A selection group can resolve one face of a selection that names several
/// faces or their union. Its profile stands for the selection only when it has
/// at least one loop or region for each selected region and each curve of the
/// own loops of each selected region bounds one of them. A curve that the
/// Sketch of `owner` no longer holds is not tested; a loop with no held curve
/// fails.
pub(super) fn holds_selected_boundaries(
    stream: &str,
    owner: u32,
    selection: &DesignSketchProfileRegionSelection,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    picked: &PlanarProfileRef,
) -> bool {
    let loop_curves = |index: u32| {
        usize::try_from(index)
            .ok()
            .and_then(|index| sketch.profiles.get(index))
            .into_iter()
            .flatten()
            .map(|use_| &use_.entity)
    };
    let mut bounding = HashSet::<&SketchEntityId>::new();
    let picks = match picked {
        PlanarProfileRef::SketchProfiles { profiles, .. } => {
            for index in profiles.as_slice() {
                bounding.extend(loop_curves(*index));
            }
            profiles.as_slice().len()
        }
        PlanarProfileRef::SketchRegions { regions, .. } => {
            for region in regions.as_slice() {
                match region {
                    SketchProfileRegion::Loops { loops } => {
                        for index in std::iter::once(loops.outer()).chain(loops.holes().to_vec()) {
                            bounding.extend(loop_curves(index));
                        }
                    }
                    SketchProfileRegion::Trimmed {
                        outer_boundary,
                        hole_boundaries,
                    } => bounding.extend(
                        outer_boundary
                            .iter()
                            .chain(hole_boundaries.iter().flatten())
                            .map(|use_| &use_.entity),
                    ),
                }
            }
            regions.as_slice().len()
        }
        _ => return false,
    };
    picks >= selection.selected_regions().len()
        && selection.regions.iter().all(|ring| {
            let mut tested = false;
            ring.members.iter().all(|member| {
                let mut held = curves
                    .iter()
                    .filter(|curve| {
                        native_stream(&curve.id) == Some(stream)
                            && curve.owner_reference == Some(owner)
                            && curve.primary_id.get() == u64::from(member.curve_primary_id.get())
                            && member.curve_secondary_id.is_none_or(|secondary| {
                                curve.secondary_id == u64::from(secondary.get())
                            })
                    })
                    .peekable();
                if held.peek().is_none() {
                    return true;
                }
                tested = true;
                held.any(|curve| {
                    bounding.contains(&crate::ids::neutral_sketch_curve_id(
                        &sketch.id,
                        curve.primary_id.get(),
                        curve.secondary_id,
                    ))
                })
            }) && tested
        })
}

#[cfg(test)]
mod tests;
