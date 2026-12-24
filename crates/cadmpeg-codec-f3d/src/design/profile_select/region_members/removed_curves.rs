// SPDX-License-Identifier: Apache-2.0
//! Counted region selections that name curves their Sketch no longer holds.

use super::{later_curves, resolve};
use crate::design::profile_select::ScopedExtrudeProfileResolution;
use crate::design::profiles::PlanarProfileRef;
use crate::design::sketches::{Sketch, SketchEntity};
use crate::records::sketch_geometry::SketchCurveIdentity;
use crate::records::topology::sketch_profile::DesignSketchProfileOperand;
use cadmpeg_core::CodecError;

/// The regions that the surviving curves of the selection bound.
///
/// `None` when every named identity has a curve record in the Sketch, or when
/// a boundary loop has no surviving curve. The curves that the Sketch gained
/// after the selection was stored take no part. The surviving members pass the
/// same boundary and composition rules as a selection without removed curves.
pub(in crate::design::profile_select) fn resolve_surviving(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    let Some(mut selection) = profile.region_selection.clone() else {
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(profile.entity_id.suffix()) else {
        return Ok(None);
    };
    let held = curves
        .iter()
        .filter(|curve| {
            crate::ids::native_stream(&curve.id) == Some(stream)
                && curve.owner_reference == Some(owner)
        })
        .map(|curve| curve.primary_id.get())
        .collect::<std::collections::HashSet<_>>();
    let mut removed = false;
    for ring in selection.regions.iter_mut().chain(
        selection
            .atomic_regions
            .iter_mut()
            .flat_map(|atomic| &mut atomic.loops),
    ) {
        let named = ring.members.len();
        ring.members
            .retain(|member| held.contains(&u64::from(member.curve_primary_id.get())));
        if ring.members.is_empty() {
            return Ok(None);
        }
        removed |= ring.members.len() != named;
    }
    if !removed {
        return Ok(None);
    }
    let later = later_curves(stream, owner, profile, curves, sketch, entities);
    let held_then = entities
        .iter()
        .filter(|entity| !later.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    let mut surviving = profile.clone();
    surviving.region_selection = Some(selection);
    resolve(
        stream,
        &surviving,
        sketch,
        curves,
        &held_then,
        ScopedExtrudeProfileResolution {
            entities: &held_then,
            ..resolution
        },
        true,
    )
}
