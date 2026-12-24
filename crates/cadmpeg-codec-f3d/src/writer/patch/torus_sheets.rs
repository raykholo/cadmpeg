// SPDX-License-Identifier: Apache-2.0
//! The sheet of each self-intersecting torus of a retained archive and of its
//! edited document.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, ResourceLimit};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::torus_sheet::{is_spindle, spindle_sheet_selections, Sheet};
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::ids::SurfaceId;

use crate::native::F3dNative;

/// Sheets by surface.
pub(super) type TorusSheets = BTreeMap<SurfaceId, Sheet>;

/// The sheet that each self-intersecting torus record of the archive selects.
/// The decoder folds the sheet and the sign of the minor radius into the face
/// reversal, so the retained reversal and that sign state the sheet.
pub(super) fn retained_sheets(baseline: &CadIr, native: Option<&F3dNative>) -> TorusSheets {
    let flipped = native
        .into_iter()
        .flat_map(|native| &native.face_sidedness)
        .map(|metadata| (&metadata.face, metadata.carrier_flipped))
        .collect::<BTreeMap<_, _>>();
    let tori = baseline
        .geometry
        .surfaces
        .iter()
        .filter_map(|surface| match surface.geometry.solved() {
            Some(SolvedSurfaceGeometry::Torus(torus)) if is_spindle(torus) => {
                Some((&surface.id, torus.minor_radius().get() < 0.0))
            }
            _ => None,
        })
        .collect::<BTreeMap<_, _>>();
    baseline
        .geometry
        .faces
        .iter()
        .filter_map(|face| {
            let inward = *tori.get(&face.surface)?;
            let sheet = if *flipped.get(&face.id)? == inward {
                Sheet::Outer
            } else {
                Sheet::Inner
            };
            Some((face.surface.clone(), sheet))
        })
        .collect()
}

/// The sheet of each self-intersecting torus of `target`. An unedited torus
/// keeps the sheet of its record. An edited torus takes the sheet on which the
/// boundaries of its faces lie, and the sheet of its record when they select
/// none.
pub(super) fn edited_sheets(
    ctx: &DecodeContext<'_>,
    retained: &TorusSheets,
    target: &CadIr,
    edited: &BTreeSet<String>,
) -> Result<TorusSheets, ResourceLimit> {
    let mut sheets = retained.clone();
    let edits_spindle = target.geometry.surfaces.iter().any(|surface| {
        edited.contains(surface.id.as_str())
            && matches!(
                surface.geometry.solved(),
                Some(SolvedSurfaceGeometry::Torus(torus)) if is_spindle(torus)
            )
    });
    if edits_spindle {
        for selection in spindle_sheet_selections(target, ctx)? {
            if let (true, Ok(sheet)) =
                (edited.contains(selection.surface.as_str()), selection.sheet)
            {
                sheets.insert(selection.surface, sheet);
            }
        }
    }
    Ok(sheets)
}
