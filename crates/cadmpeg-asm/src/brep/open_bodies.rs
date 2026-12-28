// SPDX-License-Identifier: Apache-2.0
//! Bodies whose faces close on almost all of their edges.
//!
//! The records do not state whether a body is a solid: a sheet can own only
//! single-sided faces. The use of its edges is the one sign that a body that
//! the decode states as a sheet is a solid with a gap.

use cadmpeg_ir::ids::{BodyId, EdgeId};
use cadmpeg_ir::topology::{BodyKind, Sense};

use super::{AsmBrep, FastMap, FastSet};

/// Fewer faces than this do not enclose a volume with plane faces.
const LEAST_FACES: usize = 4;
/// At most one edge in this many is open.
const EDGES_PER_OPEN_EDGE: usize = 10;

/// A sheet whose faces close on almost all of their edges.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NearlyClosedBody {
    /// The emitted body, stated as a sheet.
    pub body: BodyId,
    /// The number of faces of the body.
    pub faces: usize,
    /// The edges with unequal numbers of forward and reversed uses.
    pub open_edges: usize,
    /// The edges that a face of the body uses, without those that collapse to
    /// a point.
    pub edges: usize,
}

#[derive(Default)]
struct Uses<'a> {
    faces: usize,
    double_sided: bool,
    edges: FastMap<&'a EdgeId, (usize, usize)>,
}

/// Lists each sheet of single-sided faces that is closed but for a few edges.
pub(super) fn nearly_closed_bodies(
    out: &AsmBrep,
    collapsed: &FastSet<EdgeId>,
) -> Vec<NearlyClosedBody> {
    let mut sheets = out
        .bodies
        .iter()
        .filter(|body| body.kind == BodyKind::Sheet)
        .map(|body| (&body.id, Uses::default()))
        .collect::<FastMap<_, _>>();
    if sheets.is_empty() {
        return Vec::new();
    }
    let shell_bodies = out
        .regions
        .iter()
        .filter(|region| sheets.contains_key(&region.body))
        .flat_map(|region| {
            region
                .stated_shells()
                .map(move |shell| (shell, &region.body))
        })
        .collect::<FastMap<_, _>>();
    let double_sided = out
        .face_sidedness
        .iter()
        .filter(|sidedness| sidedness.containment.is_some())
        .map(|sidedness| &sidedness.face)
        .collect::<FastSet<_>>();
    let mut loop_bodies = FastMap::default();
    for face in &out.faces {
        let Some(&body) = shell_bodies.get(&face.shell) else {
            continue;
        };
        let Some(uses) = sheets.get_mut(body) else {
            continue;
        };
        uses.faces += 1;
        uses.double_sided |= double_sided.contains(&face.id);
        for stated in face.loops.stated() {
            loop_bodies.insert(stated, body);
        }
    }
    for coedge in &out.coedges {
        if collapsed.contains(&coedge.edge) {
            continue;
        }
        let uses = loop_bodies
            .get(&coedge.owner_loop)
            .and_then(|body| sheets.get_mut(*body));
        let Some(uses) = uses else { continue };
        let (forward, reversed) = uses.edges.entry(&coedge.edge).or_default();
        match coedge.sense {
            Sense::Forward => *forward += 1,
            Sense::Reversed => *reversed += 1,
        }
    }
    out.bodies
        .iter()
        .filter_map(|body| {
            let uses = sheets.get(&body.id)?;
            let open_edges = uses
                .edges
                .values()
                .filter(|(forward, reversed)| forward != reversed)
                .count();
            let edges = uses.edges.len();
            (uses.faces >= LEAST_FACES
                && !uses.double_sided
                && open_edges != 0
                && open_edges <= edges / EDGES_PER_OPEN_EDGE)
                .then(|| NearlyClosedBody {
                    body: body.id.clone(),
                    faces: uses.faces,
                    open_edges,
                    edges,
                })
        })
        .collect()
}

#[cfg(test)]
mod tests;
