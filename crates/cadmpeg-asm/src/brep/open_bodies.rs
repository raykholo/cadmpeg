// SPDX-License-Identifier: Apache-2.0
//! Bodies that are open where the source solid is closed.
//!
//! The records do not state whether a body is a solid: a sheet can own only
//! single-sided faces. The use of its edges is the one sign that a body that
//! the decode states as a sheet is a solid with a gap. A face inside the
//! material whose second side is not stated always leaves a gap.

use cadmpeg_ir::ids::{BodyId, EdgeId};
use cadmpeg_ir::topology::{BodyKind, Sense};

use super::dense::{IdCache, ReachableBits, RecordTableView, R_EDGE, R_EMITTED_ENTITY};
use super::inner_faces::one_sided_inner_faces;
use super::AsmBrep;
use crate::fast_hash::{FastMap, FastSet};
use crate::sab::Record;

/// Fewer faces than this do not enclose a volume with plane faces.
const LEAST_FACES: u64 = 4;
/// At most one edge in this many is open.
const EDGES_PER_OPEN_EDGE: u64 = 10;

pub(crate) fn is_nearly_closed(faces: u64, double_sided: u64, open_edges: u64, edges: u64) -> bool {
    faces >= LEAST_FACES
        && double_sided < faces
        && open_edges != 0
        && open_edges <= edges / EDGES_PER_OPEN_EDGE
}

/// What leaves a body open.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Gap {
    /// The source stores no other use of the open edges.
    Stored,
    /// The decode leaves out a face, or a side of a face, of the body.
    LeftOut,
}

/// A body that the decode states with a gap in its boundary.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NearlyClosedBody {
    /// The emitted body.
    pub body: BodyId,
    /// The number of faces of the body.
    pub faces: usize,
    /// The edges with unequal numbers of forward and reversed uses.
    pub open_edges: usize,
    /// The edges that a face of the body uses, without those that collapse to
    /// a point.
    pub edges: usize,
    /// The faces inside the material that state one side only.
    pub one_sided_inner_faces: usize,
    /// What leaves the body open.
    pub gap: Gap,
}

impl std::fmt::Display for NearlyClosedBody {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(
            formatter,
            "{} of the {} edges of its {} faces are open",
            self.open_edges, self.edges, self.faces
        )?;
        if self.one_sided_inner_faces != 0 {
            write!(
                formatter,
                ", and {} double-sided face(s) inside its material state one side only",
                self.one_sided_inner_faces
            )?;
        }
        formatter.write_str(match self.gap {
            Gap::Stored => "; the source stores no other use of these edges",
            Gap::LeftOut => "; the decode leaves out a face or a side of a face",
        })
    }
}

#[derive(Default)]
struct Uses<'a> {
    faces: usize,
    double_sided: usize,
    one_sided_inner: usize,
    partial: bool,
    edges: FastMap<&'a EdgeId, (usize, usize)>,
}

/// The edges that a coedge record names whose use the graph does not state:
/// a coedge left out, or the partner of a stated coedge.
pub(super) fn edges_with_unread_uses_dense(
    records: &[impl AsRef<Record>],
    view: &RecordTableView,
    reach: &ReachableBits,
    id_cache: &mut IdCache,
) -> FastSet<EdgeId> {
    let mut edges = FastSet::default();
    for (pos, record) in records.iter().enumerate() {
        if !view.kinds[pos].is_coedge() {
            continue;
        }
        let record = record.as_ref();
        let Some(edge) = record.ref_at(6) else {
            continue;
        };
        if !reach.has_index(view, edge, R_EDGE) {
            continue;
        }
        let stated = reach.has(view.canon_pos(pos), R_EMITTED_ENTITY)
            && record
                .ref_at(5)
                .is_none_or(|partner| reach.has_index(view, partner, R_EMITTED_ENTITY));
        if !stated {
            edges.insert(EdgeId::from(id_cache.for_index(&view.lookup, edge)));
        }
    }
    edges
}

/// Lists each sheet that is closed but for a few edges, without the sheets of
/// double-sided faces, and each body with a face inside its material that
/// states one side only. `unread` gives the edges with a use that the decode
/// leaves out.
pub(super) fn nearly_closed_bodies(
    out: &AsmBrep,
    collapsed: &FastSet<EdgeId>,
    unread: impl FnOnce() -> FastSet<EdgeId>,
) -> Vec<NearlyClosedBody> {
    let mut one_sided = FastMap::<_, usize>::default();
    for body in one_sided_inner_faces(out) {
        *one_sided.entry(body).or_default() += 1;
    }
    let mut sheets = out
        .bodies
        .iter()
        .filter(|body| body.kind == BodyKind::Sheet || one_sided.contains_key(&body.id))
        .map(|body| {
            let uses = Uses {
                one_sided_inner: one_sided.get(&body.id).copied().unwrap_or(0),
                ..Uses::default()
            };
            (&body.id, uses)
        })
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
    let stated = out
        .faces
        .iter()
        .filter_map(|face| super::inner_faces::stored_face(&face.id))
        .collect::<FastSet<_>>();
    let double_sided = out
        .face_sidedness
        .iter()
        .filter(|sidedness| sidedness.containment.is_some() && !stated.contains(&sidedness.face))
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
        uses.double_sided += usize::from(double_sided.contains(&face.id));
        uses.partial |= face.loops.boundary().is_none();
        for stated in face.loops.stated() {
            loop_bodies.insert(stated, body);
        }
    }
    for shell in out.shells.iter().filter(|shell| shell.unstated.is_some()) {
        let uses = shell_bodies
            .get(&shell.id)
            .and_then(|body| sheets.get_mut(*body));
        if let Some(uses) = uses {
            uses.partial = true;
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
    let open = |uses: &Uses<'_>| {
        uses.edges
            .values()
            .filter(|(forward, reversed)| forward != reversed)
            .count()
    };
    let named = out
        .bodies
        .iter()
        .filter_map(|body| {
            let uses = sheets.get(&body.id)?;
            let open_edges = open(uses);
            let nearly_closed = is_nearly_closed(
                cadmpeg_core::decode::u64_from_index(uses.faces),
                cadmpeg_core::decode::u64_from_index(uses.double_sided),
                cadmpeg_core::decode::u64_from_index(open_edges),
                cadmpeg_core::decode::u64_from_index(uses.edges.len()),
            );
            (nearly_closed || uses.one_sided_inner != 0).then_some((body, uses, open_edges))
        })
        .collect::<Vec<_>>();
    if named.is_empty() {
        return Vec::new();
    }
    let unread = unread();
    named
        .into_iter()
        .map(|(body, uses, open_edges)| {
            let left_out = uses.one_sided_inner != 0
                || uses.partial
                || uses.edges.iter().any(|(edge, (forward, reversed))| {
                    forward != reversed && unread.contains(*edge)
                });
            NearlyClosedBody {
                body: body.id.clone(),
                faces: uses.faces,
                open_edges,
                edges: uses.edges.len(),
                one_sided_inner_faces: uses.one_sided_inner,
                gap: if left_out { Gap::LeftOut } else { Gap::Stored },
            }
        })
        .collect()
}

#[cfg(test)]
mod tests;
