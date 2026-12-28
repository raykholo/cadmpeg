// SPDX-License-Identifier: Apache-2.0
//! The second side of a face that lies inside the material of its body.
//!
//! A double-sided face with containment `in` has material on both sides. It
//! bounds the material twice, once for each side. The neutral topology states
//! one side for each face, so the decode states a second face with the
//! opposite sense on the same surface.

use cadmpeg_ir::ids::{BodyId, CoedgeId, FaceId, LoopId};
use cadmpeg_ir::topology::{Coedge, Face, FaceLoops, Loop, LoopBoundary, LoopRing, Sense};

use super::records::FaceContainment;
use super::units::Pass;
use super::{AsmBrep, FastMap, FastSet};
use crate::ids::{brep_id, IdFormat};

const OPPOSITE_FACE: &str = ":opposite-face#";

/// Whether `face` states the second side of a face inside the material.
#[must_use]
pub fn is_opposite_face(face: &FaceId) -> bool {
    face.as_str().contains(OPPOSITE_FACE)
}

fn record_index(id: &str) -> Option<usize> {
    id.rsplit_once('#')?.1.parse().ok()
}

fn opposite(sense: Sense) -> Sense {
    match sense {
        Sense::Forward => Sense::Reversed,
        Sense::Reversed => Sense::Forward,
    }
}

/// The faces inside the material: containment `in`, in a body that also owns
/// a single-sided face. Each comes with its position and its body.
fn faces_inside_material(out: &AsmBrep) -> Vec<(usize, &BodyId)> {
    let mut inside = FastSet::default();
    let mut double_sided = FastSet::default();
    for sidedness in &out.face_sidedness {
        if let Some(containment) = sidedness.containment {
            double_sided.insert(&sidedness.face);
            if containment == FaceContainment::In {
                inside.insert(&sidedness.face);
            }
        }
    }
    if inside.is_empty() {
        return Vec::new();
    }
    let shell_bodies = out
        .regions
        .iter()
        .flat_map(|region| {
            region
                .stated_shells()
                .map(move |shell| (shell, &region.body))
        })
        .collect::<FastMap<_, _>>();
    let bounded_bodies = out
        .faces
        .iter()
        .filter(|face| !double_sided.contains(&face.id))
        .filter_map(|face| shell_bodies.get(&face.shell))
        .collect::<FastSet<_>>();
    out.faces
        .iter()
        .enumerate()
        .filter(|(_, face)| inside.contains(&face.id))
        .filter_map(|(index, face)| {
            let body = shell_bodies.get(&face.shell)?;
            bounded_bodies.contains(body).then_some((index, *body))
        })
        .collect()
}

/// The body of each face inside the material whose second side the graph does
/// not state. A graph that dropped its sidedness records names none.
#[must_use]
pub fn one_sided_inner_faces(graph: &AsmBrep) -> Vec<&BodyId> {
    faces_inside_material(graph)
        .into_iter()
        .map(|(_, body)| body)
        .collect()
}

/// The second side of one face, with positions of the coedges it opposes.
struct OppositeSide {
    source: FaceId,
    record: usize,
    face: Face,
    loops: Vec<Loop>,
    coedges: Vec<(usize, Coedge)>,
}

/// `None` where the face has a loop with a pole occurrence, whose place in the
/// reversed ring the record does not state.
fn opposite_side(
    out: &AsmBrep,
    face: &Face,
    loops: &FastMap<&LoopId, usize>,
    coedges: &FastMap<&CoedgeId, usize>,
    format: IdFormat,
) -> Option<OppositeSide> {
    let record = record_index(face.id.as_str())?;
    let face_id = brep_id!(format, FaceId, "opposite-face", record);
    let loop_id = |id: &LoopId| {
        Some(brep_id!(
            format,
            LoopId,
            "opposite-loop",
            record_index(id.as_str())?
        ))
    };
    let coedge_id = |id: &CoedgeId| {
        Some(brep_id!(
            format,
            CoedgeId,
            "opposite-coedge",
            record_index(id.as_str())?
        ))
    };
    let mut side = OppositeSide {
        source: face.id.clone(),
        record,
        face: Face {
            id: face_id.clone(),
            sense: opposite(face.sense),
            loops: match &face.loops {
                FaceLoops::Unspecified { loops } => {
                    FaceLoops::unspecified(loops.iter().map(loop_id).collect::<Option<_>>()?)
                }
                FaceLoops::Classified { outer, inner } => FaceLoops::classified(
                    loop_id(outer)?,
                    inner.iter().map(loop_id).collect::<Option<_>>()?,
                ),
                FaceLoops::PartialUnspecified { .. } | FaceLoops::PartialClassified { .. } => {
                    return None
                }
            },
            ..face.clone()
        },
        loops: Vec::new(),
        coedges: Vec::new(),
    };
    for stated in face.loops.stated() {
        let source = &out.loops[*loops.get(stated)?];
        let LoopBoundary::Ring(ring) = &source.boundary else {
            return None;
        };
        if !ring.vertex_uses().is_empty() {
            return None;
        }
        let owner_loop = loop_id(stated)?;
        let mut members = Vec::new();
        for member in ring.coedges().iter().rev() {
            let at = *coedges.get(member)?;
            let coedge = &out.coedges[at];
            let id = coedge_id(member)?;
            members.push(id.clone());
            let mut pcurves = coedge.pcurves.clone();
            pcurves.reverse();
            for pcurve in &mut pcurves {
                if let Some(range) = &mut pcurve.parameter_range {
                    let [start, end] = range.endpoints();
                    *range =
                        cadmpeg_ir::geometry::procedural_curves::DirectedParameterRange::new([
                            end, start,
                        ])
                        .ok()?;
                }
            }
            side.coedges.push((
                at,
                Coedge {
                    id,
                    owner_loop: owner_loop.clone(),
                    edge: coedge.edge.clone(),
                    radial_next: coedge.radial_next.clone(),
                    sense: opposite(coedge.sense),
                    pcurves,
                    use_curve: None,
                },
            ));
        }
        side.loops.push(Loop {
            id: owner_loop,
            face: face_id.clone(),
            boundary: LoopBoundary::Ring(LoopRing::new(members, Vec::new()).ok()?),
        });
    }
    Some(side)
}

/// States the second side of each face inside the material. The stored face
/// then bounds the material on one side, as its sidedness record states.
pub(super) fn state_opposite_sides(out: &mut AsmBrep, format: IdFormat) {
    let inside = faces_inside_material(out);
    if inside.is_empty() {
        return;
    }
    let sides = {
        let loops = out
            .loops
            .iter()
            .enumerate()
            .map(|(index, row)| (&row.id, index))
            .collect::<FastMap<_, _>>();
        let coedges = out
            .coedges
            .iter()
            .enumerate()
            .map(|(index, row)| (&row.id, index))
            .collect::<FastMap<_, _>>();
        inside
            .into_iter()
            .filter_map(|(index, _)| {
                opposite_side(out, &out.faces[index], &loops, &coedges, format)
            })
            .collect::<Vec<_>>()
    };
    let stated = sides
        .iter()
        .map(|side| &side.source)
        .collect::<FastSet<_>>();
    for sidedness in &mut out.face_sidedness {
        if stated.contains(&sidedness.face) {
            sidedness.containment = None;
        }
    }
    for side in sides {
        out.mark(Pass::OppositeSides, side.record);
        out.faces.push(side.face);
        out.loops.extend(side.loops);
        for (at, coedge) in side.coedges {
            out.coedges[at].radial_next = coedge.id.clone();
            out.coedges.push(coedge);
        }
    }
}

#[cfg(test)]
mod tests;
