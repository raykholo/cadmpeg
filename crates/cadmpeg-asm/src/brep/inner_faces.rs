// SPDX-License-Identifier: Apache-2.0
//! The second side of a face that lies inside the material of its body.
//!
//! A double-sided face with containment `in` has material on both sides. It
//! bounds the material twice, once for each side. The neutral topology states
//! one side for each face, so the decode states a second face with the
//! opposite sense on the same surface.

use cadmpeg_ir::geometry::{Curve, CurveGeometry};
use cadmpeg_ir::ids::{BodyId, CoedgeId, CurveId, FaceId, LoopId, PcurveId};
use cadmpeg_ir::topology::reversal::reverse_uses;
use cadmpeg_ir::topology::{Coedge, Face, FaceLoops, Loop, LoopBoundary, LoopRing};

use super::records::FaceContainment;
use super::AsmBrep;
use crate::fast_hash::{FastMap, FastSet};
use crate::ids::{brep_id, IdFormat};

const OPPOSITE_FACE: &str = ":opposite-face#";

/// Whether `face` states the second side of a face inside the material.
#[must_use]
pub fn is_opposite_face(face: &FaceId) -> bool {
    face.as_str()
        .rsplit_once(':')
        .is_some_and(|(_, tail)| tail.starts_with("opposite-face#"))
}

/// The stored face whose second side `face` states.
#[must_use]
pub fn stored_face(face: &FaceId) -> Option<FaceId> {
    let (scope, tail) = face.as_str().rsplit_once(OPPOSITE_FACE)?;
    FaceId::mint(format!("{scope}:entity#{tail}")).ok()
}

fn record_index(id: &str) -> Option<usize> {
    id.rsplit_once('#')?.1.parse().ok()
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
    let stated = out
        .faces
        .iter()
        .filter_map(|face| stored_face(&face.id))
        .collect::<FastSet<_>>();
    out.faces
        .iter()
        .enumerate()
        .filter(|(_, face)| inside.contains(&face.id) && !stated.contains(&face.id))
        .filter_map(|(index, face)| {
            let body = shell_bodies.get(&face.shell)?;
            bounded_bodies.contains(body).then_some((index, *body))
        })
        .collect()
}

/// The bodies whose inner faces state both sides, in body order.
#[must_use]
pub fn bodies_with_opposite_sides(graph: &AsmBrep) -> Vec<(&BodyId, usize)> {
    let shell_bodies = graph
        .regions
        .iter()
        .flat_map(|region| {
            region
                .stated_shells()
                .map(move |shell| (shell, &region.body))
        })
        .collect::<FastMap<_, _>>();
    let mut counts = FastMap::<_, usize>::default();
    for face in graph.faces.iter().filter(|face| is_opposite_face(&face.id)) {
        if let Some(body) = shell_bodies.get(&face.shell) {
            *counts.entry(*body).or_default() += 1;
        }
    }
    graph
        .bodies
        .iter()
        .filter_map(|body| counts.get(&body.id).map(|count| (&body.id, *count)))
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
    face: Face,
    loops: Vec<Loop>,
    coedges: Vec<(usize, Coedge)>,
    curves: Vec<Curve>,
}

/// `None` where the face has a loop with a pole occurrence, whose place in the
/// reversed ring the record does not state.
fn opposite_side(
    out: &AsmBrep,
    face: &Face,
    loops: &FastMap<&LoopId, usize>,
    coedges: &FastMap<&CoedgeId, usize>,
    curves: &FastMap<&CurveId, usize>,
    pcurves: &FastMap<&PcurveId, usize>,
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
        face: Face {
            id: face_id.clone(),
            sense: face.sense.reversed(),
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
        curves: Vec::new(),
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
            let mut uses = coedge.pcurves.clone();
            let Ok(()) = reverse_uses(&mut uses, |use_| {
                Ok::<_, std::convert::Infallible>(
                    pcurves
                        .get(&use_.pcurve)
                        .and_then(|&at| out.pcurves[at].directed_range_of(use_, coedge.sense)),
                )
            });
            let mut use_curve = coedge.use_curve.clone();
            if let Some(carrier) = &mut use_curve {
                let mut curve = out.curves[*curves.get(&carrier.curve)?].clone();
                let CurveGeometry::Solved(shape) = &mut curve.geometry else {
                    return None;
                };
                shape.reverse_parameterization()?;
                curve.id = brep_id!(
                    format,
                    CurveId,
                    "opposite-use-curve",
                    record_index(member.as_str())?
                );
                if let Some(range) = curve.parameter_range {
                    let [start, end] = range.endpoints();
                    curve.parameter_range =
                        Some(cadmpeg_ir::scalar::IncreasingParameterInterval::new([
                            -end, -start,
                        ])?);
                }
                let [start, end] = carrier.parameter_range.endpoints();
                carrier.parameter_range =
                    cadmpeg_ir::scalar::ParameterInterval::new([-end, -start]).ok()?;
                carrier.curve = curve.id.clone();
                side.curves.push(curve);
            }
            side.coedges.push((
                at,
                Coedge {
                    id,
                    owner_loop: owner_loop.clone(),
                    sense: coedge.sense.reversed(),
                    pcurves: uses,
                    use_curve,
                    ..coedge.clone()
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
/// keeps its source sidedness in the native arena.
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
        let curves = out
            .curves
            .iter()
            .enumerate()
            .map(|(index, curve)| (&curve.id, index))
            .collect::<FastMap<_, _>>();
        let pcurves = out
            .pcurves
            .iter()
            .enumerate()
            .map(|(index, pcurve)| (&pcurve.id, index))
            .collect::<FastMap<_, _>>();
        inside
            .into_iter()
            .filter_map(|(index, _)| {
                let face = &out.faces[index];
                opposite_side(out, face, &loops, &coedges, &curves, &pcurves, format)
            })
            .collect::<Vec<_>>()
    };
    for side in sides {
        out.faces.push(side.face);
        out.loops.extend(side.loops);
        out.curves.extend(side.curves);
        for (at, coedge) in side.coedges {
            out.coedges[at].radial_next = coedge.id.clone();
            out.coedges.push(coedge);
        }
    }
}

#[cfg(test)]
mod tests;
