// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::ids::EdgeId;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

use super::{add, id, optional_rows, text, vector};
use crate::loss::OnshapeLossCode;

/// How near a vertex must lie to the tip of a cone or to a plane to be a boundary there.
const LONE_TOLERANCE_MM: f64 = 1e-6;

/// The vertex that is the one loop without coedges of a face: the tip of a cone, or the point
/// where another part of the body touches a plane. On a surface without a stored equation, it is
/// the one vertex that is left for the one such loop that is left. The face by its id, then the
/// vertex; and the face whose vertex is only the one left. `loose` holds the vertices that no edge
/// of the body ends on.
pub(super) fn lone_vertices<'a>(
    faces: &'a [Value],
    loose: &[(&'a str, [f64; 3])],
) -> (BTreeMap<&'a str, &'a str>, Option<&'a str>) {
    let mut lone = BTreeMap::new();
    for face in faces {
        let Some(native) = face.get("id").and_then(Value::as_str) else {
            continue;
        };
        let Some(surface) = face.get("surface") else {
            continue;
        };
        let (tip, plane) = (cone_tip(surface), plane(surface));
        let bare = face
            .get("loops")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
            .filter(|row| bare(row))
            .count();
        let at: Vec<&str> = loose
            .iter()
            .filter(|(_, place)| {
                let at_tip = tip.is_some_and(|tip| {
                    place
                        .iter()
                        .zip(tip)
                        .all(|(a, b)| (a - b).abs() <= LONE_TOLERANCE_MM)
                });
                at_tip || plane.is_some_and(|plane| plane.gap(*place) <= LONE_TOLERANCE_MM)
            })
            .map(|(vertex, _)| *vertex)
            .collect();
        if let (1, [vertex]) = (bare, at.as_slice()) {
            lone.insert(native, *vertex);
        }
    }
    let mut seen = BTreeSet::new();
    let shared: BTreeSet<&str> = lone
        .values()
        .copied()
        .filter(|vertex| !seen.insert(*vertex))
        .collect();
    lone.retain(|_, vertex| !shared.contains(vertex));
    let left = remaining(faces, loose, &lone);
    lone.extend(left);
    (lone, left.map(|(face, _)| face))
}

/// The one loop without coedges and the one vertex that `lone` does not pair, where the face of
/// the loop has a surface without a stored equation.
fn remaining<'a>(
    faces: &'a [Value],
    loose: &[(&'a str, [f64; 3])],
    lone: &BTreeMap<&'a str, &'a str>,
) -> Option<(&'a str, &'a str)> {
    let mut open = faces.iter().flat_map(|face| {
        let paired = face
            .get("id")
            .and_then(Value::as_str)
            .is_some_and(|native| lone.contains_key(native));
        face.get("loops")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
            .filter(move |row| !paired && bare(row))
            .map(move |_| face)
    });
    let face = open.next()?;
    let mut free = loose
        .iter()
        .map(|(vertex, _)| *vertex)
        .filter(|vertex| !lone.values().any(|paired| paired == vertex));
    let vertex = free.next()?;
    let unstated = face.pointer("/surface/type").and_then(Value::as_str) == Some("OTHER");
    if !unstated || open.next().is_some() || free.next().is_some() {
        return None;
    }
    Some((face.get("id")?.as_str()?, vertex))
}

/// Whether a loop row states its coedges and has none.
fn bare(row: &Value) -> bool {
    row.get("coedges")
        .and_then(Value::as_array)
        .is_some_and(Vec::is_empty)
}

/// A stored plane, in millimeters, with a unit normal.
#[derive(Clone, Copy)]
struct Plane {
    origin: [f64; 3],
    normal: [f64; 3],
}

impl Plane {
    fn gap(&self, point: [f64; 3]) -> f64 {
        point
            .iter()
            .zip(self.origin)
            .zip(self.normal)
            .map(|((at, origin), normal)| (at - origin) * normal)
            .sum::<f64>()
            .abs()
    }
}

fn plane(surface: &Value) -> Option<Plane> {
    if surface.get("type").and_then(Value::as_str) != Some("PLANE") {
        return None;
    }
    Some(Plane {
        origin: vector(surface.get("origin")?, 1000.0).ok()?,
        normal: crate::reader::topology::unit(vector(surface.get("normal")?, 1.0).ok()?).ok()?,
    })
}

/// Where the radius of a stored cone is zero, in millimeters.
fn cone_tip(surface: &Value) -> Option<[f64; 3]> {
    if surface.get("type").and_then(Value::as_str) != Some("CONE") {
        return None;
    }
    let origin = vector(surface.get("origin")?, 1000.0).ok()?;
    let axis = vector(surface.get("axis")?, 1.0).ok()?;
    let length = axis.iter().map(|value| value * value).sum::<f64>().sqrt();
    let radius = surface.get("radius")?.as_f64()? * 1000.0;
    let back = radius / surface.get("halfAngle")?.as_f64()?.tan() / length;
    let tip = [
        origin[0] - back * axis[0],
        origin[1] - back * axis[1],
        origin[2] - back * axis[2],
    ];
    tip.iter().all(|value| value.is_finite()).then_some(tip)
}

pub(super) fn face_loops(
    face: &Value,
    topology: &mut cadmpeg_ir::brep::Topology,
    edges: &BTreeSet<String>,
    lone: Option<&str>,
    report: &mut crate::reader::Report,
    assumed: &mut BTreeSet<OnshapeLossCode>,
) -> Result<Value, String> {
    let native = text(face, "id")?;
    let mut loops = Vec::new();
    let mut outer = Vec::new();
    let mut classified = true;
    let mut partial = face.get("loops").and_then(Value::as_array).is_none();
    for (index, row) in optional_rows(face, "loops")?.iter().enumerate() {
        let coedges = optional_rows(row, "coedges")?;
        let loop_id = id("loop", &format!("{native}/{index}"));
        if let Some(vertex) = lone.filter(|_| bare(row)) {
            add(
                &mut topology.loops,
                json!({"id":loop_id,"face":id("face",native),
                "boundary":{"kind":"vertex","vertex":id("vertex",vertex),"pcurves":[]}}),
            )?;
            match row.get("isOuter").and_then(Value::as_bool) {
                Some(true) => outer.push(loop_id.clone()),
                Some(false) => {}
                None => classified = false,
            }
            loops.push(loop_id);
            continue;
        }
        let usable = !coedges.is_empty()
            && coedges.iter().all(|coedge| {
                coedge.get("orientation").and_then(Value::as_bool).is_some()
                    && coedge
                        .get("edgeId")
                        .and_then(Value::as_str)
                        .is_some_and(|edge| edges.contains(&id("edge", edge)))
            });
        if !usable {
            partial = true;
            continue;
        }
        let loop_native = format!("{native}/{index}");
        let mut members = Vec::new();
        for (index, coedge) in coedges.iter().enumerate() {
            let coedge_id = id("coedge", &format!("{loop_native}/{index}"));
            add(
                &mut topology.coedges,
                json!({
                "id":coedge_id,"owner_loop":loop_id,
                "edge":id("edge", text(coedge,"edgeId")?),
                "radial_next":coedge_id,
                "sense":if coedge["orientation"] == false { "reversed" } else { "forward" },
                "pcurves":[]
                }),
            )?;
            members.push(coedge_id);
        }
        assumed.insert(OnshapeLossCode::EvaluationCoedgeSenseAssumed);
        add(
            &mut topology.loops,
            json!({"id":loop_id,"face":id("face",native),
            "boundary":{"kind":"ring","coedges":members,"vertex_uses":[]}}),
        )?;
        match row.get("isOuter").and_then(Value::as_bool) {
            Some(true) => outer.push(loop_id.clone()),
            Some(false) => {}
            None => classified = false,
        }
        loops.push(loop_id);
    }
    if loops.is_empty() {
        partial = true;
    }
    if partial {
        report.push_coded(native, OnshapeLossCode::EvaluationBoundaryPartial,
            "rollback face boundary is incomplete; exporter must store nonempty ordered coedges with edgeId and orientation, and each referenced edge with its carrier and end vertices or end points");
    }
    if classified && outer.len() == 1 {
        let inner: Vec<_> = loops.into_iter().filter(|lp| lp != &outer[0]).collect();
        Ok(
            json!({"kind":if partial {"partial_classified"} else {"classified"},
            "outer":outer[0],"inner":inner}),
        )
    } else {
        Ok(json!({"kind":if partial {"partial_unspecified"} else {"unspecified"},"loops":loops}))
    }
}

pub(super) fn radial_rings(topology: &mut cadmpeg_ir::brep::Topology) {
    let used: BTreeSet<&EdgeId> = topology.coedges.iter().map(|coedge| &coedge.edge).collect();
    for shell in &mut topology.shells {
        shell.members.retain(|member| match member {
            cadmpeg_ir::topology::ShellMember::WireEdge { id } => !used.contains(id),
            _ => true,
        });
    }
    cadmpeg_ir::topology::radial_rings::link(&mut topology.coedges);
}
