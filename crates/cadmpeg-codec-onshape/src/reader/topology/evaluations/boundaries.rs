// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::ids::EdgeId;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

use super::{add, id, optional_rows, text, vector};
use crate::loss::OnshapeLossCode;

/// How near a vertex must lie to the tip of a cone to be that tip.
const TIP_TOLERANCE_MM: f64 = 1e-6;

/// The vertex at the tip of each conical face that stores one loop without coedges: the face by
/// its id, then the vertex. `loose` holds the vertices that no edge of the body ends on.
pub(super) fn cone_tips<'a>(
    faces: &'a [Value],
    loose: &[(&'a str, [f64; 3])],
) -> BTreeMap<&'a str, &'a str> {
    let mut tips = BTreeMap::new();
    for face in faces {
        let Some(native) = face.get("id").and_then(Value::as_str) else {
            continue;
        };
        let Some(tip) = face.get("surface").and_then(cone_tip) else {
            continue;
        };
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
                place
                    .iter()
                    .zip(tip)
                    .all(|(a, b)| (a - b).abs() <= TIP_TOLERANCE_MM)
            })
            .map(|(vertex, _)| *vertex)
            .collect();
        if let (1, [vertex]) = (bare, at.as_slice()) {
            tips.insert(native, *vertex);
        }
    }
    let mut uses: BTreeMap<&str, usize> = BTreeMap::new();
    for vertex in tips.values() {
        *uses.entry(vertex).or_default() += 1;
    }
    tips.retain(|_, vertex| uses.get(vertex) == Some(&1));
    tips
}

/// Whether a loop row states its coedges and has none.
fn bare(row: &Value) -> bool {
    row.get("coedges")
        .and_then(Value::as_array)
        .is_some_and(Vec::is_empty)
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
    tip: Option<&str>,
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
        if let Some(vertex) = tip.filter(|_| bare(row)) {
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
