// SPDX-License-Identifier: Apache-2.0
//! A region pick in which a boundary edge states one end of its part of the source curve.
//!
//! Each sketch curve splits where another one meets it. So one vertex, with the end of the
//! directed curve that it is, names one piece of the curve.

use std::collections::BTreeSet;
use std::rc::Rc;

use serde_json::Value;

use super::closing::{all_undivided, one_part, with_face};
use super::construction::{self, Net};
use super::{
    id, kind, operation, rows, sketch, text, vertex_order, whole_conic_edge, ArcSense, FaceRegion,
    Mapping, Recovery, SketchEntityId, SolvedEntity, SolvedGeometry, SolvedSketch, NO_SOURCE_CURVE,
};

const REFUSED: &str = "the sketch-region intersection trimming is not supported yet";

/// An angle, in radians, this close below a full turn is the start of the turn.
const SEAM: f64 = 1e-9;

/// A stored vertex at an end of the listed part of a curve.
struct End {
    /// The curves that meet the listed one at the vertex; none where the vertex is the start of
    /// the listed circle.
    partners: Vec<SketchEntityId>,
    /// Which of two common points the vertex is: counted along the curve where the piece ends
    /// at it, and against the curve where the piece starts at it.
    order: Option<usize>,
    /// Whether the directed curve starts here.
    start: bool,
    /// Whether an edge of the sketched face, and no sketch curve, meets the listed curve here.
    on_face: bool,
}

/// One listed boundary: the side of the curve that the region is on, and the stored ends.
struct Listed<'a> {
    curve: &'a SolvedEntity,
    clockwise: bool,
    left: bool,
    ends: Vec<End>,
}

/// The curves that meet `curve` at `end`. A vertex on a face edge states the edge by its history,
/// so the one face edge that meets the curve is the edge.
fn partners(
    curve: &SketchEntityId,
    end: &End,
    solved: &SolvedSketch,
    net: &Net,
    recovery: &mut Recovery,
) -> Mapping<Vec<SketchEntityId>> {
    if !end.on_face {
        return Ok(end.partners.clone());
    }
    let mut meeting = Vec::new();
    for edge in solved.face.as_ref().map_err(Clone::clone)? {
        let one = std::slice::from_ref(&edge.curve.id);
        if net.holds(&edge.curve.id) && !net.shared(curve, one, recovery)?.is_empty() {
            meeting.push(edge.curve.id.clone());
        }
    }
    if meeting.len() > 1 {
        return Err("more than one edge of the sketched face meets the listed curve".into());
    }
    if meeting.is_empty() {
        return Err("no edge of the sketched face meets the listed curve".into());
    }
    Ok(meeting)
}

impl Listed<'_> {
    /// The faces of `net` that border the listed part, one set for each stored end.
    fn faces(
        &self,
        solved: &SolvedSketch,
        net: &Net,
        recovery: &mut Recovery,
    ) -> Mapping<Vec<BTreeSet<usize>>> {
        if self.ends.is_empty() {
            return Ok(vec![net.along(&self.curve.id, self.left)]);
        }
        self.ends
            .iter()
            .map(|end| {
                if end.partners.is_empty() && !end.on_face {
                    let frame = self.curve.conic.ok_or(REFUSED)?;
                    let Some(start) = net.circle_start(&self.curve.id, frame.angle, recovery)?
                    else {
                        // Nothing divides the circle here, so one piece runs through the start.
                        return Ok(net.at_angle(&self.curve.id, frame.angle, self.left));
                    };
                    return Ok(net.at_vertex(
                        &self.curve.id,
                        start,
                        end.start != self.clockwise,
                        self.left,
                    ));
                }
                let partners = partners(&self.curve.id, end, solved, net, recovery)?;
                let mut shared = net.shared(&self.curve.id, &partners, recovery)?;
                if let (Some(frame), true) = (self.curve.conic, shared.len() > 1) {
                    let turn = |at: f64| {
                        let turned = at - frame.angle;
                        let along = (if self.clockwise { -turned } else { turned })
                            .rem_euclid(std::f64::consts::TAU);
                        // A crossing at the reference direction itself comes first.
                        if std::f64::consts::TAU - along <= SEAM {
                            0.0
                        } else {
                            along
                        }
                    };
                    for (at, _) in &mut shared {
                        *at = turn(*at);
                    }
                }
                shared.sort_by(|a, b| a.0.total_cmp(&b.0));
                let vertex = match (shared.as_slice(), end.order) {
                    ([], _) => {
                        return Err(
                            "the sketch-region intersection curves do not meet at one point".into(),
                        )
                    }
                    ([(_, only)], None) => *only,
                    ([first, second], Some(order)) => {
                        // On a conic that a sketch curve meets, the start of a piece counts
                        // against the curve. Each other end counts along it.
                        let along = end.on_face
                            || matches!(self.curve.geometry, SolvedGeometry::Line { .. });
                        if (order == 0) == (end.start && !along) {
                            second.1
                        } else {
                            first.1
                        }
                    }
                    ([_, _, ..], None) => {
                        return Err("the sketch-region intersection order is ambiguous".into())
                    }
                    _ => return Err(REFUSED.into()),
                };
                // Pieces of circles run counterclockwise.
                Ok(net.at_vertex(
                    &self.curve.id,
                    vertex,
                    end.start != self.clockwise,
                    self.left,
                ))
            })
            .collect()
    }
}

/// Whether the stored edge states one end of its part of the source curve.
fn one_ended(stored: &Value, native: &str, solved: &SolvedSketch) -> bool {
    let Ok((_, source)) = construction::boundary(stored, native) else {
        return false;
    };
    let Some(edge) = stored.get(0) else {
        return false;
    };
    let single = matches!(rows(edge, "disambiguationData"), Ok([data])
        if text(data, "disambiguationType").is_ok_and(|kind| kind == "TOPOLOGY")
            && matches!(rows(data, "entities"), Ok([_])));
    single
        && solved
            .entity(&id("entity", &format!("{native}/{source}")))
            .is_some_and(|entity| {
                matches!(entity.geometry, SolvedGeometry::Line { .. })
                    || own_start(edge, source)
                    || matches!(whole_conic_edge(edge, native), Ok(false))
            })
}

/// Whether the one stored vertex of `edge` is a vertex of the source curve alone.
fn own_start(edge: &Value, source: &str) -> bool {
    edge.pointer("/disambiguationData/0/entities/0/0")
        .is_some_and(|vertex| {
            vertex.get("queryType").and_then(Value::as_str) == Some("IMPRINT")
                && vertex
                    .pointer("/derivedFrom/sketchEntityId")
                    .and_then(Value::as_str)
                    == Some(source)
        })
}

fn ends(edge: &Value, native: &str, source: &str, solved: &SolvedSketch) -> Mapping<Vec<End>> {
    if edge.get("disambiguationData").is_none() {
        return Ok(Vec::new());
    }
    let [data] = rows(edge, "disambiguationData")? else {
        return Err(REFUSED.into());
    };
    if text(data, "disambiguationType")? != "TOPOLOGY" {
        return Err(REFUSED.into());
    }
    let stored = rows(data, "entities")?;
    let mut ends = Vec::with_capacity(stored.len());
    for pair in stored {
        let [vertex, side] = pair.as_array().map(Vec::as_slice).ok_or(REFUSED)? else {
            return Err(REFUSED.into());
        };
        let start = match side.as_i64() {
            Some(-1) => true,
            Some(1) => false,
            _ => return Err(REFUSED.into()),
        };
        if vertex.get("queryType").and_then(Value::as_str) == Some("IMPRINT") {
            own_vertex(vertex, native, source, solved)?;
            ends.push(End {
                partners: Vec::new(),
                order: None,
                start,
                on_face: false,
            });
            continue;
        }
        kind(vertex, "VERTEX", "INTERSECT")?;
        if operation(vertex, ".imprint")? != native {
            return Err(REFUSED.into());
        }
        let mut own = 0_usize;
        let mut partners = Vec::new();
        let curves = rows(vertex, "derivedFrom")?;
        let on_face = matches!(curves, [_, _]) && curves.iter().any(of_body);
        for curve in curves {
            if on_face && of_body(curve) {
                continue;
            }
            kind(curve, "EDGE", "SKETCH_ENTITY")?;
            if operation(curve, ".wireOp")? != native {
                return Err(REFUSED.into());
            }
            let name = text(curve, "sketchEntityId")?;
            if name == source {
                own = usize::checked_add(own, 1).ok_or(super::BUDGET_LOSS)?;
                continue;
            }
            let partner = solved
                .entity(&id("entity", &format!("{native}/{name}")))
                .ok_or("a sketch-region trimming curve has no solved geometry")?;
            if partner.construction {
                return Err(construction::REFUSAL.into());
            }
            partners.push(partner.id.clone());
        }
        if own != 1 || partners.is_empty() != on_face {
            return Err(REFUSED.into());
        }
        ends.push(End {
            partners,
            order: vertex_order(vertex)?,
            start,
            on_face,
        });
    }
    match ends.as_slice() {
        [_] => Ok(ends),
        [one, two] if one.start != two.start && one.order.is_none() && two.order.is_none() => {
            Ok(ends)
        }
        _ => Err(REFUSED.into()),
    }
}

/// Whether `curve` names an edge of a body by the step that made it.
fn of_body(curve: &Value) -> bool {
    curve.get("entityType").and_then(Value::as_str) == Some("EDGE")
        && matches!(
            curve.get("queryType").and_then(Value::as_str),
            Some("SWEPT_EDGE" | "CAP_EDGE" | "SPLIT")
        )
}

/// The arrangement in which the `listed` edges name a region, and whether the edges of the
/// sketched face are part of it.
fn arrangement(
    listed: &[Listed<'_>],
    solved: &SolvedSketch,
    recovery: &mut Recovery,
) -> Mapping<(Rc<Net>, bool)> {
    if !listed
        .iter()
        .flat_map(|one| &one.ends)
        .any(|end| end.on_face)
    {
        return Ok((Net::of(solved, &[], recovery)?, false));
    }
    let net = with_face(solved, recovery)?.ok_or(
        "a listed edge ends on an edge of the sketched face, and the sketch takes no face edges",
    )?;
    Ok((net, true))
}

/// Refuses a vertex of one curve alone unless it is the start of the whole circle `source`.
fn own_vertex(vertex: &Value, native: &str, source: &str, solved: &SolvedSketch) -> Mapping<()> {
    kind(vertex, "VERTEX", "IMPRINT")?;
    let curve = vertex.get("derivedFrom").ok_or(REFUSED)?;
    kind(curve, "EDGE", "SKETCH_ENTITY")?;
    let circle = solved
        .entity(&id("entity", &format!("{native}/{source}")))
        .is_some_and(|entity| matches!(entity.geometry, SolvedGeometry::Circle { .. }));
    if operation(vertex, ".imprint")? != native
        || operation(curve, ".wireOp")? != native
        || text(curve, "sketchEntityId")? != source
        || !circle
        || !matches!(vertex_order(vertex)?, None | Some(0))
    {
        return Err(REFUSED.into());
    }
    Ok(())
}

/// The region of a face query of the sketch `native` in which a boundary states one end of its
/// part of the curve; none where no boundary does.
pub(super) fn face(
    resolved: &Value,
    native: &str,
    solved: &SolvedSketch,
    recovery: &mut Recovery,
) -> Mapping<Option<FaceRegion>> {
    let Ok([disambiguation]) = rows(resolved, "disambiguationData") else {
        return Ok(None);
    };
    if text(disambiguation, "disambiguationType")? != "TOPOLOGY" {
        return Ok(None);
    }
    let boundaries = rows(disambiguation, "entities")?;
    recovery.budget.work(lookups(boundaries, solved)?)?;
    if !boundaries
        .iter()
        .any(|stored| one_ended(stored, native, solved))
    {
        return Ok(None);
    }
    let listed = listed(boundaries, native, solved)?;
    let find = |net: &Net, recovery: &mut Recovery| bordering(&listed, solved, net, recovery);
    let (net, faced) = arrangement(&listed, solved, recovery)?;
    let candidates = find(&net, recovery)?;
    let [face] = candidates.as_slice() else {
        return Err(if candidates.is_empty() {
            "no region of the sketch borders each listed edge at its stated vertices".into()
        } else {
            "several regions of the sketch border each listed edge at its stated vertices".into()
        });
    };
    net.require_clear_ends(recovery)?;
    if !faced {
        if let Some((net, face)) = one_part(solved, net.face_area(*face)?, find, recovery)? {
            return stated(solved, &listed, &net, face, recovery).map(Some);
        }
    }
    stated(solved, &listed, &net, *face, recovery).map(Some)
}

/// Whether a listed edge of the face query states one end of its part of the source curve.
pub(super) fn has_one_end(resolved: &Value) -> bool {
    resolved
        .pointer("/disambiguationData/0/entities")
        .and_then(Value::as_array)
        .is_some_and(|boundaries| {
            boundaries.iter().any(|stored| {
                stored
                    .pointer("/0/disambiguationData/0/entities")
                    .and_then(Value::as_array)
                    .is_some_and(|ends| ends.len() == 1)
            })
        })
}

/// Whether the face query states no end of a listed edge.
pub(super) fn lists_whole_edges(resolved: &Value) -> bool {
    resolved
        .pointer("/disambiguationData/0/entities")
        .and_then(Value::as_array)
        .is_some_and(|boundaries| {
            boundaries
                .iter()
                .all(|stored| stored.pointer("/0/disambiguationData").is_none())
        })
}

/// Every region of a face query that borders each listed edge on its stated side.
pub(super) fn beside(
    resolved: &Value,
    sketches: &[SolvedSketch],
    recovery: &mut Recovery,
) -> Mapping<Vec<FaceRegion>> {
    kind(resolved, "FACE", "IMPRINT")?;
    let native = operation(resolved, ".imprint")?;
    recovery.budget.work(sketches.len())?;
    let solved = sketch::find(sketches, &id("sketch", native))
        .ok_or("the selected sketch has no resolved geometry and plane")?;
    let [disambiguation] = rows(resolved, "disambiguationData")? else {
        return Err("the sketch region has no unique boundary disambiguation".into());
    };
    if text(disambiguation, "disambiguationType")? != "TOPOLOGY" {
        return Err("the sketch region has no topology boundary disambiguation".into());
    }
    let boundaries = rows(disambiguation, "entities")?;
    recovery.budget.work(lookups(boundaries, solved)?)?;
    let listed = listed(boundaries, native, solved)?;
    let find = |net: &Net, recovery: &mut Recovery| bordering(&listed, solved, net, recovery);
    let (net, faced) = arrangement(&listed, solved, recovery)?;
    let faces = find(&net, recovery)?;
    net.require_clear_ends(recovery)?;
    let areas = faces
        .iter()
        .map(|face| net.face_area(*face))
        .collect::<Mapping<Vec<_>>>()?;
    if !faced {
        all_undivided(solved, areas, find, recovery)?;
    }
    faces
        .into_iter()
        .map(|face| stated(solved, &listed, &net, face, recovery))
        .collect()
}

fn lookups(boundaries: &[Value], solved: &SolvedSketch) -> Mapping<usize> {
    boundaries
        .len()
        .checked_mul(solved.all_entities().count())
        .ok_or_else(|| super::BUDGET_LOSS.into())
}

fn listed<'a>(
    boundaries: &[Value],
    native: &str,
    solved: &'a SolvedSketch,
) -> Mapping<Vec<Listed<'a>>> {
    boundaries
        .iter()
        .map(|stored| {
            let (side, source) = construction::boundary(stored, native)?;
            let curve = solved
                .entity(&id("entity", &format!("{native}/{source}")))
                .ok_or(NO_SOURCE_CURVE)?;
            if curve.construction {
                return Err(construction::REFUSAL.into());
            }
            let clockwise = curve.side_clockwise()?;
            Ok(Listed {
                curve,
                clockwise,
                left: (side == 1) != clockwise,
                ends: ends(stored.get(0).ok_or(REFUSED)?, native, source, solved)?,
            })
        })
        .collect()
}

/// The faces of `net` that border every listed edge.
fn bordering(
    listed: &[Listed<'_>],
    solved: &SolvedSketch,
    net: &Net,
    recovery: &mut Recovery,
) -> Mapping<Vec<usize>> {
    let mut candidates: Option<BTreeSet<usize>> = None;
    for listed in listed {
        for faces in listed.faces(solved, net, recovery)? {
            candidates = Some(match candidates {
                Some(known) => known.intersection(&faces).copied().collect(),
                None => faces,
            });
        }
    }
    Ok(candidates.into_iter().flatten().collect())
}

fn stated(
    solved: &SolvedSketch,
    listed: &[Listed<'_>],
    net: &Net,
    face: usize,
    recovery: &mut Recovery,
) -> Mapping<FaceRegion> {
    let trimmed = || listed.iter().filter(|listed| !listed.ends.is_empty());
    Ok(FaceRegion {
        sketch: solved.id.clone(),
        region: net.region(face, recovery)?,
        crossing_order_assumed: trimmed()
            .flat_map(|listed| &listed.ends)
            .any(|end| end.order.is_some()),
        arc_sense: if trimmed().any(|listed| listed.clockwise) {
            ArcSense::Assumed
        } else {
            ArcSense::Stated
        },
        boundary_inferred: false,
        arrangement_assumed: true,
    })
}
