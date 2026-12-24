// SPDX-License-Identifier: Apache-2.0
//! Resolve stored profile rings of which one crosses another one, runs along a
//! line and back, or lists a shortened line that lies on another line.

use super::cap_regions::sample_points;
use super::own_rings::{extrude_rings, region, whole_curve_joined, Ring, StoredRings};
use super::{DesignParameterScope, ScopedExtrudeProfileResolution, SketchCurveSelectionResolution};
use crate::design::geometry::{
    boundary_use_carrier, boundary_walk_holds, islanded_sketch_regions, point_on_sketch_entity,
    point_segment_distance, sketch_entity_endpoints, BoundaryCarrier,
};
use crate::design::profiles::{PlanarProfileRef, SketchProfileRegion};
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::math::Point2;
use std::collections::HashSet;

/// The profile that stored rings state.
pub(super) struct RingAreas {
    pub(super) profile: PlanarProfileRef,
    /// Whether a ring has a spur.
    pub(super) spur: bool,
    /// Whether a ring lists a line that lies on another line of the ring and
    /// does not have its stored piece count.
    pub(super) overlap: bool,
}

/// Read the area of the one profile that `scope` stores.
pub(super) fn of_extrude(
    scope: &DesignParameterScope,
    selection: &SketchCurveSelectionResolution<'_>,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<RingAreas>, CodecError> {
    match extrude_rings(scope, selection, resolution.entities) {
        Some(stored) => resolve(stored, resolution),
        None => Ok(None),
    }
}

/// The areas of `stored`. `None` when a ring does not close with its stored
/// pieces, apart from its spurs and its overlapping lines.
pub(super) fn resolve(
    (sketch, stored): StoredRings<'_>,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<RingAreas>, CodecError> {
    let mut regions = Vec::new();
    let mut spur = false;
    let mut overlap = false;
    for rings in stored {
        let mut walks = Vec::new();
        let mut overlapping = Vec::new();
        for ring in rings {
            let Some((ring, lines)) = without_overlaps(ring, resolution)? else {
                return Ok(None);
            };
            overlapping.extend(lines);
            let Some((ring, found)) = without_spurs(ring, resolution) else {
                return Ok(None);
            };
            spur |= found;
            walks.push(ring);
        }
        let selected = match region(&walks, sketch, resolution)? {
            Some(region) => vec![region],
            None => match crossed_area(&walks, sketch, resolution)? {
                Some(regions) => regions,
                None => return Ok(None),
            },
        };
        if !overlapping
            .iter()
            .all(|line| runs_on_boundary(*line, &selected, resolution))
        {
            return Ok(None);
        }
        overlap |= !overlapping.is_empty();
        for region in selected {
            if !regions.contains(&region) {
                regions.push(region);
            }
        }
    }
    Ok(PlanarProfileRef::sketch_regions(sketch.id.clone(), regions)
        .ok()
        .map(|profile| RingAreas {
            profile,
            spur,
            overlap,
        }))
}

type LineEnds = (Point2, Point2);

/// `ring` without the lines that `overlapping_line` finds, and these lines.
/// `None` when the search reaches the work cap.
fn without_overlaps(
    mut ring: Ring,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<(Ring, Vec<LineEnds>)>, CodecError> {
    let mut lines = Vec::new();
    loop {
        let count = ring.len();
        if !resolution.profile_work.charge_walks(count.checked_mul(count)) {
            return Ok(None);
        }
        let Some((member, line)) = overlapping_line(&ring, resolution)? else {
            return Ok(Some((ring, lines)));
        };
        ring.remove(member);
        lines.push(line);
    }
}

/// A line of `ring` that stores several pieces, that lies on a longer line of
/// the ring, and that no end of a listed curve divides.
fn overlapping_line(
    ring: &[(SketchEntityUse, [u32; 2])],
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<(usize, LineEnds)>, CodecError> {
    let ScopedExtrudeProfileResolution {
        entities,
        linear_tolerance: tolerance,
        ctx,
        ..
    } = resolution;
    let line = |use_: &SketchEntityUse| match &named(use_, entities)?.geometry {
        SketchGeometry::Curve(PlanarCurve::Line { start, end }) => Some((start.get(), end.get())),
        _ => None,
    };
    let mut ends = Vec::new();
    for (use_, _) in ring {
        if let Some(entity) = named(use_, entities) {
            ends.extend(sketch_entity_endpoints(entity, ctx)?.into_iter().flatten());
        }
    }
    for (member, (use_, [_, pieces])) in ring.iter().enumerate() {
        let Some((start, end)) = line(use_).filter(|_| *pieces > 1) else {
            continue;
        };
        let lies_on_longer = ring.iter().any(|(other, _)| {
            other.entity != use_.entity
                && line(other).is_some_and(|longer| {
                    distance(longer.0, longer.1) > distance(start, end) + tolerance
                        && point_segment_distance(start, longer) <= tolerance
                        && point_segment_distance(end, longer) <= tolerance
                })
        });
        let divided = ends.iter().any(|point| {
            distance(*point, start) > tolerance
                && distance(*point, end) > tolerance
                && point_segment_distance(*point, (start, end)) <= tolerance
        });
        if lies_on_longer && !divided {
            return Ok(Some((member, (start, end))));
        }
    }
    Ok(None)
}

/// Whether the line `(start, end)` lies on one boundary piece of `regions`.
fn runs_on_boundary(
    (start, end): LineEnds,
    regions: &[SketchProfileRegion],
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> bool {
    let tolerance = resolution.linear_tolerance;
    regions
        .iter()
        .filter_map(|region| match region {
            SketchProfileRegion::Trimmed {
                outer_boundary,
                hole_boundaries,
            } => Some(
                outer_boundary
                    .iter()
                    .chain(hole_boundaries.iter().flatten()),
            ),
            SketchProfileRegion::Loops { .. } => None,
        })
        .flatten()
        .any(|use_| {
            let Some(BoundaryCarrier::Line { start: from, end: to }) =
                boundary_use_carrier(use_, resolution.entities)
            else {
                return false;
            };
            [start, end]
                .into_iter()
                .all(|point| point_segment_distance(point, (from, to)) <= tolerance)
        })
}

/// A line that a ring names whole, from its first end to its last end in the
/// direction of the ring.
struct WholeLine {
    member: usize,
    from: Point2,
    to: Point2,
}

/// `ring` without its spurs, and whether it has one. The part of a longer line
/// that a spur leaves is a piece of that line, which the spur's foot cuts in
/// two. `None` when the search reaches the work cap.
fn without_spurs(
    mut ring: Ring,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Option<(Ring, bool)> {
    let mut found = false;
    loop {
        let count = ring.len();
        if !resolution.profile_work.charge_walks(count.checked_mul(count)) {
            return None;
        }
        let Some((shorter, longer, piece)) = spur(&ring, resolution) else {
            return Some((ring, found));
        };
        found = true;
        ring[longer].1 = [piece, 2];
        ring.remove(shorter);
    }
}

/// The shorter and the longer line of a spur of `ring`, and the ordinal of the
/// piece of the longer line outside the spur. The ring goes along one line to
/// its tip and back along the other one. Another curve of the ring reaches the
/// foot of the spur, and none reaches the tip.
fn spur(
    ring: &[(SketchEntityUse, [u32; 2])],
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Option<(usize, usize, u32)> {
    let ScopedExtrudeProfileResolution {
        entities,
        linear_tolerance: tolerance,
        ..
    } = resolution;
    let lines = ring
        .iter()
        .enumerate()
        .filter(|(_, (_, piece))| *piece == [1, 1])
        .filter_map(|(member, (use_, _))| {
            let SketchGeometry::Curve(PlanarCurve::Line { start, end }) =
                &named(use_, entities)?.geometry
            else {
                return None;
            };
            let (from, to) = if use_.reversed {
                (end.get(), start.get())
            } else {
                (start.get(), end.get())
            };
            Some(WholeLine { member, from, to })
        })
        .collect::<Vec<_>>();
    for incoming in &lines {
        for outgoing in &lines {
            let tip = incoming.to;
            if incoming.member == outgoing.member || distance(tip, outgoing.from) > tolerance {
                continue;
            }
            let (there, back) = (distance(incoming.from, tip), distance(outgoing.to, tip));
            let (shorter, foot, longer, far, tip_is_last) = if there < back {
                (incoming, incoming.from, outgoing, outgoing.to, false)
            } else {
                (outgoing, outgoing.to, incoming, incoming.from, true)
            };
            if there.min(back) <= tolerance
                || (there - back).abs() <= tolerance
                || point_segment_distance(foot, (tip, far)) > tolerance
            {
                continue;
            }
            let others = ring
                .iter()
                .enumerate()
                .filter(|(member, _)| *member != shorter.member && *member != longer.member)
                .map(|(_, (use_, _))| named(use_, entities))
                .collect::<Option<Vec<_>>>()?;
            let reached = |point: Point2| {
                others
                    .iter()
                    .any(|entity| point_on_sketch_entity(point, entity, tolerance))
            };
            if reached(tip) || !reached(foot) {
                continue;
            }
            // Pieces follow the parameter direction of the line.
            let tip_is_end = tip_is_last != ring[longer.member].0.reversed;
            return Some((
                shorter.member,
                longer.member,
                if tip_is_end { 1 } else { 2 },
            ));
        }
    }
    None
}

fn named<'a>(use_: &SketchEntityUse, entities: &'a [SketchEntity]) -> Option<&'a SketchEntity> {
    entities.iter().find(|entity| entity.id() == &use_.entity)
}

fn distance(left: Point2, right: Point2) -> f64 {
    (left.u - right.u).hypot(left.v - right.v)
}

/// The regions inside the first of `rings` and outside the other ones, where
/// each ring closes by itself with its stored pieces. `None` when a hole ring
/// takes nothing from the inside of the exterior ring.
fn crossed_area(
    rings: &[Ring],
    sketch: &Sketch,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<Vec<SketchProfileRegion>>, CodecError> {
    let ScopedExtrudeProfileResolution {
        entities,
        linear_tolerance: tolerance,
        profile_work: work,
        ctx,
        ..
    } = resolution;
    if rings.len() < 2 {
        return Ok(None);
    }
    let mut listed = HashSet::new();
    let mut walks = Vec::new();
    for ring in rings {
        let curves = ring
            .iter()
            .map(|(use_, _)| &use_.entity)
            .collect::<HashSet<_>>();
        if curves.iter().any(|curve| listed.contains(curve)) {
            return Ok(None);
        }
        listed.extend(curves);
        let Some(SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        }) = region(std::slice::from_ref(ring), sketch, resolution)?
        else {
            return Ok(None);
        };
        if !hole_boundaries.is_empty() {
            return Ok(None);
        }
        walks.push(outer_boundary);
    }
    let own = entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id && listed.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    let Some(found) = islanded_sketch_regions(sketch, &own, tolerance, work, ctx)? else {
        return Ok(None);
    };
    let faces = found
        .iter()
        .map(|part| part.face.clone())
        .collect::<Vec<_>>();
    let Some(samples) = sample_points(&faces, tolerance) else {
        return Ok(None);
    };
    let mut taken = rings.iter().map(|_| false).collect::<Vec<_>>();
    let mut regions = Vec::new();
    for (part, (point, _)) in found.iter().zip(samples) {
        let Some(sides) = walks
            .iter()
            .map(|walk| boundary_walk_holds(walk, &own, point, tolerance))
            .collect::<Option<Vec<_>>>()
        else {
            return Ok(None);
        };
        if !sides[0] {
            continue;
        }
        if sides[1..].contains(&true) {
            for (taken, side) in taken.iter_mut().zip(&sides) {
                *taken |= *side;
            }
            continue;
        }
        let (Some(outer), Some(holes)) = (
            whole_curve_joined(&part.face.boundary),
            part.islands.as_ref().and_then(|islands| {
                islands
                    .iter()
                    .map(|walk| whole_curve_joined(walk))
                    .collect::<Option<Vec<_>>>()
            }),
        ) else {
            return Ok(None);
        };
        if work
            .trimmed_sketch_region(sketch, entities, &outer, &holes, tolerance)
            .is_none()
        {
            return Ok(None);
        }
        let Ok(region) = SketchProfileRegion::trimmed(outer, holes) else {
            return Ok(None);
        };
        regions.push(region);
    }
    if regions.is_empty() || taken[1..].contains(&false) {
        return Ok(None);
    }
    Ok(Some(regions))
}
