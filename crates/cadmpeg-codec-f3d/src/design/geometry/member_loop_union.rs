// SPDX-License-Identifier: Apache-2.0
//! Preserve a complete exterior loop across subdivisions by other sketch lines.

use super::{
    bounds_meet, curve_arrangement_faces, CodecError, DecodeContext, ExcludedIsland, Point2,
    ProfileGeometryWork, SketchArrangementFace,
};
use crate::design::sketches::SketchGeometry;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use std::collections::HashSet;

mod incidence;

/// Whether the piece that each entry of a group's first region names lies on
/// `boundary`. `first` pairs each entry's curve with its piece ordinal and
/// piece count, and the other curves of the region divide each line into
/// pieces.
pub(in crate::design) fn first_region_pieces_lie_on_boundary(
    entities: &[crate::design::sketches::SketchEntity],
    first: &[(cadmpeg_ir::sketches::SketchEntityId, [u32; 2])],
    boundary: &[crate::design::profiles::SketchProfileBoundaryUse],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<bool, CodecError> {
    let named = first.iter().map(|(id, _)| id).collect::<HashSet<_>>();
    let selected = entities
        .iter()
        .filter(|entity| named.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    if selected.len() != named.len() {
        return Ok(false);
    }
    let members = first
        .iter()
        .map(|(id, fields)| {
            (
                crate::design::sketches::SketchEntityUse {
                    entity: id.clone(),
                    reversed: false,
                },
                *fields,
            )
        })
        .collect::<Vec<_>>();
    incidence::lie_on_boundary(&selected, &members, boundary, tolerance, work, ctx)
}

pub(in crate::design) fn resolve_rings(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
    rings: &[Vec<(crate::design::sketches::SketchEntityUse, [u32; 2])>],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<Vec<crate::design::profiles::SketchProfileRegion>>, CodecError> {
    for ring in rings {
        eprintln!(
            "REGION2 {} resolve_rings ring members={}",
            line!(),
            ring.len()
        );
        for (use_, _) in ring {
            eprintln!(
                "REGION2 {} resolve_rings member incidence_values_some={} reversed={}",
                line!(),
                true,
                use_.reversed
            );
        }
    }

    eprintln!(
        "REGION2 {} resolve_rings entry rings={} entities={}",
        line!(),
        rings.len(),
        entities.len()
    );

    use crate::design::profiles::SketchProfileRegion;
    if !supports_entities(sketch, entities) {
        {
            eprintln!(
                "REGION2 {} resolve_rings reject count={}",
                line!(),
                rings.len()
            );
            return Ok(None);
        };
    }
    if let [program] = rings {
        return resolve(sketch, entities, program, tolerance, work, ctx);
    }
    let mut ring_faces = Vec::new();
    for program in rings {
        let named = program
            .iter()
            .map(|(use_, _)| &use_.entity)
            .collect::<HashSet<_>>();
        let selected = entities
            .iter()
            .filter(|entity| named.contains(entity.id()))
            .cloned()
            .collect::<Vec<_>>();
        let Some(regions) = resolve(sketch, &selected, program, tolerance, work, ctx)? else {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        };
        if regions.len() != 1 {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        }
        let faces = region2_geometric!(
            "resolve_rings",
            rings.len(),
            curve_arrangement_faces(sketch, &selected, tolerance, work, ctx, true)?
        );
        if faces.len() != 1 {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        }
        ring_faces.extend(faces);
    }
    let cost = ring_faces
        .iter()
        .try_fold(0usize, |count, face| count.checked_add(face.polyline.len()))
        .and_then(|count| count.checked_mul(count))
        .and_then(|count| count.checked_mul(4));
    if !cost.is_some_and(|cost| work.arrangement.charge_by(cost)) {
        work.arrangement_skipped.set(true);
        {
            eprintln!(
                "REGION2 {} resolve_rings reject count={}",
                line!(),
                rings.len()
            );
            return Ok(None);
        };
    }
    let exteriors = ring_faces
        .iter()
        .enumerate()
        .filter(|(index, outer)| {
            ring_faces.iter().enumerate().all(|(other, inner)| {
                index == &other
                    || super::polygon_strictly_contains(&outer.polyline, &inner.polyline)
            })
        })
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    let [exterior] = exteriors.as_slice() else {
        {
            eprintln!(
                "REGION2 {} resolve_rings reject count={}",
                line!(),
                rings.len()
            );
            return Ok(None);
        };
    };
    let holes = ring_faces
        .iter()
        .enumerate()
        .filter(|(index, _)| index != exterior)
        .collect::<Vec<_>>();
    for (index, (_, left)) in holes.iter().enumerate() {
        for (_, right) in &holes[index + 1..] {
            if super::polygon_edges(&left.polyline).any(|a| {
                super::polygon_edges(&right.polyline).any(|b| super::segments_intersect(a, b))
            }) || super::polygon_strictly_contains(&left.polyline, &right.polyline)
                || super::polygon_strictly_contains(&right.polyline, &left.polyline)
            {
                {
                    eprintln!(
                        "REGION2 {} resolve_rings reject count={}",
                        line!(),
                        rings.len()
                    );
                    return Ok(None);
                };
            }
        }
    }
    let hole_ids = rings
        .iter()
        .enumerate()
        .filter(|(index, _)| index != exterior)
        .flat_map(|(_, ring)| ring.iter().map(|(use_, _)| &use_.entity))
        .collect::<HashSet<_>>();
    let exterior_entities = entities
        .iter()
        .filter(|entity| !hole_ids.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    let Some(mut regions) = resolve(
        sketch,
        &exterior_entities,
        &rings[*exterior],
        tolerance,
        work,
        ctx,
    )?
    else {
        {
            eprintln!(
                "REGION2 {} resolve_rings reject count={}",
                line!(),
                rings.len()
            );
            return Ok(None);
        };
    };
    let faces = region2_geometric!(
        "resolve_rings",
        rings.len(),
        curve_arrangement_faces(sketch, &exterior_entities, tolerance, work, ctx, true)?
    );
    for (_, hole) in holes {
        let mut owners = Vec::new();
        for (index, region) in regions.iter().enumerate() {
            let SketchProfileRegion::Trimmed { outer_boundary, .. } = region else {
                {
                    eprintln!(
                        "REGION2 {} resolve_rings reject count={}",
                        line!(),
                        rings.len()
                    );
                    return Ok(None);
                };
            };
            let Some(face) = faces
                .iter()
                .find(|face| face.ring.boundary.as_slice() == outer_boundary.as_slice())
            else {
                {
                    eprintln!(
                        "REGION2 {} resolve_rings reject count={}",
                        line!(),
                        rings.len()
                    );
                    return Ok(None);
                };
            };
            if !face
                .polyline
                .len()
                .checked_mul(hole.polyline.len())
                .is_some_and(|cost| work.arrangement.charge_by(cost))
            {
                work.arrangement_skipped.set(true);
                {
                    eprintln!(
                        "REGION2 {} resolve_rings reject count={}",
                        line!(),
                        rings.len()
                    );
                    return Ok(None);
                };
            }
            if super::polygon_strictly_contains(&face.polyline, &hole.polyline)
                && hole
                    .polyline
                    .iter()
                    .all(|point| face.holds(*point, tolerance) == Some(true))
            {
                owners.push(index);
            }
        }
        let [owner] = owners.as_slice() else {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        };
        let SketchProfileRegion::Trimmed {
            hole_boundaries, ..
        } = &mut regions[*owner]
        else {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        };
        let Ok(boundary) = hole.ring.boundary.clone().try_into() else {
            {
                eprintln!(
                    "REGION2 {} resolve_rings reject count={}",
                    line!(),
                    rings.len()
                );
                return Ok(None);
            };
        };
        hole_boundaries.push(boundary);
    }
    Ok(Some(regions))
}

pub(in crate::design) fn resolve(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
    program: &[(crate::design::sketches::SketchEntityUse, [u32; 2])],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<Vec<crate::design::profiles::SketchProfileRegion>>, CodecError> {
    eprintln!(
        "REGION2 {} resolve entry members={} entities={}",
        line!(),
        program.len(),
        entities.len()
    );

    if !supports_entities(sketch, entities) {
        {
            eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
            return Ok(None);
        };
    }
    let members = program
        .iter()
        .map(|(use_, _)| use_.clone())
        .collect::<Vec<_>>();
    let named = members
        .iter()
        .map(|use_| &use_.entity)
        .collect::<HashSet<_>>();
    let selected = entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id && named.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    if selected.len() != named.len() {
        {
            eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
            return Ok(None);
        };
    }
    let selected_faces = region2_geometric!(
        "resolve",
        program.len(),
        curve_arrangement_faces(sketch, &selected, tolerance, work, ctx, true)?
    );
    let mut matching = selected_faces
        .iter()
        .filter(|face| face.ring.has_curves(&members));
    let selection = region2_geometric!("resolve", program.len(), matching.next());
    if matching.next().is_some()
        || !selection.ring.matches_members(&members)
        || selection
            .holes
            .as_ref()
            .is_none_or(|holes| !holes.is_empty())
        || selection.excluded_island != ExcludedIsland::Absent
    {
        {
            eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
            return Ok(None);
        };
    }
    if !incidence::validate(
        &selected,
        program,
        &selection.ring.boundary,
        tolerance,
        work,
        ctx,
    )? {
        {
            eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
            return Ok(None);
        };
    }
    let faces = region2_geometric!(
        "resolve",
        program.len(),
        curve_arrangement_faces(sketch, entities, tolerance, work, ctx, true)?
    );
    let mut regions = Vec::new();
    for face in &faces {
        if !bounds_meet(face.bounds, selection.bounds, tolerance) {
            {
                eprintln!(
                    "REGION2 {} resolve continue members={} entities={}",
                    line!(),
                    program.len(),
                    entities.len()
                );
                continue;
            }
        }
        if face.holes.as_ref().is_none_or(|holes| !holes.is_empty())
            || face.excluded_island != ExcludedIsland::Absent
        {
            {
                eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
                return Ok(None);
            };
        }
        let Some(inside) = interior_side(face, selection, tolerance, work) else {
            {
                eprintln!("REGION2 {} resolve reject count={}", line!(), program.len());
                return Ok(None);
            };
        };
        if !inside {
            eprintln!(
                "REGION2 {} resolve outside candidates={} matched={}",
                line!(),
                faces.len(),
                regions.len()
            );
        }
        if inside {
            regions.push(region2_geometric!(
                "resolve",
                program.len(),
                crate::design::profiles::SketchProfileRegion::trimmed(
                    face.ring.boundary.clone(),
                    Vec::new(),
                )
                .ok()
            ));
        }
    }
    eprintln!(
        "REGION2 {} resolve matched={} candidates={}",
        line!(),
        regions.len(),
        faces.len()
    );
    Ok((!regions.is_empty()).then_some(regions))
}

fn supports_entities(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
) -> bool {
    eprintln!(
        "REGION2 {} supports_entities entry entities={}",
        line!(),
        entities.len()
    );

    entities.iter().all(|entity| {
        entity.sketch != sketch.id
            || entity.construction
            || matches!(
                &entity.geometry,
                SketchGeometry::Curve(PlanarCurve::Line { .. } | PlanarCurve::Point(_))
            )
    })
}

fn interior_side(
    face: &SketchArrangementFace,
    selection: &SketchArrangementFace,
    tolerance: f64,
    work: &ProfileGeometryWork,
) -> Option<bool> {
    eprintln!(
        "REGION2 {} interior_side entry points={} selection_points={}",
        line!(),
        face.polyline.len(),
        selection.polyline.len()
    );

    let n = face.polyline.len();
    if n < 3 {
        {
            eprintln!(
                "REGION2 {} interior_side reject points={} selection_points={}",
                line!(),
                face.polyline.len(),
                selection.polyline.len()
            );
            return None;
        };
    }
    for index in 0..n {
        if !face
            .pieces
            .len()
            .checked_add(selection.pieces.len())
            .is_some_and(|count| work.arrangement.charge_by(count))
        {
            work.arrangement_skipped.set(true);
            {
                eprintln!(
                    "REGION2 {} interior_side reject points={} selection_points={}",
                    line!(),
                    face.polyline.len(),
                    selection.polyline.len()
                );
                return None;
            };
        }
        let [a, b, c] = [
            face.polyline[index],
            face.polyline[(index + 1) % n],
            face.polyline[(index + 2) % n],
        ];
        let point = Point2::new(
            a.u / 3.0 + b.u / 3.0 + c.u / 3.0,
            a.v / 3.0 + b.v / 3.0 + c.v / 3.0,
        );
        if point.u.is_finite() && point.v.is_finite() && face.holds(point, tolerance) == Some(true)
        {
            if let Some(side) = selection.holds(point, tolerance) {
                return Some(side);
            }
        }
    }
    eprintln!("REGION2 {} interior_side exhausted points={}", line!(), n);
    None
}

#[cfg(test)]
mod tests;
