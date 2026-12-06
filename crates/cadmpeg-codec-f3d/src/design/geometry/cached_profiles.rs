// SPDX-License-Identifier: Apache-2.0

use super::{
    collinear_line_segments, counted_incidence, curve_arrangement_faces, point_distance,
    profile_use_segment, ArrangementFragment, ArrangementRing, ExcludedIsland,
    ProfileBoundarySegment, ProfileGeometryWork,
};
use crate::design::profiles::{SketchProfileBoundaryUse, SketchProfileRegion};
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use std::collections::HashSet;

type CountedRegionRing = (bool, Vec<(SketchEntityUse, [u32; 2])>);

pub(in crate::design) fn matching_region(
    sketch: &Sketch,
    members: &[CountedRegionRing],
    entities: &[SketchEntity],
) -> Option<SketchProfileRegion> {
    let tolerance = sketch.profile_tolerance?;
    let work = ProfileGeometryWork::new();
    let mut selected = None;
    for region in &sketch.regions {
        let SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } = region
        else {
            continue;
        };
        let mut outer = false;
        let mut holes = HashSet::new();
        let mut matches = true;
        for (hole, members) in members {
            if *hole {
                let mut found = None;
                for (index, boundary) in hole_boundaries.iter().enumerate() {
                    if holds(boundary, members, entities, tolerance, &work)?
                        && found.replace(index).is_some()
                    {
                        return None;
                    }
                }
                matches &= found.is_some_and(|index| holes.insert(index));
            } else {
                if outer {
                    return None;
                }
                outer = true;
                matches &= holds(outer_boundary, members, entities, tolerance, &work)?;
            }
        }
        if matches
            && outer
            && holes.len() == hole_boundaries.len()
            && selected.replace(region.clone()).is_some()
        {
            return None;
        }
    }
    selected
}

fn holds(
    boundary: &[SketchProfileBoundaryUse],
    members: &[(SketchEntityUse, [u32; 2])],
    entities: &[SketchEntity],
    tolerance: f64,
    work: &ProfileGeometryWork,
) -> Option<bool> {
    let fragments = boundary
        .iter()
        .map(|usage| ArrangementFragment {
            crossing_join: false,
            curve: SketchEntityUse {
                entity: usage.entity.clone(),
                reversed: usage.reversed,
            },
            coincident: Vec::new(),
            range: Some(usage.parameter_range.endpoints()),
            joint_curves: Vec::new(),
        })
        .collect();
    let ring = ArrangementRing {
        boundary: boundary.to_vec(),
        fragments,
    };
    if counted_incidence::ring_holds(&ring, members, entities, tolerance, work).ok()? {
        return Some(true);
    }
    let mut joined = Vec::<ArrangementFragment>::new();
    for fragment in ring.fragments {
        match joined.last_mut() {
            Some(previous) if previous.curve == fragment.curve => {
                previous.range = ArrangementFragment::joined_range(
                    previous.range,
                    fragment.range,
                    fragment.curve.reversed,
                );
            }
            _ => joined.push(fragment),
        }
    }
    if joined.len() > 1 && joined.first()?.curve == joined.last()?.curve {
        let last = joined.pop()?;
        joined[0].range = ArrangementFragment::joined_range(
            last.range,
            joined[0].range,
            joined[0].curve.reversed,
        );
    }
    let joined = ArrangementRing {
        boundary: ring.boundary,
        fragments: joined,
    };
    counted_incidence::ring_holds(&joined, members, entities, tolerance, work).ok()
}

fn may_be_non_boundary(sketch: &Sketch, entity: &SketchEntity, entities: &[SketchEntity]) -> bool {
    if entity.construction
        || matches!(
            entity.geometry,
            SketchGeometry::Curve(PlanarCurve::Point(_))
        )
    {
        return true;
    }
    let Some(tolerance) = sketch.profile_tolerance else {
        return false;
    };
    if sketch.regions.is_empty() {
        return false;
    }
    let segment = |entity: &SketchEntity| match entity.geometry {
        SketchGeometry::Curve(PlanarCurve::Circle { center, radius }) => {
            Some(ProfileBoundarySegment::Arc {
                center: center.get(),
                radius,
                start_angle: 0.0,
                end_angle: std::f64::consts::TAU,
            })
        }
        _ => profile_use_segment(entity, false),
    };
    let Some(left) = segment(entity) else {
        return false;
    };
    for region in &sketch.regions {
        let SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } = region
        else {
            return false;
        };
        for usage in outer_boundary
            .iter()
            .chain(hole_boundaries.iter().flatten())
        {
            if &usage.entity == entity.id() {
                return false;
            }
            let Some(other) = entities.iter().find(|other| other.id() == &usage.entity) else {
                return false;
            };
            let Some(right) = segment(other) else {
                return false;
            };
            if collinear_line_segments(&left, &right, tolerance)
                .is_some_and(|overlap| overlap > tolerance)
            {
                return false;
            }
            if let (
                ProfileBoundarySegment::Arc {
                    center: a,
                    radius: r,
                    ..
                },
                ProfileBoundarySegment::Arc {
                    center: b,
                    radius: s,
                    ..
                },
            ) = (left, right)
            {
                if point_distance(a, b) <= tolerance && (r.get() - s.get()).abs() <= tolerance {
                    return false;
                }
            }
        }
    }
    true
}

pub(in crate::design) fn prove_non_boundary_curve(
    sketch: &Sketch,
    entity: &SketchEntity,
    entities: &[SketchEntity],
    tolerance: f64,
    parent_work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<bool, CodecError> {
    if entity.construction
        || matches!(
            entity.geometry,
            SketchGeometry::Curve(PlanarCurve::Point(_))
        )
    {
        return Ok(true);
    }
    if !may_be_non_boundary(sketch, entity, entities) {
        return Ok(false);
    }
    let work = ProfileGeometryWork::new();
    let faces = curve_arrangement_faces(sketch, entities, tolerance, &work, ctx, true);
    parent_work.inherit_search_caps(&work);
    let Some(faces) = faces? else {
        return Ok(false);
    };
    Ok(!faces
        .iter()
        .flat_map(|face| std::iter::once(&face.ring).chain(face.holes.iter().flatten()))
        .flat_map(|ring| ring.fragments.iter())
        .any(|fragment| {
            &fragment.curve.entity == entity.id()
                || fragment
                    .coincident
                    .iter()
                    .any(|other| &other.entity == entity.id())
        }))
}

pub(in crate::design) fn exact_member_face(
    sketch: &Sketch,
    entities: &[SketchEntity],
    rings: &[(bool, Vec<SketchEntityUse>)],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<(SketchProfileRegion, bool)>, CodecError> {
    let Some(faces) = curve_arrangement_faces(sketch, entities, tolerance, work, ctx, true)? else {
        crate::design::profile_probe::emit(&sketch.id, None, "exact-arrangement-unavailable", &[]);
        return Ok(None);
    };
    crate::design::profile_probe::emit(
        &sketch.id,
        None,
        "exact-arrangement",
        &[("faces", faces.len()), ("rings", rings.len())],
    );
    let mut selected = None;
    for (face_ordinal, face) in faces.into_iter().enumerate() {
        if face.excluded_island != ExcludedIsland::Absent {
            crate::design::profile_probe::emit(
                &sketch.id,
                None,
                "exact-island-unclassified",
                &[("face", face_ordinal + 1)],
            );
            continue;
        }
        let Some(holes) = &face.holes else {
            crate::design::profile_probe::emit(
                &sketch.id,
                None,
                "exact-holes-unresolved",
                &[("face", face_ordinal + 1)],
            );
            continue;
        };
        if rings.iter().filter(|(hole, _)| !hole).count() != 1 || rings.len() != holes.len() + 1 {
            crate::design::profile_probe::emit(
                &sketch.id,
                None,
                "exact-ring-count-mismatch",
                &[
                    ("face", face_ordinal + 1),
                    ("holes", holes.len()),
                    ("source_rings", rings.len()),
                ],
            );
            continue;
        }
        let mut used = HashSet::new();
        let mut matches = true;
        let mut joined_face = false;
        for (hole, members) in rings {
            let candidates = if *hole {
                holes.iter().enumerate().collect::<Vec<_>>()
            } else {
                vec![(0, &face.ring)]
            };
            let mut found = None;
            for (index, ring) in candidates {
                let charged = members
                    .len()
                    .checked_mul(members.len())
                    .and_then(|count| count.checked_mul(ring.shared_fragments().checked_add(2)?))
                    .is_some_and(|count| work.arrangement.charge_by(count));
                if !charged {
                    work.arrangement_skipped.set(true);
                    crate::design::profile_probe::emit(&sketch.id, None, "exact-work-cap", &[]);
                    return Ok(None);
                }
                let direct = ring.matches_members(members);
                let joined = if direct {
                    false
                } else if let Some(joined) = ring.joined_at_foreign_nodes() {
                    let counted = members
                        .iter()
                        .cloned()
                        .map(|usage| (usage, [1, 1]))
                        .collect::<Vec<_>>();
                    joined.matches_members(members)
                        && counted_incidence::ring_holds(
                            &joined, &counted, entities, tolerance, work,
                        )?
                } else {
                    false
                };
                crate::design::profile_probe::emit(
                    &sketch.id,
                    None,
                    "exact-ring",
                    &[
                        ("face", face_ordinal + 1),
                        ("hole", usize::from(*hole)),
                        ("members", members.len()),
                        ("boundary_curves", ring.curves().count()),
                        ("identity", usize::from(ring.has_curves(members))),
                        ("direction", usize::from(direct)),
                        ("joined", usize::from(joined)),
                    ],
                );
                if direct || joined {
                    joined_face |= joined;
                    if found.replace(index).is_some() {
                        crate::design::profile_probe::emit(
                            &sketch.id,
                            None,
                            "exact-ring-ambiguous",
                            &[],
                        );
                        return Ok(None);
                    }
                }
            }
            match found {
                Some(index) if !*hole || used.insert(index) => {}
                _ => {
                    matches = false;
                    break;
                }
            }
        }
        if matches {
            let Ok(region) = SketchProfileRegion::trimmed(
                face.ring.boundary.clone(),
                holes.iter().map(|ring| ring.boundary.clone()).collect(),
            ) else {
                return Ok(None);
            };
            if selected.replace((region, joined_face)).is_some() {
                crate::design::profile_probe::emit(&sketch.id, None, "exact-face-ambiguous", &[]);
                return Ok(None);
            }
            crate::design::profile_probe::emit(
                &sketch.id,
                None,
                "exact-face-matched",
                &[("face", face_ordinal + 1)],
            );
        }
    }
    crate::design::profile_probe::emit(
        &sketch.id,
        None,
        if selected.is_some() {
            "exact-selected"
        } else {
            "exact-no-face"
        },
        &[],
    );
    Ok(selected)
}

#[cfg(test)]
mod tests;
