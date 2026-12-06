// SPDX-License-Identifier: Apache-2.0
//! Resolve counted partial-curve member rings to atomic regions.

use super::{sketch_profile_member_entity, ScopedExtrudeProfileResolution};
use crate::design::extrude_travel::ExtrudeTravel;
use crate::design::profiles::PlanarProfileRef;
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse};
use crate::records::sketch_geometry::SketchCurveIdentity;
use crate::records::topology::sketch_profile::DesignSketchProfileOperand;
use cadmpeg_core::CodecError;

pub(super) fn resolve(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    resolution: ScopedExtrudeProfileResolution<'_>,
    allow_assumptions: bool,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    let selected = resolve_with_members(
        stream,
        profile,
        sketch,
        curves,
        entities,
        resolution,
        MemberPolicy {
            allow_assumptions,
            skip_non_boundary: false,
        },
    )?;
    if selected.is_some() {
        crate::design::profile_probe::emit(
            &sketch.id,
            Some(profile.record_index),
            "counted-prior-bound",
            &[],
        );
        return Ok(selected);
    }
    crate::design::profile_probe::emit(
        &sketch.id,
        Some(profile.record_index),
        "counted-prior-unbound",
        &[],
    );
    let exact = resolve_exact_faces(
        stream,
        profile,
        sketch,
        curves,
        entities,
        resolution,
        allow_assumptions,
    )?;
    if exact.is_some() || !allow_assumptions {
        return Ok(exact);
    }
    resolve_with_members(
        stream,
        profile,
        sketch,
        curves,
        entities,
        resolution,
        MemberPolicy {
            allow_assumptions,
            skip_non_boundary: true,
        },
    )
}

pub(super) fn resolve_exact_faces(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    resolution: ScopedExtrudeProfileResolution<'_>,
    allow_assumptions: bool,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    let Some(selection) = profile.planar_region_selection() else {
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(profile.entity_id.suffix()) else {
        return Ok(None);
    };
    let trace = |stage: &str, counts: &[(&str, usize)]| {
        crate::design::profile_probe::emit(&sketch.id, Some(profile.record_index), stage, counts);
    };
    let work = crate::design::geometry::ProfileGeometryWork::new();
    let result = (|| {
        let mut found = Vec::new();
        let mut joined = false;
        let mut coincident_direction = false;
        for (selected_ordinal, selected) in selection.selected_regions().into_iter().enumerate() {
            let Some(groups) = selected.resolution() else {
                crate::design::profile_probe::emit(
                    &sketch.id,
                    Some(profile.record_index),
                    "counted-region-coverage-failed",
                    &[],
                );
                return Ok(None);
            };
            for (atomic_ordinal, loops) in groups.into_iter().enumerate() {
                trace(
                    "counted-region-start",
                    &[
                        ("selected_region", selected_ordinal),
                        ("atomic_region", atomic_ordinal),
                        ("rings", loops.len()),
                        ("members", loops.iter().map(|ring| ring.members.len()).sum()),
                    ],
                );
                let mut rings = Vec::new();
                let mut counted = Vec::new();
                for ring in loops {
                    let mut members = Vec::new();
                    let mut pieces = Vec::new();
                    for member in &ring.members {
                        let Some(entity) = sketch_profile_member_entity(
                            stream, owner, member, sketch, curves, entities,
                        ) else {
                            trace("counted-region-identity-missing", &[]);
                            return Ok(None);
                        };
                        let usage = SketchEntityUse {
                            entity: entity.clone(),
                            reversed: member.incidence_flag,
                        };
                        pieces.push((usage.clone(), member.incidence_values.map(u32::from)));
                        members.push(usage);
                    }
                    rings.push((ring.hole, members));
                    counted.push(pieces);
                }
                let (regions, face_joined) =
                    if counted.iter().flatten().all(|(_, words)| *words == [1, 1]) {
                        let Some((region, joined)) =
                            crate::design::geometry::cached_profiles::exact_member_face(
                                sketch,
                                entities,
                                &rings,
                                resolution.linear_tolerance,
                                &work,
                                resolution.ctx,
                            )?
                        else {
                            return Ok(None);
                        };
                        (vec![region], joined)
                    } else {
                        trace(
                            "counted-partial-start",
                            &[
                                ("rings", counted.len()),
                                ("members", counted.iter().map(Vec::len).sum()),
                            ],
                        );
                        let Some(selected) =
                            crate::design::geometry::arrangement_regions_matching_counted_rings(
                                sketch,
                                entities,
                                &counted,
                                &unnamed_curves(curves, sketch, entities),
                                resolution.linear_tolerance,
                                &work,
                                resolution.ctx,
                            )?
                        else {
                            trace("counted-partial-unmatched", &[]);
                            return Ok(None);
                        };
                        trace(
                            "counted-partial-result",
                            &[
                                ("regions", selected.regions.len()),
                                ("identity_unique", usize::from(selected.identity_unique)),
                                ("island_absence", usize::from(selected.island_absence)),
                                (
                                    "crossing_assumed",
                                    usize::from(selected.crossing_runs_assumed()),
                                ),
                            ],
                        );
                        if selected.coincident && !selected.identity_unique && !allow_assumptions
                            || selected.island_absence
                            || selected.crossing_runs_assumed()
                        {
                            return Ok(None);
                        }
                        coincident_direction |= selected.coincident && !selected.identity_unique;
                        let [region] = selected.regions.as_slice() else {
                            trace(
                                "counted-partial-region-count",
                                &[("regions", selected.regions.len())],
                            );
                            return Ok(None);
                        };
                        let holes = match region {
                            crate::design::profiles::SketchProfileRegion::Loops { loops } => {
                                loops.holes().len()
                            }
                            crate::design::profiles::SketchProfileRegion::Trimmed {
                                hole_boundaries,
                                ..
                            } => hole_boundaries.len(),
                        };
                        if rings.iter().filter(|(hole, _)| !hole).count() != 1
                            || rings.iter().filter(|(hole, _)| *hole).count() != holes
                        {
                            trace(
                                "counted-partial-hole-count",
                                &[
                                    ("boundary_holes", holes),
                                    (
                                        "stated_holes",
                                        rings.iter().filter(|(hole, _)| *hole).count(),
                                    ),
                                    (
                                        "stated_exteriors",
                                        rings.iter().filter(|(hole, _)| !hole).count(),
                                    ),
                                ],
                            );
                            return Ok(None);
                        }
                        (selected.regions, selected.joined_rings != 0)
                    };
                joined |= face_joined;
                for region in regions {
                    if found.contains(&region) {
                        trace("counted-region-duplicate", &[("regions", found.len())]);
                        return Ok(None);
                    }
                    found.push(region);
                }
            }
        }
        let selected = PlanarProfileRef::sketch_regions(sketch.id.clone(), found).ok();
        if selected.is_some() && coincident_direction {
            resolution.profile_work.note_coincident_direction_assumed();
        }
        if selected.is_some() && joined {
            resolution.profile_work.note_piece_partition_assumed();
        }
        Ok(selected)
    })();
    resolution.profile_work.inherit_search_caps(&work);
    result
}

#[derive(Clone, Copy)]
struct MemberPolicy {
    allow_assumptions: bool,
    skip_non_boundary: bool,
}

fn resolve_with_members(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    resolution: ScopedExtrudeProfileResolution<'_>,
    MemberPolicy {
        allow_assumptions,
        skip_non_boundary,
    }: MemberPolicy,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    crate::design::profile_probe::counted(&sketch.id, profile);
    let Some(selection) = profile.planar_region_selection() else {
        crate::design::profile_probe::program(
            &sketch.id,
            profile.record_index,
            "guard-prior-selection-unread",
            &[],
        );
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(profile.entity_id.suffix()) else {
        crate::design::profile_probe::program(
            &sketch.id,
            profile.record_index,
            "guard-prior-owner-range",
            &[],
        );
        return Ok(None);
    };
    let Some(regions) = selection.resolution_regions() else {
        crate::design::profile_probe::program(
            &sketch.id,
            profile.record_index,
            "guard-prior-atomic-coverage",
            &[],
        );
        return Ok(None);
    };
    let mut rings = Vec::new();
    let mut skipped = 0usize;
    for (ring_ordinal, region) in regions.into_iter().enumerate() {
        crate::design::profile_probe::program(
            &sketch.id,
            profile.record_index,
            "program-prior-ring-try",
            &[
                ("ring", ring_ordinal as u64),
                ("members", region.members.len() as u64),
            ],
        );
        let mut members = Vec::new();
        for (member_ordinal, member) in region.members.iter().enumerate() {
            crate::design::profile_probe::program(
                &sketch.id,
                profile.record_index,
                "program-prior-member-try",
                &[
                    ("ring", ring_ordinal as u64),
                    ("member", member_ordinal as u64),
                ],
            );
            if skip_non_boundary
                && super::boundary_members::ignorable(
                    stream,
                    owner,
                    (
                        u64::from(member.curve_primary_id.get()),
                        member
                            .curve_secondary_id
                            .map_or(0, |id| u64::from(id.get())),
                    ),
                    sketch,
                    curves,
                    entities,
                    resolution,
                )?
            {
                if !allow_assumptions || skipped != 0 {
                    crate::design::profile_probe::program(
                        &sketch.id,
                        profile.record_index,
                        "guard-prior-skip-policy",
                        &[],
                    );
                    return Ok(None);
                }
                skipped += 1;
                continue;
            }
            let Some(entity) =
                sketch_profile_member_entity(stream, owner, member, sketch, curves, entities)
            else {
                crate::design::profile_probe::program(
                    &sketch.id,
                    profile.record_index,
                    "guard-prior-identity-unresolved",
                    &[],
                );
                return Ok(None);
            };
            members.push((
                SketchEntityUse {
                    entity: entity.clone(),
                    reversed: member.incidence_flag,
                },
                member.incidence_values.map(u32::from),
            ));
        }
        if members.is_empty() {
            crate::design::profile_probe::program(
                &sketch.id,
                profile.record_index,
                "guard-prior-empty-ring",
                &[],
            );
            return Ok(None);
        }
        rings.push(members);
    }
    let Some(selected) = crate::design::geometry::arrangement_regions_matching_counted_rings(
        sketch,
        entities,
        &rings,
        &unnamed_curves(curves, sketch, entities),
        resolution.linear_tolerance,
        resolution.profile_work,
        resolution.ctx,
    )?
    else {
        if skipped != 0 {
            crate::design::profile_probe::program(
                &sketch.id,
                profile.record_index,
                "guard-prior-unmatched-after-skip",
                &[],
            );
            return Ok(None);
        }
        let resolved = crate::design::geometry::member_loop_union::resolve_rings(
            sketch,
            entities,
            &rings,
            resolution.linear_tolerance,
            resolution.profile_work,
            resolution.ctx,
        )?
        .and_then(|regions| PlanarProfileRef::sketch_regions(sketch.id.clone(), regions).ok());
        if resolved.is_none() {
            crate::design::profile_probe::program(
                &sketch.id,
                profile.record_index,
                "guard-prior-union-unmatched",
                &[],
            );
        }
        return Ok(resolved);
    };
    let crossing_runs_assumed = selected.crossing_runs_assumed();
    if !allow_assumptions
        && ((selected.coincident && !selected.identity_unique)
            || selected.island_absence
            || crossing_runs_assumed)
    {
        crate::design::profile_probe::program(
            &sketch.id,
            profile.record_index,
            "guard-prior-assumption-policy",
            &[],
        );
        return Ok(None);
    }
    let resolved = PlanarProfileRef::sketch_regions(sketch.id.clone(), selected.regions).ok();
    if resolved.is_some() {
        if skipped != 0 {
            if !selected.identity_unique || selected.island_absence || crossing_runs_assumed {
                crate::design::profile_probe::program(
                    &sketch.id,
                    profile.record_index,
                    "guard-prior-skipped-proof",
                    &[],
                );
                return Ok(None);
            }
            resolution.profile_work.note_non_boundary_member_skipped();
        }
        if crossing_runs_assumed {
            resolution.profile_work.note_crossing_runs_assumed();
        }
        if selected.coincident && (allow_assumptions || !selected.identity_unique) {
            resolution.profile_work.note_coincident_direction_assumed();
        }
        if selected.island_absence {
            resolution.profile_work.note_island_absence_assumed();
        }
        if selected.joined_rings != 0 {
            resolution.profile_work.note_piece_partition_assumed();
        }
    }
    Ok(resolved)
}

/// The entities of `sketch` whose curve records carry tail marker `1`. A
/// counted region member list never names them.
fn unnamed_curves(
    curves: &[SketchCurveIdentity],
    sketch: &Sketch,
    entities: &[SketchEntity],
) -> std::collections::HashSet<cadmpeg_ir::design::ids::SketchEntityId> {
    let marked = curves
        .iter()
        .filter(|curve| curve.tail_marker == Some(1))
        .map(|curve| curve.id.as_str())
        .collect::<std::collections::HashSet<_>>();
    entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id)
        .filter(|entity| {
            entity
                .native_ref
                .as_deref()
                .is_some_and(|native| marked.contains(native))
        })
        .map(|entity| entity.id().clone())
        .collect()
}

/// The regions that the certified Extrude transition selects, when every
/// curve that the counted member rings name bounds one of them.
///
/// A ring names the curves of one face of the arrangement that omits the
/// curves with tail marker `1`; a face that such a curve splits is several
/// atomic regions, and no atomic region has the ring's curves. The transition
/// certificate (the far cap of a Join or `NewBody`, the removed planes of a
/// Cut) fixes the atomic regions that the Extrude takes; each named curve
/// has to bound one of them. A selection that names a curve identity the
/// Sketch no longer holds is left to the stale-identity rule.
pub(super) fn resolve_certified(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    resolution: ScopedExtrudeProfileResolution<'_>,
    states: (i64, i64),
    sweep: &ExtrudeTravel,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    let Some(selection) = &profile.region_selection else {
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(profile.entity_id.suffix()) else {
        return Ok(None);
    };
    let Some(regions) = selection.resolution_regions() else {
        return Ok(None);
    };
    let mut named = Vec::new();
    for region in regions {
        for member in &region.members {
            let has_identity = curves.iter().any(|curve| {
                crate::ids::native_stream(&curve.id) == Some(stream)
                    && curve.owner_reference == Some(owner)
                    && curve.primary_id.get() == u64::from(member.curve_primary_id.get())
            });
            if !has_identity {
                return Ok(None);
            }
            let Some(entity) = sketch_profile_member_entity(
                stream,
                owner,
                member,
                sketch,
                curves,
                resolution.entities,
            ) else {
                return Ok(None);
            };
            named.push(vec![entity.clone()]);
        }
    }
    if named.is_empty() {
        return Ok(None);
    }
    Ok(super::stored_loop_cap::certified_regions_bounded_by(
        sketch, &named, resolution, states, sweep,
    )?
    .filter(|(_, losses)| losses.is_empty())
    .map(|(profile, _)| profile))
}

pub(super) fn resolve_stale(
    stream: &str,
    profile: &DesignSketchProfileOperand,
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    resolution: ScopedExtrudeProfileResolution<'_>,
    states: (i64, i64),
    sweep: &ExtrudeTravel,
) -> Result<Option<PlanarProfileRef>, CodecError> {
    let Some(selection) = profile.planar_region_selection() else {
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(profile.entity_id.suffix()) else {
        return Ok(None);
    };
    let mut stale = false;
    let Some(regions) = selection.resolution_regions() else {
        return Ok(None);
    };
    let mut owned = Vec::new();
    for region in regions {
        let mut members = Vec::new();
        for member in &region.members {
            let has_identity = curves.iter().any(|curve| {
                crate::ids::native_stream(&curve.id) == Some(stream)
                    && curve.owner_reference == Some(owner)
                    && curve.primary_id.get() == u64::from(member.curve_primary_id.get())
            });
            if has_identity {
                let Some(entity) = sketch_profile_member_entity(
                    stream,
                    owner,
                    member,
                    sketch,
                    curves,
                    resolution.entities,
                ) else {
                    return Ok(None);
                };
                members.push(entity.clone());
            } else {
                stale = true;
            }
        }
        owned.push(members);
    }
    if !stale {
        return Ok(None);
    }
    let Some(candidate) =
        super::cap_regions::compact::removed_candidate(sketch, resolution, states, sweep)?
    else {
        return Ok(None);
    };
    let PlanarProfileRef::SketchRegions { regions, .. } = &candidate else {
        return Ok(None);
    };
    if regions.len() != owned.len() {
        return Ok(None);
    }
    let mut assignments = vec![None; owned.len()];
    for index in 0..owned.len() {
        let mut visited = vec![false; owned.len()];
        if !assign_region(index, &owned, regions, &mut assignments, &mut visited) {
            return Ok(None);
        }
    }
    Ok(Some(candidate))
}

fn assign_region(
    index: usize,
    owned: &[Vec<cadmpeg_ir::design::ids::SketchEntityId>],
    regions: &[crate::design::profiles::SketchProfileRegion],
    assignments: &mut [Option<usize>],
    visited: &mut [bool],
) -> bool {
    for (target, region) in regions.iter().enumerate() {
        let crate::design::profiles::SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } = region
        else {
            continue;
        };
        if visited[target]
            || !owned[index].iter().all(|entity| {
                outer_boundary
                    .iter()
                    .chain(hole_boundaries.iter().flatten())
                    .any(|use_| &use_.entity == entity)
            })
        {
            continue;
        }
        visited[target] = true;
        if assignments[target]
            .is_none_or(|previous| assign_region(previous, owned, regions, assignments, visited))
        {
            assignments[target] = Some(index);
            return true;
        }
    }
    false
}
