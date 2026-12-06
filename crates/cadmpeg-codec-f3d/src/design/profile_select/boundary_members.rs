// SPDX-License-Identifier: Apache-2.0

use super::{
    profile_curve_selection_candidates, EntitySelectionPathResolution,
    ScopedExtrudeProfileResolution,
};
use crate::design::profiles::{PlanarProfileRef, ProfileRef};
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use crate::records::sketch_geometry::SketchCurveIdentity;
use crate::records::topology::construction::DesignConstructionOperandGroup;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;

pub(super) fn ignorable(
    stream: &str,
    owner: u32,
    (primary, secondary): (u64, u64),
    sketch: &Sketch,
    curves: &[SketchCurveIdentity],
    entities: &[SketchEntity],
    scoped: ScopedExtrudeProfileResolution<'_>,
) -> Result<bool, CodecError> {
    let mut matching = curves.iter().filter(|curve| {
        crate::ids::native_stream(&curve.id) == Some(stream)
            && curve.owner_reference == Some(owner)
            && curve.primary_id.get() == primary
            && (secondary == 0 || curve.secondary_id == secondary)
    });
    let Some(curve) = matching.next() else {
        let point = crate::ids::neutral_sketch_point_id(&sketch.id, primary);
        let is_point = secondary == 0
            && entities.iter().any(|entity| {
                entity.sketch == sketch.id
                    && entity.id() == &point
                    && matches!(
                        entity.geometry,
                        SketchGeometry::Curve(PlanarCurve::Point(_))
                    )
            });
        crate::design::profile_probe::emit(
            &sketch.id,
            None,
            if is_point {
                "omission-point-confirmed"
            } else {
                "omission-identity-unknown"
            },
            &[],
        );
        return Ok(is_point);
    };
    if matching.next().is_some() {
        crate::design::profile_probe::emit(&sketch.id, None, "omission-identity-ambiguous", &[]);
        return Ok(false);
    }
    if curve.construction == Some(true) {
        crate::design::profile_probe::emit(
            &sketch.id,
            None,
            "omission-construction-confirmed",
            &[],
        );
        return Ok(true);
    }
    let id =
        crate::ids::neutral_sketch_curve_id(&sketch.id, curve.primary_id.get(), curve.secondary_id);
    let Some(entity) = entities
        .iter()
        .find(|entity| entity.sketch == sketch.id && entity.id() == &id)
    else {
        crate::design::profile_probe::emit(&sketch.id, None, "omission-curve-not-projected", &[]);
        return Ok(false);
    };
    crate::design::geometry::cached_profiles::prove_non_boundary_curve(
        sketch,
        entity,
        entities,
        scoped.linear_tolerance,
        scoped.profile_work,
        scoped.ctx,
    )
}

pub(super) fn resolve(
    group: &DesignConstructionOperandGroup,
    resolution: &EntitySelectionPathResolution<'_>,
    scoped: ScopedExtrudeProfileResolution<'_>,
    allow_skip: bool,
) -> Result<Option<ProfileRef>, CodecError> {
    let work = crate::design::geometry::ProfileGeometryWork::new();
    let result = resolve_with_work(group, resolution, scoped, allow_skip, &work);
    scoped.profile_work.inherit_search_caps(&work);
    result
}

fn resolve_with_work(
    group: &DesignConstructionOperandGroup,
    resolution: &EntitySelectionPathResolution<'_>,
    scoped: ScopedExtrudeProfileResolution<'_>,
    allow_skip: bool,
    work: &crate::design::geometry::ProfileGeometryWork,
) -> Result<Option<ProfileRef>, CodecError> {
    let Some(stream) = crate::ids::native_stream(&group.id) else {
        return Ok(None);
    };
    let Some((id, candidates)) =
        profile_curve_selection_candidates(group, stream, resolution, true, true)
    else {
        let selections = resolution
            .profile_curves
            .iter()
            .filter(|selection| {
                crate::ids::native_stream(&selection.id) == Some(stream)
                    && selection.scope_record_index == group.scope_record_index
                    && selection.group_record_index == group.record_index
            })
            .collect::<Vec<_>>();
        let mut placements = resolution.placements.iter().filter(|placement| {
            crate::ids::native_stream(&placement.id) == Some(stream)
                && selections.iter().any(|selection| {
                    selection.owner_text.parse::<u64>().ok() == Some(placement.entity_id.suffix())
                })
        });
        if let Some(placement) = placements.next().filter(|_| placements.next().is_none()) {
            crate::design::profile_probe::emit(
                &crate::ids::neutral_sketch_id(placement),
                group.members().first().map(|member| member.value),
                "boundary-candidates-unbound",
                &[
                    ("selections", selections.len()),
                    (
                        "invalid_layouts",
                        selections
                            .iter()
                            .filter(|selection| !selection.valid_layout())
                            .count(),
                    ),
                ],
            );
        }
        return Ok(None);
    };
    let Some(sketch) = resolution.sketches.iter().find(|sketch| sketch.id == id) else {
        return Ok(None);
    };
    let Some(placement) = resolution
        .placements
        .iter()
        .find(|placement| crate::ids::neutral_sketch_id(placement) == id)
    else {
        return Ok(None);
    };
    let Ok(owner) = u32::try_from(placement.entity_id.suffix()) else {
        return Ok(None);
    };
    let trace = |stage: &str, counts: &[(&str, usize)]| {
        crate::design::profile_probe::emit(
            &sketch.id,
            group.members().first().map(|member| member.value),
            stage,
            counts,
        );
    };
    trace("boundary-start", &[("candidate_members", candidates.len())]);
    let mut cursor = 0usize;
    let mut regions = Vec::new();
    let mut skipped = 0usize;
    let mut joined = false;
    for (ordinal, record) in group.members().iter().enumerate() {
        let Some(selection) = resolution.profile_curves.iter().find(|selection| {
            crate::ids::native_stream(&selection.id) == Some(stream)
                && selection.scope_record_index == group.scope_record_index
                && selection.group_record_index == group.record_index
                && usize::try_from(selection.group_member_ordinal).ok() == Some(ordinal)
                && selection.record_index == record.value
        }) else {
            trace("guard-boundary-record-missing", &[]);
            return Ok(None);
        };
        for (region_ordinal, stored) in selection.regions().enumerate() {
            let mut rings = Vec::new();
            let mut roles = Vec::new();
            for (ring_ordinal, ring) in stored.iter().enumerate() {
                crate::design::profile_probe::program(
                    &sketch.id,
                    selection.record_index,
                    "program-boundary-ring-try",
                    &[
                        ("region", region_ordinal as u64),
                        ("ring", ring_ordinal as u64),
                        ("members", ring.entries.len() as u64),
                    ],
                );
                roles.push(!ring.outer);
                let mut members = Vec::new();
                for (member_ordinal, entry) in ring.entries.iter().enumerate() {
                    crate::design::profile_probe::program(
                        &sketch.id,
                        selection.record_index,
                        "program-boundary-member-try",
                        &[
                            ("region", region_ordinal as u64),
                            ("ring", ring_ordinal as u64),
                            ("member", member_ordinal as u64),
                        ],
                    );
                    let Some(ids) = candidates.get(cursor) else {
                        trace("guard-boundary-cursor-range", &[]);
                        return Ok(None);
                    };
                    let Some(next) = cursor.checked_add(1) else {
                        trace("guard-boundary-cursor-overflow", &[]);
                        return Ok(None);
                    };
                    cursor = next;
                    if ignorable(
                        stream,
                        owner,
                        (entry.primary_id, entry.secondary_id),
                        sketch,
                        resolution.curve_identities,
                        resolution.sketch_entities,
                        scoped,
                    )? {
                        if !allow_skip || skipped != 0 {
                            trace("guard-boundary-skip-policy", &[]);
                            return Ok(None);
                        }
                        skipped += 1;
                        continue;
                    }
                    let [entity] = ids.as_slice() else {
                        trace("boundary-identity-count", &[("candidates", ids.len())]);
                        trace("guard-boundary-identity-count", &[]);
                        return Ok(None);
                    };
                    let [direction @ (0 | 1), ordinal, count] = entry.entry_fields else {
                        trace("boundary-direction-unread", &[]);
                        trace("guard-boundary-direction-words", &[]);
                        return Ok(None);
                    };
                    members.push((
                        SketchEntityUse {
                            entity: entity.clone(),
                            reversed: direction == 1,
                        },
                        [ordinal, count],
                    ));
                }
                if members.is_empty() {
                    trace("guard-boundary-empty-ring", &[]);
                    return Ok(None);
                }
                rings.push(members);
            }
            trace(
                "boundary-region-start",
                &[
                    ("rings", rings.len()),
                    ("members", rings.iter().map(Vec::len).sum()),
                    ("holes", roles.iter().filter(|hole| **hole).count()),
                ],
            );
            if rings.iter().flatten().all(|(_, words)| *words == [1, 1]) {
                let uses = roles
                    .into_iter()
                    .zip(
                        rings
                            .iter()
                            .map(|ring| ring.iter().map(|(usage, _)| usage.clone()).collect()),
                    )
                    .collect::<Vec<_>>();
                let Some((region, face_joined)) =
                    crate::design::geometry::cached_profiles::exact_member_face(
                        sketch,
                        resolution.sketch_entities,
                        &uses,
                        scoped.linear_tolerance,
                        work,
                        scoped.ctx,
                    )?
                else {
                    trace("guard-boundary-exact-face", &[]);
                    return Ok(None);
                };
                joined |= face_joined;
                if !regions.contains(&region) {
                    regions.push(region);
                }
                continue;
            }
            let mut selected = crate::design::geometry::arrangement_regions_matching_counted_rings(
                sketch,
                resolution.sketch_entities,
                &rings,
                &std::collections::HashSet::new(),
                scoped.linear_tolerance,
                work,
                scoped.ctx,
            )?;
            let exact = selected.as_ref().is_some_and(|selected| {
                selected.identity_unique
                    && !selected.island_absence
                    && !selected.crossing_runs_assumed()
            });
            if !exact {
                trace(
                    "boundary-counted-rejected",
                    &[
                        ("matched", usize::from(selected.is_some())),
                        (
                            "identity_unique",
                            usize::from(
                                selected
                                    .as_ref()
                                    .is_some_and(|region| region.identity_unique),
                            ),
                        ),
                        (
                            "island_absence",
                            usize::from(
                                selected
                                    .as_ref()
                                    .is_some_and(|region| region.island_absence),
                            ),
                        ),
                        (
                            "crossing_assumed",
                            usize::from(
                                selected
                                    .as_ref()
                                    .is_some_and(|region| region.crossing_runs_assumed()),
                            ),
                        ),
                    ],
                );
                trace("guard-boundary-partial-proof", &[]);
                return Ok(None);
            }
            let Some(selected) = selected.take() else {
                trace("guard-boundary-partial-empty", &[]);
                return Ok(None);
            };
            joined |= selected.joined_rings != 0;
            for region in selected.regions {
                if !regions.contains(&region) {
                    regions.push(region);
                }
            }
        }
    }
    if cursor != candidates.len() {
        trace(
            "boundary-member-count",
            &[("consumed", cursor), ("candidates", candidates.len())],
        );
        trace("guard-boundary-member-count", &[]);
        return Ok(None);
    }
    let profile = PlanarProfileRef::sketch_regions(id, regions)
        .ok()
        .map(ProfileRef::Planar);
    if profile.is_some() && joined {
        scoped.profile_work.note_piece_partition_assumed();
    }
    if profile.is_some() && skipped != 0 {
        scoped.profile_work.note_non_boundary_member_skipped();
    }
    Ok(profile)
}

#[cfg(test)]
mod tests;
