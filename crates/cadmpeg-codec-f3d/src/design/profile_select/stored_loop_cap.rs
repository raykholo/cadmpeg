// SPDX-License-Identifier: Apache-2.0
//! Resolve a typed curve-loop selection through its certified Extrude transition.

use super::region_trace;

use super::{
    cap_regions, profile_curve_selection_candidates, EntitySelectionPathResolution,
    ScopedExtrudeProfileResolution,
};
use crate::design::extrude_travel::ExtrudeTravel;
use crate::design::profiles::{PlanarProfileRef, SketchProfileRegion};
use crate::design::sketches::Sketch;
use crate::ids::native_stream;
use crate::loss::F3dLossCode;
use crate::records::feature::extrude::DesignExtrudeOperation;
use crate::records::topology::construction::DesignConstructionOperandGroup;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ids::SketchEntityId;

pub(super) fn resolve(
    group: &DesignConstructionOperandGroup,
    resolution: &EntitySelectionPathResolution<'_>,
    scoped: ScopedExtrudeProfileResolution<'_>,
    states: (i64, i64),
    sweep: &ExtrudeTravel,
) -> Result<Option<(PlanarProfileRef, Vec<F3dLossCode>)>, CodecError> {
    let Some(stream) = native_stream(&group.id) else {
        region_trace(
            "certificate.resolve",
            "native_stream_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let compact = resolution.profile_curves.iter().any(|selection| {
        native_stream(&selection.id) == Some(stream)
            && selection.scope_record_index == group.scope_record_index
            && selection.group_record_index == group.record_index
            && selection.compact_references()
    });
    let Some((sketch, curves)) =
        profile_curve_selection_candidates(group, stream, resolution, compact, false)
    else {
        region_trace(
            "certificate.resolve",
            "curve_join_failed",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let Some(source) = resolution
        .sketches
        .iter()
        .find(|source| source.id == sketch)
    else {
        region_trace(
            "certificate.resolve",
            "sketch_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let candidate = certified_regions_bounded_by(source, &curves, scoped, states, sweep)?;
    region_trace(
        "certificate.resolve",
        "certified_regions_bounded_by",
        format_args!("states={states:?} sweep={sweep:?} candidate={candidate:?}"),
    );
    if candidate.is_some() {
        return Ok(candidate);
    }
    let mut selections = resolution.profile_curves.iter().filter(|selection| {
        native_stream(&selection.id) == Some(stream)
            && selection.scope_record_index == group.scope_record_index
            && selection.group_record_index == group.record_index
    });
    let Some(selection) = selections.next() else {
        region_trace(
            "certificate.resolve",
            "selection_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if selections.next().is_some() {
        region_trace(
            "certificate.resolve",
            "multiple_selections",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let [stored] = selection.groups.as_slice() else {
        region_trace(
            "certificate.resolve",
            "requires_one_group",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let [ring] = stored.region.as_slice() else {
        region_trace(
            "certificate.resolve",
            "requires_one_ring",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if !ring.outer
        || !stored.further.is_empty()
        || ring.entries.iter().any(|entry| {
            let [flag, ordinal, count] = entry.entry_fields;
            flag > 1 || ordinal == 0 || ordinal > count
        })
    {
        region_trace(
            "certificate.resolve",
            "outer_further_or_incidence_check",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let named: Vec<SketchEntityId> = curves.iter().flatten().cloned().collect();
    Ok(
        cap_regions::joined::candidate(source, scoped, states, sweep, &named)?
            .map(|profile| (profile, Vec::new())),
    )
}

pub(super) fn resolve_stale(
    group: &DesignConstructionOperandGroup,
    resolution: &EntitySelectionPathResolution<'_>,
    scoped: ScopedExtrudeProfileResolution<'_>,
    states: (i64, i64),
    sweep: &ExtrudeTravel,
) -> Result<Option<(PlanarProfileRef, Vec<F3dLossCode>)>, CodecError> {
    let Some(stream) = native_stream(&group.id) else {
        region_trace(
            "certificate.resolve_stale",
            "native_stream_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let [member] = group.members() else {
        region_trace(
            "certificate.resolve_stale",
            "requires_one_member",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let mut selections = resolution.profile_curves.iter().filter(|selection| {
        native_stream(&selection.id) == Some(stream)
            && selection.scope_record_index == group.scope_record_index
            && selection.group_record_index == group.record_index
    });
    let Some(selection) = selections.next() else {
        region_trace(
            "certificate.resolve_stale",
            "selection_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if selections.next().is_some()
        || selection.record_index != member.value
        || selection.compact_references()
    {
        region_trace(
            "certificate.resolve_stale",
            "selection_record_or_compact_check",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let [stored] = selection.groups.as_slice() else {
        region_trace(
            "certificate.resolve_stale",
            "requires_one_group",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if !stored.further.is_empty() {
        region_trace(
            "certificate.resolve_stale",
            "further_regions_present",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let Some((sketch, entries)) =
        super::profile_curve_selection_candidates(group, stream, resolution, false, true)
    else {
        region_trace(
            "certificate.resolve_stale",
            "curve_join_failed",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if !entries.iter().any(Vec::is_empty) || entries.iter().any(|ids| ids.len() > 1) {
        region_trace(
            "certificate.resolve_stale",
            "requires_missing_and_single_piece_entries",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let Some(sketch) = resolution
        .sketches
        .iter()
        .find(|source| source.id == sketch)
    else {
        region_trace(
            "certificate.resolve_stale",
            "sketch_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let mut rings = Vec::new();
    let mut entries = entries.into_iter();
    let mut named = Vec::new();
    for ring in &stored.region {
        let mut members = Vec::new();
        for entry in &ring.entries {
            let [direction @ (0 | 1), _, _] = entry.entry_fields else {
                region_trace(
                    "certificate.resolve_stale",
                    "traversal_flag_invalid",
                    format_args!("check failed at {}:{}", file!(), line!()),
                );
                return Ok(None);
            };
            let Some(ids) = entries.next() else {
                region_trace(
                    "certificate.resolve_stale",
                    "entry_absent",
                    format_args!("check failed at {}:{}", file!(), line!()),
                );
                return Ok(None);
            };
            if let Some(entity) = ids.into_iter().next() {
                if named.contains(&entity) {
                    region_trace(
                        "certificate.resolve_stale",
                        "repeated_named_entity",
                        format_args!("check failed at {}:{}", file!(), line!()),
                    );
                    return Ok(None);
                }
                named.push(entity.clone());
                members.push(crate::design::sketches::SketchEntityUse {
                    entity,
                    reversed: direction == 1,
                });
            }
        }
        if members.is_empty() {
            region_trace(
                "certificate.resolve_stale",
                "empty_ring",
                format_args!("check failed at {}:{}", file!(), line!()),
            );
            return Ok(None);
        }
        rings.push(members);
    }
    if entries.next().is_some() {
        region_trace(
            "certificate.resolve_stale",
            "unused_entries",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let entities = resolution
        .sketch_entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id && named.contains(entity.id()))
        .cloned()
        .collect::<Vec<_>>();
    let work = crate::design::geometry::ProfileGeometryWork::new();
    let Some(initial) = crate::design::geometry::arrangement_regions_matching_member_rings(
        sketch,
        &entities,
        &rings,
        &std::collections::HashSet::new(),
        scoped.linear_tolerance,
        &work,
        scoped.ctx,
    )?
    else {
        region_trace(
            "certificate.resolve_stale",
            "member_ring_match_failed",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if initial.regions.len() != 1
        || !initial.identity_unique
        || initial.coincident
        || initial.island_absence
        || work.assumed_flags().into_iter().any(|assumed| assumed)
    {
        region_trace(
            "certificate.resolve_stale",
            "initial_region_ambiguous_or_assumed",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let SketchProfileRegion::Trimmed {
        outer_boundary,
        hole_boundaries,
    } = &initial.regions[0]
    else {
        region_trace(
            "certificate.resolve_stale",
            "initial_region_not_trimmed",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    for (ring, members) in stored.region.iter().zip(&rings) {
        let boundaries = if ring.outer {
            std::slice::from_ref(outer_boundary)
        } else {
            hole_boundaries.as_slice()
        };
        if boundaries
            .iter()
            .filter(|boundary| {
                boundary.len() == members.len()
                    && members.iter().all(|member| {
                        boundary
                            .iter()
                            .filter(|use_| use_.entity == member.entity)
                            .count()
                            == 1
                    })
            })
            .count()
            != 1
        {
            region_trace(
                "certificate.resolve_stale",
                "ring_boundary_membership_failed",
                format_args!("check failed at {}:{}", file!(), line!()),
            );
            return Ok(None);
        }
    }
    let curves = named
        .into_iter()
        .map(|entity| vec![entity])
        .collect::<Vec<_>>();
    let Some((candidate, mut losses)) =
        certified_regions_bounded_by(sketch, &curves, scoped, states, sweep)?
    else {
        region_trace(
            "certificate.resolve_stale",
            "certificate_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let PlanarProfileRef::SketchRegions { regions, .. } = &candidate else {
        region_trace(
            "certificate.resolve_stale",
            "candidate_not_regions",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if !super::compact_members::boundaries_agree(&initial.regions, regions) {
        region_trace(
            "certificate.resolve_stale",
            "boundaries_disagree",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    losses.push(F3dLossCode::FeatureProfileRegionIdentitiesStale);
    Ok(Some((candidate, losses)))
}

/// The exact reading requires every curve to bound a selected region.
/// Split entries and partial boundary matches require a loss.
pub(super) fn certified_regions_bounded_by(
    sketch: &Sketch,
    curves: &[Vec<SketchEntityId>],
    scoped: ScopedExtrudeProfileResolution<'_>,
    states: (i64, i64),
    sweep: &ExtrudeTravel,
) -> Result<Option<(PlanarProfileRef, Vec<F3dLossCode>)>, CodecError> {
    let candidate = match sweep.operation {
        DesignExtrudeOperation::Cut => {
            cap_regions::compact::removed_candidate(sketch, scoped, states, sweep)?
        }
        _ => cap_regions::compact::added_candidate(sketch, scoped, states, sweep)?,
    };
    let Some(candidate) = candidate else {
        region_trace(
            "certificate.certified_regions_bounded_by",
            "cap_candidate_absent",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    let PlanarProfileRef::SketchRegions { regions, .. } = &candidate else {
        region_trace(
            "certificate.certified_regions_bounded_by",
            "candidate_not_regions",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    };
    if !cap_regions::overlap::regions_are_disjoint(
        regions,
        scoped.entities,
        scoped.linear_tolerance,
        scoped.ctx,
    )? {
        region_trace(
            "certificate.certified_regions_bounded_by",
            "regions_not_disjoint",
            format_args!("check failed at {}:{}", file!(), line!()),
        );
        return Ok(None);
    }
    let losses = stored_entry_losses(regions, curves, scoped)?;
    region_trace(
        "certificate.certified_regions_bounded_by",
        "stored_entry_losses",
        format_args!("losses={losses:?}"),
    );
    Ok(losses.map(|losses| (candidate, losses)))
}

/// The losses the stored entries `curves` charge against the certified
/// `regions`. Each entry needs a piece that bounds a region, shares a
/// boundary interval with a region, or enters the interior of a region
/// without dividing it. `None` when an entry has none of these.
fn stored_entry_losses(
    regions: &[SketchProfileRegion],
    curves: &[Vec<SketchEntityId>],
    scoped: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<Vec<F3dLossCode>>, CodecError> {
    let mut coincident_boundary = false;
    let mut partial_entry = false;
    for pieces in curves {
        partial_entry |=
            pieces.len() > 1 || pieces.iter().any(|curve| !bounds_region(regions, curve));
        if pieces.iter().any(|curve| bounds_region(regions, curve)) {
            continue;
        }
        let entities = pieces
            .iter()
            .filter_map(|curve| scoped.entities.iter().find(|entity| entity.id() == curve))
            .collect::<Vec<_>>();
        let overlaps = entities.iter().any(|entity| {
            regions.iter().any(|region| match region {
                SketchProfileRegion::Trimmed {
                    outer_boundary,
                    hole_boundaries,
                } => outer_boundary
                    .iter()
                    .chain(hole_boundaries.iter().flatten())
                    .any(|use_| {
                        crate::design::geometry::curve_overlaps_boundary_use(
                            entity,
                            use_,
                            scoped.entities,
                            scoped.linear_tolerance,
                        )
                    }),
                SketchProfileRegion::Loops { .. } => false,
            })
        });
        if overlaps {
            coincident_boundary = true;
            continue;
        }
        // A piece inside the selected material that bounds no selected
        // region does not divide it: the stored loop traverses it as a slit.
        let mut enters = false;
        for entity in &entities {
            if cap_regions::overlap::curve_enters_region_interior(
                entity,
                regions,
                scoped.entities,
                scoped.linear_tolerance,
                scoped.ctx,
            )? {
                enters = true;
                break;
            }
        }
        if !enters {
            region_trace(
                "certificate.stored_entry_losses",
                "entry_neither_boundary_nor_interior",
                format_args!("check failed at {}:{}", file!(), line!()),
            );
            return Ok(None);
        }
    }
    let mut losses = Vec::new();
    if partial_entry {
        losses.push(F3dLossCode::FeatureProfilePartialEntryAssumed);
    }
    if coincident_boundary {
        losses.push(F3dLossCode::FeatureProfileCoincidentBoundaryAssumed);
    }
    Ok(Some(losses))
}

/// Whether `curve` has a use in the exterior or a hole ring of a region.
fn bounds_region(regions: &[SketchProfileRegion], curve: &SketchEntityId) -> bool {
    regions.iter().any(|region| match region {
        SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } => outer_boundary
            .iter()
            .chain(hole_boundaries.iter().flat_map(|ring| ring.iter()))
            .any(|use_| use_.entity == *curve),
        SketchProfileRegion::Loops { .. } => false,
    })
}

#[cfg(test)]
mod tests;
