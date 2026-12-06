// SPDX-License-Identifier: Apache-2.0

use crate::records::topology::entity_selection::DesignProfileCurveSelection;
use crate::records::topology::sketch_profile::DesignSketchProfileOperand;
use cadmpeg_ir::design::ids::SketchId;

pub(in crate::design) fn compact(sketch: &SketchId, selection: &DesignProfileCurveSelection) {
    if !super::full_enabled() {
        return;
    }
    for (group, stored) in selection.groups.iter().enumerate() {
        for (region, rings) in std::iter::once(&stored.region)
            .chain(&stored.further)
            .enumerate()
        {
            for (ring, boundary) in rings.iter().enumerate() {
                super::program(
                    sketch,
                    selection.record_index,
                    "program-compact-ring",
                    &[
                        ("group", group as u64),
                        ("region", region as u64),
                        ("ring", ring as u64),
                        ("members", boundary.entries.len() as u64),
                        ("hole", u64::from(!boundary.outer)),
                    ],
                );
                for (member, entry) in boundary.entries.iter().enumerate() {
                    super::program(
                        sketch,
                        selection.record_index,
                        "program-compact-member",
                        &[
                            ("group", group as u64),
                            ("region", region as u64),
                            ("ring", ring as u64),
                            ("member", member as u64),
                            ("primary", entry.primary_id),
                            ("secondary", entry.secondary_id),
                            ("direction", u64::from(entry.entry_fields[0])),
                            ("piece", u64::from(entry.entry_fields[1])),
                            ("pieces", u64::from(entry.entry_fields[2])),
                        ],
                    );
                }
            }
        }
    }
}

pub(in crate::design) fn counted(sketch: &SketchId, profile: &DesignSketchProfileOperand) {
    if !super::full_enabled() {
        return;
    }
    super::program(
        sketch,
        profile.record_index,
        "program-counted-admission",
        &[
            (
                "frame_present",
                u64::from(profile.region_selection.is_some()),
            ),
            (
                "planar_admitted",
                u64::from(profile.planar_region_selection().is_some()),
            ),
        ],
    );
    let Some(selection) = profile.region_selection.as_ref() else {
        super::program(
            sketch,
            profile.record_index,
            "guard-counted-selection-unread",
            &[],
        );
        return;
    };
    for (region, selected) in selection.selected_regions().into_iter().enumerate() {
        let own = selected
            .own
            .iter()
            .enumerate()
            .map(|(ring, boundary)| (0, ring, *boundary));
        let atomic = selection
            .atomic_regions
            .iter()
            .filter(|atomic| {
                selected
                    .own
                    .first()
                    .is_some_and(|own| own.region_ordinal == atomic.region_ordinal)
            })
            .enumerate()
            .flat_map(|(group, atomic)| {
                atomic
                    .loops
                    .iter()
                    .enumerate()
                    .map(move |(ring, boundary)| (group + 1, ring, boundary))
            });
        for (group, ring, boundary) in own.chain(atomic) {
            super::program(
                sketch,
                profile.record_index,
                "program-counted-ring",
                &[
                    ("region", region as u64),
                    ("group", group as u64),
                    ("ring", ring as u64),
                    ("members", boundary.members.len() as u64),
                    ("hole", u64::from(boundary.hole)),
                ],
            );
            for (member, entry) in boundary.members.iter().enumerate() {
                let pieces = entry.incidence_values.map(u32::from);
                super::program(
                    sketch,
                    profile.record_index,
                    "program-counted-member",
                    &[
                        ("region", region as u64),
                        ("group", group as u64),
                        ("ring", ring as u64),
                        ("member", member as u64),
                        ("primary", u64::from(entry.curve_primary_id.get())),
                        (
                            "secondary",
                            entry.curve_secondary_id.map_or(0, |id| u64::from(id.get())),
                        ),
                        ("direction", u64::from(entry.incidence_flag)),
                        ("piece", u64::from(pieces[0])),
                        ("pieces", u64::from(pieces[1])),
                    ],
                );
            }
        }
    }
}
