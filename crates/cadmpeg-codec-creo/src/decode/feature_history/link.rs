// SPDX-License-Identifier: Apache-2.0
//! Sketch-history links and generated surface identity helpers.

use super::super::sketch_ids::{model_sketch_id, section_owner_feature_id};
use super::super::uniqueness::{
    exactly_one, unique_feature_definition_for_transform, unique_feature_section_transform,
    UniqueById,
};
use crate::container::ContainerScan;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::section::{SectionGeometry, SectionUse};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ids::FeatureId as IrFeatureId;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use std::collections::{BTreeMap, BTreeSet};

pub(in super::super) fn link_feature_sketch_history(
    scan: &ContainerScan,
    feature_ids: &BTreeSet<IrFeatureId>,
    features: &mut [FeatureRecord],
) -> Result<(), CodecError> {
    for transform in &scan.features.section_transforms {
        if unique_feature_section_transform(
            &scan.features.section_transforms,
            transform.definition_id,
            transform.offset,
        )
        .is_none()
        {
            continue;
        }
        let Some(feature_id) = transform.feature_id else {
            continue;
        };
        let owner = crate::identity::compose_checked::<IrFeatureId>(
            &crate::identity::MODEL_FEATURE,
            feature_id,
        )?;
        let Some(definition) =
            unique_feature_definition_for_transform(&scan.features.definitions, transform)
        else {
            continue;
        };
        let Some(sketch) = model_sketch_id(scan, definition) else {
            continue;
        };
        let Some(sketch_feature) = section_owner_feature_id(scan, transform.definition_id, &sketch)
        else {
            continue;
        };
        if !feature_ids.contains(&sketch_feature) {
            continue;
        }
        let Some(feature) = exactly_one(features.iter_mut().filter(|feature| feature.id == owner))
        else {
            continue;
        };
        if !feature.dependencies.contains(&sketch_feature) {
            feature.dependencies.push(sketch_feature);
        }
    }
    Ok(())
}

pub(in super::super) fn surface_kind_for_geometry(
    geometry: &SurfaceGeometry,
) -> Option<crate::surface::SurfaceKind> {
    solved_surface_kind(geometry.solved()?)
}

fn solved_surface_kind(geometry: &SolvedSurfaceGeometry) -> Option<crate::surface::SurfaceKind> {
    match geometry {
        SolvedSurfaceGeometry::Plane(_) => Some(crate::surface::SurfaceKind::Plane),
        SolvedSurfaceGeometry::Cylinder(_) => Some(crate::surface::SurfaceKind::Cylinder),
        SolvedSurfaceGeometry::Cone(_) => Some(crate::surface::SurfaceKind::Cone),
        SolvedSurfaceGeometry::Sphere(_) => Some(crate::surface::SurfaceKind::TorusOrSphere),
        SolvedSurfaceGeometry::Torus(_) => Some(crate::surface::SurfaceKind::TorusOrSphere),
        SolvedSurfaceGeometry::Nurbs(_) => Some(crate::surface::SurfaceKind::Spline),
        SolvedSurfaceGeometry::Transformed(placed) => solved_surface_kind(placed.basis()),
        SolvedSurfaceGeometry::Polygonal(_) | SolvedSurfaceGeometry::Unknown { .. } => None,
    }
}

pub(in super::super) fn generated_surface_id_for_feature(
    tables: &[crate::feature::entity::FeatureEntityTable],
    feature_id: u32,
    source_entity_id: u32,
) -> Option<u32> {
    let mut matches = tables
        .iter()
        .filter(|table| table.feature_id == feature_id)
        .flat_map(|table| {
            table
                .entries
                .iter()
                .filter(|entry| entry.source_entity_id() == Some(source_entity_id))
                .filter(|entry| table.contains_surface_id(entry.entity_id))
                .map(|entry| entry.entity_id)
        });
    let surface_id = matches.next()?;
    matches.next().is_none().then_some(surface_id)
}

/// A generated-entity table with the facts that admit its profile entries.
pub(in super::super) struct GeneratedProfileTable<'t> {
    table: &'t crate::feature::entity::FeatureEntityTable,
    rows: &'t UniqueById<'t, crate::surface::SurfaceRow>,
    /// Whether the table has the form that states rowless profile entries.
    states_rowless: bool,
    /// One surface kind of each family that the entries after the caps own.
    side_kinds: Vec<crate::surface::SurfaceKind>,
}

impl<'t> GeneratedProfileTable<'t> {
    pub(in super::super) fn new(
        table: &'t crate::feature::entity::FeatureEntityTable,
        rows: &'t UniqueById<'t, crate::surface::SurfaceRow>,
    ) -> Self {
        let mut side_kinds = Vec::<crate::surface::SurfaceKind>::new();
        for entry in table.entries.iter().skip(2) {
            if let Some(kind) = owned_surface_kind(table, entry.entity_id, rows) {
                if !side_kinds.iter().any(|known| known.same_family(kind)) {
                    side_kinds.push(kind);
                }
            }
        }
        Self {
            table,
            rows,
            states_rowless: generated_profile_table_shape(table),
            side_kinds,
        }
    }

    /// Whether `entry`, an entry of this table, is a generated profile entry
    /// of one of the kinds.
    pub(in super::super) fn admits(
        &self,
        entry: &crate::feature::entity::FeatureEntityTableEntry,
        expected_kinds: &[crate::surface::SurfaceKind],
    ) -> bool {
        if entry.source_entity_id().is_none() {
            return false;
        }
        if self.table.contains_surface_id(entry.entity_id) {
            return owned_surface_kind(self.table, entry.entity_id, self.rows)
                .is_some_and(|kind| has_family(expected_kinds, kind));
        }
        self.states_rowless
            && self
                .side_kinds
                .iter()
                .any(|kind| has_family(expected_kinds, *kind))
    }
}

fn has_family(kinds: &[crate::surface::SurfaceKind], kind: crate::surface::SurfaceKind) -> bool {
    kinds.iter().any(|expected| expected.same_family(kind))
}

/// The kind of the one row of a surface that the table states and its feature
/// owns.
fn owned_surface_kind(
    table: &crate::feature::entity::FeatureEntityTable,
    surface_id: u32,
    rows: &UniqueById<'_, crate::surface::SurfaceRow>,
) -> Option<crate::surface::SurfaceKind> {
    rows.get(surface_id)
        .filter(|row| table.contains_surface_id(surface_id) && row.feature_id == table.feature_id)
        .map(|row| row.kind)
}

fn entity_ids_are_distinct(table: &crate::feature::entity::FeatureEntityTable) -> bool {
    let mut seen = BTreeSet::new();
    table
        .entries
        .iter()
        .all(|entry| seen.insert(entry.entity_id))
}

/// The source of the one cylinder of a complete section's sweep table that also
/// retains sources the section no longer holds. A circle of the section with
/// this identifier is the sweep's profile.
pub(in super::super) fn retained_table_circle_profile_source(
    segment_table_complete: bool,
    definition: &crate::feature::definitions::FeatureDefinition,
    tables: &[crate::feature::entity::FeatureEntityTable],
    rows: &[crate::surface::SurfaceRow],
) -> Option<u32> {
    if !segment_table_complete {
        return None;
    }
    let feature_id = definition.identity.owner_feature_id()?;
    let section_ids = definition
        .segments
        .iter()
        .flat_map(|table| table.rows.ids())
        .chain(
            definition
                .order_table
                .iter()
                .flat_map(|order| order.stored_rows().map(|row| row.external_id)),
        )
        .collect::<BTreeSet<_>>();
    retained_table_circle_source(feature_id, &section_ids, tables, rows)
}

/// The table form of [`retained_table_circle_profile_source`]: two owned cap
/// planes, then one owned source-less cylinder among rowless sources of which
/// exactly one is in `section_ids`.
fn retained_table_circle_source(
    feature_id: u32,
    section_ids: &BTreeSet<u32>,
    tables: &[crate::feature::entity::FeatureEntityTable],
    rows: &[crate::surface::SurfaceRow],
) -> Option<u32> {
    let table = exactly_one(tables.iter().filter(|table| {
        table.feature_id == feature_id && table.surface_ids_iter().next().is_some()
    }))?;
    let [first, second, rest @ ..] = table.entries.as_slice() else {
        return None;
    };
    let cylinder = exactly_one(
        rest.iter()
            .filter(|entry| entry.source_entity_id().is_none()),
    )?;
    let profile = exactly_one(rest.iter().filter(|entry| {
        entry
            .source_entity_id()
            .is_some_and(|source| section_ids.contains(&source))
    }))?;
    if table.table_class_id != 29
        || first.class_id() != 204
        || second.class_id() != 203
        || first.source_entity_id().is_some()
        || second.source_entity_id().is_some()
        || !rest.iter().all(|entry| entry.class_id() == 200)
        || !rest
            .iter()
            .filter(|entry| entry.source_entity_id().is_some())
            .all(|entry| table.contains_non_surface_entity_id(entry.entity_id))
        || table.surface_ids_iter().count() != 3
        || !entity_ids_are_distinct(table)
    {
        return None;
    }
    let owned = [
        (first, crate::surface::SurfaceKind::Plane),
        (second, crate::surface::SurfaceKind::Plane),
        (cylinder, crate::surface::SurfaceKind::Cylinder),
    ]
    .into_iter()
    .all(|(entry, kind)| {
        table.contains_surface_id(entry.entity_id)
            && crate::surface::unique_surface_row(rows, entry.entity_id)
                .is_some_and(|row| row.feature_id == feature_id && row.kind == kind)
    });
    owned.then(|| profile.source_entity_id()).flatten()
}

/// The section entities that generate faces, by owning feature and source
/// entity identifier. One index serves every sketch of a file.
pub(in super::super) struct SectionFaceIndex {
    /// The surface kind of the one entry with a surface that names the source.
    /// `None` marks several entries, or a surface the feature does not own.
    surfaces: BTreeMap<(u32, u32), Option<crate::surface::SurfaceKind>>,
    /// The tables that state the source in one entry without a surface, as
    /// positions in `side_kinds`.
    rowless: BTreeMap<(u32, u32), Vec<usize>>,
    /// The surface kinds of the sides of each table that `rowless` names.
    side_kinds: Vec<Vec<crate::surface::SurfaceKind>>,
    /// The circles that generate the one cylinder of a table.
    circles: BTreeSet<(u32, u32)>,
    /// The sources of the faces of trajectory sweeps and blends.
    path_faces: BTreeSet<(u32, u32)>,
}

impl SectionFaceIndex {
    pub(in super::super) fn of_scan(scan: &ContainerScan) -> Self {
        Self::new(
            &scan.features.rows,
            &scan.features.entity_tables,
            &scan.surfaces.rows,
        )
    }

    fn new(
        feature_rows: &[crate::feature::rows::FeatureRow],
        tables: &[crate::feature::entity::FeatureEntityTable],
        rows: &[crate::surface::SurfaceRow],
    ) -> Self {
        let rows = UniqueById::new(rows, |row| row.id);
        let forms = crate::feature::rows::unanimous_forms(feature_rows);
        let mut index = Self {
            surfaces: BTreeMap::new(),
            rowless: BTreeMap::new(),
            side_kinds: Vec::new(),
            circles: BTreeSet::new(),
            path_faces: BTreeSet::new(),
        };
        let mut surface_tables = BTreeMap::new();
        let mut blind_circles = BTreeMap::<(u32, u32), usize>::new();
        for table in tables {
            let feature_id = table.feature_id;
            index.admit_entries(table, &rows, forms.get(&feature_id).copied());
            if table.surface_ids_iter().next().is_some() {
                surface_tables
                    .entry(feature_id)
                    .and_modify(|only| *only = None)
                    .or_insert(Some(table));
            }
            if let Some(source) = blind_circular_profile_source(table, &rows) {
                *blind_circles.entry((feature_id, source)).or_default() += 1;
            }
        }
        for (feature_id, table) in surface_tables {
            if let Some(source) =
                table.and_then(|table| two_cap_circular_profile_source(table, &rows))
            {
                index.circles.insert((feature_id, source));
            }
        }
        index.circles.extend(
            blind_circles
                .into_iter()
                .filter(|(_, count)| *count == 1)
                .map(|(circle, _)| circle),
        );
        index
    }

    fn admit_entries(
        &mut self,
        table: &crate::feature::entity::FeatureEntityTable,
        rows: &UniqueById<'_, crate::surface::SurfaceRow>,
        form: Option<u32>,
    ) {
        let feature_id = table.feature_id;
        let path_feature = matches!(
            form,
            Some(crate::feature::rows::TRAJECTORY_SWEEP_FORM | crate::feature::rows::BLEND_FORM)
        );
        // `None` marks a source that several entries of the table name.
        let mut table_sources = BTreeMap::<u32, Option<u32>>::new();
        for entry in &table.entries {
            let Some(source) = entry.source_entity_id() else {
                continue;
            };
            table_sources
                .entry(source)
                .and_modify(|only| *only = None)
                .or_insert(Some(entry.entity_id));
            if table.contains_surface_id(entry.entity_id) {
                self.surfaces
                    .entry((feature_id, source))
                    .and_modify(|only| *only = None)
                    .or_insert_with(|| owned_surface_kind(table, entry.entity_id, rows));
            }
            if path_feature
                && rows
                    .get(entry.entity_id)
                    .is_some_and(|row| row.feature_id == feature_id)
            {
                self.path_faces.insert((feature_id, source));
            }
        }
        let profile = GeneratedProfileTable::new(table, rows);
        if !profile.states_rowless || profile.side_kinds.is_empty() {
            return;
        }
        let position = self.side_kinds.len();
        for (source, entity_id) in table_sources {
            if entity_id.is_some_and(|id| !table.contains_surface_id(id)) {
                self.rowless
                    .entry((feature_id, source))
                    .or_default()
                    .push(position);
            }
        }
        self.side_kinds.push(profile.side_kinds);
    }

    /// Whether the generated-entity tables state that the section entity is a
    /// profile of the feature, with a surface of one of the kinds.
    pub(in super::super) fn is_generated_profile(
        &self,
        segment_table_complete: bool,
        feature_id: Option<u32>,
        source_entity_id: u32,
        expected_kinds: &[crate::surface::SurfaceKind],
    ) -> bool {
        if !segment_table_complete {
            return false;
        }
        let Some(feature_id) = feature_id else {
            return false;
        };
        let source = (feature_id, source_entity_id);
        if self
            .surfaces
            .get(&source)
            .copied()
            .flatten()
            .is_some_and(|kind| has_family(expected_kinds, kind))
        {
            return true;
        }
        let rowless_matches = self
            .rowless
            .get(&source)
            .into_iter()
            .flatten()
            .filter_map(|position| self.side_kinds.get(*position))
            .filter(|kinds| kinds.iter().any(|kind| has_family(expected_kinds, *kind)))
            .count();
        rowless_matches == 1
            || (expected_kinds.contains(&crate::surface::SurfaceKind::Cylinder)
                && self.circles.contains(&source))
    }

    /// Whether a trajectory sweep or a blend states a face generated from the
    /// section entity. Such a face can have any surface family, and one entity
    /// of a sweep generates one face per path curve.
    pub(in super::super) fn generates_path_face(
        &self,
        feature_id: Option<u32>,
        source_entity_id: u32,
    ) -> bool {
        feature_id.is_some_and(|id| self.path_faces.contains(&(id, source_entity_id)))
    }
}

#[cfg(test)]
pub(in super::super) fn section_entity_is_generated_profile(
    segment_table_complete: bool,
    feature_id: Option<u32>,
    source_entity_id: u32,
    expected_kinds: &[crate::surface::SurfaceKind],
    tables: &[crate::feature::entity::FeatureEntityTable],
    rows: &[crate::surface::SurfaceRow],
) -> bool {
    SectionFaceIndex::new(&[], tables, rows).is_generated_profile(
        segment_table_complete,
        feature_id,
        source_entity_id,
        expected_kinds,
    )
}

/// The circle of a table with one rowless cap, one cap, and one cylinder.
fn blind_circular_profile_source(
    table: &crate::feature::entity::FeatureEntityTable,
    rows: &UniqueById<'_, crate::surface::SurfaceRow>,
) -> Option<u32> {
    let [rowless_cap, cap, profile, cylinder] = table.entries.as_slice() else {
        return None;
    };
    ([
        rowless_cap.class_id(),
        cap.class_id(),
        profile.class_id(),
        cylinder.class_id(),
    ] == [204, 203, 200, 200]
        && cylinder.source_entity_id().is_none()
        && table.contains_surface_id(cap.entity_id)
        && table.contains_non_surface_entity_id(rowless_cap.entity_id)
        && table.contains_non_surface_entity_id(profile.entity_id)
        && owned_surface_kind(table, cylinder.entity_id, rows)
            == Some(crate::surface::SurfaceKind::Cylinder))
    .then(|| profile.source_entity_id())
    .flatten()
}

/// The circle of a feature's one table with surfaces, when the table states two
/// caps and one cylinder.
fn two_cap_circular_profile_source(
    table: &crate::feature::entity::FeatureEntityTable,
    rows: &UniqueById<'_, crate::surface::SurfaceRow>,
) -> Option<u32> {
    let [first, second, profile, cylinder] = table.entries.as_slice() else {
        return None;
    };
    if table.table_class_id != 29
        || [
            first.class_id(),
            second.class_id(),
            profile.class_id(),
            cylinder.class_id(),
        ] != [204, 203, 200, 200]
        || first.source_entity_id().is_some()
        || second.source_entity_id().is_some()
        || cylinder.source_entity_id().is_some()
        || !table.contains_non_surface_entity_id(profile.entity_id)
        || table.surface_ids_iter().count() != 3
        || !entity_ids_are_distinct(table)
    {
        return None;
    }
    [
        (first, crate::surface::SurfaceKind::Plane),
        (second, crate::surface::SurfaceKind::Plane),
        (cylinder, crate::surface::SurfaceKind::Cylinder),
    ]
    .into_iter()
    .all(|(entry, kind)| owned_surface_kind(table, entry.entity_id, rows) == Some(kind))
    .then(|| profile.source_entity_id())
    .flatten()
}

fn generated_profile_table_shape(table: &crate::feature::entity::FeatureEntityTable) -> bool {
    let [first, second, rest @ ..] = table.entries.as_slice() else {
        return false;
    };
    if table.table_class_id != 29
        || first.class_id() != 204
        || second.class_id() != 203
        || rest.is_empty()
        || !rest.iter().all(|entry| entry.source_entity_id().is_some())
    {
        return false;
    }
    entity_ids_are_distinct(table)
}

pub(in super::super) fn section_generated_profile_surface_kinds(
    geometry: &SectionGeometry,
) -> Option<&'static [crate::surface::SurfaceKind]> {
    match geometry {
        SectionGeometry::Line { .. } => Some(&[crate::surface::SurfaceKind::Plane]),
        SectionGeometry::Arc { .. } | SectionGeometry::Circle { .. } => {
            Some(&[crate::surface::SurfaceKind::Cylinder])
        }
        SectionGeometry::Nurbs { .. } => Some(&[
            crate::surface::SurfaceKind::Spline,
            crate::surface::SurfaceKind::Extrusion(crate::surface::ExtrusionVariant::Linear),
        ]),
        _ => None,
    }
}

pub(in super::super) fn ordered_analytic_surface_id_for_feature(
    surface_rows: &[crate::surface::SurfaceRow],
    tables: &[crate::feature::entity::FeatureEntityTable],
    feature_id: u32,
    order: &crate::feature::definitions::FeatureOrderTable,
    external_id: u32,
    geometry: &SurfaceGeometry,
) -> Option<u32> {
    order.internal_id(external_id)?;
    analytic_surface_id_for_feature(surface_rows, tables, feature_id, external_id, geometry)
}

pub(in super::super) fn analytic_surface_id_for_feature(
    surface_rows: &[crate::surface::SurfaceRow],
    tables: &[crate::feature::entity::FeatureEntityTable],
    feature_id: u32,
    external_id: u32,
    geometry: &SurfaceGeometry,
) -> Option<u32> {
    let surface_id = generated_surface_id_for_feature(tables, feature_id, external_id)?;
    let expected_kind = surface_kind_for_geometry(geometry)?;
    crate::surface::unique_surface_row(surface_rows, surface_id)
        .is_some_and(|row| row.feature_id == feature_id && row.kind.same_family(expected_kind))
        .then_some(surface_id)
}

pub(in super::super) fn ordered_family_surface_bindings_for_feature(
    surface_rows: &[crate::surface::SurfaceRow],
    feature_id: u32,
    tables: &[crate::feature::entity::FeatureEntityTable],
    order: &crate::feature::definitions::FeatureOrderTable,
    external_ids: impl IntoIterator<Item = u32>,
    expected_kind: crate::surface::SurfaceKind,
) -> BTreeMap<u32, u32> {
    let mut bindings = BTreeMap::new();
    let mut bound_surfaces = BTreeSet::new();
    for external_id in external_ids {
        if order.internal_id(external_id).is_none() {
            return BTreeMap::new();
        }
        let Some(surface_id) = generated_surface_id_for_feature(tables, feature_id, external_id)
        else {
            return BTreeMap::new();
        };
        if !crate::surface::unique_surface_row(surface_rows, surface_id)
            .is_some_and(|row| row.feature_id == feature_id && row.kind.same_family(expected_kind))
            || bound_surfaces.contains(&surface_id)
        {
            return BTreeMap::new();
        }
        bound_surfaces.insert(surface_id);
        bindings.insert(external_id, surface_id);
    }
    bindings
}

pub(in super::super) fn profile_segment_ids(
    definition_id: u32,
    segments: &[&crate::feature::definitions::FeatureSegment],
    profiles: &[Vec<SectionUse>],
) -> BTreeSet<u32> {
    let mut ids = BTreeSet::new();
    for segment in segments {
        let matches = profiles.iter().flatten().any(|entity_use| {
            let Some(suffix) = entity_use
                .entity
                .as_str()
                .strip_prefix("creo:featdefs:sketch_entity#")
            else {
                return false;
            };
            let Some((scope, external)) = suffix.split_once(':') else {
                return false;
            };
            crate::identity::matches_numbered_identity(scope, "", definition_id)
                && crate::identity::matches_numbered_identity(external, "", segment.external_id)
        });
        if matches {
            ids.insert(segment.external_id);
        }
    }
    ids
}

#[cfg(test)]
mod tests;
