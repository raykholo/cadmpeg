// SPDX-License-Identifier: Apache-2.0
//! The plane of a trajectory sweep's section.
//!
//! The section definition of a `07 S2D` header stores a compact
//! section-location frame. A mirrored or patterned copy of a feature keeps the
//! frame of its source, so the frame is stated only where the finished body
//! confirms it: the cap face that the section covers, named by the
//! generated-table entry class `204`, lies in the frame's plane.

use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::sketch::{Sketch, SketchOrigin, SketchPlane};
use cadmpeg_ir::document::{CadIr, Topology};
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::PositiveReal;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use crate::container::ContainerScan;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::Operation;
use crate::decode::sketch_ids::model_sketch_id;
use crate::decode::uniqueness::exactly_one;
use crate::feature::definitions::{FeatureDefinition, FeatureParameterFrameKind};
use crate::feature::entity::FeatureEntityTable;
use crate::identity::numbered_identity;
use crate::surface::{unique_surface_row, SurfaceKind, SurfaceRow};

use super::names::{FEATURE, SURFACE};

/// The generated-table class of the cap face that lies on the section.
const SECTION_CAP_CLASS: u32 = 204;

/// The largest difference from parallel, and the largest distance in
/// millimetres, at which a cap face lies in the stored plane.
const PLANE_TOLERANCE: f64 = 1e-6;

/// The surface of the one section cap of `feature`: a plane row of that
/// feature which the one class-`204` entry of its one table names.
fn section_cap(tables: &[FeatureEntityTable], rows: &[SurfaceRow], feature: u32) -> Option<u32> {
    let table = exactly_one(tables.iter().filter(|table| table.feature_id == feature))?;
    let entry = exactly_one(
        table
            .entries
            .iter()
            .filter(|entry| entry.class_id() == SECTION_CAP_CLASS),
    )?;
    let row = unique_surface_row(rows, entry.entity_id)?;
    (row.feature_id == feature && row.kind == SurfaceKind::Plane).then_some(row.id)
}

/// The one frame the section record of `definition` stores, with its origin in
/// millimetres. The values are the two in-plane axes, the normal and the
/// origin.
fn record_frame(
    definition: &FeatureDefinition,
    length_scale: Option<PositiveReal>,
) -> Option<FrameValue> {
    let frame = exactly_one(
        definition
            .parameter_frames
            .iter()
            .filter(|frame| frame.kind == FeatureParameterFrameKind::SectionRecord),
    )?;
    let v = frame.decoded_values?.get();
    let scale = length_scale.map_or(1.0, PositiveReal::get);
    Some(FrameValue {
        origin: FinitePoint3::new(Point3::new(v[9] * scale, v[10] * scale, v[11] * scale))?,
        x_axis: UnitVector3::normalized(Vector3::new(v[0], v[1], v[2]))?,
        y_axis: UnitVector3::normalized(Vector3::new(v[3], v[4], v[5]))?,
        z_axis: UnitVector3::normalized(Vector3::new(v[6], v[7], v[8]))?,
    })
}

/// Whether the solved plane of `surface` is the plane of `frame`.
fn lies_in(geometry: &Topology, surface: u32, frame: &FrameValue) -> bool {
    let Some(carrier) = exactly_one(
        geometry
            .surfaces
            .iter()
            .filter(|item| numbered_identity(item.id.as_str(), SURFACE) == Some(surface)),
    ) else {
        return false;
    };
    let Some(SolvedSurfaceGeometry::Plane(plane)) = carrier.geometry.solved() else {
        return false;
    };
    let normal = Vector3::from(frame.z_axis);
    let cap = Vector3::from(*plane.frame().axis());
    let across = normal.cross(cap);
    let point = *plane.origin().as_raw();
    let origin = *frame.origin.as_raw();
    let height = normal.dot(Vector3::new(
        point.x - origin.x,
        point.y - origin.y,
        point.z - origin.z,
    ));
    across.dot(across) <= PLANE_TOLERANCE * PLANE_TOLERANCE && height.abs() <= PLANE_TOLERANCE
}

/// Give the one unplaced sketch of `feature` the frame its section record
/// stores, where the section cap of `feature` lies in that plane.
fn place(
    geometry: &Topology,
    sketches: &mut [Sketch],
    tables: &[FeatureEntityTable],
    rows: &[SurfaceRow],
    feature: &FeatureId,
    frame: FrameValue,
) {
    let confirmed = numbered_identity(feature.as_str(), FEATURE)
        .and_then(|key| section_cap(tables, rows, key))
        .is_some_and(|surface| lies_in(geometry, surface, &frame));
    let mut owned = sketches
        .iter_mut()
        .filter(|sketch| sketch.owner == *feature);
    let (true, Some(sketch), None) = (confirmed, owned.next(), owned.next()) else {
        return;
    };
    let SketchPlane::Placed(placement) = &mut sketch.plane else {
        return;
    };
    if placement.resolved.is_some() {
        return;
    }
    placement.resolved = Some(frame);
    placement.inputs.clear();
    sketch.origin = Some(SketchOrigin::Stored);
}

/// State the section plane of each trajectory sweep whose section record and
/// finished body agree.
pub(super) fn apply(
    scan: &ContainerScan,
    length_scale: Option<PositiveReal>,
    ir: &mut CadIr,
    timeline: &[&FeatureRecord],
) {
    for record in timeline {
        if !matches!(record.operation, Operation::Sweep(_)) {
            continue;
        }
        let Some(key) = numbered_identity(record.id.as_str(), FEATURE) else {
            continue;
        };
        let Some(definition) = exactly_one(
            scan.features
                .definitions
                .iter()
                .filter(|definition| definition.identity.owner_feature_id() == Some(key)),
        ) else {
            continue;
        };
        let Some(frame) = record_frame(definition, length_scale) else {
            continue;
        };
        let section = model_sketch_id(scan, definition);
        if !ir
            .design
            .sketches
            .iter()
            .any(|sketch| sketch.owner == record.id && section.as_ref() == Some(&sketch.id))
        {
            continue;
        }
        place(
            &ir.geometry,
            &mut ir.design.sketches,
            &scan.features.entity_tables,
            &scan.surfaces.rows,
            &record.id,
            frame,
        );
    }
}

#[cfg(test)]
mod tests;
