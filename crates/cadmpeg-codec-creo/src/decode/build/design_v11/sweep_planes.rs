// SPDX-License-Identifier: Apache-2.0
//! The planes of a trajectory sweep's section and path sketches.
//!
//! The section definition of a `07 S2D` header stores a compact
//! section-location frame. A mirrored or patterned copy of a feature keeps the
//! frame of its source, so the frame is stated only where the finished body
//! confirms it: the cap face that the section covers, named by the
//! generated-table entry class `204`, lies in the frame's plane.
//!
//! The path sketch's definition can store its section-location frame with one
//! framing byte before the array header. That frame is read here alone, where
//! it is the definition's one section-location frame and lies in the plane
//! that the section names.

use std::collections::BTreeMap;

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::sketch::{Sketch, SketchOrigin, SketchPlane};
use cadmpeg_ir::document::{CadIr, Topology};
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::PositiveReal;
use cadmpeg_ir::units::FinitePoint3;

use crate::container::ContainerScan;
use crate::datum::DatumPlaneRecord;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Operation, Sweep};
use crate::decode::sketch_ids::model_sketch_id;
use crate::decode::surfaces::prototypes::{
    first_instance_nonvisible_plane_frames, frame_places_plane, PrototypeLocalFrame,
};
use crate::decode::uniqueness::exactly_one;
use crate::feature::definitions::{
    FeatureDefinition, FeatureParameterFrame, FeatureParameterFrameKind, FeatureParameterFrameOwner,
};
use crate::feature::entity::FeatureEntityTable;
use crate::identity::numbered_identity;
use crate::surface::{unique_surface_row, SurfaceKind, SurfaceRow};
use crate::vecmath::{cross, dot, local_system_lanes, normalize, scale, unit_direction};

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
    frame_value(frame, length_scale)
}

/// The frame that `frame` stores, with its origin in millimetres.
fn frame_value(
    frame: &FeatureParameterFrame,
    length_scale: Option<PositiveReal>,
) -> Option<FrameValue> {
    let [x_axis, y_axis, z_axis, origin] = local_system_lanes(frame.decoded_values?.get());
    let factor = length_scale.map_or(1.0, PositiveReal::get);
    Some(FrameValue {
        origin: FinitePoint3::new(Point3::from(scale(origin, factor)))?,
        x_axis: unit_direction(x_axis)?,
        y_axis: unit_direction(y_axis)?,
        z_axis: unit_direction(z_axis)?,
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
    let across = normal.cross(Vector3::from(*plane.frame().axis()));
    let height = normal.dot(plane.origin().get().vector_from(frame.origin.get()));
    across.dot(across) <= PLANE_TOLERANCE * PLANE_TOLERANCE && height.abs() <= PLANE_TOLERANCE
}

/// Give an unplaced `sketch` the stored `frame`.
fn resolve(sketch: &mut Sketch, frame: FrameValue) {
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

/// The framed `local_sys` of `definition`, where it is the one frame that a
/// section location owns and its plane is the one that the section names: the
/// datum of that identifier, or else the nonvisible plane row.
fn path_frame(
    definition: &FeatureDefinition,
    datums: &[DatumPlaneRecord],
    rows: &BTreeMap<u32, PrototypeLocalFrame>,
    length_scale: Option<PositiveReal>,
) -> Option<FrameValue> {
    let frame = exactly_one(
        definition
            .parameter_frames
            .iter()
            .filter(|frame| frame.owner == FeatureParameterFrameOwner::SectionLocation),
    )?;
    (frame.kind == FeatureParameterFrameKind::FramedLocalSystem).then_some(())?;
    let [x_axis, y_axis, z_axis, origin] = local_system_lanes(frame.decoded_values?.get());
    let normal = normalize(z_axis)?;
    (dot(cross(x_axis, y_axis), normal) >= 1.0 - PLANE_TOLERANCE).then_some(())?;
    let id = definition.section_3d.as_ref()?.sketch_plane_entity_id?;
    let named = if datums.iter().any(|datum| datum.id == id) {
        let plane = exactly_one(datums.iter().filter(|datum| datum.id == id))?.plane();
        let normal = plane.normal();
        (scale(normal, plane.offset()), normal, [0.0; 3])
    } else {
        *rows.get(&id)?
    };
    frame_places_plane(named, origin, normal).then_some(())?;
    frame_value(frame, length_scale)
}

/// Give the path sketch of each trajectory sweep the plane that its framed
/// `local_sys` states. A plane that another rule resolved stays.
fn apply_paths(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    length_scale: Option<PositiveReal>,
    ir: &mut CadIr,
    timeline: &[&FeatureRecord],
) -> Result<(), CodecError> {
    for record in timeline {
        let Operation::Sweep(Sweep {
            path: Some(path), ..
        }) = &record.operation
        else {
            continue;
        };
        let Some(definition) =
            exactly_one(scan.features.definitions.iter().filter(|definition| {
                model_sketch_id(scan, definition).as_ref() == Some(&path.sketch)
            }))
        else {
            continue;
        };
        if !definition
            .parameter_frames
            .iter()
            .any(|frame| frame.kind == FeatureParameterFrameKind::FramedLocalSystem)
        {
            continue;
        }
        // The nonvisible rows are reported where they are transferred.
        let mut unreported = Vec::new();
        let rows = first_instance_nonvisible_plane_frames(ctx, scan, &mut unreported)?;
        let Some(frame) = path_frame(definition, &scan.planes.datums, &rows, length_scale) else {
            continue;
        };
        let mut sketches = ir.design.sketches.iter_mut();
        if let Some(sketch) = sketches.find(|sketch| sketch.id == path.sketch) {
            resolve(sketch, frame);
        }
    }
    Ok(())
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
    resolve(sketch, frame);
}

/// State the path plane of each trajectory sweep, and its section plane where
/// the section record and the finished body agree.
pub(super) fn apply(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    length_scale: Option<PositiveReal>,
    ir: &mut CadIr,
    timeline: &[&FeatureRecord],
) -> Result<(), CodecError> {
    apply_paths(ctx, scan, length_scale, ir, timeline)?;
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
    Ok(())
}

#[cfg(test)]
mod tests;
