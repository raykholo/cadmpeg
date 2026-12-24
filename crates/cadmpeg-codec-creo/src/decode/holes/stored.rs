// SPDX-License-Identifier: Apache-2.0
//! What the keyed definition entry of a hole states: its depth, the plane it
//! starts on, its drilling sense and its offset references.

use std::num::NonZeroU32;

use cadmpeg_ir::geometry::analytic::CylinderSurface;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{FiniteReal, Length, NonZeroLength};

use super::super::feature_history::dimensions::feature_dimension_table_complete;
use super::super::operation::{HoleDepth, HoleOffset, HolePattern};
use super::super::sketch::equations_coordinate::approximately_equal;
use super::super::uniqueness::exactly_one;
use crate::container::ContainerScan;
use crate::feature::definitions::FeatureDimension;
use crate::feature::hole_entries::{HoleEntry, HoleFrame, HoleInstruction, Operand};
use crate::feature::rows::{hole_depth_choice, HoleDepthChoice};
use crate::feature::schema::SchemaClass;
use crate::vecmath::{add, dot, scale, sub};

/// Instruction kind of the face a hole is placed on.
const PLACEMENT_FACE: u32 = 5;
/// Instruction kind of a distance from a reference plane.
const OFFSET_REFERENCE: u32 = 6;
/// Instruction kind of the datum plane a straight hole starts on.
const START_PLANE: u32 = 26;
/// Instruction kind of the drill-point angle, in degrees.
const POINT_ANGLE: u32 = 5528;
/// Instruction kind of the depth to the drill shoulder.
const DEPTH: u32 = 5538;
/// Instruction kind of the header of the pattern that made the hole.
const PATTERN_HEADER: u32 = 7054;
/// Transform kind of the frame that the pattern copies.
const LEADER_FRAME: u32 = 12;
/// Transform kinds of the displacement from the leader, without an entity and
/// for the pattern header.
const COPY_DISPLACEMENT: u32 = 20;
const HEADER_DISPLACEMENT: u32 = 40;
/// Transform kind whose frame lies on the plane of its entity.
const PLANE_FRAME: u32 = 29;
/// Section dimension types of a length and of an angle.
const LENGTH_DIMENSION: u32 = 2;
const ANGLE_DIMENSION: u32 = 10;

fn close(first: f64, second: f64) -> bool {
    FiniteReal::new(first)
        .zip(FiniteReal::new(second))
        .is_some_and(|(first, second)| approximately_equal(first, second))
}

/// The one keyed entry of a hole feature.
fn entry<'a>(scan: &'a ContainerScan<'_>, feature_id: u32) -> Option<&'a HoleEntry> {
    exactly_one(
        scan.features
            .hole_entries
            .iter()
            .filter(|entry| entry.feature_id == feature_id),
    )
}

/// Whether exactly one surface row, visible or not, has the identifier, and
/// the feature owns it.
fn owns_surface(scan: &ContainerScan<'_>, feature_id: u32, surface_id: u32) -> bool {
    exactly_one(
        scan.surfaces
            .rows
            .iter()
            .chain(&scan.surfaces.nonvisible_rows)
            .filter(|row| row.id == surface_id),
    )
    .is_some_and(|row| row.feature_id == feature_id)
}

/// The row that `instruction` names in the section that `entry` holds: the
/// first geometry operand is the external identifier, the second one a surface
/// of the hole, and no dimension and no reference is named.
fn section_dimension<'a>(
    scan: &'a ContainerScan<'_>,
    entry: &HoleEntry,
    instruction: &HoleInstruction,
    dimension_type: u32,
) -> Option<&'a FeatureDimension> {
    let [Operand::Id(external_id), Operand::Id(surface_id)] = instruction.geometry else {
        return None;
    };
    ([instruction.dimension, instruction.reference] == [Operand::Null; 2]
        && owns_surface(scan, entry.feature_id, surface_id))
    .then_some(())?;
    let table = exactly_one(scan.features.definitions.iter().filter_map(|definition| {
        let schema = definition.identity.schema_id().map(NonZeroU32::get);
        (schema == Some(SchemaClass::Hole.code()) && entry.range.contains(&definition.offset))
            .then_some(definition.dimensions.as_ref()?)
    }))?;
    feature_dimension_table_complete(table).then_some(())?;
    exactly_one(
        table
            .rows
            .iter()
            .filter(|row| row.external_id == external_id),
    )
    .filter(|row| row.dimension_type == dimension_type)
}

/// The depth to the shoulder that the depth instruction of a drilled hole
/// states. The section of the same entry must state this depth and the drill
/// point angle too.
pub(in crate::decode) fn stored_depth(
    scan: &ContainerScan<'_>,
    feature_id: u32,
) -> Option<NonZeroLength> {
    (hole_depth_choice(&scan.features.rows, feature_id) == Some(HoleDepthChoice::Profile))
        .then_some(())?;
    let entry = entry(scan, feature_id)?;
    let agrees = |kind, dimension_type, in_section: fn(f64) -> f64| {
        let instruction = entry.instruction(kind)?;
        let value = instruction.value.filter(|value| *value > 0.0)?;
        let row = section_dimension(scan, entry, instruction, dimension_type)?;
        close(row.value.resolved()?.abs(), in_section(value)).then_some(value)
    };
    agrees(POINT_ANGLE, ANGLE_DIMENSION, f64::to_radians)?;
    NonZeroLength::new(agrees(DEPTH, LENGTH_DIMENSION, |value| value)?)
}

/// The depth of a hole from its depth choice, the depth that its dimension
/// table or its geometry gives, and the depth of its instruction. A measured
/// depth checks the instruction: where the two differ, the instruction is not
/// the depth of this geometry and the measured depth stands as a measured one.
pub(in crate::decode) fn hole_depth(
    choice: Option<HoleDepthChoice>,
    found: Option<HoleDepth>,
    stored: Option<NonZeroLength>,
) -> HoleDepth {
    if choice == Some(HoleDepthChoice::ThroughAll) {
        return HoleDepth::ThroughAll;
    }
    match (found, stored) {
        (Some(HoleDepth::Computed(measured)), Some(stored))
            if close(measured.get().abs(), stored.get()) =>
        {
            HoleDepth::Stored(stored)
        }
        (Some(found), _) => found,
        (None, Some(stored)) => HoleDepth::Stored(stored),
        (None, None) => HoleDepth::Unread,
    }
}

/// The face that the placement instruction names at zero distance.
pub(in crate::decode) fn placement_face(scan: &ContainerScan<'_>, feature_id: u32) -> Option<u32> {
    zero_distance_operand(entry(scan, feature_id)?, scan, PLACEMENT_FACE)
}

/// The entity that the one instruction of `kind` names at zero distance, with
/// a surface of the hole as the other operand.
fn zero_distance_operand(entry: &HoleEntry, scan: &ContainerScan<'_>, kind: u32) -> Option<u32> {
    let instruction = entry.instruction(kind)?;
    let [Operand::Id(entity), Operand::Id(surface)] = instruction.geometry else {
        return None;
    };
    (instruction.value == Some(0.0)
        && [instruction.dimension, instruction.reference] == [Operand::Null; 2]
        && owns_surface(scan, entry.feature_id, surface)
        && !owns_surface(scan, entry.feature_id, entity))
    .then_some(entity)
}

/// Where a through hole starts and which way it is drilled.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(in crate::decode) struct DrilledFromPlane {
    /// Geometry identifier of the datum plane.
    pub(in crate::decode) plane: u32,
    /// The end of the bore axis on that plane.
    pub(in crate::decode) position: Point3,
    /// Unit direction from the plane into the bore.
    pub(in crate::decode) direction: Vector3,
}

/// The start of a through hole on the datum plane that its instruction names.
/// The bore leaves that plane on one side, which is the drilling sense: the
/// plane is perpendicular to the axis and holds exactly one end of the wall,
/// whose other end is `length` from `bore`'s origin along its axis.
pub(in crate::decode) fn drilled_from_plane(
    scan: &ContainerScan<'_>,
    feature_id: u32,
    bore: &CylinderSurface,
    length: NonZeroLength,
) -> Option<DrilledFromPlane> {
    (hole_depth_choice(&scan.features.rows, feature_id) == Some(HoleDepthChoice::ThroughAll))
        .then_some(())?;
    let entry = entry(scan, feature_id)?;
    let plane = zero_distance_operand(entry, scan, START_PLANE)?;
    let frame = entry.transform(PLANE_FRAME, plane)?.frame;
    let [.., normal] = frame.axes;
    let axis = <[f64; 3]>::from(*bore.frame().axis().as_raw());
    (close(dot(normal, normal), 1.0) && close(dot(axis, normal).abs(), 1.0)).then_some(())?;
    let near = <[f64; 3]>::from(bore.origin().get());
    let far = add(near, scale(axis, length.get()));
    let on_plane = |point| close(dot(sub(point, frame.origin), normal), 0.0);
    let (position, direction) = match (on_plane(near), on_plane(far)) {
        (true, false) => (near, axis),
        (false, true) => (far, scale(axis, -1.0)),
        _ => return None,
    };
    let sense = length.get().signum();
    Some(DrilledFromPlane {
        plane,
        position: Point3::from(position),
        direction: Vector3::from(scale(direction, sense)),
    })
}

/// The distances from reference planes that the entry states, in row order.
/// The rows give a dimension or none and no reference.
pub(in crate::decode) fn offset_references(
    scan: &ContainerScan<'_>,
    feature_id: u32,
) -> Vec<HoleOffset> {
    let Some(entry) = entry(scan, feature_id) else {
        return Vec::new();
    };
    let offset = |row: &HoleInstruction| {
        let [Operand::Id(plane), Operand::Id(surface)] = row.geometry else {
            return None;
        };
        let dimension = match row.dimension {
            Operand::Null => None,
            Operand::Id(id) => Some(id),
            Operand::Reserved => return None,
        };
        (row.reference == Operand::Null && owns_surface(scan, feature_id, surface))
            .then_some(())?;
        Some(HoleOffset {
            plane,
            distance: Length::new(row.value?)?,
            dimension,
        })
    };
    entry
        .instructions
        .iter()
        .filter(|row| row.kind == OFFSET_REFERENCE)
        .map(offset)
        .collect::<Option<Vec<_>>>()
        .unwrap_or_default()
}

/// The origin and the normal of a reference plane: the frame that the entry
/// stores for it, or its datum record when the entry stores none.
fn reference_plane(
    scan: &ContainerScan<'_>,
    entry: &HoleEntry,
    plane: u32,
) -> Option<([f64; 3], [f64; 3])> {
    if entry
        .transforms
        .iter()
        .any(|row| row.kind == PLANE_FRAME && row.entity_id == plane)
    {
        let frame = entry.transform(PLANE_FRAME, plane)?.frame;
        let [.., normal] = frame.axes;
        return close(dot(normal, normal), 1.0).then_some((frame.origin, normal));
    }
    let datum = exactly_one(scan.planes.datums.iter().filter(|datum| datum.id == plane))?.plane();
    Some((scale(datum.normal(), datum.offset()), datum.normal()))
}

/// Whether two offset references put the hole at `position`: each distance is
/// the one of the position along the normal of its plane, and the two planes
/// and the drilling direction are perpendicular to each other. The references
/// of a pattern member place the leader of the pattern and do not.
pub(in crate::decode) fn offsets_place(
    scan: &ContainerScan<'_>,
    feature_id: u32,
    offsets: &[HoleOffset],
    position: [f64; 3],
    direction: [f64; 3],
) -> bool {
    let normal = |offset: &HoleOffset| {
        let (origin, normal) = reference_plane(scan, entry(scan, feature_id)?, offset.plane)?;
        (close(dot(sub(position, origin), normal), offset.distance.get())
            && close(dot(normal, direction), 0.0))
        .then_some(normal)
    };
    let [first, second] = offsets else {
        return false;
    };
    normal(first)
        .zip(normal(second))
        .is_some_and(|(first, second)| close(dot(first, second), 0.0))
}

/// The pattern that made a hole as a displaced copy of its leader. The entry
/// names the header, states the same displacement for the header and for the
/// copy, and its frame is the displaced leader frame. Exactly one hole that no
/// pattern made has that leader frame.
pub(in crate::decode) fn pattern_copy(
    scan: &ContainerScan<'_>,
    feature_id: u32,
) -> Option<HolePattern> {
    const UNTURNED: [[f64; 3]; 3] = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]];
    let same = |first: HoleFrame, second: HoleFrame| {
        let slots = |frame: HoleFrame| frame.axes.into_iter().chain([frame.origin]).flatten();
        slots(first)
            .zip(slots(second))
            .all(|(first, second)| close(first, second))
    };
    let entry = entry(scan, feature_id)?;
    let header = zero_distance_operand(entry, scan, PATTERN_HEADER)?;
    let displacement = entry.transform(COPY_DISPLACEMENT, 0)?.frame;
    let unturned = HoleFrame {
        axes: UNTURNED,
        ..displacement
    };
    let of_header = entry.transform(HEADER_DISPLACEMENT, header)?.frame;
    (same(displacement, unturned) && same(displacement, of_header)).then_some(())?;
    let copied = entry.transform(LEADER_FRAME, 0)?.frame;
    let displaced = HoleFrame {
        origin: add(copied.origin, displacement.origin),
        ..copied
    };
    same(displaced, entry.frame).then_some(())?;
    let leader = exactly_one(scan.features.hole_entries.iter().filter(|other| {
        other
            .instructions
            .iter()
            .all(|row| row.kind != PATTERN_HEADER)
            && same(other.frame, copied)
    }))?;
    let [x, y, z] = displacement.origin.map(Length::new);
    Some(HolePattern {
        header,
        leader: leader.feature_id,
        translation: [x?, y?, z?],
    })
}

#[cfg(test)]
mod tests;
