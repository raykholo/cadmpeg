// SPDX-License-Identifier: Apache-2.0
//! Flat-wall feature forms and owner-bound thickness dimensions.

use crate::container::ContainerScan;
use crate::decode::operation::Operation;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::sweep::planes::feature_plane_equations;
use crate::decode::uniqueness::{exactly_one, unique_feature_profile_ref};
use crate::feature::dimensions::ModelDimension;
use crate::feature::schema::SchemaClass;
use crate::vecmath::dot;
use cadmpeg_ir::design::ops::sheet_metal::NormalSide;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::scalar::NonZeroLength;

/// Difference from one of the cosine between a cap normal and the section
/// normal.
const EPS_CAP_ALIGNMENT: f64 = 1.0e-10;
/// Relative distance within which a cap lies at its station.
const EPS_CAP_STATION: f64 = 1.0e-6;

/// Whether the feature has rows and all of them state the flat-wall form.
pub(super) fn states_flat_wall(scan: &ContainerScan, feature_id: u32) -> bool {
    let mut rows = scan
        .features
        .rows
        .iter()
        .filter(|row| row.feature_id == feature_id)
        .peekable();
    rows.peek().is_some()
        && rows.all(|row| {
            row.root_schema_class == Some(SchemaClass::Surface) && row.feature_form() == Some(1024)
        })
}

/// Read a flat wall when every row of its owner states the flat-wall form.
pub(in super::super) fn wall_operation(
    scan: &ContainerScan,
    ir: &CadIr,
    carriers: &SourceUnitCarriers,
    feature_id: u32,
) -> Option<Operation> {
    if !states_flat_wall(scan, feature_id) {
        return None;
    }
    let thickness = signed_thickness(&scan.features.dimensions, feature_id);
    Some(Operation::Wall {
        profile: unique_feature_profile_ref(scan, carriers, feature_id),
        thickness,
        side: thickness
            .and_then(|thickness| material_side(scan, ir, carriers, feature_id, thickness)),
    })
}

/// The side of the section that the wall's own caps enclose.
///
/// One cap must lie on the section plane and one a thickness from it. A plane
/// of the wall that is unread, or that is parallel to the section at another
/// station, states no side.
fn material_side(
    scan: &ContainerScan,
    ir: &CadIr,
    carriers: &SourceUnitCarriers,
    feature_id: u32,
    thickness: NonZeroLength,
) -> Option<NormalSide> {
    let section = exactly_one(
        scan.features
            .section_transforms
            .iter()
            .filter(|transform| transform.feature_id == Some(feature_id)),
    )?;
    let (origin, normal) = (section.origin(), section.normal());
    let thickness = thickness.get().abs();
    let scale = origin.map(f64::abs).into_iter().fold(thickness, f64::max);
    let at = |station: f64, expected: f64| {
        (station - expected).abs() <= EPS_CAP_STATION * scale.max(1.0)
    };
    let (mut on_section, mut along, mut against) = (false, false, false);
    for plane in feature_plane_equations(scan, ir, carriers, feature_id)? {
        if (dot(plane.normal, normal).abs() - 1.0).abs() > EPS_CAP_ALIGNMENT {
            continue;
        }
        let station = dot(
            std::array::from_fn(|axis| plane.origin[axis] - origin[axis]),
            normal,
        );
        if at(station, 0.0) {
            on_section = true;
        } else if at(station, thickness) {
            along = true;
        } else if at(station, -thickness) {
            against = true;
        } else {
            return None;
        }
    }
    match (on_section, along, against) {
        (true, true, false) => Some(NormalSide::Along),
        (true, false, true) => Some(NormalSide::Against),
        _ => None,
    }
}

fn signed_thickness(dimensions: &[ModelDimension], feature_id: u32) -> Option<NonZeroLength> {
    let mut value = None;
    for dimension in dimensions
        .iter()
        .filter(|row| row.feature_id == Some(feature_id) && row.dim_type == 9)
    {
        let candidate = NonZeroLength::new(dimension.value?)?;
        if value.is_some_and(|previous| previous != candidate) {
            return None;
        }
        value = Some(candidate);
    }
    value
}

#[cfg(test)]
mod tests;
