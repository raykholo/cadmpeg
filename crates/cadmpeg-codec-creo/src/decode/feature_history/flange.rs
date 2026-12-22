// SPDX-License-Identifier: Apache-2.0
//! Flange feature forms and owner-bound angle, height, and radius dimensions.

use crate::container::ContainerScan;
use crate::decode::operation::Operation;
use crate::feature::dimensions::ModelDimension;
use cadmpeg_ir::design::ops::sheet_metal::HeightDatum;
use cadmpeg_ir::scalar::{Angle, PositiveLength};

/// First `attr_arr` element of the dimensions that state the wall's own height
/// and angle, as opposed to the other dimensions the flange owns.
const WALL_DIMENSION_ATTRIBUTE: u32 = 0x121;
/// `dim_type` of a wall height measured from the outer sharp corner.
const OUTER_HEIGHT_DIMENSION_TYPE: u32 = 1;
/// `dim_type` of a wall height measured from the inner sharp corner.
const INNER_HEIGHT_DIMENSION_TYPE: u32 = 2;
/// `dim_type` of a radius dimension.
const RADIUS_DIMENSION_TYPE: u32 = 3;

/// Read an agreed flange form and its consensus owner-bound dimensions.
pub(in super::super) fn flange_operation(
    scan: &ContainerScan,
    feature_id: u32,
) -> Option<Operation> {
    let mut rows = scan
        .features
        .rows
        .iter()
        .filter(|row| row.feature_id == feature_id)
        .peekable();
    rows.peek()?;
    if !rows.all(|row| {
        row.root_schema_class
            .is_some_and(|class| class.code() == 952)
            && row.feature_form() == Some(0)
    }) {
        return None;
    }
    let angle = (|| {
        let mut value = None;
        for dimension in scan
            .features
            .dimensions
            .iter()
            .filter(|row| row.feature_id == Some(feature_id) && row.dim_type == 10)
        {
            let candidate = Angle::new(dimension.value?.to_radians())?;
            if value.is_some_and(|previous| previous != candidate) {
                return None;
            }
            value = Some(candidate);
        }
        value
    })();
    Some(Operation::Flange {
        angle,
        height: height(&scan.features.dimensions, feature_id),
        radius: radius(&scan.features.dimensions, feature_id),
    })
}

/// The wall height: every owner-bound length dimension that carries the wall
/// attribute must state one positive value and one sharp corner.
fn height(dimensions: &[ModelDimension], feature_id: u32) -> Option<(PositiveLength, HeightDatum)> {
    agreed(
        dimensions
            .iter()
            .filter(|row| {
                row.feature_id == Some(feature_id)
                    && row.attribute == Some(WALL_DIMENSION_ATTRIBUTE)
            })
            .filter_map(|row| {
                let datum = match row.dim_type {
                    OUTER_HEIGHT_DIMENSION_TYPE => HeightDatum::OuterSharp,
                    INNER_HEIGHT_DIMENSION_TYPE => HeightDatum::InnerSharp,
                    _ => return None,
                };
                Some(
                    row.value
                        .and_then(PositiveLength::new)
                        .map(|value| (value, datum)),
                )
            }),
    )
}

/// The inside bend radius: every owner-bound radius dimension must state one
/// positive value.
fn radius(dimensions: &[ModelDimension], feature_id: u32) -> Option<PositiveLength> {
    agreed(
        dimensions
            .iter()
            .filter(|row| {
                row.feature_id == Some(feature_id) && row.dim_type == RADIUS_DIMENSION_TYPE
            })
            .map(|row| row.value.and_then(PositiveLength::new)),
    )
}

/// The value every candidate states, or `None` when there is no candidate, one
/// is unread, or two differ.
fn agreed<T: PartialEq>(mut candidates: impl Iterator<Item = Option<T>>) -> Option<T> {
    let first = candidates.next()??;
    candidates
        .all(|candidate| candidate.as_ref() == Some(&first))
        .then_some(first)
}

#[cfg(test)]
mod tests;
