// SPDX-License-Identifier: Apache-2.0
//! Constructions that state only a resolved value.

use std::collections::BTreeMap;

use crate::extents::{real_at, MM_PER_M};
use crate::layout::reference_plane;
use crate::psm::Object;
use cadmpeg_ir::design::construction::{kinds, Construction, ConstructionKind, PlaneValue};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

const REAL: usize = 8;
const EPS_NORMAL_UNIT: f64 = 1e-6;

/// A construction with no stored inputs, steps, solution selector, or mode,
/// and no value in any other configuration. The caller states its resolved
/// value through struct update.
pub(crate) fn empty<K: ConstructionKind>() -> Construction<K> {
    Construction {
        inputs: Vec::new(),
        after: Vec::new(),
        solution: None,
        mode: None,
        resolved: None,
        resolved_in: BTreeMap::new(),
    }
}

pub(crate) fn reference_plane(object: &Object<'_>) -> Result<Construction<kinds::Plane>, String> {
    let at = |base: usize| -> Result<Vector3, String> {
        let get = |index: usize| {
            index
                .checked_mul(REAL)
                .and_then(|bytes| base.checked_add(bytes))
                .ok_or_else(|| "an offset overflows".to_owned())
                .and_then(|offset| real_at(object, offset, "reference plane"))
        };
        Ok(Vector3::new(get(0)?, get(1)?, get(2)?))
    };
    let point = at(reference_plane::POINT)?;
    let normal = at(reference_plane::NORMAL)?;
    if (normal.norm() - 1.0).abs() > EPS_NORMAL_UNIT {
        return Err("the reference plane normal is not a unit vector".to_owned());
    }
    let basis = if normal.x.abs() <= normal.y.abs() && normal.x.abs() <= normal.z.abs() {
        Vector3::new(1.0, 0.0, 0.0)
    } else if normal.y.abs() <= normal.z.abs() {
        Vector3::new(0.0, 1.0, 0.0)
    } else {
        Vector3::new(0.0, 0.0, 1.0)
    };
    Ok(Construction::<kinds::Plane> {
        resolved: Some(PlaneValue {
            origin: FinitePoint3::new(Point3::new(
                point.x * MM_PER_M,
                point.y * MM_PER_M,
                point.z * MM_PER_M,
            ))
            .ok_or_else(|| "a stored point is not finite".to_owned())?,
            normal: UnitVector3::normalized(normal)
                .ok_or_else(|| "the reference plane normal is not a unit vector".to_owned())?,
            x_axis: UnitVector3::normalized(normal.cross(basis))
                .ok_or_else(|| "the reference plane frame is degenerate".to_owned())?,
        }),
        ..empty()
    })
}
