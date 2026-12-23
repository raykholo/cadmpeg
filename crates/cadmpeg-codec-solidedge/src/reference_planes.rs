// SPDX-License-Identifier: Apache-2.0
//! Reference planes: the stored placement, and the parents that drive it.

mod parents;

use crate::construction;
use crate::extents::{real_at, DOUBLE_CLASS, MM_PER_M};
use crate::features::{feature_id, Kind, Listed};
use crate::layout::double_value;
use crate::layout::{reference_plane, reference_plane_construction};
use crate::loss::SolidEdgeLossCode;
use crate::psm::TypeTable;
use crate::psm::{Cluster, Object};
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::{kinds, Construction, PlaneValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::datum::{Datum, DatumElement};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};
use std::collections::{BTreeMap, BTreeSet};

const REAL: usize = 8;
const EPS_NORMAL_UNIT: f64 = 1e-6;

/// An x axis perpendicular to `normal`, for a plane that stores none.
fn made_x_axis(normal: Vector3) -> Option<UnitVector3> {
    let basis = if normal.x.abs() <= normal.y.abs() && normal.x.abs() <= normal.z.abs() {
        Vector3::new(1.0, 0.0, 0.0)
    } else if normal.y.abs() <= normal.z.abs() {
        Vector3::new(0.0, 1.0, 0.0)
    } else {
        Vector3::new(0.0, 0.0, 1.0)
    };
    UnitVector3::normalized(normal.cross(basis))
}

/// The plane of a `ReferencePlaneObject` as a construction, in millimetres.
pub(crate) fn plane(object: &Object<'_>) -> Result<Construction<kinds::Plane>, String> {
    let at = |base: usize, slot: &str| -> Result<Vector3, String> {
        let get = |index: usize| {
            index
                .checked_mul(REAL)
                .and_then(|bytes| base.checked_add(bytes))
                .ok_or_else(|| "an offset overflows".to_owned())
                .and_then(|offset| real_at(object, offset, slot))
        };
        Ok(Vector3::new(get(0)?, get(1)?, get(2)?))
    };
    let point = at(reference_plane::POINT, "reference-plane point slot 13")?;
    let normal = at(reference_plane::NORMAL, "reference-plane normal slot 37")?;
    if (normal.norm() - 1.0).abs() > EPS_NORMAL_UNIT {
        return Err("the reference-plane normal slot 37 is not a unit vector".to_owned());
    }
    Ok(Construction::<kinds::Plane> {
        resolved: Some(PlaneValue {
            origin: finite_point(Vector3::new(
                point.x * MM_PER_M,
                point.y * MM_PER_M,
                point.z * MM_PER_M,
            ))?,
            normal: UnitVector3::normalized(normal).ok_or_else(|| {
                "the reference-plane normal slot 37 is not a unit vector".to_owned()
            })?,
            x_axis: at(reference_plane::X_AXIS, "reference-plane x-axis slot 61")
                .ok()
                .filter(|axis| {
                    (axis.norm() - 1.0).abs() <= EPS_NORMAL_UNIT
                        && axis.dot(normal).abs() <= EPS_NORMAL_UNIT
                })
                .and_then(|axis| UnitVector3::normalized(axis - normal.scale(axis.dot(normal))))
                .or_else(|| made_x_axis(normal))
                .ok_or_else(|| "the reference plane frame is degenerate".to_owned())?,
        }),
        ..construction::empty()
    })
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let feature_indices = ir
        .design
        .features
        .iter()
        .enumerate()
        .map(|(i, row)| (row.id.clone(), i))
        .collect::<std::collections::BTreeMap<_, _>>();
    let mut earlier = BTreeSet::new();
    for entry in listed {
        if !matches!(&entry.kind, Kind::Other(class) if class == "ReferencePlaneObject") {
            continue;
        }
        let result = cluster
            .object(entry.object)
            .ok_or_else(|| "the plane object is absent".to_owned())
            .and_then(|object| {
                let mut plane = plane(&object)?;
                let placed = plane.resolved.as_ref().ok_or("the plane has no position")?;
                let followed = parents::inputs(cluster, types, &object, placed, &earlier, ir).map(
                    |followed| {
                        plane.inputs = followed.inputs;
                        followed.assumed
                    },
                );
                Ok((plane, followed))
            });
        match result {
            Ok((plane, followed)) => {
                if let Some(feature) = feature_indices
                    .get(&feature_id(entry.object))
                    .and_then(|&i| ir.design.features.get_mut(i))
                {
                    earlier.insert(entry.object);
                    feature.definition.operation = FeatureOperation::Datum(Box::new(Datum {
                        element: DatumElement::Plane(plane),
                        link: None,
                        native_options: if followed.is_err() {
                            stored_options(cluster, types, entry.object)
                        } else {
                            NativeOptions::new()
                        },
                        source_settings: BTreeMap::new(),
                    }));
                    let reason = match followed {
                        Ok(assumed) => {
                            if let Some(assumed) = assumed {
                                losses.push(SolidEdgeLossCode::FeaturePlaneOriginAssumed.note(
                                    format!(
                                        "reference-plane object {:#x}: the plane follows its \
                                         parents; {assumed}",
                                        entry.object
                                    ),
                                ));
                            }
                            continue;
                        }
                        Err(reason) => reason,
                    };
                    let unread = unread_construction(cluster, types, entry.object);
                    if !unread.is_empty() {
                        feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                        losses.push(SolidEdgeLossCode::FeaturePlaneUnread.note(format!(
                            "reference-plane object {:#x}: the {} do not read; the plane is stated at its stored position without them",
                            entry.object,
                            unread.join(", ")
                        )));
                    }
                    losses.push(
                        SolidEdgeLossCode::FeaturePlaneConstructionAssumed.note(format!(
                        "reference-plane object {:#x}: the plane is stated at its stored position \
                         and does not follow its parents: {reason}; the construction type and \
                         parent identifiers remain native",
                        entry.object
                    )),
                    );
                }
            }
            Err(reason) => {
                if let Some(feature) = feature_indices
                    .get(&feature_id(entry.object))
                    .and_then(|&i| ir.design.features.get_mut(i))
                {
                    if let Some(kind) =
                        CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "ReferencePlaneObject")
                    {
                        feature.definition.operation = FeatureOperation::Native {
                            kind,
                            marker: None,
                            native_options: stored_options(cluster, types, entry.object),
                            source_settings: BTreeMap::new(),
                        };
                    }
                }
                losses.push(
                    SolidEdgeLossCode::FeaturePlaneUnread
                        .note(format!("reference-plane object {}: {reason}", entry.object)),
                );
            }
        }
    }
}

/// The parent slots with the native option and the diagnostic name of each.
const PARENTS: [(usize, &str, &str); 3] = [
    (
        reference_plane_construction::FIRST_PARENT,
        "plane-first-parent-object",
        "first parent slot",
    ),
    (
        reference_plane_construction::SECOND_PARENT,
        "plane-second-parent-object",
        "second parent slot",
    ),
    (
        reference_plane_construction::EDGE,
        "plane-third-parent-object",
        "third parent slot",
    ),
];

/// The identifier in the construction slot `after` bytes after the function
/// name that ends at `end`.
fn construction_slot(object: &Object<'_>, end: usize, after: usize) -> Option<u32> {
    View::u32_le_at(object.bytes, end.checked_add(after)?)
}

/// The construction type that the object `id` holds.
fn construction_type(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<FiniteReal> {
    cluster
        .object(id)
        .filter(|target| types.class_name(target.form, target.flags) == Some(DOUBLE_CLASS))
        .and_then(|target| View::f64_le_at(target.bytes, double_value::VALUE))
        .and_then(FiniteReal::new)
}

fn stored_options(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> NativeOptions {
    let mut options = BTreeMap::new();
    let Some((object, end)) = cluster
        .object(id)
        .and_then(|object| Some((object, parents::function_end(&object)?)))
    else {
        return options;
    };
    let key = |name| CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name);
    let integer = |id: u32| NativeOption::Integer(Dimension::Literal(i64::from(id)));
    if let Some(selector) = construction_slot(&object, end, reference_plane_construction::KIND) {
        if let Some(key) = key("plane-construction-selector-object") {
            options.insert(key, integer(selector));
        }
        if let (Some(value), Some(key)) = (
            construction_type(cluster, types, selector),
            key("plane-construction-kind"),
        ) {
            options.insert(key, NativeOption::Real(Dimension::Literal(value)));
        }
    }
    for (after, name, _) in PARENTS {
        if let (Some(value), Some(key)) = (construction_slot(&object, end, after), key(name)) {
            options.insert(key, integer(value));
        }
    }
    options
}

/// The construction parts of a plane object that do not read: an absent
/// function, a slot that lies outside the object, or a stored type object
/// with no finite value.
fn unread_construction(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Vec<&'static str> {
    let Some(object) = cluster.object(id) else {
        return Vec::new();
    };
    let Some(end) = parents::function_end(&object) else {
        return vec!["construction function and slots"];
    };
    let mut unread = Vec::new();
    match construction_slot(&object, end, reference_plane_construction::KIND) {
        None => unread.push("construction type slot"),
        Some(0) => {}
        Some(selector) => {
            if construction_type(cluster, types, selector).is_none() {
                unread.push("construction type value");
            }
        }
    }
    for (after, _, name) in PARENTS {
        if construction_slot(&object, end, after).is_none() {
            unread.push(name);
        }
    }
    unread
}

fn finite_point(at: Vector3) -> Result<FinitePoint3, String> {
    FinitePoint3::new(Point3::new(at.x, at.y, at.z)).ok_or_else(|| {
        "the reference-plane point slot 13 is not finite after unit conversion".to_owned()
    })
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]
    use super::*;

    fn object(bytes: &[u8]) -> Object<'_> {
        Object {
            id: 1,
            form: 0,
            flags: 0,
            bytes,
        }
    }

    #[test]
    fn stored_plane_preserves_point_and_normal() {
        let mut bytes = vec![0; reference_plane::LEN];
        for (offset, value) in [
            (reference_plane::POINT, 0.025_f64),
            (reference_plane::NORMAL + 16, 1.0),
        ] {
            bytes[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
        }
        let resolved = plane(&object(&bytes)).unwrap().resolved.unwrap();
        assert_eq!(
            resolved.origin,
            FinitePoint3::new(Point3::new(25.0, 0.0, 0.0)).unwrap()
        );
        assert_eq!(
            resolved.normal,
            UnitVector3::normalized(Vector3::new(0.0, 0.0, 1.0)).unwrap()
        );
    }

    #[test]
    fn non_finite_point_names_its_slot() {
        let mut bytes = vec![0; reference_plane::LEN];
        bytes[reference_plane::POINT..reference_plane::POINT + 8]
            .copy_from_slice(&f64::NAN.to_le_bytes());
        assert!(plane(&object(&bytes))
            .unwrap_err()
            .contains("point slot 13"));
    }

    #[test]
    fn invalid_plane_stays_unread() {
        assert!(plane(&object(&[0; reference_plane::LEN])).is_err());
        assert!(plane(&object(&[0; 12])).is_err());
    }
}
