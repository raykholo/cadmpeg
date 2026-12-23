// SPDX-License-Identifier: Apache-2.0
//! Typed joints of the placement relations (`docs/formats/solidedge.md` §9.7
//! and §9.9).
//!
//! A pick object stores the point and the direction of its connector in the
//! coordinates of the referenced document. A relation becomes a joint when both
//! connectors read and, for a relation that is not suppressed, the occurrence
//! placements satisfy it.

use std::collections::BTreeMap;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::{
    kinds, AxisValue, Construction, ConstructionInput, InputReference, PlaneValue,
};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::shared::{Alignment, Joint, JointConnector, JointKind};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OccurrencePath, PathStep, PickContext, PickTarget, Picked, Picks, Selection,
    StepRef,
};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::{OperandRecord, Placements, RelationRecord, PICK_CLASS, REF_PLANE_CLASS};
use crate::construction;
use crate::extents::MM_PER_M;
use crate::layout::{
    assembly_old_pick, assembly_plane_pick, assembly_point_pick, assembly_ref_plane_frame,
    assembly_ref_plane_head,
};
use crate::psm::{Cluster, TypeTable};
use crate::reference_planes::in_plane_axis;

/// The form bytes of an axis pick (§9.7).
const AXIS_TAGS: [u8; 3] = [3, 23, 30];
/// Bytes between the name of a reference plane and its frame (§9.7).
const REF_PLANE_NAME_TAIL: usize = 8;
/// Bit of a planar relation's flags that states a free offset (§9.7).
const FREE_OFFSET_FLAG: u32 = 0x4;
/// Bit of an axial relation's flags that locks the rotation (§9.7).
const LOCK_ROTATION_FLAG: u32 = 0x8;
/// Largest deviation of a stored direction's length from `1`.
const EPS_DIRECTION: f64 = 1e-6;
/// Largest sine between two placed directions that are parallel.
const EPS_PARALLEL: f64 = 1e-6;
/// Largest distance between placed connectors that coincide, in millimetres.
const EPS_PLACED: f64 = 1e-4;

/// The geometry of a pick, in millimetres in the coordinates of its document.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum PickGeometry {
    Plane {
        point: Point3,
        normal: Vector3,
        x_axis: Option<Vector3>,
    },
    Axis {
        point: Point3,
        direction: Vector3,
    },
    Point(Point3),
}

/// Why a relation has no typed joint.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Untyped {
    Kind,
    Connector,
    Combination,
    ParallelOffset,
    Range,
    Placement,
    NotSatisfied,
}

impl Untyped {
    pub(super) fn reason(self) -> &'static str {
        match self {
            Self::Kind => "of a class without a typed joint",
            Self::Connector => "with a pick whose point or direction does not read",
            Self::Combination => "with picks of kinds that the relation does not combine",
            Self::ParallelOffset => "between parallel axes at a stored distance",
            Self::Range => "with a range limit that does not read",
            Self::Placement => "with an occurrence whose placement does not read",
            Self::NotSatisfied => "that the stored placements do not satisfy",
        }
    }
}

fn vector(bytes: &[u8], at: usize) -> Option<Vector3> {
    let [x, y, z] = super::super::reals::<3>(bytes, at)?;
    Some(Vector3::new(x, y, z))
}

fn point(bytes: &[u8], at: usize) -> Option<Point3> {
    let stored = vector(bytes, at)?.scale(MM_PER_M);
    let point = Point3::new(stored.x, stored.y, stored.z);
    point.is_finite().then_some(point)
}

fn direction(bytes: &[u8], at: usize) -> Option<Vector3> {
    vector(bytes, at).filter(|direction| (direction.norm() - 1.0).abs() <= EPS_DIRECTION)
}

/// The geometry of a `CLSID_JMembassy` pick. An older pick has one form byte
/// for planes and axes, and `axial` states which of the two it is.
pub(super) fn membassy(bytes: &[u8], axial: bool) -> Option<PickGeometry> {
    if View::u16_le_at(bytes, assembly_plane_pick::MARKER)? != assembly_plane_pick::MARKER_VALUE {
        return None;
    }
    if bytes.len() == assembly_point_pick::LEN {
        return point(bytes, assembly_point_pick::POINT).map(PickGeometry::Point);
    }
    let tag = *bytes.get(assembly_plane_pick::TAG)?;
    let (at, along, axis) = if tag == assembly_old_pick::TAG_VALUE {
        (
            assembly_old_pick::POINT,
            assembly_old_pick::DIRECTION,
            axial,
        )
    } else if tag == assembly_plane_pick::TAG_VALUE || AXIS_TAGS.contains(&tag) {
        (
            assembly_plane_pick::POINT,
            assembly_plane_pick::NORMAL,
            tag != assembly_plane_pick::TAG_VALUE,
        )
    } else {
        return None;
    };
    let point = point(bytes, at)?;
    let direction = direction(bytes, along)?;
    Some(if axis {
        PickGeometry::Axis { point, direction }
    } else {
        PickGeometry::Plane {
            point,
            normal: direction,
            x_axis: None,
        }
    })
}

/// The plane of an assembly reference plane object.
pub(super) fn ref_plane(bytes: &[u8]) -> Option<PickGeometry> {
    let units =
        usize::try_from(View::u32_le_at(bytes, assembly_ref_plane_head::NAME_COUNT)?).ok()?;
    let start = units
        .checked_mul(2)?
        .checked_add(assembly_ref_plane_head::LEN)?
        .checked_add(REF_PLANE_NAME_TAIL)?;
    let frame = bytes.get(start..start.checked_add(assembly_ref_plane_frame::LEN)?)?;
    let normal = direction(frame, assembly_ref_plane_frame::NORMAL)?;
    let x_axis = direction(frame, assembly_ref_plane_frame::X_AXIS)?;
    if x_axis.dot(normal).abs() > EPS_DIRECTION {
        return None;
    }
    Some(PickGeometry::Plane {
        point: point(frame, assembly_ref_plane_frame::ORIGIN)?,
        normal,
        x_axis: Some(x_axis),
    })
}

fn geometry(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    pick: u32,
    axial: bool,
) -> Option<PickGeometry> {
    let object = cluster.object(pick)?;
    let class = types.class_name(object.form, object.flags);
    if super::same_class(class, REF_PLANE_CLASS) {
        ref_plane(object.bytes)
    } else if super::same_class(class, PICK_CLASS) {
        membassy(object.bytes, axial)
    } else {
        None
    }
}

impl PickGeometry {
    fn placed(self, transform: Transform) -> Option<Self> {
        let at = |point| transform.apply_point(point).map(|point| point.get());
        let along = |vector| transform.apply_vector(vector).map(|vector| vector.get());
        Some(match self {
            Self::Plane { point, normal, .. } => Self::Plane {
                point: at(point)?,
                normal: along(normal)?,
                x_axis: None,
            },
            Self::Axis { point, direction } => Self::Axis {
                point: at(point)?,
                direction: along(direction)?,
            },
            Self::Point(point) => Self::Point(at(point)?),
        })
    }
}

/// The pick of `operand`: the pick object, on the operand's occurrence or in
/// the assembly itself.
fn inputs(operand: &OperandRecord, pick: u32) -> Vec<ConstructionInput> {
    let context = operand.occurrence.clone().map(|occurrence| {
        PickContext::Occurrence(OccurrencePath(vec![PathStep {
            occurrence: StepRef::Occurrence(occurrence),
            configuration: None,
        }]))
    });
    let picked = Picked {
        target: PickTarget::Native { within: None },
        context,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("solidedge"),
            value: NativeNameValue::Integers(vec![i64::from(pick)]),
        }),
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    };
    vec![ConstructionInput {
        role: None,
        reference: Some(InputReference::Picks(Selection {
            at: Anchor::Current,
            picks: Members::new(vec![picked]).map_or(Picks::Unread, Picks::Named),
            native: None,
        })),
        value: None,
        reversed: None,
    }]
}

fn connector(operand: &OperandRecord, pick: u32, geometry: PickGeometry) -> Option<JointConnector> {
    let inputs = inputs(operand, pick);
    Some(match geometry {
        PickGeometry::Plane {
            point,
            normal,
            x_axis,
        } => JointConnector::Plane(Construction::<kinds::Plane> {
            inputs,
            resolved: Some(PlaneValue {
                origin: FinitePoint3::new(point)?,
                normal: UnitVector3::normalized(normal)?,
                x_axis: match x_axis {
                    Some(x_axis) => UnitVector3::normalized(x_axis)?,
                    None => in_plane_axis(normal)?,
                },
            }),
            ..construction::empty()
        }),
        PickGeometry::Axis { point, direction } => {
            JointConnector::Axis(Construction::<kinds::Axis> {
                inputs,
                resolved: Some(AxisValue {
                    origin: FinitePoint3::new(point)?,
                    direction: UnitVector3::normalized(direction)?,
                }),
                ..construction::empty()
            })
        }
        PickGeometry::Point(point) => JointConnector::Point(Construction::<kinds::Point> {
            inputs,
            resolved: Some(FinitePoint3::new(point)?),
            ..construction::empty()
        }),
    })
}

/// Whether two unit directions are parallel, and in the same sense.
fn sense(first: Vector3, second: Vector3) -> Option<bool> {
    (first.cross(second).norm() <= EPS_PARALLEL).then(|| first.dot(second) > 0.0)
}

fn on_line(at: Point3, origin: Point3, direction: Vector3) -> bool {
    at.vector_from(origin).cross(direction).norm() <= EPS_PLACED
}

/// The kind and the alignment of a joint, whether the second connector comes
/// first, and whether the placed connectors satisfy it.
struct Reading {
    kind: JointKind,
    alignment: Option<Alignment>,
    swapped: bool,
    satisfied: bool,
}

fn planar(record: &RelationRecord, first: PickGeometry, second: PickGeometry) -> Option<Reading> {
    let (
        PickGeometry::Plane {
            point: from,
            normal,
            ..
        },
        PickGeometry::Plane {
            point: to,
            normal: other,
            ..
        },
    ) = (first, second)
    else {
        return None;
    };
    let opposed = record.opposed?;
    let offset = record.offset?;
    let agrees = sense(normal, other) == Some(!opposed);
    let free = record.flags? & FREE_OFFSET_FLAG != 0;
    let gap = to.vector_from(from).dot(normal);
    Some(Reading {
        kind: if free {
            JointKind::Parallel
        } else {
            JointKind::Coincident {
                offset: Some(Dimension::Literal(Length::new(offset)?)),
            }
        },
        alignment: Some(if opposed {
            Alignment::Opposed
        } else {
            Alignment::Aligned
        }),
        swapped: false,
        satisfied: agrees && (free || (gap - offset).abs() <= EPS_PLACED),
    })
}

fn axial(first: PickGeometry, second: PickGeometry) -> Option<Reading> {
    let (
        PickGeometry::Axis {
            point: from,
            direction,
        },
        PickGeometry::Axis {
            point: to,
            direction: other,
        },
    ) = (first, second)
    else {
        return None;
    };
    let same = sense(direction, other);
    Some(Reading {
        kind: JointKind::Concentric,
        alignment: same.map(|same| {
            if same {
                Alignment::Aligned
            } else {
                Alignment::Opposed
            }
        }),
        swapped: false,
        satisfied: same.is_some() && on_line(to, from, direction),
    })
}

fn point_connect(first: PickGeometry, second: PickGeometry) -> Option<Reading> {
    let coincident = || JointKind::Coincident { offset: None };
    let (kind, swapped, satisfied) = match (first, second) {
        (PickGeometry::Point(first), PickGeometry::Point(second)) => {
            (coincident(), false, first.distance(second) <= EPS_PLACED)
        }
        (PickGeometry::Point(at), PickGeometry::Plane { point, normal, .. }) => (
            coincident(),
            true,
            at.vector_from(point).dot(normal).abs() <= EPS_PLACED,
        ),
        (PickGeometry::Plane { point, normal, .. }, PickGeometry::Point(at)) => (
            coincident(),
            false,
            at.vector_from(point).dot(normal).abs() <= EPS_PLACED,
        ),
        (PickGeometry::Point(at), PickGeometry::Axis { point, direction }) => (
            JointKind::PointOnAxis { distance: None },
            false,
            on_line(at, point, direction),
        ),
        (PickGeometry::Axis { point, direction }, PickGeometry::Point(at)) => (
            JointKind::PointOnAxis { distance: None },
            true,
            on_line(at, point, direction),
        ),
        _ => return None,
    };
    Some(Reading {
        kind,
        alignment: None,
        swapped,
        satisfied,
    })
}

/// The typed joint of a placement relation.
pub(super) fn joint(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    placements: &Placements,
    record: &RelationRecord,
) -> Result<Joint, Untyped> {
    if !matches!(record.kind, "planar" | "axial" | "point") {
        return Err(Untyped::Kind);
    }
    if record.range == Some(true) {
        return Err(Untyped::Range);
    }
    if record.kind == "axial" && record.offset.is_some_and(|offset| offset != 0.0) {
        return Err(Untyped::ParallelOffset);
    }
    let [first, second] = record.operands.as_slice() else {
        return Err(Untyped::Kind);
    };
    let side = |operand: &OperandRecord| -> Result<(JointConnector, PickGeometry), Untyped> {
        let pick = operand.pick.ok_or(Untyped::Connector)?;
        let local =
            geometry(cluster, types, pick, record.kind == "axial").ok_or(Untyped::Connector)?;
        let connector = connector(operand, pick, local).ok_or(Untyped::Connector)?;
        let transform = if operand.occurrence.is_some() {
            placements
                .get(&operand.reference)
                .and_then(|placed| placed.transform)
                .ok_or(Untyped::Placement)?
        } else {
            Transform::identity()
        };
        let placed = local.placed(transform).ok_or(Untyped::Placement)?;
        Ok((connector, placed))
    };
    let (first, first_placed) = side(first)?;
    let (second, second_placed) = side(second)?;
    let suppressed = record.suppressed == Some(true);
    let reading = match record.kind {
        "planar" => planar(record, first_placed, second_placed),
        "axial" => axial(first_placed, second_placed),
        _ => point_connect(first_placed, second_placed),
    }
    .ok_or(Untyped::Combination)?;
    if !suppressed && !reading.satisfied {
        return Err(Untyped::NotSatisfied);
    }
    let mut native_options = NativeOptions::new();
    if record.kind == "axial" {
        if let Some(flags) = record.flags {
            native_options.insert(
                cadmpeg_ir::codec_name!("solidedge:lock-rotation"),
                NativeOption::Bool(Dimension::Literal(flags & LOCK_ROTATION_FLAG != 0)),
            );
        }
    }
    Ok(Joint {
        connectors: if reading.swapped {
            [second, first]
        } else {
            [first, second]
        },
        kind: reading.kind,
        alignment: reading.alignment,
        native_options,
        source_settings: BTreeMap::new(),
    })
}

#[cfg(test)]
mod tests;
