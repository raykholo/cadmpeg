// SPDX-License-Identifier: Apache-2.0
//! The construction of a reference plane from its parents
//! (`docs/formats/solidedge.md` §8.2).

use std::collections::BTreeSet;
use std::f64::consts::PI;

use cadmpeg_ir::design::construction::{
    kinds, AnyConstruction, AxisValue, Construction, ConstructionInput, InputReference, InputRole,
    PlaneValue, Relation, ScalarDimension, Subject,
};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OrderedSelection, PickTarget, Picked, Picks, PrincipalEntity, Selection,
    Witness,
};
use cadmpeg_ir::geometry::InlineSurface;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{Angle, Length};
use cadmpeg_ir::units::UnitVector3;

use super::finite_point;
use crate::construction;
use crate::extents::{dimension_value, double_slot, named, slot, DIMENSION_CLASS, MM_PER_M};
use crate::features::{counted_name_end, feature_id};
use crate::layout::reference_plane_construction as slots;
use crate::patterns::PLANE_CLASS;
use crate::proxy;
use crate::psm::{Cluster, Object, TypeTable};

/// The function of a plane built from parents, with its zero byte.
const FUNCTION: &[u8] = b"JMCreateReferencePlane\0";
/// The class of a picked face, edge or vertex.
const PROXY_CLASS: &str = "CLSID_JMTopologyProxy";
/// The construction type of a plane parallel to its first parent.
const PARALLEL: f64 = 11.0;
/// The construction type of a plane at an angle to its first parent.
const ANGLED: f64 = 12.0;
/// The side values.
const AGAINST_NORMAL: f64 = 1.0;
const ALONG_NORMAL: f64 = 2.0;
/// The edge sense values.
const ALONG_EDGE: f64 = 3.0;
const AGAINST_EDGE: f64 = 4.0;
/// How far the stored point can lie from the calculated plane, in millimetres.
const EPS_PLACE_MM: f64 = 1e-4;
/// The largest difference between two unit vectors that state one direction.
const EPS_DIRECTION: f64 = 1e-6;

/// The offset after the construction function name of a plane object.
pub(super) fn function_end(object: &Object<'_>) -> Option<usize> {
    counted_name_end(object.bytes, FUNCTION)
}

/// A plane or planar face that a construction starts from, in millimetres.
struct Parent {
    origin: Vector3,
    normal: Vector3,
    reference: InputReference,
    /// Whether the normal of the picked entity is opposite to `normal`.
    opposed: bool,
}

/// The inputs of a plane and the plane that they give.
struct Built {
    inputs: Vec<ConstructionInput>,
    origin: Vector3,
    normal: Vector3,
}

struct Reader<'r, 'a> {
    cluster: &'r Cluster<'a>,
    types: &'r TypeTable,
    object: &'r Object<'a>,
    end: usize,
    /// The planes that an earlier datum states.
    earlier: &'r BTreeSet<u32>,
}

/// The inputs that build the plane `placed` from its parents, or the reason
/// that the plane does not follow them.
pub(super) fn inputs(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    placed: &PlaneValue,
    earlier: &BTreeSet<u32>,
) -> Result<Vec<ConstructionInput>, String> {
    let reader = Reader {
        cluster,
        types,
        object,
        end: function_end(object).ok_or("the plane has no construction function")?,
        earlier,
    };
    let kind = reader.double(slots::KIND, "construction type")?;
    let mut built = if kind == PARALLEL {
        reader.parallel()?
    } else if kind == ANGLED {
        reader.angled()?
    } else {
        return Err(format!("the construction type {kind} is not read"));
    };
    let stored = placed.origin.get();
    let apart = (Vector3::new(stored.x, stored.y, stored.z) - built.origin).dot(built.normal);
    if apart.abs() > EPS_PLACE_MM || !same(built.normal, Vector3::from(placed.normal)) {
        return Err("the parents do not give the stored plane".to_owned());
    }
    if kind == PARALLEL {
        built.inputs.extend(reader.x_axis(placed)?);
    }
    Ok(built.inputs)
}

impl Reader<'_, '_> {
    fn double(&self, after: usize, what: &str) -> Result<f64, String> {
        double_slot(self.cluster, self.types, self.object, self.end, after, what)
    }

    fn slot(&self, after: usize) -> Result<u32, String> {
        slot(self.object, self.end, after)
    }

    /// The object of `class` that the slot at `after` names.
    fn operand(&self, after: usize, class: &str, what: &str) -> Result<Object<'_>, String> {
        let (object, found) = named(self.cluster, self.types, self.slot(after)?, what)?;
        if found == class {
            Ok(object)
        } else {
            Err(format!("the {what} object is of class {found}"))
        }
    }

    fn empty(&self, after: usize, what: &str) -> Result<(), String> {
        if self.slot(after)? == 0 {
            Ok(())
        } else {
            Err(format!("the effect of its {what} is not read"))
        }
    }

    fn measure(&self) -> Result<f64, String> {
        let object = self.operand(slots::MEASURE, DIMENSION_CLASS, "distance or angle")?;
        dimension_value(&object, "distance or angle")
    }

    fn parent(&self, after: usize, what: &str) -> Result<Parent, String> {
        let (object, class) = named(self.cluster, self.types, self.slot(after)?, what)?;
        match class {
            PLANE_CLASS => self.plane_parent(&object, what),
            PROXY_CLASS => face_parent(&object, what),
            other => Err(format!("the {what} object is of class {other}")),
        }
    }

    fn plane_parent(&self, object: &Object<'_>, what: &str) -> Result<Parent, String> {
        let value = super::plane(object)?
            .resolved
            .ok_or_else(|| format!("the {what} has no position"))?;
        let at = value.origin.get();
        let origin = Vector3::new(at.x, at.y, at.z);
        let normal = Vector3::from(value.normal);
        let (target, opposed) = if function_end(object).is_none() {
            base_plane(origin, normal)
                .ok_or_else(|| format!("the {what} is not a base reference plane"))?
        } else if self.earlier.contains(&object.id) {
            (
                PickTarget::Datum {
                    feature: feature_id(object.id),
                    part: None,
                },
                false,
            )
        } else {
            return Err(format!("the {what} is not an earlier datum"));
        };
        Ok(Parent {
            origin,
            normal,
            reference: picks(selection(Picked {
                target,
                context: None,
                native: None,
                domain: None,
                witness: None,
                resolved: None,
                resolution: None,
            })?),
            opposed,
        })
    }

    /// The plane of construction type 11.
    fn parallel(&self) -> Result<Built, String> {
        let parent = self.parent(slots::FIRST_PARENT, "first parent")?;
        let key_point = self.slot(slots::KEY_POINT)?;
        let measured = self.slot(slots::MEASURE)? != 0;
        if key_point != 0 {
            if measured {
                return Err("the plane has a key point and a distance".to_owned());
            }
            return self.through_key_point(parent);
        }
        if !measured {
            return Ok(Built {
                inputs: vec![input(
                    Subject::Whole,
                    Relation::Coincident,
                    parent.reference,
                )],
                origin: parent.origin,
                normal: parent.normal,
            });
        }
        let distance = self.measure()? * MM_PER_M;
        let side = self.double(slots::SIDE, "side")?;
        let along = if side == ALONG_NORMAL {
            distance
        } else if side == AGAINST_NORMAL {
            -distance
        } else {
            return Err(format!("the side {side} is not read"));
        };
        let stated = if parent.opposed { -along } else { along };
        Ok(Built {
            inputs: vec![ConstructionInput {
                value: Some(ScalarDimension::Length(Dimension::Literal(
                    Length::new(stated).ok_or("the plane distance is not finite")?,
                ))),
                ..input(Subject::Whole, Relation::Offset, parent.reference)
            }],
            origin: parent.origin + parent.normal.scale(along),
            normal: parent.normal,
        })
    }

    /// The plane parallel to `parent` that contains the key point.
    fn through_key_point(&self, parent: Parent) -> Result<Built, String> {
        let vertex = self.operand(slots::KEY_POINT, PROXY_CLASS, "key point")?;
        let origin =
            proxy::key_point(vertex.bytes).ok_or("the key point object has no vertex point")?;
        let point = picks(selection(native_pick(
            vertex.id,
            Witness {
                point: Some(finite_point(origin)?),
                direction: None,
                endpoints: None,
                frame: None,
                curves: Vec::new(),
                surface: None,
                body: None,
            },
        ))?);
        Ok(Built {
            inputs: vec![
                ConstructionInput {
                    reversed: Some(parent.opposed),
                    ..input(Subject::Whole, Relation::Parallel, parent.reference)
                },
                input(Subject::Whole, Relation::Coincident, point),
            ],
            origin,
            normal: parent.normal,
        })
    }

    /// The plane of construction type 12.
    fn angled(&self) -> Result<Built, String> {
        self.empty(slots::EDGE, "edge")?;
        self.empty(slots::KEY_POINT, "key point")?;
        self.operand(slots::FIRST_PARENT, PLANE_CLASS, "first parent")?;
        self.operand(slots::SECOND_PARENT, PLANE_CLASS, "second parent")?;
        let first = self.parent(slots::FIRST_PARENT, "first parent")?;
        let second = self.parent(slots::SECOND_PARENT, "second parent")?;
        let side = self.double(slots::SIDE, "side")?;
        let sense = self.double(slots::EDGE_SENSE, "edge sense")?;
        if side != ALONG_NORMAL || sense != ALONG_EDGE {
            return Err(format!(
                "the side {side} with the edge sense {sense} is not read"
            ));
        }
        let angle = self.measure()?;
        let cross = first.normal.cross(second.normal);
        let square = cross.dot(cross);
        if square.sqrt() <= EPS_DIRECTION {
            return Err("the two parents are parallel".to_owned());
        }
        let origin = (second
            .normal
            .cross(cross)
            .scale(first.origin.dot(first.normal))
            + cross
                .cross(first.normal)
                .scale(second.origin.dot(second.normal)))
        .scale(1.0 / square);
        let line = cross.scale(1.0 / square.sqrt());
        let normal = first.normal.scale(angle.cos()) + line.cross(first.normal).scale(angle.sin());
        let stated = if first.opposed { angle + PI } else { angle };
        let axis = Construction::<kinds::Axis> {
            inputs: vec![
                input(
                    Subject::Whole,
                    Relation::Coincident,
                    first.reference.clone(),
                ),
                input(Subject::Whole, Relation::Coincident, second.reference),
            ],
            resolved: Some(AxisValue {
                origin: finite_point(origin)?,
                direction: UnitVector3::normalized(line)
                    .ok_or("the line of the two parents has no direction")?,
            }),
            ..construction::empty()
        };
        Ok(Built {
            inputs: vec![
                input(
                    Subject::Whole,
                    Relation::Coincident,
                    InputReference::Built(Box::new(AnyConstruction::Axis(axis))),
                ),
                ConstructionInput {
                    value: Some(ScalarDimension::Angle(Dimension::Literal(
                        Angle::new(half_turn(stated)).ok_or("the plane angle is not finite")?,
                    ))),
                    ..input(Subject::Whole, Relation::Angle, first.reference)
                },
            ],
            origin,
            normal,
        })
    }

    /// The input that directs the x axis, where an operand does: a straight
    /// edge, or the second parent of a parallel plane.
    fn x_axis(&self, placed: &PlaneValue) -> Result<Option<ConstructionInput>, String> {
        let (direction, reference) = if self.slot(slots::EDGE)? != 0 {
            if self.slot(slots::SECOND_PARENT)? != 0 {
                return Err("the plane has an edge and a second parent".to_owned());
            }
            self.edge()?
        } else if self.slot(slots::SECOND_PARENT)? != 0 {
            self.cross_direction()?
        } else {
            return Ok(None);
        };
        let sense = self.double(slots::EDGE_SENSE, "edge sense")?;
        let opposed = if sense == ALONG_EDGE {
            false
        } else if sense == AGAINST_EDGE {
            true
        } else {
            return Err(format!("the edge sense {sense} is not read"));
        };
        let axis = direction.scale(if opposed { -1.0 } else { 1.0 });
        if !same(axis, Vector3::from(placed.x_axis)) {
            return Err("the operands do not give the stored x axis".to_owned());
        }
        Ok(Some(ConstructionInput {
            reversed: Some(opposed),
            ..input(Subject::XAxis, Relation::Parallel, reference)
        }))
    }

    /// The direction and the pick of the straight edge.
    fn edge(&self) -> Result<(Vector3, InputReference), String> {
        let edge = self.operand(slots::EDGE, PROXY_CLASS, "edge")?;
        let line = proxy::edge_line(edge.bytes).ok_or("the edge is not a straight edge")?;
        let (edges, stated): (OrderedSelection, bool) = proxy::edge_selection(&edge);
        if !stated || !matches!(&edges.picks, Picks::Named(picks) if picks.as_slice().len() == 1) {
            return Err("the edge object does not select one edge".to_owned());
        }
        Ok((line.direction, picks(edges)))
    }

    /// The vector product of the first and the second parent normal.
    fn cross_direction(&self) -> Result<(Vector3, InputReference), String> {
        let first = self.parent(slots::FIRST_PARENT, "first parent")?;
        let second = self.parent(slots::SECOND_PARENT, "second parent")?;
        let direction = UnitVector3::normalized(first.normal.cross(second.normal))
            .ok_or("the two parents are parallel")?;
        let built = Construction::<kinds::Direction> {
            inputs: [first.reference, second.reference]
                .into_iter()
                .map(|reference| input(Subject::Whole, Relation::Perpendicular, reference))
                .collect(),
            resolved: Some(direction),
            ..construction::empty()
        };
        Ok((
            Vector3::from(direction),
            InputReference::Built(Box::new(AnyConstruction::Direction(built))),
        ))
    }
}

fn face_parent(object: &Object<'_>, what: &str) -> Result<Parent, String> {
    let witness = proxy::sole_face_witness(object.bytes)
        .ok_or_else(|| format!("the {what} does not select one face"))?;
    let Some(InlineSurface::Plane(surface)) = &witness.surface else {
        return Err(format!("the {what} is not a planar face"));
    };
    let at = surface.origin().get();
    Ok(Parent {
        origin: Vector3::new(at.x, at.y, at.z),
        normal: Vector3::from(*surface.frame().axis()),
        reference: picks(selection(native_pick(object.id, witness.clone()))?),
        opposed: false,
    })
}

/// The principal plane that a base reference plane is, and whether its normal
/// is opposite to the normal of that principal plane.
fn base_plane(origin: Vector3, normal: Vector3) -> Option<(PickTarget, bool)> {
    if origin.norm() > EPS_PLACE_MM {
        return None;
    }
    let (entity, opposed) = [
        (PrincipalEntity::XyPlane, Vector3::new(0.0, 0.0, 1.0), false),
        (PrincipalEntity::YzPlane, Vector3::new(1.0, 0.0, 0.0), false),
        (PrincipalEntity::XzPlane, Vector3::new(0.0, -1.0, 0.0), true),
    ]
    .into_iter()
    .find_map(|(entity, axis, opposed)| same(axis, normal).then_some((entity, opposed)))?;
    Some((
        PickTarget::Principal {
            entity,
            container: None,
        },
        opposed,
    ))
}

fn same(first: Vector3, second: Vector3) -> bool {
    (first - second).norm() <= EPS_DIRECTION
}

/// `angle` as a value in (−π, π].
fn half_turn(angle: f64) -> f64 {
    let turn = angle.rem_euclid(2.0 * PI);
    if turn > PI {
        turn - 2.0 * PI
    } else {
        turn
    }
}

fn input(subject: Subject, relation: Relation, reference: InputReference) -> ConstructionInput {
    ConstructionInput {
        role: Some(InputRole { subject, relation }),
        reference: Some(reference),
        value: None,
        reversed: None,
    }
}

fn picks(selection: OrderedSelection) -> InputReference {
    InputReference::Picks(selection)
}

fn selection(pick: Picked) -> Result<OrderedSelection, String> {
    Ok(Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(vec![pick]).map_err(|_| "the parent selection is invalid".to_owned())?,
        ),
        native: None,
    })
}

fn native_pick(id: u32, witness: Witness) -> Picked {
    Picked {
        target: PickTarget::Native { within: None },
        context: None,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("solidedge"),
            value: NativeNameValue::Integers(vec![i64::from(id)]),
        }),
        domain: None,
        witness: Some(witness),
        resolved: None,
        resolution: None,
    }
}
