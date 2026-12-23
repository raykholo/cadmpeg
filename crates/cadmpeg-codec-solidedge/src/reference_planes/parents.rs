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
use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve, SketchPlane};
use cadmpeg_ir::design::selection::{
    Anchor, Members, OrderedSelection, PickTarget, Picked, Picks, PrincipalEntity, Selection,
    Witness,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::InlineSurface;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::finite_point;
use crate::construction;
use crate::extents::{dimension_value, double_slot, named, slot, DIMENSION_CLASS, MM_PER_M};
use crate::features::{counted_name_end, feature_id};
use crate::layout::reference_plane_construction as slots;
use crate::patterns::PLANE_CLASS;
use crate::proxy;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::sketch_id;

/// The function of a plane built from parents, with its zero byte.
const FUNCTION: &[u8] = b"JMCreateReferencePlane\0";
/// The class of a picked face, edge or vertex.
const PROXY_CLASS: &str = "CLSID_JMTopologyProxy";
/// The construction type of a plane parallel to its first parent.
const PARALLEL: f64 = 11.0;
/// The construction type of a plane at an angle to its first parent.
const ANGLED: f64 = 12.0;
/// The construction type of a plane normal to a curve at one of its ends.
const NORMAL_TO_CURVE: f64 = 13.0;
/// The construction type of a plane through three points.
const THREE_POINTS: f64 = 18.0;
/// The class of the profile that holds the curve of a plane normal to a curve.
const CURVE_CLASS: &str = "CLSID_JProfile";
/// The two values that select an end of that curve.
const CURVE_ENDS: [f64; 2] = [14.0, 15.0];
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

/// What a plane that follows its parents still takes from its stored value.
const ORIGIN_ASSUMED: &str = "no known operand states its origin in the plane, or its x axis \
     where no operand directs it, and both are stated at their stored position";
const CURVE_X_AXIS_ASSUMED: &str =
    "no input states its x axis, which is stated at its stored direction";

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
    /// The document, for the sketches stated before the planes.
    ir: &'r CadIr,
}

/// The inputs of a plane that follows its parents.
pub(super) struct Followed {
    pub(super) inputs: Vec<ConstructionInput>,
    /// The part of the placement that the inputs do not state.
    pub(super) assumed: Option<&'static str>,
}

/// The inputs that build the plane `placed` from its parents, or the reason
/// that the plane does not follow them.
pub(super) fn inputs(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    placed: &PlaneValue,
    earlier: &BTreeSet<u32>,
    ir: &CadIr,
) -> Result<Followed, String> {
    let reader = Reader {
        cluster,
        types,
        object,
        end: function_end(object).ok_or("the plane has no construction function")?,
        earlier,
        ir,
    };
    let kind = reader.double(slots::KIND, "construction type")?;
    let (mut built, assumed) = if kind == PARALLEL {
        (reader.parallel()?, Some(ORIGIN_ASSUMED))
    } else if kind == ANGLED {
        (reader.angled(placed)?, Some(ORIGIN_ASSUMED))
    } else if kind == NORMAL_TO_CURVE {
        (reader.normal_to_curve(placed)?, Some(CURVE_X_AXIS_ASSUMED))
    } else if kind == THREE_POINTS {
        (reader.three_points(placed)?, None)
    } else {
        return Err(format!("the construction type {kind} is not read"));
    };
    let apart = (vector(placed.origin) - built.origin).dot(built.normal);
    if apart.abs() > EPS_PLACE_MM || !same(built.normal, Vector3::from(placed.normal)) {
        return Err("the parents do not give the stored plane".to_owned());
    }
    if kind == PARALLEL || (kind == ANGLED && reader.slot(slots::EDGE)? != 0) {
        built.inputs.extend(reader.x_axis(placed)?);
    }
    Ok(Followed {
        inputs: built.inputs,
        assumed,
    })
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
        let (origin, point) = self.vertex(slots::KEY_POINT, "key point")?;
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

    /// The point and the pick of the vertex that the slot at `after` names.
    fn vertex(&self, after: usize, what: &str) -> Result<(Vector3, InputReference), String> {
        let vertex = self.operand(after, PROXY_CLASS, what)?;
        let point = proxy::key_point(vertex.bytes)
            .ok_or_else(|| format!("the {what} object has no vertex point"))?;
        let pick = picks(selection(native_pick(
            vertex.id,
            Witness {
                point: Some(finite_point(point)?),
                direction: None,
                endpoints: None,
                frame: None,
                curves: Vec::new(),
                surface: None,
                body: None,
            },
        ))?);
        Ok((point, pick))
    }

    /// The plane of construction type 12.
    fn angled(&self, placed: &PlaneValue) -> Result<Built, String> {
        self.empty(slots::KEY_POINT, "key point")?;
        if self.slot(slots::EDGE)? != 0 {
            return self.angled_about_edge(placed);
        }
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

    /// The plane at an angle to a planar face about a straight edge of it.
    /// The stored point lies in the face turned about the edge, so it states
    /// the sense of the turn: side 2 turns the face toward its outward normal
    /// and side 1 into the body.
    fn angled_about_edge(&self, placed: &PlaneValue) -> Result<Built, String> {
        self.empty(slots::SECOND_PARENT, "second parent")?;
        let face = self.operand(slots::FIRST_PARENT, PROXY_CLASS, "first parent")?;
        let parent = face_parent(&face, "first parent")?;
        let (line, edge) = self.edge()?;
        let along = line.direction;
        if along.dot(parent.normal).abs() > EPS_DIRECTION
            || (line.start - parent.origin).dot(parent.normal).abs() > EPS_PLACE_MM
        {
            return Err("the edge does not lie in the face".to_owned());
        }
        let angle = self.measure()?;
        if !(angle > 0.0 && angle < PI) {
            return Err(format!("the plane angle {angle} is not read"));
        }
        let side = self.double(slots::SIDE, "side")?;
        let from = vector(placed.origin) - line.start;
        let lift = (from - along.scale(from.dot(along))).dot(parent.normal);
        if !(side == ALONG_NORMAL && lift > EPS_PLACE_MM
            || side == AGAINST_NORMAL && lift < -EPS_PLACE_MM)
        {
            return Err(format!(
                "the side {side} does not give the side of the stored plane"
            ));
        }
        let across = along.cross(parent.normal);
        let turn = if Vector3::from(placed.normal).dot(across) < 0.0 {
            -angle
        } else {
            angle
        };
        let axis = Construction::<kinds::Axis> {
            inputs: vec![input(Subject::Whole, Relation::Coincident, edge)],
            resolved: Some(AxisValue {
                origin: finite_point(line.start)?,
                direction: UnitVector3::normalized(along)
                    .ok_or("the edge of the plane has no direction")?,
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
                        Angle::new(turn).ok_or("the plane angle is not finite")?,
                    ))),
                    ..input(Subject::Whole, Relation::Angle, parent.reference)
                },
            ],
            origin: line.start,
            normal: parent.normal.scale(turn.cos()) + across.scale(turn.sin()),
        })
    }

    /// The plane of construction type 18: its origin is the first point, its
    /// x axis runs to the second, and the order of the three points gives the
    /// normal.
    fn three_points(&self, placed: &PlaneValue) -> Result<Built, String> {
        self.empty(slots::MEASURE, "distance or angle")?;
        self.empty(slots::EDGE_SENSE, "edge sense")?;
        self.empty(slots::KEY_POINT, "key point")?;
        let side = self.double(slots::SIDE, "side")?;
        if side != ALONG_NORMAL {
            return Err(format!("the side {side} of three points is not read"));
        }
        let (first, first_pick) = self.vertex(slots::FIRST_PARENT, "first point")?;
        let (second, second_pick) = self.vertex(slots::SECOND_PARENT, "second point")?;
        let (third, third_pick) = self.vertex(slots::EDGE, "third point")?;
        let x_axis = UnitVector3::normalized(second - first).ok_or("two points coincide")?;
        let normal = UnitVector3::normalized((second - first).cross(third - first))
            .ok_or("the three points lie on one line")?;
        if (vector(placed.origin) - first).norm() > EPS_PLACE_MM
            || !same(Vector3::from(x_axis), Vector3::from(placed.x_axis))
        {
            return Err("the points do not give the stored origin and x axis".to_owned());
        }
        let line = Construction::<kinds::Axis> {
            inputs: [first_pick.clone(), second_pick.clone()]
                .into_iter()
                .map(|point| input(Subject::Whole, Relation::Coincident, point))
                .collect(),
            resolved: Some(AxisValue {
                origin: finite_point(first)?,
                direction: x_axis,
            }),
            ..construction::empty()
        };
        Ok(Built {
            inputs: vec![
                input(Subject::Whole, Relation::Coincident, first_pick.clone()),
                input(Subject::Whole, Relation::Coincident, second_pick),
                input(Subject::Whole, Relation::Coincident, third_pick),
                input(Subject::Origin, Relation::Coincident, first_pick),
                ConstructionInput {
                    reversed: Some(false),
                    ..input(
                        Subject::XAxis,
                        Relation::Parallel,
                        InputReference::Built(Box::new(AnyConstruction::Axis(line))),
                    )
                },
            ],
            origin: first,
            normal: Vector3::from(normal),
        })
    }

    /// The plane of construction type 13 at an end of an arc. Its normal
    /// points away from the arc at that end.
    fn normal_to_curve(&self, placed: &PlaneValue) -> Result<Built, String> {
        self.empty(slots::SIDE, "side")?;
        self.empty(slots::KEY_POINT, "key point")?;
        let profile = self.slot(slots::FIRST_PARENT)?;
        if self.slot(slots::EDGE)? != profile {
            return Err("the plane names two curves".to_owned());
        }
        self.operand(slots::FIRST_PARENT, CURVE_CLASS, "curve")?;
        let end = self.double(slots::MEASURE, "curve end")?;
        if !CURVE_ENDS.contains(&end) {
            return Err(format!("the curve end {end} is not read"));
        }
        let (entity, ends) = self.arc_ends(profile)?;
        let stored = vector(placed.origin);
        let (ratio, origin, normal) = ends
            .into_iter()
            .find(|(_, point, _)| (*point - stored).norm() <= EPS_PLACE_MM)
            .ok_or("the stored origin is not an end of the arc")?;
        let curve = picks(selection(Picked {
            target: PickTarget::SketchEntity(entity),
            context: None,
            native: None,
            domain: None,
            witness: None,
            resolved: None,
            resolution: None,
        })?);
        let at = |subject| -> Result<ConstructionInput, String> {
            Ok(ConstructionInput {
                value: Some(ScalarDimension::Ratio(Dimension::Literal(
                    FiniteReal::new(ratio).ok_or("the curve ratio is not finite")?,
                ))),
                ..input(subject, Relation::AtParameter, curve.clone())
            })
        };
        Ok(Built {
            inputs: vec![
                at(Subject::Whole)?,
                ConstructionInput {
                    // The normal runs against the arc at its start.
                    reversed: Some(ratio == 0.0),
                    ..input(Subject::Whole, Relation::Perpendicular, curve.clone())
                },
                at(Subject::Origin)?,
            ],
            origin,
            normal,
        })
    }

    /// The one arc of the stated sketch of `profile`, and for each of its two
    /// ends the ratio along it, the point, and the direction away from the arc.
    fn arc_ends(
        &self,
        profile: u32,
    ) -> Result<(SketchEntityId, [(f64, Vector3, Vector3); 2]), String> {
        let id = sketch_id(profile);
        let design = &self.ir.design;
        let frame = design
            .sketches
            .iter()
            .find(|sketch| sketch.id == id)
            .and_then(|sketch| match &sketch.plane {
                SketchPlane::Placed(placed) => placed.resolved.as_ref(),
                SketchPlane::Block => None,
            })
            .ok_or("the curve is not in a stated sketch")?;
        let mut curves = design
            .sketch_entities
            .iter()
            .filter(|entity| entity.sketch == id);
        let (Some(entity), None) = (curves.next(), curves.next()) else {
            return Err("the curve profile does not hold one curve".to_owned());
        };
        let EntityDefinition::Free(PlanarCurve::Arc {
            center,
            radius,
            start,
            end,
        }) = &entity.definition
        else {
            return Err("the curve is not an arc".to_owned());
        };
        let (x, y) = (Vector3::from(frame.x_axis), Vector3::from(frame.y_axis));
        let origin = vector(frame.origin);
        let center = center.get();
        let at = |ratio: f64, angle: f64, away: f64| {
            let (sin, cos) = angle.sin_cos();
            let u = center.u + radius.get() * cos;
            let v = center.v + radius.get() * sin;
            let tangent = y.scale(cos) - x.scale(sin);
            (ratio, origin + x.scale(u) + y.scale(v), tangent.scale(away))
        };
        Ok((
            entity.id.clone(),
            [at(0.0, start.get(), -1.0), at(1.0, end.get(), 1.0)],
        ))
    }

    /// The input that directs the x axis, where an operand does: a straight
    /// edge, or the second parent of a parallel plane.
    fn x_axis(&self, placed: &PlaneValue) -> Result<Option<ConstructionInput>, String> {
        let (direction, reference) = if self.slot(slots::EDGE)? != 0 {
            if self.slot(slots::SECOND_PARENT)? != 0 {
                return Err("the plane has an edge and a second parent".to_owned());
            }
            let (line, pick) = self.edge()?;
            (line.direction, pick)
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

    /// The line and the pick of the straight edge.
    fn edge(&self) -> Result<(proxy::EdgeLine, InputReference), String> {
        let edge = self.operand(slots::EDGE, PROXY_CLASS, "edge")?;
        let line = proxy::edge_line(edge.bytes).ok_or("the edge is not a straight edge")?;
        let (edges, stated): (OrderedSelection, bool) = proxy::edge_selection(&edge);
        if !stated || !matches!(&edges.picks, Picks::Named(picks) if picks.as_slice().len() == 1) {
            return Err("the edge object does not select one edge".to_owned());
        }
        Ok((line, picks(edges)))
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

fn vector(point: FinitePoint3) -> Vector3 {
    let at = point.get();
    Vector3::new(at.x, at.y, at.z)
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
