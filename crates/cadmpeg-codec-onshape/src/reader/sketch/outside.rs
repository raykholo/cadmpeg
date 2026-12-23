// SPDX-License-Identifier: Apache-2.0
//! The constraint operands that lie outside their sketch.
//!
//! An operand is read when it names the model origin, a default plane, a face,
//! edge or vertex of the state before the sketch, or, through a stored query
//! with the same id, a construction plane or an entity of an earlier sketch. A
//! relation states it only where the solved sketch meets the trace of its
//! stored geometry.

use std::cell::OnceCell;

use cadmpeg_ir::design::ids::{ParameterId, SketchEntityId};
use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::super::features::{datum_leaf, parameter, queries, value};
use super::super::history::History;
use super::super::topology::{Carrier, Inputs, OperandKind, State};
use super::super::{id, optional_rows, query, rows, topology, Mapping};
use super::{
    created_default_plane, dummy_plane_operation, find, locus_position, names_origin, External,
    Located, Locus, LocusKind, Reference, Relation, SketchFrame, SolvedEntity, SolvedGeometry,
    SolvedSketch,
};

/// How far the solved sketch can lie from a stored operand, in millimetres.
const OPERAND_TOLERANCE_MM: f64 = 1e-6;
/// How far a measured angle can lie from the stated one, in radians.
const OPERAND_ANGLE_TOLERANCE: f64 = 1e-6;
/// The sine below which a stored direction is parallel or normal to a sketch.
const OPERAND_PARALLEL_TOLERANCE: f64 = 1e-9;

/// The deterministic ids of the default planes, with the planes' names.
const DEFAULT_PLANE_IDS: [(&str, &str); 3] = [("JCC", "Front"), ("JDC", "Top"), ("JEC", "Right")];

/// The curve or point that geometry shows in the plane of a sketch.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Trace {
    Point([f64; 2]),
    /// A line, by two of its points. A sketch line gives its ends.
    Line([[f64; 2]; 2]),
    Circle {
        center: [f64; 2],
        radius: f64,
    },
}

/// One operand outside the sketch.
pub(super) struct Operand {
    pub(super) reference: External,
    pub(super) trace: Trace,
    /// What a refusal calls it.
    pub(super) name: String,
}

/// The relations of one projected point or curve.
pub(super) struct Projection {
    pub(super) place: Relation,
    /// The relation that holds the radius of a projected circle.
    pub(super) size: Option<Relation>,
}

/// The geometry that the constraints of one sketch can name outside it.
pub(super) struct Outside<'a, 'b> {
    inputs: &'a Inputs<'b>,
    history: &'a History,
    ordinal: usize,
    feature: &'a Value,
    frame: SketchFrame,
    state: OnceCell<Mapping<State>>,
}

impl<'a, 'b> Outside<'a, 'b> {
    pub(super) fn new(
        inputs: &'a Inputs<'b>,
        history: &'a History,
        ordinal: usize,
        feature: &'a Value,
        frame: SketchFrame,
    ) -> Self {
        Self {
            inputs,
            history,
            ordinal,
            feature,
            frame,
            state: OnceCell::new(),
        }
    }

    /// The model origin.
    pub(super) fn origin(&self) -> Mapping<External> {
        Ok(External::Origin(
            Projector::new(self.frame)?.point([0.0; 3]),
        ))
    }

    /// The one operand that the query list `key` of `constraint` names.
    pub(super) fn operand(&self, constraint: &Value, key: &str) -> Mapping<Operand> {
        let [query] = queries(constraint, key)? else {
            return Err("multiple external constraint references are not supported yet".into());
        };
        let projector = Projector::new(self.frame)?;
        if names_origin(query) {
            let at = projector.point([0.0; 3]);
            return Ok(Operand {
                reference: External::Origin(at),
                trace: Trace::Point(at),
                name: "the origin".into(),
            });
        }
        if let Some(plane) = default_plane(query) {
            return Ok(Operand {
                reference: External::Plane(plane),
                trace: projector.plane(plane)?,
                name: format!("the {plane} plane"),
            });
        }
        let ids = optional_rows(query, "deterministicIds")?;
        let [native] = ids else {
            return Err(format!(
                "the external reference {key} does not identify the sketch origin or one stored edge or vertex"
            ));
        };
        let native = native
            .as_str()
            .ok_or("an external reference id is not a string")?;
        let state = self
            .state
            .get_or_init(|| self.inputs.sketched_state(self.ordinal, self.feature))
            .as_ref();
        if let Ok(state) = state {
            if let Some(carrier) = state.carrier(native) {
                return self.stored(state, native, carrier, &projector);
            }
            if let Some(plane) = state.face_plane(native) {
                return self.face(native, plane, &projector);
            }
        }
        if let Some(named) = self.named(native)? {
            return match named {
                Named::Plane(plane) => self.datum(native, &plane, &projector),
                Named::Sketched { sketch, entity } => {
                    self.sketched(native, &sketch, &entity, &projector)
                }
            };
        }
        match state {
            Err(reason) => Err(format!(
                "the state that holds external reference {native} is not read: {reason}"
            )),
            Ok(_) => Err(format!(
                "external reference {native} does not identify the sketch origin, a default plane, or a face, edge or vertex of the state before the sketch, and no stored query names it as a construction plane or a sketch entity"
            )),
        }
    }

    /// The edge or vertex `native` of `state`.
    fn stored(
        &self,
        state: &State,
        native: &str,
        carrier: Mapping<Carrier>,
        projector: &Projector,
    ) -> Mapping<Operand> {
        let carrier = carrier.map_err(|reason| format!("external reference {native}: {reason}"))?;
        let witness = match carrier {
            Carrier::Point(position) => Located::Vertex(position),
            Carrier::Line { .. } | Carrier::Circle { .. } => Located::Edge(
                state
                    .input
                    .samples
                    .iter()
                    .find(|sample| sample.edge == native)
                    .cloned()
                    .map(Box::new),
            ),
        };
        // The stored states prove the producers of edges, not of vertices.
        let producer = matches!(witness, Located::Edge(_))
            .then(|| self.producer(native, OperandKind::Edge))
            .flatten();
        Ok(Operand {
            trace: projector
                .carrier(carrier)
                .map_err(|reason| format!("external reference {native}: {reason}"))?,
            reference: External::Topology {
                native: native.to_owned(),
                producer,
                witness,
            },
            name: format!("external reference {native}"),
        })
    }

    fn producer(&self, native: &str, kind: OperandKind) -> Option<String> {
        self.inputs
            .producer(self.ordinal, native, kind)
            .ok()
            .filter(|producer| self.history.features.contains_key(&id("feature", producer)))
    }

    /// The planar face `native`, which shows as a line where it is normal to
    /// the sketch.
    fn face(
        &self,
        native: &str,
        plane: Mapping<([f64; 3], [f64; 3])>,
        projector: &Projector,
    ) -> Mapping<Operand> {
        let refuse = |reason: String| format!("external reference {native}: {reason}");
        let (origin, normal) = plane.map_err(refuse)?;
        Ok(Operand {
            trace: projector.upright(origin, normal).map_err(refuse)?,
            reference: External::Topology {
                native: native.to_owned(),
                producer: self.producer(native, OperandKind::Face),
                witness: Located::Face { origin, normal },
            },
            name: format!("external reference {native}"),
        })
    }

    /// What the stored queries of the studio that select the id `native` alone
    /// name it.
    fn named(&self, native: &str) -> Mapping<Option<Named>> {
        let mut pending: Vec<&Value> = self.inputs.features().iter().collect();
        let mut found: Option<Named> = None;
        while let Some(node) = pending.pop() {
            match node {
                Value::Array(children) => pending.extend(children),
                Value::Object(fields) => {
                    pending.extend(fields.values());
                    let selects = fields
                        .get("deterministicIds")
                        .and_then(Value::as_array)
                        .is_some_and(
                            |ids| matches!(ids.as_slice(), [only] if only.as_str() == Some(native)),
                        );
                    let Some(named) = selects.then(|| Named::of(node)).flatten() else {
                        continue;
                    };
                    if found.as_ref().is_some_and(|found| *found != named) {
                        return Err(format!(
                            "the stored queries name external reference {native} in two ways"
                        ));
                    }
                    found = Some(named);
                }
                _ => {}
            }
        }
        Ok(found)
    }

    /// The plane of the construction plane feature `plane`.
    fn datum(&self, native: &str, plane: &str, projector: &Projector) -> Mapping<Operand> {
        let refuse =
            |reason: String| format!("external reference {native}, a construction plane: {reason}");
        let frame = self.history.plane(plane).map_err(refuse)?;
        Ok(Operand {
            trace: projector
                .upright(frame.origin, topology::unit(frame.normal).map_err(refuse)?)
                .map_err(refuse)?,
            reference: External::Datum(plane.to_owned()),
            name: format!("external reference {native}"),
        })
    }

    /// The curve or point `entity` of the earlier sketch `sketch`.
    fn sketched(
        &self,
        native: &str,
        sketch: &str,
        entity: &str,
        projector: &Projector,
    ) -> Mapping<Operand> {
        let refuse =
            |reason: String| format!("external reference {native}, a sketch entity: {reason}");
        let sketches = self.inputs.sketches.borrow();
        let solved = find(&sketches, &id("sketch", sketch))
            .ok_or_else(|| refuse("its sketch has no solved geometry before this sketch".into()))?;
        let frame = Projector::new(solved.frame).map_err(refuse)?;
        let (carrier, reference) = match sketch_entity(solved, sketch, entity).map_err(refuse)? {
            Sketched::Curve(curve) => {
                let carrier = match curve.geometry {
                    SolvedGeometry::Point { position } => Carrier::Point(frame.lift(position)),
                    SolvedGeometry::Line { start, end } => {
                        let through = frame.lift(start);
                        Carrier::Line {
                            through,
                            direction: topology::unit(topology::sub(frame.lift(end), through))
                                .map_err(refuse)?,
                        }
                    }
                    SolvedGeometry::Circle { center, radius }
                    | SolvedGeometry::Arc { center, radius, .. } => Carrier::Circle {
                        center: frame.lift(center),
                        normal: frame.normal,
                        radius,
                    },
                    _ => {
                        return Err(refuse(format!(
                            "a sketch {} has no reading against another sketch",
                            curve.geometry.kind()
                        )))
                    }
                };
                (carrier, External::SketchEntity(curve.id.clone()))
            }
            Sketched::Point(point) => {
                let position = frame.lift(point);
                (
                    Carrier::Point(position),
                    External::Topology {
                        native: native.to_owned(),
                        producer: Some(sketch.to_owned()).filter(|sketch| {
                            self.history.features.contains_key(&id("feature", sketch))
                        }),
                        witness: Located::Vertex(position),
                    },
                )
            }
        };
        Ok(Operand {
            trace: projector.carrier(carrier).map_err(refuse)?,
            reference,
            name: format!("external reference {native}"),
        })
    }

    /// The relations that hold `local` on the projection that the `PROJECTED`
    /// row `constraint` states.
    pub(super) fn projection(
        &self,
        constraint: &Value,
        local: &Locus,
        entities: &[SolvedEntity],
    ) -> Mapping<Projection> {
        let kind = value(constraint, "projectionType").unwrap_or("USE");
        let key = match kind {
            "USE" => "externalSecond",
            "USE_END" => {
                self.require_projected_edge(constraint)?;
                "externalVertex"
            }
            _ => return Err(format!("the projection type {kind} is not supported yet")),
        };
        let operand = self.operand(constraint, key)?;
        let at = Trace::of(local, entities)?;
        if !at.meets(&operand.trace) {
            return Err(format!(
                "the projection of {} is not at {} in the solved sketch",
                operand.name, operand.name
            ));
        }
        match (at, operand.trace) {
            (Trace::Point(_), Trace::Point(_)) => Ok(Projection {
                place: Relation::Coincident {
                    first: local.clone(),
                    second: Reference::External(operand.reference),
                },
                size: None,
            }),
            (Trace::Line(_), Trace::Line(_)) => Ok(Projection {
                place: Relation::Collinear {
                    first: local.entity.clone(),
                    second: operand.reference,
                },
                size: None,
            }),
            (Trace::Circle { .. }, Trace::Circle { .. }) => Ok(Projection {
                place: Relation::Concentric {
                    first: local.entity.clone(),
                    second: Reference::External(operand.reference.clone()),
                },
                size: Some(Relation::Equal {
                    first: local.entity.clone(),
                    second: Reference::External(operand.reference),
                }),
            }),
            _ => Err(format!(
                "the projection of {} is of another kind than its sketch entity",
                operand.name
            )),
        }
    }

    /// Requires the edge that a projected end names to be the edge that
    /// another row of the sketch projects. The relation of the end states the
    /// vertex alone.
    fn require_projected_edge(&self, constraint: &Value) -> Mapping<()> {
        if parameter(constraint, "externalVertexEdge").is_err() {
            return Ok(());
        }
        let ids = |row: &Value, key: &str| -> Option<Vec<Value>> {
            let [query] = queries(row, key).ok()? else {
                return None;
            };
            Some(rows(query, "deterministicIds").ok()?.to_vec())
        };
        let edge = ids(constraint, "externalVertexEdge")
            .ok_or("the edge of a projected end names no stored edge")?;
        let projected = optional_rows(self.feature, "constraints")?
            .iter()
            .any(|row| {
                row.get("constraintType").and_then(Value::as_str) == Some("PROJECTED")
                    && value(row, "projectionType").unwrap_or("USE") == "USE"
                    && ids(row, "externalSecond").as_ref() == Some(&edge)
            });
        if projected {
            Ok(())
        } else {
            Err("the edge of a projected end is not projected into the sketch".into())
        }
    }
}

/// What a stored query names a deterministic id.
#[derive(Debug, PartialEq)]
enum Named {
    /// The plane of this construction plane feature.
    Plane(String),
    /// An entity, or an end or center of one, of this sketch feature.
    Sketched { sketch: String, entity: String },
}

impl Named {
    /// The creation that the text of `source` states, where this reader reads it.
    fn of(source: &Value) -> Option<Self> {
        let text = source.get("queryString")?.as_str()?;
        if text.trim().is_empty() {
            return None;
        }
        let leaves = query::resolved_leaves(source).ok()?;
        let [leaf] = leaves.as_slice() else {
            return None;
        };
        if let Some(plane) = datum_leaf(leaf).ok()? {
            return Some(Self::Plane(plane));
        }
        let field = |key: &str| leaf.get(key).and_then(Value::as_str);
        if field("queryType") != Some("SKETCH_ENTITY")
            || field("historyType") != Some("CREATION")
            || !matches!(field("entityType"), Some("EDGE" | "VERTEX"))
        {
            return None;
        }
        let [operation] = leaf.get("operationId")?.as_array()?.as_slice() else {
            return None;
        };
        Some(Self::Sketched {
            sketch: operation.as_str()?.strip_suffix(".wireOp")?.to_owned(),
            entity: field("sketchEntityId")?.to_owned(),
        })
    }
}

/// A whole entity of a sketch, or one point of it.
enum Sketched<'a> {
    Curve(&'a SolvedEntity),
    Point(Point2),
}

/// The entity or point that the name `name` states in `sketch`, the sketch of
/// the feature `native`.
fn sketch_entity<'a>(sketch: &'a SolvedSketch, native: &str, name: &str) -> Mapping<Sketched<'a>> {
    let entity = |name: &str| sketch.entity(&id("entity", &format!("{native}/{name}")));
    if let Some(whole) = entity(name) {
        return Ok(Sketched::Curve(whole));
    }
    let end = |curve: &SolvedEntity, start: bool| match curve.geometry {
        SolvedGeometry::Line { start: a, end: b } => Ok(Sketched::Point(if start { a } else { b })),
        SolvedGeometry::Arc { .. } => curve.geometry.arc_end(start).map(Sketched::Point),
        _ => Err("the named point is not an end of its curve".to_owned()),
    };
    for curve in &sketch.entities {
        if let [first, last] = curve.endpoint_refs.as_slice() {
            if first == name || last == name {
                return end(curve, first == name);
            }
        }
    }
    // A curve that stores no id for a point is named by its own id and a
    // suffix. The stored direction of an arc is not kept, so its ends are not
    // told apart here.
    if let Some((owner, suffix)) = name.rsplit_once('.') {
        match (entity(owner), suffix) {
            (Some(curve), "start" | "end")
                if matches!(curve.geometry, SolvedGeometry::Line { .. }) =>
            {
                return end(curve, suffix == "start");
            }
            (Some(curve), "center") => {
                if let SolvedGeometry::Circle { center, .. }
                | SolvedGeometry::Arc { center, .. }
                | SolvedGeometry::Ellipse { center, .. } = curve.geometry
                {
                    return Ok(Sketched::Point(center));
                }
            }
            _ => {}
        }
    }
    Err(format!("the sketch has no readable entity or point {name}"))
}

/// The default plane that `query` names.
fn default_plane(query: &Value) -> Option<&'static str> {
    let named = |name: &str| {
        DEFAULT_PLANE_IDS
            .into_iter()
            .find(|(_, plane)| *plane == name)
            .map(|(_, plane)| plane)
    };
    let source = query
        .get("queryString")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    if !source.is_empty() {
        return created_default_plane(query).or_else(|| named(&dummy_plane_operation(source)?));
    }
    if query.get("btType").and_then(Value::as_str) == Some("BTMIndividualCreatedByQuery-137") {
        return named(query.get("featureId")?.as_str()?);
    }
    let [native] = query.get("deterministicIds")?.as_array()?.as_slice() else {
        return None;
    };
    let native = native.as_str()?;
    DEFAULT_PLANE_IDS
        .into_iter()
        .find(|(id, _)| *id == native)
        .map(|(_, plane)| plane)
}

fn dot3(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.into_iter().zip(b).map(|(a, b)| a * b).sum()
}

fn dot([a, b]: [f64; 2], [c, d]: [f64; 2]) -> f64 {
    a * c + b * d
}

fn cross([a, b]: [f64; 2], [c, d]: [f64; 2]) -> f64 {
    a * d - b * c
}

fn sub([a, b]: [f64; 2], [c, d]: [f64; 2]) -> [f64; 2] {
    [a - c, b - d]
}

fn near(a: [f64; 2], b: [f64; 2]) -> bool {
    let [u, v] = sub(a, b);
    u.abs() <= OPERAND_TOLERANCE_MM && v.abs() <= OPERAND_TOLERANCE_MM
}

/// The unit direction of the line through `start` and `end`.
fn direction([start, end]: [[f64; 2]; 2]) -> Option<[f64; 2]> {
    let [u, v] = sub(end, start);
    let length = u.hypot(v);
    (length > 0.0).then(|| [u / length, v / length])
}

/// The signed distance of `point` from the line.
fn offset(point: [f64; 2], line: [[f64; 2]; 2]) -> Option<f64> {
    Some(cross(direction(line)?, sub(point, line[0])))
}

/// Projects model geometry along the normal of a sketch.
struct Projector {
    origin: [f64; 3],
    normal: [f64; 3],
    u: [f64; 3],
    v: [f64; 3],
}

impl Projector {
    fn new(frame: SketchFrame) -> Mapping<Self> {
        let normal = topology::unit(frame.normal)?;
        let u = topology::unit(frame.u_axis)?;
        Ok(Self {
            origin: frame.origin,
            normal,
            u,
            v: topology::cross(normal, u),
        })
    }

    fn point(&self, point: [f64; 3]) -> [f64; 2] {
        let from = topology::sub(point, self.origin);
        [dot3(from, self.u), dot3(from, self.v)]
    }

    /// The model position of the sketch point `point`.
    fn lift(&self, point: Point2) -> [f64; 3] {
        std::array::from_fn(|axis| {
            self.origin[axis] + point.u * self.u[axis] + point.v * self.v[axis]
        })
    }

    /// The line in which the plane through `through` with the unit normal
    /// `normal` cuts the sketch. `None` where the two planes are parallel.
    fn cut(&self, through: [f64; 3], normal: [f64; 3]) -> Option<Trace> {
        let across = [dot3(normal, self.u), dot3(normal, self.v)];
        let sine = across[0].hypot(across[1]);
        if sine <= OPERAND_PARALLEL_TOLERANCE {
            return None;
        }
        let along = dot3(normal, topology::sub(through, self.origin)) / (sine * sine);
        let foot = across.map(|n| n * along);
        Some(Trace::Line([
            foot,
            [foot[0] - across[1] / sine, foot[1] + across[0] / sine],
        ]))
    }

    /// The line as which a plane that is normal to the sketch shows in it.
    fn upright(&self, through: [f64; 3], normal: [f64; 3]) -> Mapping<Trace> {
        if dot3(normal, self.normal).abs() > OPERAND_PARALLEL_TOLERANCE {
            return Err("the plane is not normal to the sketch".into());
        }
        self.cut(through, normal)
            .ok_or_else(|| "the plane is parallel to the sketch".into())
    }

    /// The line in which the default plane `name` cuts the sketch.
    fn plane(&self, name: &str) -> Mapping<Trace> {
        let normal = match name {
            "Top" => [0.0, 0.0, 1.0],
            "Front" => [0.0, -1.0, 0.0],
            _ => [1.0, 0.0, 0.0],
        };
        self.cut([0.0; 3], normal)
            .ok_or_else(|| format!("the {name} plane is parallel to the sketch"))
    }

    fn carrier(&self, carrier: Carrier) -> Mapping<Trace> {
        Ok(match carrier {
            Carrier::Point(point) => Trace::Point(self.point(point)),
            Carrier::Line { through, direction } => {
                let along = [dot3(direction, self.u), dot3(direction, self.v)];
                let sine = along[0].hypot(along[1]);
                let through = self.point(through);
                if sine <= OPERAND_PARALLEL_TOLERANCE {
                    Trace::Point(through)
                } else {
                    Trace::Line([
                        through,
                        [through[0] + along[0] / sine, through[1] + along[1] / sine],
                    ])
                }
            }
            Carrier::Circle {
                center,
                normal,
                radius,
            } => {
                let tilt = topology::cross(normal, self.normal);
                if dot3(tilt, tilt).sqrt() > OPERAND_PARALLEL_TOLERANCE {
                    return Err("the circular edge is not parallel to the sketch".into());
                }
                Trace::Circle {
                    center: self.point(center),
                    radius,
                }
            }
        })
    }
}

impl Trace {
    /// The solved point, line or circle at `locus`.
    pub(super) fn of(locus: &Locus, entities: &[SolvedEntity]) -> Mapping<Self> {
        if let Ok(at) = locus_position(locus, entities) {
            return Ok(Self::Point([at.u, at.v]));
        }
        let entity = entities
            .iter()
            .find(|entity| locus.kind == LocusKind::Entity && entity.id == locus.entity)
            .ok_or("the sketch operand has no solved position")?;
        match entity.geometry {
            SolvedGeometry::Line { start, end } => {
                Ok(Self::Line([[start.u, start.v], [end.u, end.v]]))
            }
            SolvedGeometry::Circle { center, radius }
            | SolvedGeometry::Arc { center, radius, .. } => Ok(Self::Circle {
                center: [center.u, center.v],
                radius,
            }),
            _ => Err(format!(
                "a sketch {} has no reading against geometry outside the sketch",
                entity.geometry.kind()
            )),
        }
    }

    /// Whether the two are one point, line or circle, or the point lies on
    /// the curve.
    pub(super) fn meets(&self, other: &Self) -> bool {
        match (*self, *other) {
            (Self::Point(a), Self::Point(b)) => near(a, b),
            (Self::Point(point), Self::Line(line)) | (Self::Line(line), Self::Point(point)) => {
                offset(point, line).is_some_and(|at| at.abs() <= OPERAND_TOLERANCE_MM)
            }
            (Self::Point(point), Self::Circle { center, radius })
            | (Self::Circle { center, radius }, Self::Point(point)) => {
                let [u, v] = sub(point, center);
                (u.hypot(v) - radius).abs() <= OPERAND_TOLERANCE_MM
            }
            (Self::Line(ends), Self::Line(line)) => ends.into_iter().all(|point| {
                offset(point, line).is_some_and(|at| at.abs() <= OPERAND_TOLERANCE_MM)
            }),
            (
                Self::Circle { center, radius },
                Self::Circle {
                    center: other,
                    radius: size,
                },
            ) => near(center, other) && (radius - size).abs() <= OPERAND_TOLERANCE_MM,
            (Self::Line(_), Self::Circle { .. }) | (Self::Circle { .. }, Self::Line(_)) => false,
        }
    }

    /// The distance between two points, a point and a line, or two parallel
    /// lines, of which `self` gives its ends.
    fn separation(&self, other: &Self) -> Mapping<f64> {
        match (*self, *other) {
            (Self::Point(a), Self::Point(b)) => {
                let [u, v] = sub(a, b);
                Ok(u.hypot(v))
            }
            (Self::Point(point), Self::Line(line)) | (Self::Line(line), Self::Point(point)) => {
                offset(point, line)
                    .map(f64::abs)
                    .ok_or_else(|| "a dimensioned line has no direction".into())
            }
            (Self::Line([start, end]), Self::Line(line)) => {
                let (Some(first), Some(last)) = (offset(start, line), offset(end, line)) else {
                    return Err("a dimensioned line has no direction".into());
                };
                if (first - last).abs() > OPERAND_TOLERANCE_MM {
                    return Err("a distance needs parallel lines".into());
                }
                Ok(first.abs())
            }
            _ => Err(
                "a distance between a circle and an operand outside the sketch is not supported yet"
                    .into(),
            ),
        }
    }
}

/// The relation of the dimension `kind` between the sketch operand `local` and
/// `operand` outside the sketch, which `leads` puts first. The solved sketch
/// must measure the stated `value`.
pub(super) fn dimension(
    kind: &str,
    constraint: &Value,
    (operand, local, leads): (Operand, Locus, bool),
    (parameter_id, stated): (ParameterId, Option<f64>),
    entities: &[SolvedEntity],
) -> Mapping<Relation> {
    let stated = stated
        .ok_or("the value of a dimension to an operand outside the sketch is not read")?
        .abs();
    let at = Trace::of(&local, entities)?;
    let disagrees = |measured: f64| {
        format!(
            "the solved sketch measures {measured} to {}, not the stated {stated}",
            operand.name
        )
    };
    let order = |local: Locus, external: External, leads: bool| {
        let (local, external) = (Reference::Locus(local), Reference::External(external));
        if leads {
            (external, local)
        } else {
            (local, external)
        }
    };
    let directed = match parameter(constraint, "direction") {
        Ok(_) => value(constraint, "direction").ok_or("the dimension direction is not text")?,
        Err(_) => "MINIMUM",
    };
    match kind {
        "ANGLE" => {
            let (Trace::Line(first), Trace::Line(second)) = (at, operand.trace) else {
                return Err("an angle needs two lines".into());
            };
            let (Some(first), Some(second)) = (direction(first), direction(second)) else {
                return Err("a dimensioned line has no direction".into());
            };
            let between = cross(first, second).atan2(dot(first, second)).abs();
            let turn = std::f64::consts::TAU;
            let half = std::f64::consts::PI;
            let agrees = [between, half - between, half + between, turn - between]
                .into_iter()
                .any(|angle| {
                    let apart = (stated - angle).rem_euclid(turn);
                    apart.min(turn - apart) <= OPERAND_ANGLE_TOLERANCE
                });
            if !agrees {
                return Err(disagrees(between));
            }
            let (first, second) = order(local, operand.reference, leads);
            Ok(Relation::Angle {
                first,
                second,
                value: parameter_id,
            })
        }
        "CENTERLINE_DIMENSION" => {
            if directed != "MINIMUM" {
                return Err("a directed centerline dimension is not supported yet".into());
            }
            let leads = match (at, operand.trace) {
                (Trace::Point(_), Trace::Line(_)) => false,
                (Trace::Line(_), Trace::Point(_)) => true,
                _ => return Err("a centerline dimension needs one point and one line".into()),
            };
            let measured = 2.0 * at.separation(&operand.trace)?;
            if (measured - stated).abs() > OPERAND_TOLERANCE_MM {
                return Err(disagrees(measured));
            }
            let (point, centerline) = order(local, operand.reference, leads);
            Ok(Relation::DistanceAcross {
                point,
                centerline,
                value: parameter_id,
            })
        }
        _ => {
            let (measured, axis, leads) = match directed {
                "MINIMUM" => (at.separation(&operand.trace)?, None, leads),
                "HORIZONTAL" | "VERTICAL" => {
                    let (Trace::Point(a), Trace::Point(b)) = (at, operand.trace) else {
                        return Err("a directed distance needs two points".into());
                    };
                    let horizontal = directed == "HORIZONTAL";
                    let [u, v] = sub(b, a);
                    let delta = if horizontal { u } else { v };
                    // The first point has the smaller coordinate.
                    let leads = if delta == 0.0 { leads } else { delta < 0.0 };
                    (delta.abs(), Some(horizontal), leads)
                }
                _ => {
                    return Err(format!(
                        "the distance direction {directed} is not supported yet"
                    ))
                }
            };
            if (measured - stated).abs() > OPERAND_TOLERANCE_MM {
                return Err(disagrees(measured));
            }
            let (first, second) = order(local, operand.reference, leads);
            Ok(Relation::Distance {
                first,
                second,
                axis,
                value: parameter_id,
            })
        }
    }
}

/// The sketch curve that a `TANGENT`, `EQUAL` or `CONCENTRIC` constraint of
/// `kind` relates to `operand` outside the sketch, which the solved sketch
/// must keep. A `CONCENTRIC` constraint can name its circle or arc by the
/// center.
pub(super) fn curve(
    kind: &str,
    local: &Locus,
    operand: &Operand,
    entities: &[SolvedEntity],
) -> Mapping<SketchEntityId> {
    let round = entities.iter().any(|entity| {
        entity.id == local.entity
            && matches!(
                entity.geometry,
                SolvedGeometry::Circle { .. } | SolvedGeometry::Arc { .. }
            )
    });
    let whole = local.kind == LocusKind::Entity;
    if kind == "CONCENTRIC" && !(round && (whole || local.kind == LocusKind::Center)) {
        return Err(format!(
            "only a sketch circle or arc can be concentric with {}",
            operand.name
        ));
    }
    if kind != "CONCENTRIC" && !whole {
        return Err("an endpoint constraint needs explicit loci".into());
    }
    let at = Trace::of(
        &Locus {
            kind: LocusKind::Entity,
            entity: local.entity.clone(),
        },
        entities,
    )?;
    let size = |a: f64, b: f64| (a - b).abs() <= OPERAND_TOLERANCE_MM;
    let kept = match (kind, at, operand.trace) {
        ("TANGENT", Trace::Line(line), Trace::Circle { center, radius })
        | ("TANGENT", Trace::Circle { center, radius }, Trace::Line(line)) => {
            offset(center, line).is_some_and(|across| size(across.abs(), radius))
        }
        (
            "TANGENT",
            Trace::Circle { center, radius },
            Trace::Circle {
                center: other,
                radius: far,
            },
        ) => {
            let [u, v] = sub(center, other);
            let apart = u.hypot(v);
            apart > OPERAND_TOLERANCE_MM
                && (size(apart, radius + far) || size(apart, (radius - far).abs()))
        }
        ("EQUAL", Trace::Circle { radius, .. }, Trace::Circle { radius: far, .. }) => {
            size(radius, far)
        }
        ("CONCENTRIC", Trace::Circle { center, .. }, Trace::Circle { center: other, .. }) => {
            near(center, other)
        }
        _ => {
            return Err(format!(
                "the {kind} constraint between these curves and {} is not supported yet",
                operand.name
            ))
        }
    };
    if kept {
        Ok(local.entity.clone())
    } else {
        Err(format!(
            "the solved sketch does not keep the {kind} constraint with {}",
            operand.name
        ))
    }
}

/// The measured operand and the centerline of a centerline dimension between
/// two sketch operands, whose `stated` value is twice the distance between
/// them. Of two lines, the centerline is the construction line, and the first
/// one where both or neither is a construction line.
pub(super) fn across(
    (first, second): (Locus, Locus),
    stated: Option<f64>,
    entities: &[SolvedEntity],
) -> Mapping<(Locus, Locus)> {
    const OPERANDS: &str =
        "a centerline dimension needs a point or a line, and a line to measure across";
    let a = Trace::of(&first, entities).map_err(|_| OPERANDS)?;
    let b = Trace::of(&second, entities).map_err(|_| OPERANDS)?;
    let construction = |locus: &Locus| {
        entities
            .iter()
            .any(|entity| entity.id == locus.entity && entity.construction)
    };
    let leads = match (a, b) {
        (Trace::Point(_), Trace::Line(_)) => false,
        (Trace::Line(_), Trace::Point(_)) => true,
        (Trace::Line(_), Trace::Line(_)) => construction(&first) || !construction(&second),
        _ => return Err(OPERANDS.into()),
    };
    let lines = matches!((a, b), (Trace::Line(_), Trace::Line(_)));
    let ((from, at), (centerline, line)) = if leads {
        ((second, b), (first, a))
    } else {
        ((first, a), (second, b))
    };
    let measured = 2.0 * at.separation(&line)?;
    match stated.map(f64::abs) {
        Some(stated) if (measured - stated).abs() > OPERAND_TOLERANCE_MM => Err(format!(
            "the solved sketch measures {measured} across the centerline, not the stated {stated}"
        )),
        None if lines => {
            Err("the value of a centerline dimension between two lines is not read".into())
        }
        _ => Ok((from, centerline)),
    }
}

/// Requires `second` to be the image of `first` in the line of `operand`.
pub(super) fn require_mirrored(
    first: &Locus,
    second: &Locus,
    operand: &Operand,
    entities: &[SolvedEntity],
) -> Mapping<()> {
    let Trace::Line(line) = operand.trace else {
        return Err(format!("{} is no line to mirror about", operand.name));
    };
    let axis = direction(line).ok_or("the mirror line has no direction")?;
    let image = |point: [f64; 2]| {
        let from = sub(point, line[0]);
        let along = 2.0 * dot(from, axis);
        [
            line[0][0] + along * axis[0] - from[0],
            line[0][1] + along * axis[1] - from[1],
        ]
    };
    let geometry = |locus: &Locus| {
        entities
            .iter()
            .find(|entity| entity.id == locus.entity)
            .map(|entity| &entity.geometry)
            .ok_or("a mirrored sketch entity is missing")
    };
    let pair = |a: [[f64; 2]; 2], b: [[f64; 2]; 2]| {
        near(image(a[0]), b[0]) && near(image(a[1]), b[1])
            || near(image(a[0]), b[1]) && near(image(a[1]), b[0])
    };
    let size = |a: f64, b: f64| (a - b).abs() <= OPERAND_TOLERANCE_MM;
    let mirrored = if let (Ok(a), Ok(b)) = (
        locus_position(first, entities),
        locus_position(second, entities),
    ) {
        near(image([a.u, a.v]), [b.u, b.v])
    } else {
        let (a, b) = (geometry(first)?, geometry(second)?);
        match (a, b) {
            (
                SolvedGeometry::Line { start, end },
                SolvedGeometry::Line {
                    start: other,
                    end: last,
                },
            ) => pair(
                [[start.u, start.v], [end.u, end.v]],
                [[other.u, other.v], [last.u, last.v]],
            ),
            (
                SolvedGeometry::Circle { center, radius },
                SolvedGeometry::Circle {
                    center: other,
                    radius: far,
                },
            ) => near(image([center.u, center.v]), [other.u, other.v]) && size(*radius, *far),
            (
                SolvedGeometry::Arc { center, radius, .. },
                SolvedGeometry::Arc {
                    center: other,
                    radius: far,
                    ..
                },
            ) => {
                let ends = |arc: &SolvedGeometry| -> Mapping<[[f64; 2]; 2]> {
                    let (start, end) = (arc.arc_end(true)?, arc.arc_end(false)?);
                    Ok([[start.u, start.v], [end.u, end.v]])
                };
                // A reflection reverses the arc, so its start goes to the end.
                let ([start, end], [other_start, other_end]) = (ends(a)?, ends(b)?);
                near(image([center.u, center.v]), [other.u, other.v])
                    && size(*radius, *far)
                    && near(image(start), other_end)
                    && near(image(end), other_start)
            }
            (
                SolvedGeometry::Nurbs { points, .. },
                SolvedGeometry::Nurbs { points: others, .. },
            ) => {
                let images: Vec<_> = points.iter().map(|p| image([p.u, p.v])).collect();
                let others: Vec<_> = others.iter().map(|p| [p.u, p.v]).collect();
                images.len() == others.len()
                    && (images.iter().zip(&others).all(|(a, b)| near(*a, *b))
                        || images
                            .iter()
                            .zip(others.iter().rev())
                            .all(|(a, b)| near(*a, *b)))
            }
            _ => {
                return Err(format!(
                    "a mirrored sketch {} is not compared with its image",
                    a.kind()
                ))
            }
        }
    };
    if mirrored {
        Ok(())
    } else {
        Err(format!(
            "the solved sketch is not symmetric about {}",
            operand.name
        ))
    }
}
