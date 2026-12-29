// SPDX-License-Identifier: Apache-2.0
//! The constraint operands that lie outside their sketch.
//!
//! An operand is read when it names the model origin, a default plane, or an
//! edge or vertex of the state before the sketch. A relation states it only
//! where the solved sketch meets the trace of its stored geometry.

use cadmpeg_ir::design::ids::ParameterId;
use serde_json::Value;

use super::super::features::{parameter, queries, value};
use super::super::topology::Carrier;
use super::super::{optional_rows, rows, topology, Mapping};
use super::{
    created_plane, dummy_plane_operation, locus_position, names_origin, stored_id, Against,
    ConstraintKind, DimensionScope, External, Located, Locus, LocusKind, Reference, SketchFrame,
    SolvedEntity, SolvedGeometry,
};

/// How far the solved sketch can lie from a stored operand, in millimetres.
const OPERAND_TOLERANCE_MM: f64 = 1e-6;
/// How far a measured angle can lie from the stated one, in radians.
const OPERAND_ANGLE_TOLERANCE: f64 = 1e-6;
/// The sine below which a stored direction is parallel or normal to a sketch.
const OPERAND_PARALLEL_TOLERANCE: f64 = 1e-9;
/// How far the knots of a spline and of its image can differ, on the range 0 to 1.
const KNOT_TOLERANCE: f64 = 1e-9;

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
    pub(super) place: Against,
    /// The relation that holds the radius of a projected circle.
    pub(super) size: Option<Against>,
}

/// The geometry that the constraints of one sketch can name outside it.
pub(super) struct Outside<'s, 'a, 'b> {
    scope: &'s DimensionScope<'a, 'b>,
    projector: Projector,
}

impl<'s, 'a, 'b> Outside<'s, 'a, 'b> {
    pub(super) fn new(scope: &'s DimensionScope<'a, 'b>, frame: SketchFrame) -> Mapping<Self> {
        Ok(Self {
            scope,
            projector: Projector::new(frame)?,
        })
    }

    /// The place of the model point `point` in the sketch.
    pub(super) fn at(&self, point: [f64; 3]) -> [f64; 2] {
        self.projector.point(point)
    }

    /// The model origin.
    pub(super) fn origin(&self) -> External {
        External::Origin(self.at([0.0; 3]))
    }

    /// The model origin as the point that a `HORIZONTAL` or `VERTICAL` row
    /// aligns `first` with. The solved positions must agree on that axis.
    pub(super) fn aligned_origin(
        &self,
        first: &Locus,
        entities: &[SolvedEntity],
        kind: ConstraintKind,
    ) -> Mapping<External> {
        if let Trace::Point(at) = Trace::of(first, entities)? {
            let [u, v] = sub(at, self.at([0.0; 3]));
            let apart = if kind == ConstraintKind::Horizontal {
                v
            } else {
                u
            };
            if apart.abs() > OPERAND_TOLERANCE_MM {
                return Err(
                    "the operand aligned with the origin is not in line with it in the solved sketch"
                        .into(),
                );
            }
        }
        Ok(self.origin())
    }

    /// The one operand that the query list `key` of `constraint` names.
    fn operand(&self, constraint: &Value, key: &str) -> Mapping<Operand> {
        let [query] = queries(constraint, key)? else {
            return Err("multiple external constraint references are not supported yet".into());
        };
        self.named(query)
    }

    /// The operand that `query` names.
    fn named(&self, query: &Value) -> Mapping<Operand> {
        if names_origin(query) {
            let at = self.at([0.0; 3]);
            return Ok(Operand {
                reference: External::Origin(at),
                trace: Trace::Point(at),
                name: "the origin".into(),
            });
        }
        if let Some(plane) = default_plane(query) {
            return Ok(Operand {
                reference: External::Plane(plane),
                trace: self.projector.plane(plane)?,
                name: format!("the {plane} plane"),
            });
        }
        let native = stored_id(query).map_err(|reason| {
            format!("the external reference does not identify the sketch origin: {reason}")
        })?;
        let state = self.scope.state().map_err(|reason| {
            format!("the state that holds external reference {native} is not read: {reason}")
        })?;
        let carrier = state
            .carrier(native)
            .ok_or_else(|| {
                format!(
                    "external reference {native} does not identify the sketch origin, a default plane, or an edge or vertex of the state before the sketch"
                )
            })?
            .map_err(|reason| format!("external reference {native}: {reason}"))?;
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
        Ok(Operand {
            trace: self
                .projector
                .carrier(carrier)
                .map_err(|reason| format!("external reference {native}: {reason}"))?,
            reference: External::Topology {
                native: native.to_owned(),
                maker: self.scope.maker(native),
                witness,
            },
            name: format!("external reference {native}"),
        })
    }

    /// The relation that holds `first` on the operand that `query` names.
    pub(super) fn coincident(
        &self,
        query: &Value,
        first: Locus,
        entities: &[SolvedEntity],
    ) -> Mapping<Against> {
        let operand = self.named(query)?;
        let at = Trace::of(&first, entities)?;
        if !at.meets(&operand.trace) {
            return Err(format!(
                "the operand coincident with {} is not at {} in the solved sketch",
                operand.name, operand.name
            ));
        }
        match (&at, &operand.trace) {
            (Trace::Line(_), Trace::Line(_)) => Ok(Against::Collinear {
                first: first.entity,
                second: operand.reference,
            }),
            (Trace::Circle { .. }, Trace::Circle { .. }) => Err(format!(
                "two coincident circles have no single relation: {}",
                operand.name
            )),
            _ => Ok(Against::Coincident {
                first,
                second: operand.reference,
            }),
        }
    }

    /// The relations that hold `local` on the projection that the `PROJECTED`
    /// row `constraint` states.
    pub(super) fn projection(
        &self,
        constraint: &Value,
        local: Locus,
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
        let at = Trace::of(&local, entities)?;
        if !at.meets(&operand.trace) {
            return Err(format!(
                "the projection of {} is not at {} in the solved sketch",
                operand.name, operand.name
            ));
        }
        match (at, operand.trace) {
            (Trace::Point(_), Trace::Point(_)) => Ok(Projection {
                place: Against::Coincident {
                    first: local,
                    second: operand.reference,
                },
                size: None,
            }),
            (Trace::Line(_), Trace::Line(_)) => Ok(Projection {
                place: Against::Collinear {
                    first: local.entity,
                    second: operand.reference,
                },
                size: None,
            }),
            (Trace::Circle { .. }, Trace::Circle { .. }) => Ok(Projection {
                place: Against::Concentric {
                    first: local.entity.clone(),
                    second: operand.reference.clone(),
                },
                size: Some(Against::Equal {
                    first: local.entity,
                    second: operand.reference,
                }),
            }),
            _ => Err(format!(
                "the projection of {} is of another kind than its sketch entity",
                operand.name
            )),
        }
    }

    /// The relation that mirrors `first` and `second` about the line that `externalMirror` names.
    pub(super) fn mirrored(
        &self,
        constraint: &Value,
        first: Locus,
        second: Locus,
        entities: &[SolvedEntity],
    ) -> Mapping<Against> {
        if first == second {
            return Err("a mirror constraint needs two distinct operands".into());
        }
        let operand = self
            .operand(constraint, "externalMirror")
            .map_err(|reason| format!("the mirror line lies outside the sketch: {reason}"))?;
        require_mirrored(&first, &second, &operand, entities)?;
        Ok(Against::Symmetric {
            first,
            second,
            about: operand.reference,
        })
    }

    /// The outside operand of the dimension `kind`, its sketch operand, and whether the outside
    /// operand comes first. `None` where both operands lie on the sketch.
    pub(super) fn measured(
        &self,
        kind: &str,
        constraint: &Value,
        locus: &impl Fn(&str) -> Mapping<Locus>,
    ) -> Mapping<Option<(Operand, Locus, bool)>> {
        let named = |key: &str| {
            parameter(constraint, key)
                .is_ok_and(|row| rows(row, "queries").map_or(true, |queries| !queries.is_empty()))
        };
        let (external, local) = match (named("externalFirst"), named("externalSecond")) {
            (false, false) => return Ok(None),
            (true, false) => ("externalFirst", "localSecond"),
            (false, true) => ("externalSecond", "localFirst"),
            (true, true) => return Err("both dimension operands point outside the sketch".into()),
        };
        if !matches!(kind, "DISTANCE" | "CENTERLINE_DIMENSION" | "ANGLE") {
            return Err(format!(
                "a {kind} dimension measures a sketch curve, and its operand points outside the sketch"
            ));
        }
        let operand = self
            .operand(constraint, external)
            .map_err(|reason| format!("a dimension operand points outside the sketch: {reason}"))?;
        Ok(Some((operand, locus(local)?, external == "externalFirst")))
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
        let projected = optional_rows(self.scope.feature, "constraints")?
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
        return created_plane(query).or_else(|| named(&dummy_plane_operation(source)?));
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

    /// The line in which the default plane `name` cuts the sketch.
    fn plane(&self, name: &str) -> Mapping<Trace> {
        let normal = match name {
            "Top" => [0.0, 0.0, 1.0],
            "Front" => [0.0, -1.0, 0.0],
            _ => [1.0, 0.0, 0.0],
        };
        let across = [dot3(normal, self.u), dot3(normal, self.v)];
        let sine = across[0].hypot(across[1]);
        if sine <= OPERAND_PARALLEL_TOLERANCE {
            return Err(format!("the {name} plane is parallel to the sketch"));
        }
        let along = -dot3(normal, self.origin) / (sine * sine);
        let through = across.map(|n| n * along);
        Ok(Trace::Line([
            through,
            [through[0] - across[1] / sine, through[1] + across[0] / sine],
        ]))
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
) -> Mapping<Against> {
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
            Ok(Against::Angle {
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
            Ok(Against::Distance {
                first: point,
                second: centerline,
                axis: None,
                doubled: true,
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
            Ok(Against::Distance {
                first,
                second,
                axis,
                doubled: false,
                value: parameter_id,
            })
        }
    }
}

/// The knots of a spline, scaled to the range 0 to 1.
fn unit_knots(knots: &[Value]) -> Mapping<Vec<f64>> {
    let stated: Option<Vec<f64>> = knots.iter().map(Value::as_f64).collect();
    let stated = stated.ok_or("a mirrored sketch spline states a knot that is no number")?;
    let (Some(first), Some(last)) = (stated.first().copied(), stated.last().copied()) else {
        return Err("a mirrored sketch spline states no knots".into());
    };
    let length = last - first;
    if !(length > 0.0 && length.is_finite()) {
        return Err("the knots of a mirrored sketch spline have no length".into());
    }
    Ok(stated.iter().map(|knot| (knot - first) / length).collect())
}

/// Requires `second` to be the image of `first` in the line of `operand`.
fn require_mirrored(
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
                SolvedGeometry::Nurbs {
                    degree,
                    knots,
                    points,
                },
                SolvedGeometry::Nurbs {
                    degree: other_degree,
                    knots: other_knots,
                    points: others,
                },
            ) => {
                let (knots, mut other_knots) = (unit_knots(knots)?, unit_knots(other_knots)?);
                let same = |a: &[f64], b: &[f64]| {
                    a.len() == b.len()
                        && a.iter()
                            .zip(b)
                            .all(|(a, b)| (a - b).abs() <= KNOT_TOLERANCE)
                };
                let forward = same(&knots, &other_knots);
                other_knots.reverse();
                for knot in &mut other_knots {
                    *knot = 1.0 - *knot;
                }
                let backward = same(&knots, &other_knots);
                let images: Vec<_> = points.iter().map(|p| image([p.u, p.v])).collect();
                let others: Vec<_> = others.iter().map(|p| [p.u, p.v]).collect();
                degree.as_u64().is_some()
                    && degree.as_u64() == other_degree.as_u64()
                    && images.len() == others.len()
                    && (forward && images.iter().zip(&others).all(|(a, b)| near(*a, *b))
                        || backward
                            && images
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
