// SPDX-License-Identifier: Apache-2.0
//! The relations and dimensions of a profile (`docs/formats/solidedge.md`
//! §5.5, §5.6).
//!
//! A relation is stated only where one of its operands is a stated curve of
//! the profile, its other operands are stated curves or model curves, and the
//! stored curves meet it.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::{FRAC_PI_2, PI, TAU};

use cadmpeg_core::decode::{bounded_len, DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::{FeatureId, ParameterId, SketchConstraintId, SketchEntityId};
use cadmpeg_ir::design::ops::sketch::{
    AngleOperands, AngleSector, DefiningRole, DistanceAxis, EntityRole, Operand, Planar,
    PlanarCurve, RadialMeasure, SketchConstraint, SketchEntity, SketchOffset, SketchRelation,
};
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::selection::PrincipalEntity;
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::ids::{IdentityKey, ProductDefinitionId};
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length};
use cadmpeg_ir::units::FinitePoint2;

use super::current_members::curve_ends;
use super::{entity_id, free_entity, sketch_id, ListedCurve, MM_PER_M};
use crate::layout::{
    sketch_fixed, sketch_offset, sketch_offset_pair, sketch_point_alignment, sketch_relation,
};
use crate::proxy::model_operand;
use operands::{Index, Scope, Unread};

mod dimension;
pub(super) mod operands;

/// A stored curve meets a relation within this distance, in millimetres.
const EPS_RELATION_MM: f64 = 1e-6;

/// The dimension class.
const DIMENSION_CLASS: &str = "CLSID_JDim";
/// The point index of a fixed relation that holds the complete curve.
const WHOLE_CURVE: u32 = 0xFFFF_FFFF;
/// Bytes of one word.
const WORD: usize = 4;

/// A characteristic point of a curve, in the direction of the stated curve.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Place {
    Start,
    End,
    Center,
}

/// A characteristic point of the member `curve`. `place` is `None` for a hole
/// position, which is a point itself.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct PointOf {
    curve: u32,
    place: Option<Place>,
    /// The stored point index.
    index: u32,
}

/// A relation between members of one profile.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Relation {
    Coincident(PointOf, PointOf),
    Midpoint(PointOf, u32),
    PointOn(PointOf, u32),
    HorizontalLine(u32),
    VerticalLine(u32),
    HorizontalPoints(PointOf, PointOf),
    VerticalPoints(PointOf, PointOf),
    Equal(u32, u32),
    Parallel(u32, u32),
    Perpendicular(u32, u32),
    Collinear(u32, u32),
    Concentric(u32, u32),
    Tangent(u32, u32),
    /// The distance between two points, with its axis. The coordinate of the
    /// second point is not less than that of the first along the axis.
    Distance(PointOf, PointOf, DistanceAxis<Planar>, Length),
    /// The distance from a line to a point.
    LineDistance(u32, PointOf, Length),
    Radius(u32, Length),
    Diameter(u32, Length),
    /// The angle between a local axis and a line.
    Angle {
        line: u32,
        along_y: bool,
        sector: Option<AngleSector>,
        value: Angle,
    },
    Fixed(u32),
    FixedPoint(PointOf),
    /// Pairs of a source and its result at one signed distance.
    Offset(Vec<[u32; 2]>, Length),
}

impl Relation {
    /// The value of a dimension, in millimetres or radians.
    fn measured(&self) -> Option<(Quantity, f64)> {
        match self {
            Self::Distance(.., value)
            | Self::LineDistance(.., value)
            | Self::Radius(_, value)
            | Self::Diameter(_, value) => Some((Quantity::LENGTH, value.get())),
            Self::Angle { value, .. } => Some((Quantity::ANGLE, value.get())),
            _ => None,
        }
    }

    /// The curves the relation names.
    fn operands(&self) -> Vec<u32> {
        match self {
            Self::Coincident(a, b)
            | Self::HorizontalPoints(a, b)
            | Self::VerticalPoints(a, b)
            | Self::Distance(a, b, ..) => vec![a.curve, b.curve],
            Self::Midpoint(point, curve)
            | Self::PointOn(point, curve)
            | Self::LineDistance(curve, point, _) => vec![point.curve, *curve],
            Self::Equal(a, b)
            | Self::Parallel(a, b)
            | Self::Perpendicular(a, b)
            | Self::Collinear(a, b)
            | Self::Concentric(a, b)
            | Self::Tangent(a, b) => vec![*a, *b],
            Self::FixedPoint(point) => vec![point.curve],
            Self::HorizontalLine(id)
            | Self::VerticalLine(id)
            | Self::Radius(id, _)
            | Self::Diameter(id, _)
            | Self::Angle { line: id, .. }
            | Self::Fixed(id) => vec![*id],
            Self::Offset(pairs, _) => pairs.iter().flatten().copied().collect(),
        }
    }

    /// Whether the relation holds a curve of the profile, and each operand that
    /// can only be a sketch entity is such a curve.
    fn holds_own(&self, scope: &Scope<'_>) -> bool {
        match self {
            Self::Midpoint(point, _) => scope.own(point.curve),
            Self::Offset(pairs, _) => pairs.iter().flatten().all(|id| scope.own(*id)),
            _ => self.operands().into_iter().any(|id| scope.own(id)),
        }
    }

    /// The points the relation names.
    fn points(&self) -> Vec<PointOf> {
        match self {
            Self::Coincident(a, b)
            | Self::HorizontalPoints(a, b)
            | Self::VerticalPoints(a, b)
            | Self::Distance(a, b, ..) => vec![*a, *b],
            Self::Midpoint(point, _)
            | Self::PointOn(point, _)
            | Self::FixedPoint(point)
            | Self::LineDistance(_, point, _) => {
                vec![*point]
            }
            _ => Vec::new(),
        }
    }
}

/// The result of reading a profile member that is no curve.
pub(crate) enum Reading {
    /// A relation that the curves meet, and whether it is a dimension whose
    /// value the geometry determines.
    Agrees(Relation, bool),
    /// The stored curves do not meet the relation.
    Disagrees,
    Unread(Unread),
}

/// A relation that a sketch states.
pub(crate) struct ListedRelation {
    /// The profile object of the sketch.
    pub(super) profile: u32,
    /// The member identifier of the relation.
    pub(super) member: u32,
    /// Whether the profile is a pattern profile (§5.4).
    pub(super) pattern: bool,
    pub(super) relation: Relation,
    /// Whether the geometry determines the value of the dimension.
    pub(super) driven: bool,
}

/// Read the member `id` as a relation between the curves of `scope`.
pub(super) fn read(scope: &Scope<'_>, id: u32) -> Reading {
    let Some(object) = scope.cluster.object(id) else {
        return Reading::Unread(Unread::Other);
    };
    let Some(class) = scope.class(id) else {
        return Reading::Unread(Unread::Other);
    };
    let member = Member {
        scope: *scope,
        bytes: object.bytes,
    };
    let is_dimension = class == DIMENSION_CLASS;
    let found = if is_dimension {
        member.dimension()
    } else {
        member.relation(class)
    };
    let relation = match found {
        Ok(relation) if relation.holds_own(scope) => relation,
        Ok(_) => return Reading::Unread(Unread::Model),
        Err(reason) => return Reading::Unread(reason),
    };
    match residual(scope, &relation) {
        Some(residual) if residual <= EPS_RELATION_MM => {
            Reading::Agrees(relation, is_dimension && dimension::is_driven(object.bytes))
        }
        Some(_) => Reading::Disagrees,
        None => Reading::Unread(Unread::Other),
    }
}

/// The bytes of a relation or dimension object beside the curves it can name.
struct Member<'a> {
    scope: Scope<'a>,
    bytes: &'a [u8],
}

impl Member<'_> {
    fn word(&self, at: usize) -> Result<u32, Unread> {
        View::u32_le_at(self.bytes, at).ok_or(Unread::Other)
    }

    /// The curve that the identifier at `at` names.
    fn curve(&self, at: usize) -> Result<u32, Unread> {
        self.scope.resolve(self.word(at)?)
    }

    /// The point that the index at `index_at` names on the curve at `at`.
    fn index(&self, at: usize, index_at: usize) -> Result<Index, Unread> {
        self.scope.index(self.curve(at)?, self.word(index_at)?)
    }

    fn point(&self, at: usize, index_at: usize) -> Result<PointOf, Unread> {
        match self.index(at, index_at)? {
            Index::Point(point) => Ok(point),
            Index::Middle(_) => Err(Unread::Other),
        }
    }

    /// The relation of class `class` (§5.5).
    fn relation(&self, class: &str) -> Result<Relation, Unread> {
        let first = || self.curve(sketch_relation::FIRST);
        let pair = || -> Result<_, Unread> { Ok((first()?, self.curve(sketch_relation::SECOND)?)) };
        let aligned = || -> Result<_, Unread> {
            let a = self.point(
                sketch_point_alignment::FIRST,
                sketch_point_alignment::FIRST_INDEX,
            )?;
            let b = self.point(
                sketch_point_alignment::SECOND,
                sketch_point_alignment::SECOND_INDEX,
            )?;
            Ok((a, b))
        };
        let points = || -> Result<_, Unread> {
            let a = self.index(sketch_relation::FIRST, sketch_relation::FIRST_INDEX)?;
            let b = self.index(sketch_relation::SECOND, sketch_relation::SECOND_INDEX)?;
            Ok((a, b))
        };
        let older_aligned = || match points()? {
            (Index::Point(a), Index::Point(b)) => Ok((a, b)),
            _ => Err(Unread::Other),
        };
        Ok(match class {
            "CLSID_JKeyPoint2d" | "KeyPoint Constraint" => match points()? {
                (Index::Point(a), Index::Point(b)) => Relation::Coincident(a, b),
                (Index::Point(point), Index::Middle(of))
                | (Index::Middle(of), Index::Point(point)) => Relation::Midpoint(point, of),
                (Index::Middle(_), Index::Middle(_)) => return Err(Unread::Other),
            },
            "CLSID_JPointOn2d" | "OnElement Constraint" => Relation::PointOn(
                self.point(sketch_relation::FIRST, sketch_relation::FIRST_INDEX)?,
                self.curve(sketch_relation::SECOND)?,
            ),
            "CLSID_JHoriz2d" | "Horizontal Constraint" => Relation::HorizontalLine(first()?),
            "CLSID_JVert2d" | "Vertical Constraint" => Relation::VerticalLine(first()?),
            "CLSID_JAlignHz2d" => {
                let (a, b) = aligned()?;
                Relation::HorizontalPoints(a, b)
            }
            "CLSID_JAlignVt2d" => {
                let (a, b) = aligned()?;
                Relation::VerticalPoints(a, b)
            }
            "AlignHorizontal Constraint" => {
                let (a, b) = older_aligned()?;
                Relation::HorizontalPoints(a, b)
            }
            "AlignVertical Constraint" => {
                let (a, b) = older_aligned()?;
                Relation::VerticalPoints(a, b)
            }
            "CLSID_JEqual2d" | "Equal Constraint" => {
                let (a, b) = pair()?;
                Relation::Equal(a, b)
            }
            "CLSID_JTangent2d" | "Tangent Constraint" => {
                let (a, b) = pair()?;
                Relation::Tangent(a, b)
            }
            "CLSID_JConcentric2d" | "Concentric Constraint" => {
                let (a, b) = pair()?;
                Relation::Concentric(a, b)
            }
            "CLSID_JParallel2d" => {
                let (a, b) = pair()?;
                Relation::Parallel(a, b)
            }
            "CLSID_JPerpendicular2d" => {
                let (a, b) = pair()?;
                Relation::Perpendicular(a, b)
            }
            "CLSID_JColinear2d" => {
                let (a, b) = pair()?;
                Relation::Collinear(a, b)
            }
            "CLSID_JFix2d" => match self.word(sketch_fixed::POINT_INDEX)? {
                WHOLE_CURVE => Relation::Fixed(self.curve(sketch_fixed::OPERAND)?),
                _ => Relation::FixedPoint(
                    self.point(sketch_fixed::OPERAND, sketch_fixed::POINT_INDEX)?,
                ),
            },
            "CLSID_JOffsetCns2d" => return self.offset(),
            _ => return Err(Unread::Other),
        })
    }

    /// The offset of one or more curves (§5.5).
    fn offset(&self) -> Result<Relation, Unread> {
        let count = self
            .bytes
            .len()
            .checked_sub(sketch_offset::LEN)
            .and_then(|space| {
                let count = View::u32_le_at(self.bytes, sketch_offset::COUNT)?;
                bounded_len(u64::from(count), sketch_offset_pair::LEN, space)
            })
            .filter(|count| *count > 0)
            .ok_or(Unread::Other)?;
        let distance = View::f64_le_at(self.bytes, sketch_offset::DISTANCE)
            .and_then(|value| Length::new(value * MM_PER_M))
            .ok_or(Unread::Other)?;
        let pairs = (0..count)
            .map(|index| {
                let at = sketch_offset::LEN + sketch_offset_pair::LEN * index;
                Ok([
                    self.curve(at + sketch_offset_pair::SOURCE)?,
                    self.curve(at + sketch_offset_pair::RESULT)?,
                ])
            })
            .collect::<Result<Vec<_>, Unread>>()?;
        if let [[source, result]] = pairs.as_slice() {
            // A model line at no distance is the line of its projection.
            let lines =
                segment(&self.scope, *source).is_some() && segment(&self.scope, *result).is_some();
            if !self.scope.own(*source) && distance.get().abs() <= EPS_RELATION_MM && lines {
                return Ok(Relation::Collinear(*result, *source));
            }
        }
        if !pairs.iter().flatten().all(|id| self.scope.own(*id)) {
            return Err(Unread::Model);
        }
        // The stored distance has no sign; the curves give the side.
        let side = pairs
            .first()
            .and_then(|pair| offset_between(&self.scope, *pair))
            .ok_or(Unread::Other)?
            .0;
        let signed = Length::new(distance.get().copysign(side)).ok_or(Unread::Other)?;
        Ok(Relation::Offset(pairs, signed))
    }
}

/// The distance along the left normal of the source at which the result of
/// `pair` lies, and how far the result departs from a parallel curve.
fn offset_between(scope: &Scope<'_>, [source, result]: [u32; 2]) -> Option<(f64, f64)> {
    if let (Some(line), Some((start, along))) = (segment(scope, source), segment(scope, result)) {
        let size = length(line.1);
        if size <= 0.0 {
            return None;
        }
        let from = |point| cross(line.1, difference(line.0, point)) / size;
        let first = from(start);
        let last = from([start[0] + along[0], start[1] + along[1]]);
        return Some((first, (last - first).abs()));
    }
    // A stated arc or circle runs counterclockwise, so its left normal points
    // to its centre.
    let ((center, radius), (other, other_radius)) = (round(scope, source)?, round(scope, result)?);
    Some((radius - other_radius, distance(center, other)))
}

/// The sectors of an angle from a local axis to `line`, with the value that
/// the line gives each of them.
fn sectors(scope: &Scope<'_>, line: u32, along_y: bool) -> Option<[(AngleSector, f64); 4]> {
    let [dx, dy] = segment(scope, line)?.1;
    let axis = if along_y { FRAC_PI_2 } else { 0.0 };
    let turn = dy.atan2(dx) - axis;
    Some(
        [(false, false), (true, false), (true, true), (false, true)].map(
            |(second_reversed, clockwise)| {
                let turn = if second_reversed { turn + PI } else { turn };
                let turn = if clockwise { -turn } else { turn };
                (
                    AngleSector::Directed {
                        second_reversed,
                        clockwise,
                    },
                    turn,
                )
            },
        ),
    )
}

/// How far the end of a line of length `size` moves between two angles.
fn swing(size: f64, a: f64, b: f64) -> f64 {
    let turn = (a - b).rem_euclid(TAU);
    size * turn.min(TAU - turn)
}

/// The one sector whose angle is `value`. `None` where no sector or more than
/// one has it.
fn angle_sector(scope: &Scope<'_>, line: u32, along_y: bool, value: f64) -> Option<AngleSector> {
    let size = length(segment(scope, line)?.1);
    let mut met = sectors(scope, line, along_y)?
        .into_iter()
        .filter(|(_, turn)| swing(size, *turn, value) <= EPS_RELATION_MM)
        .map(|(sector, _)| sector);
    let found = met.next();
    if met.next().is_some() {
        None
    } else {
        found
    }
}

fn difference(a: [f64; 2], b: [f64; 2]) -> [f64; 2] {
    [b[0] - a[0], b[1] - a[1]]
}

fn length(vector: [f64; 2]) -> f64 {
    vector[0].hypot(vector[1])
}

fn distance(a: [f64; 2], b: [f64; 2]) -> f64 {
    length(difference(a, b))
}

/// The position of a characteristic point.
fn position(scope: &Scope<'_>, point: PointOf) -> Option<[f64; 2]> {
    place_on(scope.curve(point.curve)?.as_ref(), point.place)
}

fn place_on(curve: &PlanarCurve, place: Option<Place>) -> Option<[f64; 2]> {
    let coordinates = |at: &FinitePoint2| {
        let at = at.get();
        [at.u, at.v]
    };
    match (curve, place) {
        (PlanarCurve::Point(at), None) => Some(coordinates(at)),
        (
            PlanarCurve::Circle { center, .. } | PlanarCurve::Arc { center, .. },
            Some(Place::Center),
        ) => Some(coordinates(center)),
        (_, Some(place @ (Place::Start | Place::End))) => {
            let [start, end] = curve_ends(curve).ok()??;
            let (u, v) = if place == Place::Start { start } else { end };
            Some([u, v])
        }
        _ => None,
    }
}

/// The start and the direction with length of a line.
fn segment(scope: &Scope<'_>, id: u32) -> Option<([f64; 2], [f64; 2])> {
    let curve = scope.curve(id)?;
    let PlanarCurve::Line { start, end } = curve.as_ref() else {
        return None;
    };
    let (start, end) = (start.get(), end.get());
    Some(([start.u, start.v], [end.u - start.u, end.v - start.v]))
}

/// The centre and the radius of a circle or an arc.
fn round(scope: &Scope<'_>, id: u32) -> Option<([f64; 2], f64)> {
    match scope.curve(id)?.as_ref() {
        PlanarCurve::Circle { center, radius } | PlanarCurve::Arc { center, radius, .. } => {
            let at = center.get();
            Some(([at.u, at.v], radius.get()))
        }
        _ => None,
    }
}

/// The distance from `point` to the unbounded line of `line`. `None` for a
/// line without a length.
fn from_line(line: ([f64; 2], [f64; 2]), point: [f64; 2]) -> Option<f64> {
    let size = length(line.1);
    (size > 0.0).then(|| cross(line.1, difference(line.0, point)).abs() / size)
}

fn cross(a: [f64; 2], b: [f64; 2]) -> f64 {
    a[0] * b[1] - a[1] * b[0]
}

/// How far the longer of two segments departs, over its length, from the
/// direction whose product with both is `product`.
fn departure(product: f64, a: [f64; 2], b: [f64; 2]) -> Option<f64> {
    let shorter = length(a).min(length(b));
    (shorter > 0.0).then(|| product.abs() / shorter)
}

/// The distance by which the stored curves miss `relation`, in millimetres.
/// `None` where this module does not measure the relation on these curves.
fn residual(scope: &Scope<'_>, relation: &Relation) -> Option<f64> {
    let at = |point: &PointOf| position(scope, *point);
    let line = |id: &u32| segment(scope, *id);
    let circle = |id: &u32| round(scope, *id);
    Some(match relation {
        Relation::Coincident(a, b) => distance(at(a)?, at(b)?),
        Relation::Midpoint(point, of) => {
            let (start, along) = line(of)?;
            let middle = [start[0] + along[0] / 2.0, start[1] + along[1] / 2.0];
            distance(at(point)?, middle)
        }
        Relation::PointOn(point, curve) => match line(curve) {
            Some(line) => from_line(line, at(point)?)?,
            None => {
                let (center, radius) = circle(curve)?;
                (distance(center, at(point)?) - radius).abs()
            }
        },
        Relation::HorizontalLine(id) => line(id)?.1[1].abs(),
        Relation::VerticalLine(id) => line(id)?.1[0].abs(),
        Relation::HorizontalPoints(a, b) => difference(at(a)?, at(b)?)[1].abs(),
        Relation::VerticalPoints(a, b) => difference(at(a)?, at(b)?)[0].abs(),
        Relation::Equal(a, b) => match (line(a), line(b)) {
            (Some(a), Some(b)) => (length(a.1) - length(b.1)).abs(),
            _ => (circle(a)?.1 - circle(b)?.1).abs(),
        },
        Relation::Parallel(a, b) => {
            let (a, b) = (line(a)?.1, line(b)?.1);
            departure(cross(a, b), a, b)?
        }
        Relation::Perpendicular(a, b) => {
            let (a, b) = (line(a)?.1, line(b)?.1);
            departure(a[0] * b[0] + a[1] * b[1], a, b)?
        }
        Relation::Collinear(a, b) => {
            let (a, (start, along)) = (line(a)?, line(b)?);
            let end = [start[0] + along[0], start[1] + along[1]];
            from_line(a, start)?.max(from_line(a, end)?)
        }
        Relation::Concentric(a, b) => distance(circle(a)?.0, circle(b)?.0),
        Relation::Tangent(a, b) => match (line(a), line(b)) {
            (Some(_), Some(_)) => return None,
            (Some(line), None) => tangent_line(line, circle(b)?)?,
            (None, Some(line)) => tangent_line(line, circle(a)?)?,
            (None, None) => {
                let ((center, radius), (other, other_radius)) = (circle(a)?, circle(b)?);
                let apart = distance(center, other);
                let outside = apart - (radius + other_radius);
                let inside = apart - (radius - other_radius).abs();
                outside.abs().min(inside.abs())
            }
        },
        Relation::Distance(a, b, axis, value) => {
            let step = difference(at(a)?, at(b)?);
            let measured = match axis {
                DistanceAxis::Horizontal => step[0],
                DistanceAxis::Vertical => step[1],
                _ => length(step),
            };
            (measured - value.get()).abs()
        }
        Relation::LineDistance(id, point, value) => {
            (from_line(line(id)?, at(point)?)? - value.get()).abs()
        }
        Relation::Radius(id, value) => (circle(id)?.1 - value.get()).abs(),
        Relation::Diameter(id, value) => (2.0 * circle(id)?.1 - value.get()).abs(),
        Relation::Angle {
            line: id,
            along_y,
            value,
            ..
        } => {
            let size = length(line(id)?.1);
            sectors(scope, *id, *along_y)?
                .into_iter()
                .map(|(_, turn)| swing(size, turn, value.get()))
                .fold(f64::INFINITY, f64::min)
        }
        Relation::Fixed(_) => 0.0,
        Relation::FixedPoint(point) => at(point).map(|_| 0.0)?,
        Relation::Offset(pairs, value) => {
            let mut worst = 0.0_f64;
            for pair in pairs {
                let (apart, departs) = offset_between(scope, *pair)?;
                worst = worst.max((apart - value.get()).abs() + departs);
            }
            worst
        }
    })
}

fn tangent_line(line: ([f64; 2], [f64; 2]), (center, radius): ([f64; 2], f64)) -> Option<f64> {
    Some((from_line(line, center)? - radius).abs())
}

/// The identities that the entities of one sketch have.
struct Names<'a> {
    profile: u32,
    pattern: bool,
    shared: &'a BTreeSet<u32>,
    /// The curves that the sketch states.
    curves: &'a BTreeMap<u32, &'a PlanarCurve>,
}

/// The value of a dimension, which `parameter` holds where the geometry
/// determines it.
fn dimension_value<T>(value: T, parameter: Option<ParameterId>) -> Dimension<T> {
    parameter.map_or(Dimension::Literal(value), Dimension::Parameter)
}

impl Names<'_> {
    fn curve(&self, member: u32) -> SketchEntityId {
        entity_id(
            self.profile,
            member,
            self.pattern || self.shared.contains(&member),
        )
    }

    /// A characteristic point has the key of its curve and its place.
    fn point(&self, point: PointOf) -> SketchEntityId {
        let Some(place) = point.place else {
            return self.curve(point.curve);
        };
        let place = match place {
            Place::Start => "start",
            Place::End => "end",
            Place::Center => "center",
        };
        let curve = if self.pattern || self.shared.contains(&point.curve) {
            IdentityKey::from(self.profile).dash(point.curve)
        } else {
            IdentityKey::from(point.curve)
        };
        SketchEntityId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_entity"),
            curve.dash(IdentityKey::encode_segment(place)),
        )
    }

    fn relation(
        &self,
        relation: Relation,
        parameter: Option<ParameterId>,
    ) -> SketchRelation<Planar> {
        let curve = |member| {
            if self.curves.contains_key(&member) {
                Operand::Entity(self.curve(member))
            } else {
                Operand::Model(Box::new(model_operand(member, None)))
            }
        };
        let point = |point: PointOf| {
            if self.curves.contains_key(&point.curve) {
                Operand::Entity(self.point(point))
            } else {
                Operand::Model(Box::new(model_operand(point.curve, Some(point.index))))
            }
        };
        match relation {
            Relation::Coincident(a, b) => SketchRelation::Coincident {
                a: point(a),
                b: point(b),
            },
            Relation::Midpoint(a, of) => SketchRelation::Midpoint {
                point: self.point(a),
                of: curve(of),
            },
            Relation::PointOn(a, on) => SketchRelation::Coincident {
                a: point(a),
                b: curve(on),
            },
            Relation::HorizontalLine(line) => SketchRelation::Horizontal {
                a: curve(line),
                b: None,
            },
            Relation::VerticalLine(line) => SketchRelation::Vertical {
                a: curve(line),
                b: None,
            },
            Relation::HorizontalPoints(a, b) => SketchRelation::Horizontal {
                a: point(a),
                b: Some(point(b)),
            },
            Relation::VerticalPoints(a, b) => SketchRelation::Vertical {
                a: point(a),
                b: Some(point(b)),
            },
            Relation::Equal(a, b) => SketchRelation::Equal {
                members: vec![curve(a), curve(b)],
            },
            Relation::Parallel(a, b) => SketchRelation::Parallel {
                a: curve(a),
                b: curve(b),
            },
            Relation::Perpendicular(a, b) => SketchRelation::Perpendicular {
                a: curve(a),
                b: curve(b),
            },
            Relation::Collinear(a, b) => SketchRelation::Collinear {
                a: curve(a),
                b: curve(b),
            },
            Relation::Concentric(a, b) => SketchRelation::Concentric {
                a: curve(a),
                b: curve(b),
            },
            Relation::Tangent(a, b) => SketchRelation::Tangent {
                a: curve(a),
                b: curve(b),
                contact: None,
            },
            Relation::Distance(a, b, axis, value) => SketchRelation::Distance {
                a: point(a),
                b: point(b),
                along: Some(axis),
                doubled: None,
                value: dimension_value(value, parameter),
            },
            Relation::LineDistance(line, a, value) => SketchRelation::Distance {
                a: curve(line),
                b: point(a),
                along: Some(DistanceAxis::Aligned),
                doubled: None,
                value: dimension_value(value, parameter),
            },
            Relation::Radius(of, value) => SketchRelation::Radial {
                of: self.curve(of),
                measure: RadialMeasure::Radius,
                value: dimension_value(value, parameter),
            },
            Relation::Diameter(of, value) => SketchRelation::Radial {
                of: self.curve(of),
                measure: RadialMeasure::Diameter,
                value: dimension_value(value, parameter),
            },
            Relation::Angle {
                line,
                along_y,
                sector,
                value,
            } => SketchRelation::Angle {
                between: AngleOperands::Between([
                    Operand::Frame(if along_y {
                        PrincipalEntity::YAxis
                    } else {
                        PrincipalEntity::XAxis
                    }),
                    curve(line),
                ]),
                sector,
                value: dimension_value(value, parameter),
            },
            Relation::Fixed(of) => SketchRelation::Fixed { of: curve(of) },
            Relation::FixedPoint(of) => SketchRelation::Fixed { of: point(of) },
            Relation::Offset(pairs, distance) => SketchRelation::Offset(SketchOffset {
                pairs: pairs
                    .into_iter()
                    .map(|pair| pair.map(|member| self.curve(member)))
                    .collect(),
                distance: Dimension::Literal(distance),
            }),
        }
    }
}

/// What the relations of the stated sketches add to the design.
pub(super) struct Projected {
    pub(super) points: Vec<SketchEntity<Planar>>,
    pub(super) constraints: Vec<SketchConstraint<Planar>>,
    /// The parameters of the driven dimensions.
    pub(super) parameters: Vec<DesignParameter>,
    /// The constraints with an operand of the model.
    pub(super) with_model: usize,
}

/// The curves of each stated sketch by profile object and member identifier.
pub(super) fn by_profile(curves: &[ListedCurve]) -> BTreeMap<u32, BTreeMap<u32, &PlanarCurve>> {
    let mut found: BTreeMap<u32, BTreeMap<u32, &PlanarCurve>> = BTreeMap::new();
    for listed in curves {
        found
            .entry(listed.profile)
            .or_default()
            .insert(listed.member, &listed.curve);
    }
    found
}

/// The point entities that `relations` name and the constraints they state.
/// `by_profile` are the curves of the stated sketches, `shared` the curve
/// objects that several of them list, and `owners` the features of the
/// sketches by profile object.
pub(super) fn project(
    ctx: &DecodeContext<'_>,
    definition: &ProductDefinitionId,
    by_profile: &BTreeMap<u32, BTreeMap<u32, &PlanarCurve>>,
    shared: &BTreeSet<u32>,
    owners: &BTreeMap<u32, FeatureId>,
    relations: Vec<ListedRelation>,
) -> Result<Projected, CodecError> {
    let unstated = || CodecError::malformed("a sketch relation names no stated sketch");
    let mut seen = BTreeSet::new();
    let repeated: BTreeSet<u32> = relations
        .iter()
        .filter(|listed| !seen.insert(listed.member))
        .map(|listed| listed.member)
        .collect();
    let namespace = cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_constraint");
    let mut stated = BTreeSet::new();
    let mut points = Vec::new();
    let mut constraints = Vec::new();
    let mut parameters = Vec::new();
    let mut with_model = 0_usize;
    for listed in relations {
        let curves = by_profile.get(&listed.profile).ok_or_else(unstated)?;
        let names = Names {
            profile: listed.profile,
            pattern: listed.pattern,
            shared,
            curves,
        };
        for point in listed.relation.points() {
            let (Some(place), Some(curve)) = (point.place, curves.get(&point.curve)) else {
                continue;
            };
            if !stated.insert((listed.profile, point)) {
                continue;
            }
            let at = place_on(curve, point.place)
                .and_then(|[u, v]| FinitePoint2::new(Point2 { u, v }))
                .ok_or_else(|| CodecError::malformed("a sketch relation names no stated point"))?;
            ctx.charge_entities(1, "project Solid Edge sketch point")?;
            points.push(free_entity(
                names.point(point),
                listed.profile,
                PlanarCurve::Point(at),
                vec![EntityRole {
                    of: names.curve(point.curve),
                    role: match place {
                        Place::Start => DefiningRole::Start,
                        Place::End => DefiningRole::End,
                        Place::Center => DefiningRole::Center,
                    },
                }],
            ));
        }
        let key = if listed.pattern || repeated.contains(&listed.member) {
            IdentityKey::from(listed.profile).dash(listed.member)
        } else {
            IdentityKey::from(listed.member)
        };
        let parameter = match listed.relation.measured().filter(|_| listed.driven) {
            Some((quantity, value)) => {
                ctx.charge_entities(1, "project Solid Edge driven dimension")?;
                let id = ParameterId::compose(
                    &cadmpeg_ir::identity_namespace!("solidedge", "model", "parameter"),
                    key.clone(),
                );
                parameters.push(DesignParameter {
                    id: id.clone(),
                    scope: definition.clone(),
                    owner: Some(ParameterOwner::Feature(
                        owners.get(&listed.profile).ok_or_else(unstated)?.clone(),
                    )),
                    position: None,
                    name: None,
                    kind: Some(ValueKind::Quantity(quantity)),
                    unit: None,
                    definition: ParameterDefinition::Driven,
                    value: FiniteReal::new(value).map(ParameterValue::Number),
                    display: None,
                    tolerance: None,
                    decimals: None,
                    comment: None,
                    native_options: BTreeMap::new(),
                    source_settings: BTreeMap::new(),
                    native_ref: None,
                });
                Some(id)
            }
            None => None,
        };
        with_model += usize::from(
            listed
                .relation
                .operands()
                .iter()
                .any(|id| !curves.contains_key(id)),
        );
        constraints.push(SketchConstraint {
            id: SketchConstraintId::compose(&namespace, key),
            sketch: sketch_id(listed.profile),
            relation: names.relation(listed.relation, parameter),
            name: None,
            active: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
            native_ref: None,
        });
    }
    constraints.sort_by(|a, b| a.id.cmp(&b.id));
    parameters.sort_by(|a, b| a.id.cmp(&b.id));
    Ok(Projected {
        points,
        constraints,
        parameters,
        with_model,
    })
}

#[cfg(test)]
mod tests;
