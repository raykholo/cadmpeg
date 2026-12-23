// SPDX-License-Identifier: Apache-2.0
//! The relations and dimensions of a profile (`docs/formats/solidedge.md`
//! §5.5, §5.6).
//!
//! A relation is stated only where each of its operands is a stated curve of
//! the profile and the stored curves meet it.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::{SketchConstraintId, SketchEntityId};
use cadmpeg_ir::design::ops::sketch::{
    DefiningRole, DistanceAxis, EntityRole, Operand, Planar, PlanarCurve, RadialMeasure,
    SketchConstraint, SketchEntity, SketchRelation,
};
use cadmpeg_ir::ids::IdentityKey;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::units::FinitePoint2;

use super::current_members::curve_ends;
use super::{clockwise_member, entity_id, free_entity, sketch_id, ListedCurve, MM_PER_M};
use crate::layout::{
    sketch_dimension, sketch_dimension_end, sketch_dimension_operand,
    sketch_dimension_operand_older_289, sketch_dimension_operand_older_325,
    sketch_dimension_operands_112, sketch_dimension_operands_120, sketch_dimension_operands_124,
    sketch_dimension_operands_88, sketch_dimension_operands_92, sketch_point_alignment,
    sketch_relation,
};
use crate::psm::{Cluster, TypeTable};

/// A stored curve meets a relation within this distance, in millimetres.
const EPS_RELATION_MM: f64 = 1e-6;

/// The dimension class.
const DIMENSION_CLASS: &str = "CLSID_JDim";

/// Dimension kinds (§5.6).
const LINEAR: u8 = 1;
const RADIUS: u8 = 2;
const DIAMETER: u8 = 4;
/// Bit of the direction byte that selects the local y axis.
const ALONG_Y: u8 = 0x04;
/// Bit of the measure byte that selects a distance along a local axis.
const ALONG_AXIS: u8 = 0x01;

/// The operand lists of a dimension: the offset of the operand count and the
/// bytes of one operand.
const OPERAND_LISTS: [(usize, usize); 5] = [
    (
        sketch_dimension_operands_124::COUNT,
        sketch_dimension_operand::LEN,
    ),
    (
        sketch_dimension_operands_120::COUNT,
        sketch_dimension_operand::LEN,
    ),
    (
        sketch_dimension_operands_112::COUNT,
        sketch_dimension_operand::LEN,
    ),
    (
        sketch_dimension_operands_92::COUNT,
        sketch_dimension_operand_older_325::LEN,
    ),
    (
        sketch_dimension_operands_88::COUNT,
        sketch_dimension_operand_older_289::LEN,
    ),
];
/// Bytes of one word.
const WORD: usize = 4;

/// The stated curves of a profile by member identifier.
type Curves<'a> = BTreeMap<u32, &'a PlanarCurve>;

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
}

/// What a stored point index names on its curve (§5.5).
enum Index {
    Point(PointOf),
    /// The middle of a line.
    Middle(u32),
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
}

impl Relation {
    pub(super) fn is_dimension(&self) -> bool {
        matches!(
            self,
            Self::Distance(..) | Self::LineDistance(..) | Self::Radius(..)
        )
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
            | Self::LineDistance(_, point, _) => {
                vec![*point]
            }
            _ => Vec::new(),
        }
    }
}

/// The result of reading a profile member that is no curve.
pub(crate) enum Reading {
    Agrees(Relation),
    /// The stored curves do not meet the relation.
    Disagrees,
    Unread,
}

/// A relation that a stated sketch lists.
pub(crate) struct ListedRelation {
    /// The profile object of the sketch.
    pub(super) profile: u32,
    /// The member identifier of the relation.
    pub(super) member: u32,
    /// Whether the profile is a pattern profile (§5.4).
    pub(super) pattern: bool,
    pub(super) relation: Relation,
}

/// Read member `id` of a profile whose stated curves are `curves`.
pub(super) fn read(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    curves: &Curves<'_>,
    id: u32,
) -> Reading {
    let Some(object) = cluster.object(id) else {
        return Reading::Unread;
    };
    let Some(class) = types.class_name(object.form, object.flags) else {
        return Reading::Unread;
    };
    let member = Member {
        cluster,
        types,
        curves,
        bytes: object.bytes,
    };
    let found = if class == DIMENSION_CLASS {
        member.dimension()
    } else {
        member.relation(class)
    };
    let Some(relation) = found else {
        return Reading::Unread;
    };
    match residual(curves, &relation) {
        Some(residual) if residual <= EPS_RELATION_MM => Reading::Agrees(relation),
        Some(_) => Reading::Disagrees,
        None => Reading::Unread,
    }
}

/// The bytes of a relation or dimension object beside the curves it can name.
struct Member<'a> {
    cluster: &'a Cluster<'a>,
    types: &'a TypeTable,
    curves: &'a Curves<'a>,
    bytes: &'a [u8],
}

impl Member<'_> {
    /// The identifier at `at`, where it names a stated curve.
    fn curve(&self, at: usize) -> Option<u32> {
        View::u32_le_at(self.bytes, at).filter(|id| self.curves.contains_key(id))
    }

    /// The point that the index at `index_at` names on the curve at `at`.
    fn index(&self, at: usize, index_at: usize) -> Option<Index> {
        let curve = self.curve(at)?;
        let place = match (
            self.curves.get(&curve)?,
            View::u32_le_at(self.bytes, index_at)?,
        ) {
            (PlanarCurve::Point(_), 0) => None,
            (PlanarCurve::Line { .. }, 2) => return Some(Index::Middle(curve)),
            (PlanarCurve::Line { .. } | PlanarCurve::Nurbs(_), 0) => Some(Place::Start),
            (PlanarCurve::Line { .. } | PlanarCurve::Nurbs(_), 1) => Some(Place::End),
            (PlanarCurve::Circle { .. } | PlanarCurve::Arc { .. }, 0) => Some(Place::Center),
            // A clockwise arc states its two ends in exchanged order.
            (PlanarCurve::Arc { .. }, stored @ (1 | 2)) => {
                if (stored == 1) == clockwise_member(self.cluster, self.types, curve) {
                    Some(Place::End)
                } else {
                    Some(Place::Start)
                }
            }
            _ => return None,
        };
        Some(Index::Point(PointOf { curve, place }))
    }

    fn point(&self, at: usize, index_at: usize) -> Option<PointOf> {
        match self.index(at, index_at)? {
            Index::Point(point) => Some(point),
            Index::Middle(_) => None,
        }
    }

    /// The relation of class `class` (§5.5).
    fn relation(&self, class: &str) -> Option<Relation> {
        let first = || self.curve(sketch_relation::FIRST);
        let pair = || Some((first()?, self.curve(sketch_relation::SECOND)?));
        let aligned = || {
            let a = self.point(
                sketch_point_alignment::FIRST,
                sketch_point_alignment::FIRST_INDEX,
            )?;
            let b = self.point(
                sketch_point_alignment::SECOND,
                sketch_point_alignment::SECOND_INDEX,
            )?;
            Some((a, b))
        };
        let points = || {
            let a = self.index(sketch_relation::FIRST, sketch_relation::FIRST_INDEX)?;
            let b = self.index(sketch_relation::SECOND, sketch_relation::SECOND_INDEX)?;
            Some((a, b))
        };
        let older_aligned = || match points()? {
            (Index::Point(a), Index::Point(b)) => Some((a, b)),
            _ => None,
        };
        Some(match class {
            "CLSID_JKeyPoint2d" | "KeyPoint Constraint" => match points()? {
                (Index::Point(a), Index::Point(b)) => Relation::Coincident(a, b),
                (Index::Point(point), Index::Middle(of))
                | (Index::Middle(of), Index::Point(point)) => Relation::Midpoint(point, of),
                (Index::Middle(_), Index::Middle(_)) => return None,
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
            _ => return None,
        })
    }

    /// The one operand list whose count is `1` or `2` and whose operands are
    /// stated curves: the offset of each operand, its size, and the offset
    /// after the list.
    fn operands(&self) -> Option<(Vec<usize>, usize, usize)> {
        let mut found = None;
        for (count_at, size) in OPERAND_LISTS {
            let first = count_at + WORD;
            let operands: Vec<usize> = match View::u32_le_at(self.bytes, count_at) {
                Some(1) => vec![first],
                Some(2) => vec![first, first + size],
                _ => continue,
            };
            if !operands.iter().all(|at| self.curve(*at).is_some()) {
                continue;
            }
            let end = first + size * operands.len();
            if found.replace((operands, size, end)).is_some() {
                return None;
            }
        }
        found
    }

    /// The dimension (§5.6).
    fn dimension(&self) -> Option<Relation> {
        let kind = *self.bytes.get(sketch_dimension::KIND)?;
        let (operands, size, end) = self.operands()?;
        let value = View::f64_le_at(self.bytes, end + sketch_dimension_end::VALUE)?;
        let value = Length::new(value * MM_PER_M)?;
        let reference = View::u32_le_at(self.bytes, end + sketch_dimension_end::REFERENCE_LINE)?;
        let (a, b) = match (kind, operands.as_slice()) {
            (RADIUS | DIAMETER, [at]) => {
                let curve = self.curve(*at)?;
                return Some(Relation::Radius(curve, value));
            }
            (LINEAR, [at]) => {
                let curve = self.curve(*at)?;
                if !matches!(self.curves.get(&curve)?, PlanarCurve::Line { .. }) {
                    return None;
                }
                let end_of = |place| PointOf {
                    curve,
                    place: Some(place),
                };
                (end_of(Place::Start), end_of(Place::End))
            }
            (LINEAR, [first, second]) if size == sketch_dimension_operand::LEN => {
                let point = |at: usize| {
                    self.point(
                        at + sketch_dimension_operand::OBJECT,
                        at + sketch_dimension_operand::POINT_INDEX,
                    )
                };
                (point(*first)?, point(*second)?)
            }
            _ => return None,
        };
        if operands.len() == 2 && reference != 0 {
            // The distance from the reference line, which passes through the
            // point of the other operand.
            let other = if reference == a.curve {
                b
            } else if reference == b.curve {
                a
            } else {
                return None;
            };
            return Some(Relation::LineDistance(reference, other, value));
        }
        let axis = if self.bytes.get(sketch_dimension::MEASURE)? & ALONG_AXIS == 0 {
            DistanceAxis::Aligned
        } else if self.bytes.get(sketch_dimension::DIRECTION)? & ALONG_Y == 0 {
            DistanceAxis::Horizontal
        } else {
            DistanceAxis::Vertical
        };
        let [dx, dy] = difference(position(self.curves, a)?, position(self.curves, b)?);
        let exchanged = match axis {
            DistanceAxis::Horizontal => dx < 0.0,
            DistanceAxis::Vertical => dy < 0.0,
            _ => false,
        };
        let (a, b) = if exchanged { (b, a) } else { (a, b) };
        Some(Relation::Distance(a, b, axis, value))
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
fn position(curves: &Curves<'_>, point: PointOf) -> Option<[f64; 2]> {
    let curve = curves.get(&point.curve)?;
    let coordinates = |at: &FinitePoint2| {
        let at = at.get();
        [at.u, at.v]
    };
    match (curve, point.place) {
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
fn segment(curves: &Curves<'_>, id: u32) -> Option<([f64; 2], [f64; 2])> {
    let PlanarCurve::Line { start, end } = curves.get(&id)? else {
        return None;
    };
    let (start, end) = (start.get(), end.get());
    Some(([start.u, start.v], [end.u - start.u, end.v - start.v]))
}

/// The centre and the radius of a circle or an arc.
fn round(curves: &Curves<'_>, id: u32) -> Option<([f64; 2], f64)> {
    match curves.get(&id)? {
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
fn residual(curves: &Curves<'_>, relation: &Relation) -> Option<f64> {
    let at = |point: &PointOf| position(curves, *point);
    let line = |id: &u32| segment(curves, *id);
    let circle = |id: &u32| round(curves, *id);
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

    fn relation(&self, relation: Relation) -> SketchRelation<Planar> {
        let curve = |member| Operand::Entity(self.curve(member));
        let point = |point| Operand::Entity(self.point(point));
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
                value: Dimension::Literal(value),
            },
            Relation::LineDistance(line, a, value) => SketchRelation::Distance {
                a: curve(line),
                b: point(a),
                along: Some(DistanceAxis::Aligned),
                doubled: None,
                value: Dimension::Literal(value),
            },
            Relation::Radius(of, value) => SketchRelation::Radial {
                of: self.curve(of),
                measure: RadialMeasure::Radius,
                value: Dimension::Literal(value),
            },
        }
    }
}

/// The point entities and the constraints of the stated sketches.
type Projected = (Vec<SketchEntity<Planar>>, Vec<SketchConstraint<Planar>>);

/// The point entities that `relations` name and the constraints they state.
/// `curves` are the curves of all stated sketches, and `shared` the curve
/// objects that several of them list.
pub(super) fn project(
    ctx: &DecodeContext<'_>,
    curves: &[ListedCurve],
    shared: &BTreeSet<u32>,
    relations: Vec<ListedRelation>,
) -> Result<Projected, CodecError> {
    let mut by_profile: BTreeMap<u32, Curves<'_>> = BTreeMap::new();
    for listed in curves {
        by_profile
            .entry(listed.profile)
            .or_default()
            .insert(listed.member, &listed.curve);
    }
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
    for listed in relations {
        let names = Names {
            profile: listed.profile,
            pattern: listed.pattern,
            shared,
        };
        for point in listed.relation.points() {
            let Some(place) = point.place else {
                continue;
            };
            if !stated.insert((listed.profile, point)) {
                continue;
            }
            let at = by_profile
                .get(&listed.profile)
                .and_then(|curves| position(curves, point))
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
        constraints.push(SketchConstraint {
            id: SketchConstraintId::compose(&namespace, key),
            sketch: sketch_id(listed.profile),
            relation: names.relation(listed.relation),
            name: None,
            active: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
            native_ref: None,
        });
    }
    constraints.sort_by(|a, b| a.id.cmp(&b.id));
    Ok((points, constraints))
}

#[cfg(test)]
mod tests;
