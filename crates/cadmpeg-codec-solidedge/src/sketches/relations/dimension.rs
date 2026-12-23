// SPDX-License-Identifier: Apache-2.0
//! The dimensions of a profile (`docs/formats/solidedge.md` §5.6).

use std::f64::consts::TAU;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::ops::sketch::{DistanceAxis, PlanarCurve};
use cadmpeg_ir::scalar::{Angle, Length};

use super::operands::{Index, Unread};
use super::{angle_sector, difference, distance, position, Member, Place, PointOf, Relation};
use super::{EPS_RELATION_MM, WORD};
use crate::layout::{
    sketch_dimension, sketch_dimension_end, sketch_dimension_operand,
    sketch_dimension_operand_older_289, sketch_dimension_operand_older_325,
    sketch_dimension_operands_112, sketch_dimension_operands_120, sketch_dimension_operands_124,
    sketch_dimension_operands_140, sketch_dimension_operands_144, sketch_dimension_operands_88,
    sketch_dimension_operands_92,
};
use crate::sketches::MM_PER_M;

/// Dimension kinds.
const LINEAR: u8 = 1;
const RADIUS: u8 = 2;
const ANGULAR: u8 = 3;
const DIAMETER_BY_RADIUS: u8 = 4;
const DIAMETER: u8 = 5;
/// Bit of the direction byte that selects the local y axis.
const ALONG_Y: u8 = 0x04;
/// Bit of the measure byte that selects a distance along a local axis.
const ALONG_AXIS: u8 = 0x01;
/// Bit of the state byte that is set on a driving dimension.
const DRIVING: u8 = 0x01;

/// The operand lists of a dimension: the offset of the operand count and the
/// bytes of one operand.
const OPERAND_LISTS: [(usize, usize); 7] = [
    (
        sketch_dimension_operands_144::COUNT,
        sketch_dimension_operand::LEN,
    ),
    (
        sketch_dimension_operands_140::COUNT,
        sketch_dimension_operand::LEN,
    ),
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

/// Whether the geometry determines the value of a dimension object.
pub(super) fn is_driven(bytes: &[u8]) -> bool {
    bytes
        .get(sketch_dimension::STATE)
        .is_some_and(|state| state & DRIVING == 0)
}

impl Member<'_> {
    /// The one operand list whose count is `1` or `2` and whose operands name
    /// curves or model geometry: the offset of each operand, its size, and the
    /// offset after the list.
    fn operands(&self) -> Option<(Vec<usize>, usize, usize)> {
        let mut found = None;
        for (count_at, size) in OPERAND_LISTS {
            let first = count_at + WORD;
            let operands: Vec<usize> = match View::u32_le_at(self.bytes, count_at) {
                Some(1) => vec![first],
                Some(2) => vec![first, first + size],
                _ => continue,
            };
            let named = operands.iter().all(|at| {
                View::u32_le_at(self.bytes, *at).is_some_and(|id| self.scope.names_operand(id))
            });
            if !named {
                continue;
            }
            let end = first + size * operands.len();
            if found.replace((operands, size, end)).is_some() {
                return None;
            }
        }
        found
    }

    pub(super) fn dimension(&self) -> Result<Relation, Unread> {
        let kind = *self
            .bytes
            .get(sketch_dimension::KIND)
            .ok_or(Unread::Other)?;
        let (operands, size, end) = self.operands().ok_or(Unread::Other)?;
        let value =
            View::f64_le_at(self.bytes, end + sketch_dimension_end::VALUE).ok_or(Unread::Other)?;
        let reference = View::u32_le_at(self.bytes, end + sketch_dimension_end::REFERENCE_LINE)
            .ok_or(Unread::Other)?;
        let length = Length::new(value * MM_PER_M).ok_or(Unread::Other)?;
        match (kind, operands.as_slice()) {
            (RADIUS | DIAMETER_BY_RADIUS | DIAMETER, [at]) => {
                let curve = self.curve(*at)?;
                if matches!(
                    self.scope.curve(curve).as_deref(),
                    Some(PlanarCurve::Point(_))
                ) {
                    return Err(Unread::HoleSize);
                }
                Ok(if kind == DIAMETER {
                    Relation::Diameter(curve, length)
                } else {
                    Relation::Radius(curve, length)
                })
            }
            (ANGULAR, [at]) if reference == 0 => self.angle(*at, value),
            (LINEAR, [at]) => {
                let curve = self.curve(*at)?;
                if !matches!(
                    self.scope.curve(curve).as_deref(),
                    Some(PlanarCurve::Line { .. })
                ) {
                    return Err(Unread::Other);
                }
                let end_of = |place, index| PointOf {
                    curve,
                    place: Some(place),
                    index,
                };
                self.between(end_of(Place::Start, 0), end_of(Place::End, 1), length)
            }
            (LINEAR, [first, second]) if size == sketch_dimension_operand::LEN => {
                let point = |at: usize| match self.index(
                    at + sketch_dimension_operand::OBJECT,
                    at + sketch_dimension_operand::POINT_INDEX,
                )? {
                    Index::Point(point) => Ok(point),
                    Index::Middle(_) => Err(Unread::Other),
                };
                let (a, b) = (point(*first)?, point(*second)?);
                if reference == 0 {
                    return self.between(a, b, length);
                }
                // The distance from the reference line, which passes through
                // the point of the other operand.
                let reference = self.scope.resolve(reference)?;
                let other = if reference == a.curve {
                    b
                } else if reference == b.curve {
                    a
                } else {
                    return Err(Unread::Other);
                };
                Ok(Relation::LineDistance(reference, other, length))
            }
            _ => Err(Unread::Other),
        }
    }

    /// The angle from a local axis to the line at `at`.
    fn angle(&self, at: usize, value: f64) -> Result<Relation, Unread> {
        let line = self.curve(at)?;
        if !(0.0..TAU).contains(&value) {
            return Err(Unread::Other);
        }
        let along_y = self.flag(sketch_dimension::DIRECTION, ALONG_Y)?;
        Ok(Relation::Angle {
            line,
            along_y,
            sector: angle_sector(&self.scope, line, along_y, value),
            value: Angle::new(value).ok_or(Unread::Other)?,
        })
    }

    /// The distance between two points along the axis that the flags select.
    fn between(&self, a: PointOf, b: PointOf, value: Length) -> Result<Relation, Unread> {
        let axis = if !self.flag(sketch_dimension::MEASURE, ALONG_AXIS)? {
            DistanceAxis::Aligned
        } else if self.flag(sketch_dimension::DIRECTION, ALONG_Y)? {
            DistanceAxis::Vertical
        } else {
            DistanceAxis::Horizontal
        };
        let at = |point| position(&self.scope, point).ok_or(Unread::Other);
        let (from, to) = (at(a)?, at(b)?);
        // The gap between two concentric curves names their centres.
        let centers = a.place == Some(Place::Center) && b.place == Some(Place::Center);
        if centers && distance(from, to) <= EPS_RELATION_MM && value.get() > EPS_RELATION_MM {
            return Err(Unread::Other);
        }
        let [dx, dy] = difference(from, to);
        let exchanged = match axis {
            DistanceAxis::Horizontal => dx < 0.0,
            DistanceAxis::Vertical => dy < 0.0,
            _ => false,
        };
        let (a, b) = if exchanged { (b, a) } else { (a, b) };
        Ok(Relation::Distance(a, b, axis, value))
    }

    fn flag(&self, at: usize, bit: u8) -> Result<bool, Unread> {
        self.bytes
            .get(at)
            .map(|flags| flags & bit != 0)
            .ok_or(Unread::Other)
    }
}
