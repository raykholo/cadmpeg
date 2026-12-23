// SPDX-License-Identifier: Apache-2.0
//! The constraints that the offset tool stores (§6.1, Offset).
//!
//! An `OFFSET` record names two offset curves and the curve that each one starts
//! from. The first offset curve, `localOffset`, carries the `DISTANCE`
//! dimension of the group. A pair is stated only where the solved curves lie at
//! that distance, on the side that the record stores.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::ids::{ParameterId, SketchEntityId};
use serde_json::Value;

use super::super::features::{parameter, value};
use super::super::parameter::{self as quantities, Parameter};
use super::super::Mapping;
use super::{record, Locus, LocusKind, Relation, SolvedEntity, SolvedGeometry, SolvedRelation};

/// How far the solved curves can lie from the stated offset, in millimetres.
const OFFSET_TOLERANCE_MM: f64 = 1e-6;

pub(super) fn is_offset(constraint: &Value) -> bool {
    constraint.get("constraintType").and_then(Value::as_str) == Some("OFFSET")
}

/// The sketch that the offset records of one feature read.
pub(super) struct Offsets<'a> {
    pub(super) native: &'a str,
    pub(super) constraints: &'a [Value],
    pub(super) loci: &'a BTreeMap<String, Locus>,
    pub(super) entities: &'a [SolvedEntity],
    /// The arcs that Onshape runs clockwise. Their stored sides are reversed
    /// against the counterclockwise curve of the sketch.
    pub(super) clockwise: &'a BTreeSet<SketchEntityId>,
    /// The dimensions that the sketch reads.
    pub(super) parameters: &'a [Parameter],
}

impl Offsets<'_> {
    /// The relation of the `OFFSET` record `constraint`: the pair of its second
    /// offset curve. The pair of its first one is the group's dimension.
    pub(super) fn relation(&self, constraint: &Value) -> Mapping<Relation> {
        let (Some(first), Some(result)) = (
            value(constraint, "localOffset"),
            value(constraint, "localSecondOffset"),
        ) else {
            return Err("an offset record of one curve is not read".into());
        };
        let Some(source) = value(constraint, "localSecond") else {
            return Err(if parameter(constraint, "externalSecond").is_ok() {
                "the curve that the offset starts from lies outside the sketch, and a sketch offset pairs two curves of the sketch".into()
            } else {
                "the offset record names no curve that the offset starts from".into()
            });
        };
        let mut dimensions = self
            .constraints
            .iter()
            .filter(|row| group_dimension(row) && value(row, "localSecond") == Some(first));
        let (Some(dimension), None) = (dimensions.next(), dimensions.next()) else {
            return Err("the offset group does not have one distance dimension".into());
        };
        let (distance, stated) = self.distance(dimension)?;
        let side = value(constraint, "halfSpace2")
            .ok_or("the offset record stores no side for its offset curve")?;
        self.pair((source, result), Some(side), (distance, stated))
    }

    /// The offset that the group dimension `constraint` states, where an
    /// `OFFSET` record names its two curves as a curve and its offset.
    pub(super) fn dimension(&self, constraint: &Value) -> Option<Relation> {
        if !group_dimension(constraint) {
            return None;
        }
        let source = value(constraint, "localFirst")?;
        let result = value(constraint, "localSecond")?;
        let named = self.constraints.iter().any(|row| {
            is_offset(row)
                && value(row, "localMaster") == Some(source)
                && value(row, "localOffset") == Some(result)
        });
        let minimum = parameter(constraint, "direction").is_err()
            || value(constraint, "direction") == Some("MINIMUM");
        if !named || !minimum {
            return None;
        }
        self.pair(
            (source, result),
            value(constraint, "halfSpace0"),
            self.distance(constraint).ok()?,
        )
        .ok()
    }

    /// The parameter of the dimension `constraint`, with its value.
    fn distance(&self, constraint: &Value) -> Mapping<(ParameterId, f64)> {
        let entity = constraint
            .get("entityId")
            .and_then(Value::as_str)
            .ok_or("the offset dimension has no id")?;
        let id = quantities::mint(&format!("{}/{entity}", self.native))
            .map_err(|_| "the sketch dimension id is not an id")?;
        let stated = self
            .parameters
            .iter()
            .find(|parameter| parameter.id == id)
            .and_then(|parameter| parameter.value)
            .filter(|value| *value > OFFSET_TOLERANCE_MM)
            .ok_or("the value of the offset dimension is not read as a positive length")?;
        Ok((id, stated))
    }

    /// The curve of the stored name `key`.
    fn curve(&self, key: &str) -> Mapping<&SolvedEntity> {
        self.loci
            .get(key)
            .filter(|locus| locus.kind == LocusKind::Entity)
            .and_then(|locus| {
                self.entities
                    .iter()
                    .find(|entity| entity.id == locus.entity)
            })
            .ok_or_else(|| format!("offset operand {key} has no local geometry"))
    }

    /// The offset of `source` to `result` at the dimension `distance`, whose
    /// value is `stated`.
    fn pair(
        &self,
        (source, result): (&str, &str),
        side: Option<&str>,
        (distance, stated): (ParameterId, f64),
    ) -> Mapping<Relation> {
        let (source, result) = (self.curve(source)?, self.curve(result)?);
        let measured = left_offset(&source.geometry, &result.geometry)?;
        if (measured.abs() - stated).abs() > OFFSET_TOLERANCE_MM {
            return Err(format!(
                "the solved sketch measures an offset of {}, not the stated {stated}",
                measured.abs()
            ));
        }
        if let Some(side) = side {
            let left = match side {
                "LEFT" => true,
                "RIGHT" => false,
                _ => return Err(format!("the offset side {side} is not read")),
            };
            if (measured > 0.0) != (left != self.clockwise.contains(&source.id)) {
                return Err("the solved offset curve is not on the stored side".into());
            }
        }
        Ok(Relation::Offset {
            source: source.id.clone(),
            result: result.id.clone(),
            value: distance,
            negated: measured < 0.0,
        })
    }

    /// States each group dimension of `relations` as the offset of its pair.
    pub(super) fn state_dimensions(&self, relations: &mut [SolvedRelation]) {
        for constraint in self.constraints {
            let Some(offset) = self.dimension(constraint) else {
                continue;
            };
            let Some(id) = constraint
                .get("entityId")
                .and_then(Value::as_str)
                .and_then(|entity| record::mint_constraint(self.native, entity).ok())
            else {
                continue;
            };
            if let Some(stated) = relations.iter_mut().find(|row| {
                row.id == id
                    && matches!(
                        row.relation,
                        Relation::Distance { .. } | Relation::UnsupportedDistance
                    )
            }) {
                stated.relation = offset;
            }
        }
    }
}

/// Whether `constraint` is the distance dimension of an offset group.
fn group_dimension(constraint: &Value) -> bool {
    constraint.get("constraintType").and_then(Value::as_str) == Some("DISTANCE")
        && value(constraint, "sketchToolType") == Some("OFFSET")
}

/// The distance of `result` from `source` along the left normal of `source`,
/// for parallel lines and concentric arcs or circles.
fn left_offset(source: &SolvedGeometry, result: &SolvedGeometry) -> Mapping<f64> {
    use SolvedGeometry::{Arc, Circle, Line};
    match (source, result) {
        (
            Line { start, end },
            Line {
                start: first,
                end: last,
            },
        ) => {
            let (du, dv) = (end.u - start.u, end.v - start.v);
            let length = du.hypot(dv);
            if length <= OFFSET_TOLERANCE_MM {
                return Err("the offset source line has no direction".into());
            }
            let across = |u: f64, v: f64| (du * (v - start.v) - dv * (u - start.u)) / length;
            let (a, b) = (across(first.u, first.v), across(last.u, last.v));
            if (a - b).abs() > OFFSET_TOLERANCE_MM {
                return Err("the offset line is not parallel to its source".into());
            }
            Ok(a)
        }
        (
            Circle { center, radius } | Arc { center, radius, .. },
            Circle {
                center: other,
                radius: size,
            }
            | Arc {
                center: other,
                radius: size,
                ..
            },
        ) => {
            if (center.u - other.u).hypot(center.v - other.v) > OFFSET_TOLERANCE_MM {
                return Err("the offset arc is not concentric with its source".into());
            }
            // The curve runs counterclockwise, so its left is inward.
            Ok(radius - size)
        }
        _ => Err(format!(
            "an offset from a {} to a {} is not read",
            source.kind(),
            result.kind()
        )),
    }
}
