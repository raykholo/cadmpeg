// SPDX-License-Identifier: Apache-2.0
//! The `CIRCULAR_PATTERN` and `LINEAR_PATTERN` constraints of a sketch (§4).
//!
//! A row `localInstance<r>,<i>` names element `r` of instance `i`, and a
//! linear pattern adds the index along its second direction. Instance zero is
//! the seed. A pattern is stated only where every curve of every instance is
//! the image of its seed curve in the solved sketch.

use std::collections::{BTreeMap, BTreeSet};
use std::f64::consts::TAU;

use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::math::portable::Portable;
use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::super::features::{enabled, parameter};
use super::super::{rows, text, Mapping};
use super::{
    locus_position, Locus, LocusKind, PatternLayout, Relation, SolvedEntity, SolvedGeometry,
};

/// How far a copy can lie from the image of its seed, in millimetres.
const COPY_TOLERANCE_MM: f64 = 1e-6;

/// The constraint kinds that state a quantity.
const DIMENSIONS: [&str; 7] = [
    "LENGTH",
    "DISTANCE",
    "CENTERLINE_DIMENSION",
    "RADIUS",
    "DIAMETER",
    "ANGLE",
    "OFFSET",
];

/// The sketch a pattern constraint is read against.
pub(super) struct Stored<'a> {
    pub(super) loci: &'a BTreeMap<String, Locus>,
    pub(super) entities: &'a [SolvedEntity],
    pub(super) constraints: &'a [Value],
}

/// The curves of a pattern: `curves[r][i]` is curve `r` of instance `i`.
struct Copies<'a> {
    curves: Vec<Vec<&'a SolvedEntity>>,
    count: u32,
}

impl Copies<'_> {
    /// Whether instance `i` of every curve is the image of its seed under
    /// `image(point, i)`.
    fn follow(&self, image: impl Fn(Point2, u32) -> Point2) -> Mapping<bool> {
        for curve in &self.curves {
            let Some((seed, copies)) = curve.split_first() else {
                return Ok(false);
            };
            for (copy, instance) in copies.iter().zip(1..) {
                if !is_image(&seed.geometry, &copy.geometry, |point| {
                    image(point, instance)
                })? {
                    return Ok(false);
                }
            }
        }
        Ok(true)
    }

    /// The seeds, and the entities of every other instance at the index
    /// `index` gives it.
    fn stated(
        &self,
        index: impl Fn(u32) -> u32,
    ) -> (Vec<SketchEntityId>, Vec<(u32, Vec<SketchEntityId>)>) {
        let instance = |i: usize| {
            self.curves
                .iter()
                .filter_map(|curve| curve.get(i).map(|entity| entity.id.clone()))
                .collect::<Vec<_>>()
        };
        let mut instances = (1..self.count)
            .zip(1..)
            .map(|(copy, i)| (index(copy), instance(i)))
            .collect::<Vec<_>>();
        instances.sort_by_key(|(at, _)| *at);
        (instance(0), instances)
    }
}

fn close(a: Point2, b: Point2) -> bool {
    (a.u - b.u).hypot(a.v - b.v) <= COPY_TOLERANCE_MM
}

fn is_image(
    seed: &SolvedGeometry,
    copy: &SolvedGeometry,
    image: impl Fn(Point2) -> Point2,
) -> Mapping<bool> {
    Ok(match (seed, copy) {
        (SolvedGeometry::Point { position }, SolvedGeometry::Point { position: at }) => {
            close(image(*position), *at)
        }
        (SolvedGeometry::Line { start, end }, SolvedGeometry::Line { start: a, end: b }) => {
            let (start, end) = (image(*start), image(*end));
            (close(start, *a) && close(end, *b)) || (close(start, *b) && close(end, *a))
        }
        (
            SolvedGeometry::Circle { center, radius },
            SolvedGeometry::Circle {
                center: at,
                radius: copied,
            },
        ) => close(image(*center), *at) && (radius - copied).abs() <= COPY_TOLERANCE_MM,
        (
            SolvedGeometry::Arc { center, radius, .. },
            SolvedGeometry::Arc {
                center: at,
                radius: copied,
                ..
            },
        ) => {
            close(image(*center), *at)
                && (radius - copied).abs() <= COPY_TOLERANCE_MM
                && close(image(seed.arc_end(true)?), copy.arc_end(true)?)
                && close(image(seed.arc_end(false)?), copy.arc_end(false)?)
        }
        (
            SolvedGeometry::Point { .. }
            | SolvedGeometry::Line { .. }
            | SolvedGeometry::Circle { .. }
            | SolvedGeometry::Arc { .. },
            _,
        ) => false,
        _ => {
            return Err(format!(
                "the copies of a {} are not compared with their seed yet",
                seed.kind()
            ))
        }
    })
}

/// The stored number of the pattern parameter `key`.
fn literal(constraint: &Value, key: &str) -> Mapping<u32> {
    let row = parameter(constraint, key)?;
    let number = text(row, "expression")?
        .trim()
        .parse::<f64>()
        .map_err(|_| format!("{key} is an expression, which the pattern does not follow yet"))?;
    if number.fract() != 0.0 || !(1.0..=10_000.0).contains(&number) {
        return Err(format!("{key} is not a count"));
    }
    format!("{number:.0}")
        .parse()
        .map_err(|_| format!("{key} is not a count"))
}

/// The curves of each instance. A row that names a point of a curve restates
/// the curve's row, and must name a point of the same instance's curve.
fn copies<'a>(constraint: &Value, linear: bool, stored: &Stored<'a>) -> Mapping<Copies<'a>> {
    let elements = literal(constraint, "patterng")?;
    let count = literal(constraint, "patternc1")?;
    if count < 2 {
        return Err("the pattern has no copy".into());
    }
    let mut named = BTreeMap::<(u32, u32), &Locus>::new();
    for row in rows(constraint, "parameters")? {
        let Some(at) = row
            .get("parameterId")
            .and_then(Value::as_str)
            .and_then(|id| id.strip_prefix("localInstance"))
        else {
            continue;
        };
        let at = at
            .split(',')
            .map(|part| part.parse::<u32>().ok())
            .collect::<Option<Vec<_>>>()
            .ok_or("a pattern row has no instance index")?;
        let (element, instance) = match at.as_slice() {
            [element, instance] if !linear => (*element, *instance),
            [element, instance, 0] if linear => (*element, *instance),
            _ => return Err("a pattern row has another instance index form".into()),
        };
        if element >= elements || instance >= count {
            return Err("a pattern row lies outside the pattern counts".into());
        }
        let name = row
            .get("value")
            .and_then(Value::as_str)
            .filter(|name| !name.is_empty())
            .ok_or("a pattern row names no sketch entity")?;
        let locus = stored
            .loci
            .get(name)
            .ok_or_else(|| format!("pattern row {name} has no local geometry"))?;
        if named.insert((element, instance), locus).is_some() {
            return Err("a pattern row repeats".into());
        }
    }
    let entities = stored
        .entities
        .iter()
        .map(|entity| (entity.id.as_str(), entity))
        .collect::<BTreeMap<_, _>>();
    let at = |element, instance| {
        named
            .get(&(element, instance))
            .copied()
            .ok_or("a pattern row is missing")
    };
    let mut curves = Vec::new();
    let mut seeds = BTreeMap::new();
    let mut points = Vec::new();
    let mut used = BTreeSet::new();
    for element in 0..elements {
        if at(element, 0)?.kind != LocusKind::Entity {
            points.push(element);
            continue;
        }
        let mut curve = Vec::new();
        for instance in 0..count {
            let locus = at(element, instance)?;
            let entity = entities
                .get(locus.entity.as_str())
                .copied()
                .filter(|_| locus.kind == LocusKind::Entity)
                .ok_or("a pattern copy is not an entity of the sketch")?;
            if !used.insert(entity.id.as_str()) {
                return Err("a sketch entity is in two pattern instances".into());
            }
            if curve
                .first()
                .is_some_and(|seed: &&SolvedEntity| seed.construction != entity.construction)
            {
                return Err("a pattern copy differs from its seed in construction state".into());
            }
            curve.push(entity);
        }
        if let Some(seed) = curve.first() {
            seeds.insert(seed.id.as_str(), curves.len());
        }
        curves.push(curve);
    }
    if curves.is_empty() {
        return Err("the pattern names no seed curve".into());
    }
    for element in points {
        let curve = seeds
            .get(at(element, 0)?.entity.as_str())
            .and_then(|index| curves.get(*index))
            .ok_or("the pattern names a point of a curve that it does not list")?;
        for (instance, entity) in (0..count).zip(curve) {
            if at(element, instance)?.entity != entity.id {
                return Err("a pattern point does not belong to its instance's curve".into());
            }
        }
    }
    Ok(Copies { curves, count })
}

/// A circular pattern turns its seed about `localPivot` in equal steps over
/// one turn.
fn circular(constraint: &Value, stored: &Stored<'_>) -> Mapping<Relation> {
    if enabled(constraint, "openPattern")? {
        return Err("the angle of an open circular pattern is not read yet".into());
    }
    let pivot = parameter(constraint, "localPivot")?
        .get("value")
        .and_then(Value::as_str)
        .and_then(|name| stored.loci.get(name))
        .ok_or("the pattern center is not a point of the sketch")?;
    let mut center = pivot.clone();
    let round = stored.entities.iter().any(|entity| {
        entity.id == pivot.entity
            && matches!(
                entity.geometry,
                SolvedGeometry::Circle { .. }
                    | SolvedGeometry::Arc { .. }
                    | SolvedGeometry::Ellipse { .. }
            )
    });
    if center.kind == LocusKind::Entity && round {
        center.kind = LocusKind::Center;
    }
    let about = locus_position(&center, stored.entities)?;
    let copies = copies(constraint, false, stored)?;
    let count = copies.count;
    let step = TAU / f64::from(count);
    let turned = |sense: f64| {
        copies.follow(|point, instance| {
            let (sin, cos) = (sense * step * f64::from(instance)).portable_sin_cos();
            let (u, v) = (point.u - about.u, point.v - about.v);
            Point2 {
                u: about.u + u * cos - v * sin,
                v: about.v + u * sin + v * cos,
            }
        })
    };
    // The instances run counterclockwise in the design. Over one turn, a
    // clockwise source order holds the same instances in the reverse order.
    let (seeds, instances) = if turned(1.0)? {
        copies.stated(|instance| instance)
    } else if turned(-1.0)? {
        copies.stated(|instance| count - instance)
    } else {
        return Err(
            "the copies are not the seed turned about the center in equal steps over one turn"
                .into(),
        );
    };
    Ok(Relation::Pattern {
        seeds,
        layout: PatternLayout::Circular { center, count },
        instances,
    })
}

/// A linear pattern translates its seed along the line `localDirection1`.
fn linear(constraint: &Value, stored: &Stored<'_>) -> Mapping<Relation> {
    if parameter(constraint, "patternc2").is_ok() && literal(constraint, "patternc2")? != 1 {
        return Err("a second linear pattern direction is not read yet".into());
    }
    let direction = parameter(constraint, "localDirection1")?
        .get("value")
        .and_then(Value::as_str)
        .ok_or("the pattern direction is missing")?;
    let line = stored
        .loci
        .get(direction)
        .filter(|locus| locus.kind == LocusKind::Entity)
        .ok_or("the pattern direction is not a line of the sketch")?;
    let Some(SolvedGeometry::Line { start, end }) = stored
        .entities
        .iter()
        .find(|entity| entity.id == line.entity)
        .map(|entity| &entity.geometry)
    else {
        return Err("the pattern direction is not a line of the sketch".into());
    };
    let copies = copies(constraint, true, stored)?;
    let anchor = |entity: &SolvedEntity| match &entity.geometry {
        SolvedGeometry::Point { position } => Ok(*position),
        SolvedGeometry::Line { start, end } => Ok(Point2 {
            u: f64::midpoint(start.u, end.u),
            v: f64::midpoint(start.v, end.v),
        }),
        geometry => geometry.at("center"),
    };
    let first = copies
        .curves
        .first()
        .ok_or("the pattern names no seed curve")?;
    let (Some(seed), Some(copy)) = (first.first(), first.get(1)) else {
        return Err("the pattern has no copy".into());
    };
    let (seed, copy) = (anchor(seed)?, anchor(copy)?);
    let step = (copy.u - seed.u, copy.v - seed.v);
    let pitch = step.0.hypot(step.1);
    let along = (end.u - start.u, end.v - start.v);
    let length = along.0.hypot(along.1);
    if pitch <= COPY_TOLERANCE_MM
        || length <= COPY_TOLERANCE_MM
        || (along.0 * step.1 - along.1 * step.0).abs() / length > COPY_TOLERANCE_MM
    {
        return Err("the copies do not step along the pattern direction line".into());
    }
    if !copies.follow(|point, instance| Point2 {
        u: point.u + step.0 * f64::from(instance),
        v: point.v + step.1 * f64::from(instance),
    })? {
        return Err("the copies are not the seed moved in equal steps".into());
    }
    // The pitch is stated as a number, so no dimension can drive it.
    let held = copies
        .curves
        .iter()
        .flat_map(|curve| curve.iter().skip(1))
        .map(|entity| &entity.id)
        .chain([&line.entity])
        .collect::<BTreeSet<_>>();
    let driven = stored.constraints.iter().any(|other| {
        let dimension = other
            .get("constraintType")
            .and_then(Value::as_str)
            .is_some_and(|kind| DIMENSIONS.contains(&kind));
        rows(other, "parameters").is_ok_and(|parameters| {
            let outside = parameters.iter().any(|row| {
                row.get("parameterId")
                    .and_then(Value::as_str)
                    .is_some_and(|id| id.starts_with("external"))
            });
            (dimension || outside)
                && parameters.iter().any(|row| {
                    row.get("value")
                        .and_then(Value::as_str)
                        .and_then(|name| stored.loci.get(name))
                        .is_some_and(|locus| held.contains(&locus.entity))
                })
        })
    });
    if driven {
        return Err(
            "a dimension or outside geometry holds the pattern direction line or a copy, and the pattern pitch does not follow it yet"
                .into(),
        );
    }
    let count = copies.count;
    let (seeds, instances) = copies.stated(|instance| instance);
    Ok(Relation::Pattern {
        seeds,
        layout: PatternLayout::Linear {
            line: line.entity.clone(),
            reversed: along.0 * step.0 + along.1 * step.1 < 0.0,
            pitch,
            count,
        },
        instances,
    })
}

/// The pattern that the constraint of `kind` states.
pub(super) fn relation(kind: &str, constraint: &Value, stored: &Stored<'_>) -> Mapping<Relation> {
    match kind {
        "CIRCULAR_PATTERN" => circular(constraint, stored),
        _ => linear(constraint, stored),
    }
}
