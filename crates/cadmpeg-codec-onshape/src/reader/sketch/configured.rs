// SPDX-License-Identifier: Apache-2.0
//! Whether the stored geometry of a sketch is solved for the configuration of
//! its Part Studio.
//!
//! `features.json` states the sketch geometry of the last edit, whatever
//! configuration the response is for. Only `sketches.json` states the sketch
//! that a configuration solves.

use serde_json::Value;

use super::super::history::{History, Staged};
use super::super::{boolean_field, optional_rows, rows, text, topology, Mapping};
use super::outside::Trace;
use super::record::{self, Operand, Reference, Relation, SolvedGeometry, SolvedSketch};
use super::{created_default_plane, locus_position, names_origin};

/// How far a stored sketch can measure from the value of its dimension.
const CONFIGURED_SIZE_TOLERANCE_MM: f64 = 1e-6;

/// What the stored data proves about the geometry of a sketch.
pub(super) enum Proof {
    Holds,
    /// Geometry outside the sketch decides it, and no dimension speaks
    /// against it.
    Assumed,
    Missing(String),
}

/// What the stored data proves about the geometry of `sketch`, whose record is
/// `feature`. `on_face` states that the sketch lies on a body face.
pub(super) fn proof(
    feature: &Value,
    on_face: bool,
    sketch: &SolvedSketch,
    staged: &Staged,
    inputs: &topology::Inputs<'_>,
    history: &History,
) -> Mapping<Proof> {
    if !history.configured || solved(feature, inputs)? {
        return Ok(Proof::Holds);
    }
    let native = text(feature, "featureId")?;
    let mut refers = on_face;
    for constraint in optional_rows(feature, "constraints")? {
        let parameters = optional_rows(constraint, "parameters").unwrap_or(&[]);
        refers |= parameters.iter().any(names_outside);
        if !parameters.iter().any(reads_variable)
            || boolean_field(constraint, "drivenDimension") == Ok(true)
        {
            continue;
        }
        let Ok(name) = text(constraint, "entityId") else {
            return Ok(Proof::Missing(
                "a dimension that reads a variable has no id".into(),
            ));
        };
        let id = record::mint_constraint(native, name)?;
        let agrees = sketch
            .relations
            .iter()
            .find(|relation| relation.id == id)
            .and_then(|relation| {
                let value = relation.operands.iter().find_map(|operand| match operand {
                    Operand::Dimension { value, .. } => {
                        staged
                            .parameters
                            .iter()
                            .find(|parameter| parameter.id == *value)?
                            .value
                    }
                    _ => None,
                })?;
                agrees(&relation.relation, value.abs(), sketch)
            });
        match agrees {
            Some(true) => {}
            Some(false) => {
                return Ok(Proof::Missing(format!(
                    "the stored geometry does not measure the value of dimension {name}"
                )))
            }
            None => {
                return Ok(Proof::Missing(format!(
                    "the stored geometry is not measured against dimension {name}, which reads a variable"
                )))
            }
        }
    }
    Ok(match (refers, history.unproven_sketch) {
        (false, _) => Proof::Holds,
        (true, false) => Proof::Assumed,
        (true, true) => Proof::Missing(
            "the sketch refers to geometry outside it, and an earlier sketch is stored for another configuration"
                .into(),
        ),
    })
}

/// Whether `sketches.json` states an entity of the sketch `feature`.
fn solved(feature: &Value, inputs: &topology::Inputs<'_>) -> Mapping<bool> {
    let native = text(feature, "featureId")?;
    for entity in rows(feature, "entities")? {
        if inputs
            .reports_sketch_entity(native, text(entity, "entityId")?)
            .unwrap_or(false)
        {
            return Ok(true);
        }
    }
    Ok(false)
}

fn reads_variable(parameter: &Value) -> bool {
    parameter
        .get("expression")
        .and_then(Value::as_str)
        .is_some_and(|expression| expression.contains('#'))
}

/// Whether a constraint parameter names geometry that a configuration can
/// move: an operand outside the sketch other than the origin and the default
/// planes.
fn names_outside(parameter: &Value) -> bool {
    parameter
        .get("parameterId")
        .and_then(Value::as_str)
        .is_some_and(|key| key.starts_with("external"))
        && rows(parameter, "queries").is_ok_and(|queries| {
            queries
                .iter()
                .any(|query| !names_origin(query) && created_default_plane(query).is_none())
        })
}

/// Whether `sketch` measures `value` for `relation`. `None` where the relation
/// has no measure.
fn agrees(relation: &Relation, value: f64, sketch: &SolvedSketch) -> Option<bool> {
    let geometry = |id: &str| sketch.entity(id).map(|entity| &entity.geometry);
    let radius = |id: &str| match geometry(id)? {
        SolvedGeometry::Circle { radius, .. } | SolvedGeometry::Arc { radius, .. } => Some(*radius),
        _ => None,
    };
    let trace = |reference: &Reference| match reference {
        Reference::Locus(locus) => Trace::of(locus, &sketch.entities).ok(),
        Reference::External(_) => None,
    };
    let measured = match relation {
        // The reader states a relation to an operand outside the sketch, and a
        // centerline dimension, only where the geometry measures the value.
        Relation::DistanceAcross { .. }
        | Relation::Distance {
            first: Reference::External(_),
            ..
        }
        | Relation::Distance {
            second: Reference::External(_),
            ..
        }
        | Relation::Angle {
            first: Reference::External(_),
            ..
        }
        | Relation::Angle {
            second: Reference::External(_),
            ..
        } => return Some(true),
        Relation::Length { of, .. } => match geometry(of.as_str())? {
            SolvedGeometry::Line { start, end } => (end.u - start.u).hypot(end.v - start.v),
            _ => return None,
        },
        Relation::Radius { of, .. } => radius(of.as_str())?,
        Relation::Diameter { of, .. } => 2.0 * radius(of.as_str())?,
        Relation::Distance {
            first,
            second,
            axis: None,
            ..
        } => trace(first)?.separation(&trace(second)?).ok()?,
        Relation::Distance {
            first: Reference::Locus(first),
            second: Reference::Locus(second),
            axis: Some(horizontal),
            ..
        } => {
            let first = locus_position(first, &sketch.entities).ok()?;
            let second = locus_position(second, &sketch.entities).ok()?;
            if *horizontal {
                (second.u - first.u).abs()
            } else {
                (second.v - first.v).abs()
            }
        }
        _ => return None,
    };
    Some((measured - value).abs() <= CONFIGURED_SIZE_TOLERANCE_MM)
}

/// Takes the geometry from `sketch`. Its entities, dimensions and constraint
/// operands stay.
pub(super) fn withdraw(sketch: &mut SolvedSketch) {
    for entity in &mut sketch.entities {
        entity.geometry =
            record::native_geometry("sketch geometry solved for another configuration");
    }
    sketch.carriers.clear();
    for relation in &mut sketch.relations {
        relation.relation = Relation::Native;
    }
}
