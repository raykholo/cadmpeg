// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeSet;

use serde_json::Value;

use super::{picks, Assumption, Context};
use crate::loss::OnshapeLossCode;
use crate::reader::design::Source;
use crate::reader::features;
use crate::reader::helix::{self, Law};
use crate::reader::refusal::Reading;
use crate::reader::sketch::{SketchFrame, SolvedGeometry};
use crate::reader::topology::{self, State};
use cadmpeg_ir::design::construction::{kinds, Construction};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::RadialDimension;
use cadmpeg_ir::design::ops::surface::{CurveDefinition, CurveFeature};
use cadmpeg_ir::design::ops::swept::{Helix, HelixLaw, HelixShape, HelixStart};
use cadmpeg_ir::design::options::Hand;
use cadmpeg_ir::design::selection::OrderedSelection;
use cadmpeg_ir::scalar::FinitePoint3;
use cadmpeg_ir::scalar::{Angle, PositiveLength, PositiveReal};

pub(super) fn standalone(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<FeatureOperation> {
    let (helix, assumed) = decode(source, context)?;
    if let Some((code, reading)) = assumed {
        source.assume(code, reading);
    }
    Ok(FeatureOperation::Curve(Box::new(CurveFeature::new(
        CurveDefinition::Helix(helix),
    ))))
}

/// The assumption of an angle start on an axis line.
const AXIS_ANGLE_ASSUMED: &str = "a helix with a start angle on an axis line starts at the stored origin of the line, and startAngle turns its start by the right-hand rule about the advance direction from the cross product of the lowest-magnitude world axis with the stored axis (ONSHAPE-4065G)";

/// The assumption of a helix that starts at the start of its axis circle.
const CIRCLE_ASSUMED: &str = "a helix on a circle advances along the stored circle normal and starts at the start of the circle: the sketch x axis for a sketch circle, the counterclockwise start for a sketch arc, the stored start point for a model edge (ONSHAPE-4065G)";

/// The assumption of an angle start on a circle.
const CIRCLE_ANGLE_ASSUMED: &str = "a helix on a circle advances along the stored circle normal, and startAngle turns its start by the right-hand rule about the advance direction from the start of the circle: the sketch x axis for a sketch circle, the counterclockwise start for a sketch arc, the stored start point for a model edge; the radius and the axis are literal values of the circle (ONSHAPE-4065G)";

/// The assumption of a point start on a circle.
const CIRCLE_POINT_ASSUMED: &str = "a helix on a circle with a start point advances along the stored circle normal; the axis is a literal value of the circle (ONSHAPE-4065G)";

const END_POINT_ASSUMED: &str = "a helix with an end point ends at the plane through the point normal to the axis; its height is a literal value, and the angular position of the point is not read (ONSHAPE-4065H)";

/// The largest distance between a start point and the circle that is the axis.
const START_ON_CIRCLE_TOLERANCE_MM: f64 = 1e-6;

/// The position of a helix: the start of its axis, its advance direction, and the
/// direction that its start is measured from.
struct Placed {
    origin: [f64; 3],
    z: [f64; 3],
    x: [f64; 3],
    start: HelixStart,
    assumed: Option<Assumption>,
}

/// The circle that a helix takes as its axis, in millimetres.
struct AxisCircle {
    center: [f64; 3],
    normal: [f64; 3],
    /// The direction from the center to the start of the circle.
    x: [f64; 3],
    radius: f64,
    selection: OrderedSelection,
}

pub(super) fn decode(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<(Helix, Option<Assumption>)> {
    super::distinct_parameters(source.record)?;
    if source.tag("axisType").is_none() && features::parameter(source.record, "entities").is_ok() {
        return on_face(source, context);
    }
    let placed = match source.tag("axisType") {
        Some("AXIS") => on_axis(source, context)?,
        Some("CIRCLE") => on_circle(source, context)?,
        _ => {
            return Err("helix axisType requires AXIS or CIRCLE; SURFACE is not supported".into());
        }
    };
    for key in [
        "endRadToggle",
        "roundUpPitch",
        "roundUpTurns",
        "oppositeOrigin",
    ] {
        if source.flag(key)? {
            return Err(format!("helix {key} is not supported").into());
        }
    }
    let law = law(source, context, &placed)?;
    let hand = hand(source)?;
    Ok((
        Helix {
            start: Some(placed.start),
            hand: Some(Dimension::Literal(hand)),
            ..Helix::new(
                frame(placed.origin, placed.x, placed.z)?,
                HelixShape::Helix {
                    law: Some(law),
                    taper: None,
                },
            )
        },
        placed.assumed,
    ))
}

fn law(source: &Source<'_>, context: &Context<'_, '_>, placed: &Placed) -> Reading<HelixLaw> {
    let length = |key, role| -> Reading<_> {
        let value = source.quantity(key, PositiveLength::new)?;
        Ok(Some(super::bound(context.owned(source, role), value)))
    };
    let turns = || -> Reading<_> {
        let value = source.quantity("revolutions", PositiveReal::new)?;
        Ok(Some(super::bound(context.owned(source, "Turns"), value)))
    };
    match source.tag("pathType") {
        Some("TURNS_PITCH") => Ok(HelixLaw::PitchTurns {
            pitch: length("helicalPitch", "Pitch")?,
            turns: turns()?,
        }),
        Some(kind @ ("TURNS" | "PITCH")) => {
            let height = match source.tag("endType") {
                Some("HEIGHT") => length("height", "Height")?,
                Some("END_POINT") => {
                    let end = vertex(source, context, "endPoint").map_err(|refusal| {
                        format!("helix endType END_POINT needs one endPoint: {refusal}")
                    })?;
                    let height = dot(topology::sub(end, placed.origin), placed.z);
                    Some(Dimension::Literal(PositiveLength::new(height).ok_or(
                        "helix endPoint does not lie ahead of the start in the advance direction",
                    )?))
                }
                _ => return Err("helix endType requires HEIGHT or END_POINT".into()),
            };
            Ok(if kind == "TURNS" {
                HelixLaw::HeightTurns {
                    height,
                    turns: turns()?,
                }
            } else {
                HelixLaw::PitchHeight {
                    height,
                    pitch: length("helicalPitch", "Pitch")?,
                }
            })
        }
        _ => Err("helix pathType is not supported".into()),
    }
}

/// The assumption that the helix `source` makes about its end, or `None` when it states a
/// height or a pitch and turns.
pub(in crate::reader::design) fn end_assumed(source: &Source<'_>) -> Option<&'static str> {
    (source.kind() == Some("helix")
        && matches!(source.peek_tag("axisType"), Some("AXIS" | "CIRCLE"))
        && matches!(source.peek_tag("pathType"), Some("TURNS" | "PITCH"))
        && source.peek_tag("endType") == Some("END_POINT"))
    .then_some(END_POINT_ASSUMED)
}

fn on_axis(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<Placed> {
    let by_angle = match source.tag("startType") {
        Some("START_POINT") => false,
        Some("START_ANGLE") => {
            refuse_point_with_angle(source)?;
            for key in ["startAngle", "startRadius"] {
                if features::parameter(source.record, key).is_err() {
                    return Err(format!("helix startType START_ANGLE needs {key}").into());
                }
            }
            true
        }
        _ => return Err("helix startType requires START_POINT or START_ANGLE".into()),
    };
    let axis = features::sketch_axis(source.record, &context.topology.sketches.borrow()).or_else(
        |_| {
            features::load(context.topology, source.ordinal, source.record)?
                .axis(source.record, "axis")
        },
    )?;
    source.usage.account(&["axis"]);
    let direction = topology::unit(axis.direction)?;
    let z = advance(source, direction)?;
    if by_angle {
        let angle = source.quantity("startAngle", Angle::new)?;
        let radius = source.quantity("startRadius", PositiveLength::new)?;
        return Ok(Placed {
            origin: axis.origin,
            z,
            x: helix::reference(direction)?,
            start: HelixStart::Radius {
                radius: Some(RadialDimension::Radius(super::bound(
                    context.owned(source, "StartRadius"),
                    radius,
                ))),
                angle: Some(super::bound(context.owned(source, "StartAngle"), angle)),
            },
            assumed: Some((OnshapeLossCode::HelixStartFrameAssumed, AXIS_ANGLE_ASSUMED)),
        });
    }
    at_point(vertex(source, context, "startPoint")?, axis.origin, z, None)
}

fn on_circle(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<Placed> {
    let by_point = match source.tag("startType") {
        Some("START_ANGLE") => {
            refuse_point_with_angle(source)?;
            false
        }
        Some("START_POINT") | None => selects(source, "startPoint"),
        Some(_) => return Err("helix startType requires START_POINT or START_ANGLE".into()),
    };
    let circle = axis_circle(source, context)?;
    let z = advance(source, circle.normal)?;
    if by_point {
        let start = vertex(source, context, "startPoint")?;
        let placed = at_point(
            start,
            circle.center,
            z,
            Some((
                OnshapeLossCode::HelixStartFrameAssumed,
                CIRCLE_POINT_ASSUMED,
            )),
        )?;
        let radial = topology::sub(start, placed.origin);
        if (dot(radial, radial).sqrt() - circle.radius).abs() > START_ON_CIRCLE_TOLERANCE_MM {
            return Err(
                "helix startPoint and the circle of axisType CIRCLE state different radii".into(),
            );
        }
        let axial = dot(topology::sub(start, circle.center), z);
        if axial.abs() > START_ON_CIRCLE_TOLERANCE_MM {
            return Err(
                "helix startPoint lies off the plane of the circle of axisType CIRCLE".into(),
            );
        }
        return Ok(placed);
    }
    let (start, assumed) = match turned(source, context, circle.radius)? {
        Some(start) => (start, CIRCLE_ANGLE_ASSUMED),
        None => (HelixStart::Circle(circle.selection), CIRCLE_ASSUMED),
    };
    Ok(Placed {
        origin: circle.center,
        z,
        x: circle.x,
        start,
        assumed: Some((OnshapeLossCode::HelixStartFrameAssumed, assumed)),
    })
}

/// The helix that starts at `start` and turns about the line through `axis` along `z`.
fn at_point(
    start: [f64; 3],
    axis: [f64; 3],
    z: [f64; 3],
    assumed: Option<Assumption>,
) -> Reading<Placed> {
    let axial = dot(topology::sub(start, axis), z);
    let origin = std::array::from_fn(|i| axis[i] + axial * z[i]);
    Ok(Placed {
        origin,
        z,
        x: topology::unit(topology::sub(start, origin))?,
        start: point(start)?,
        assumed,
    })
}

/// The start at the stored `startAngle` on a circle of `radius`, or `None` when the angle is
/// absent or a literal zero.
fn turned(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    radius: f64,
) -> Reading<Option<HelixStart>> {
    if features::parameter(source.record, "startAngle").is_err() {
        return Ok(None);
    }
    let angle = source.quantity("startAngle", Angle::new)?;
    let parameter = context.owned(source, "StartAngle");
    if parameter.is_none() && angle.get() == 0.0 {
        return Ok(None);
    }
    refuse_point_with_angle(source)?;
    Ok(Some(HelixStart::Radius {
        radius: Some(RadialDimension::Radius(Dimension::Literal(
            PositiveLength::new(radius).ok_or("helix radius is not positive")?,
        ))),
        angle: Some(super::bound(parameter, angle)),
    }))
}

fn refuse_point_with_angle(source: &Source<'_>) -> Reading<()> {
    if selects(source, "startPoint") {
        return Err(
            "helix startAngle and startPoint both state the start; startType START_ANGLE takes no selected startPoint"
                .into(),
        );
    }
    Ok(())
}

fn selects(source: &Source<'_>, key: &str) -> bool {
    features::queries(source.record, key).is_ok()
}

fn advance(source: &Source<'_>, axis: [f64; 3]) -> Reading<[f64; 3]> {
    let reverse = source.flag("oppositeDirection")?;
    Ok(axis.map(|n| if reverse { -n } else { n }))
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.iter().zip(b).map(|(a, b)| a * b).sum()
}

fn point(at: [f64; 3]) -> Reading<HelixStart> {
    let at = FinitePoint3::new(at.into()).ok_or("helix start is not finite")?;
    Ok(HelixStart::Point(Construction::new(Vec::new(), Some(at))))
}

fn frame(origin: [f64; 3], x: [f64; 3], z: [f64; 3]) -> Reading<Construction<kinds::Frame>> {
    let frame = SketchFrame {
        origin,
        normal: z,
        u_axis: x,
    };
    Ok(Construction::new(Vec::new(), Some(frame.value()?)))
}

/// The one point under `key`: a sketch point, or a vertex of an edge of the input state.
fn vertex(source: &Source<'_>, context: &Context<'_, '_>, key: &'static str) -> Reading<[f64; 3]> {
    let point = match sketch_point(source, context, key) {
        Ok(point) => point,
        Err(refusal) => state_vertex(source, context, key).ok_or(refusal)?,
    };
    source.usage.account(&[key]);
    Ok(point)
}

fn sketch_point(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    key: &'static str,
) -> Reading<[f64; 3]> {
    let sketches = context.topology.sketches.borrow();
    let selected = features::sketch_entities_in_order(
        features::queries(source.record, key)?,
        &sketches,
        "VERTEX",
    )?;
    let [point] = selected.entities.as_slice() else {
        return Err(format!("helix {key} needs one point").into());
    };
    let sketch = sketches
        .iter()
        .find(|s| s.id == selected.sketch)
        .ok_or_else(|| format!("helix {key} sketch is missing"))?;
    let point = sketch
        .entity(point.as_str())
        .ok_or_else(|| format!("helix {key} is missing"))?
        .geometry
        .at("position")?;
    Ok(sketch.frame.at(point))
}

fn state_vertex(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    key: &'static str,
) -> Option<[f64; 3]> {
    let [query] = features::queries(source.record, key).ok()? else {
        return None;
    };
    let [id] = crate::reader::rows(query, "deterministicIds").ok()? else {
        return None;
    };
    let id = id.as_str()?;
    context.state(source)?.samples.iter().find_map(|sample| {
        let [start, end] = sample.vertices.as_ref()?;
        if start == id {
            Some(sample.start)
        } else {
            (end == id).then_some(sample.end)
        }
    })
}

/// The one circle among the selections of `source`. The stored lists of the other axis types
/// select no circle, so the shape of the selection names the list.
fn axis_circle(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<AxisCircle> {
    let mut keys = Vec::new();
    for row in crate::reader::rows(source.record, "parameters")? {
        let key = crate::reader::text(row, "parameterId")?;
        if !matches!(key, "startPoint" | "endPoint") && selects(source, key) {
            keys.push(key);
        }
    }
    let mut found = Vec::new();
    let mut others = Vec::new();
    for key in keys {
        match sketch_circle(source, context, key)? {
            Some(circle) => found.push((key, circle)),
            None => others.push(key),
        }
    }
    if !others.is_empty() {
        match features::load(context.topology, source.ordinal, source.record) {
            Ok(state) => {
                for key in others {
                    if let Some(circle) = edge_circle(source, context, &state, key)? {
                        found.push((key, circle));
                    }
                }
            }
            Err(refusal) => {
                return Err(format!(
                    "helix axisType CIRCLE has a selection that is not read: {refusal}"
                )
                .into())
            }
        }
    }
    if found.len() > 1 {
        return Err("helix axisType CIRCLE has more than one selected circle".into());
    }
    let (key, circle) = found
        .pop()
        .ok_or("helix axisType CIRCLE needs one selected circle")?;
    source.usage.account(&[key]);
    Ok(circle)
}

fn sketch_circle(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    key: &str,
) -> Reading<Option<AxisCircle>> {
    let sketches = context.topology.sketches.borrow();
    let queries = features::queries(source.record, key)?;
    let Ok(selected) = features::sketch_entities_in_order(queries, &sketches, "EDGE") else {
        return Ok(None);
    };
    let [curve] = selected.entities.as_slice() else {
        return Ok(None);
    };
    let sketch = sketches
        .iter()
        .find(|s| s.id == selected.sketch)
        .ok_or("helix circle sketch is missing")?;
    let entity = sketch
        .entity(curve.as_str())
        .ok_or("helix circle is missing")?;
    let (center, radius, angle) = match &entity.geometry {
        SolvedGeometry::Circle { center, radius } => (*center, *radius, 0.0),
        SolvedGeometry::Arc {
            center,
            radius,
            start_angle,
            ..
        } => (*center, *radius, *start_angle),
        _ => return Ok(None),
    };
    let frame = &sketch.frame;
    Ok(Some(AxisCircle {
        center: frame.at(center),
        normal: frame.normal,
        x: helix::turned(frame.normal, frame.u_axis, angle),
        radius,
        selection: picks::path(&selected, context)?,
    }))
}

fn edge_circle(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: &State,
    key: &str,
) -> Reading<Option<AxisCircle>> {
    let Some(circle) = state.circle(source.record, key)? else {
        return Ok(None);
    };
    let radial = topology::sub(circle.start, circle.center);
    let picked = picks::witnessed_picks(
        source,
        key,
        &[circle.edge.as_str()],
        context.state(source).as_deref(),
        picks::WitnessKind::Edge,
    )?;
    Ok(Some(AxisCircle {
        center: circle.center,
        normal: circle.normal,
        x: topology::unit(radial)?,
        radius: dot(radial, radial).sqrt(),
        selection: picks::selection(picked)?,
    }))
}

fn hand(source: &Source<'_>) -> Reading<Hand> {
    match source.tag("handedness") {
        Some("CW") => Ok(Hand::Right),
        Some("CCW") => Ok(Hand::Left),
        _ => Err("helix handedness requires CW or CCW".into()),
    }
}

fn on_face(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<(Helix, Option<Assumption>)> {
    let read = helix::read(source.record, source.ordinal, context.topology, &|key| {
        source.quantity_value(key, Some)
    })?;
    source.usage.account(&[
        "helixType",
        "entities",
        "endRadToggle",
        "roundUpPitch",
        "roundUpTurns",
        "oppositeOrigin",
        "handedness",
        "oppositeDirection",
    ]);
    source.usage.remark(
        "helicalPitch",
        "a helix on a cylindrical face takes its height from the face, so the pitch states no value",
    );
    let Law::HeightTurns { height, turns } = read.law else {
        return Err("a helix on a cylindrical face states no height".into());
    };
    let height = PositiveLength::new(height).ok_or("helix face height is not positive")?;
    let turns = PositiveReal::new(turns).ok_or("the helix turns are not positive")?;
    let SketchFrame {
        origin,
        normal,
        mut u_axis,
    } = read.frame;
    let (start, assumed) = if let Some(start) = turned(source, context, read.radius)? {
        // The frame keeps the zero angle. The start states the turn from it.
        u_axis = helix::turned(normal, u_axis, -source.quantity_value("startAngle", Some)?);
        (start, helix::FACE_ANGLE_ASSUMED)
    } else {
        (point(read.start)?, helix::FACE_FRAME_ASSUMED)
    };
    Ok((
        Helix {
            start: Some(start),
            hand: Some(Dimension::Literal(read.hand)),
            ..Helix::new(
                frame(origin, u_axis, normal)?,
                HelixShape::Helix {
                    law: Some(HelixLaw::HeightTurns {
                        height: Some(Dimension::Literal(height)),
                        turns: Some(super::bound(context.owned(source, "Turns"), turns)),
                    }),
                    taper: None,
                },
            )
        },
        Some((OnshapeLossCode::HelixFaceFrameAssumed, assumed)),
    ))
}

pub(super) fn swept_path(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<Option<FeatureId>> {
    let Some(owners) = source.dependencies.get("path") else {
        return Ok(None);
    };
    let owners: BTreeSet<_> = owners.values().collect();
    if owners.len() != 1 {
        return Ok(None);
    }
    let Some(helix) = context.sources.features.iter().find(|s| {
        owners
            .iter()
            .any(|owner| crate::reader::id("feature", owner) == s.id)
            && s.kind() == Some("helix")
            && s.ordinal < source.ordinal
            && s.suppressed != Some(true)
    }) else {
        return Ok(None);
    };
    for query in features::queries(source.record, "path")? {
        for leaf in crate::reader::query::resolved_leaves(query)? {
            let native = helix
                .record
                .get("featureId")
                .and_then(Value::as_str)
                .ok_or("helix feature id is missing")?;
            let operations = leaf.get("operationId").and_then(Value::as_array);
            if leaf.get("entityType").and_then(Value::as_str) != Some("EDGE")
                || !operations.is_some_and(|ids| {
                    ids.len() == 1
                        && ids[0].as_str().is_some_and(|id| {
                            [".wireOp", ".opHelix"]
                                .iter()
                                .any(|suffix| id.strip_suffix(suffix) == Some(native))
                        })
                })
            {
                return Err("helix sweep path requires an edge selection".into());
            }
        }
    }
    if source.flag("pathOppositeDirection")? {
        return Err("pathOppositeDirection is not supported on a helix path".into());
    }
    let helix = FeatureId::mint(helix.id.clone()).map_err(|_| "invalid helix feature")?;
    Ok(Some(helix))
}
