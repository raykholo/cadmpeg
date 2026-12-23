// SPDX-License-Identifier: Apache-2.0
use std::collections::{BTreeMap, BTreeSet};

use serde_json::Value;

use super::{picks, Assumption, Context};
use crate::loss::OnshapeLossCode;
use crate::reader::design::Source;
use crate::reader::features;
use crate::reader::refusal::Reading;
use crate::reader::sketch::{SketchFrame, SolvedGeometry};
use crate::reader::topology::{self, EdgeCircle};
use cadmpeg_ir::design::construction::{kinds, Construction, ConstructionKind, FrameValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::RadialDimension;
use cadmpeg_ir::design::ops::surface::{CurveDefinition, CurveFeature};
use cadmpeg_ir::design::ops::swept::{
    HelicalSection, HelicalSweep, Helix, HelixLaw, HelixShape, HelixStart,
};
use cadmpeg_ir::design::options::Hand;
use cadmpeg_ir::design::options::{BodyForm, NativeOptions, SolidOutput};
use cadmpeg_ir::design::selection::OrderedSelection;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::{Angle, PositiveLength, PositiveReal};
use cadmpeg_ir::units::{FinitePoint3, FiniteVector3, UnitVector3};

pub(super) fn standalone(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<(FeatureOperation, Option<Assumption>)> {
    let (helix, assumed) = decode(source, context)?;
    Ok((
        FeatureOperation::Curve(Box::new(CurveFeature {
            definition: CurveDefinition::Helix(helix),
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
        })),
        assumed,
    ))
}

/// The assumption of an angle start on an axis line.
const AXIS_ANGLE_ASSUMED: &str = "a helix with a start angle on an axis line takes its radius from startRadius and starts at the stored origin of the line, and startAngle turns its start by the right-hand rule about the advance direction from the cross product of the lowest-magnitude world axis with the stored axis (ONSHAPE-4065G)";

/// The assumption of a helix that starts at the start of its axis circle.
const CIRCLE_ASSUMED: &str = "a helix on a circle advances along the stored circle normal and starts at the start of the circle: the sketch x axis for a sketch circle, the counterclockwise start for a sketch arc, the stored start point for a model edge (ONSHAPE-4065G)";

/// The assumption of an angle start on a circle.
const CIRCLE_ANGLE_ASSUMED: &str = "a helix on a circle advances along the stored circle normal, and startAngle turns its start by the right-hand rule about the advance direction from the start of the circle: the sketch x axis for a sketch circle, the counterclockwise start for a sketch arc, the stored start point for a model edge; the radius and the axis are literal values of the circle (ONSHAPE-4065G)";

/// The assumption of a point start on a circle.
const CIRCLE_POINT_ASSUMED: &str = "a helix on a circle with a start point advances along the stored circle normal; the axis is a literal value of the circle (ONSHAPE-4065G)";

const END_POINT_ASSUMED: &str = "a helix with an end point ends at the plane through the point of endPoint normal to the axis; its height is a literal value, and the angular position of the point is not read (ONSHAPE-4065H)";

/// The largest distance between a start point and the circle that is the axis.
const START_ON_CIRCLE_TOLERANCE_MM: f64 = 1e-6;

/// An end point within this axial distance of the start states no height.
const END_AHEAD_TOLERANCE_MM: f64 = 1e-6;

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
            placement: frame(placed.origin, placed.x, placed.z)?,
            start: Some(placed.start),
            shape: HelixShape::Helix {
                law: Some(law),
                taper: None,
            },
            hand: Some(Dimension::Literal(hand)),
        },
        placed.assumed,
    ))
}

fn law(source: &Source<'_>, context: &Context<'_, '_>, placed: &Placed) -> Reading<HelixLaw> {
    match source.tag("pathType") {
        Some("TURNS_PITCH") => Ok(HelixLaw::PitchTurns {
            pitch: Some(Dimension::Literal(
                source.quantity("helicalPitch", PositiveLength::new)?,
            )),
            turns: Some(Dimension::Literal(
                source.quantity("revolutions", PositiveReal::new)?,
            )),
        }),
        Some(kind @ ("TURNS" | "PITCH")) => {
            let height = match source.tag("endType") {
                Some("HEIGHT") => source.quantity("height", PositiveLength::new)?,
                Some("END_POINT") => {
                    let end = vertex(source, context, "endPoint").map_err(|refusal| {
                        format!("helix endType END_POINT needs one endPoint: {refusal}")
                    })?;
                    Some(dot(topology::sub(end, placed.origin), placed.z))
                        .filter(|along| *along > END_AHEAD_TOLERANCE_MM)
                        .and_then(PositiveLength::new)
                        .ok_or(
                            "helix endPoint does not lie ahead of the start in the advance direction",
                        )?
                }
                _ => return Err("helix endType requires HEIGHT or END_POINT".into()),
            };
            let height = Some(Dimension::Literal(height));
            Ok(if kind == "TURNS" {
                HelixLaw::HeightTurns {
                    height,
                    turns: Some(Dimension::Literal(
                        source.quantity("revolutions", PositiveReal::new)?,
                    )),
                }
            } else {
                HelixLaw::PitchHeight {
                    height,
                    pitch: Some(Dimension::Literal(
                        source.quantity("helicalPitch", PositiveLength::new)?,
                    )),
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
            x: crate::reader::helix::reference(direction)?,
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
        start: HelixStart::Point(resolved(
            FinitePoint3::new(start.into()).ok_or("helix start is not finite")?,
        )),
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

fn resolved<K: ConstructionKind>(value: K::Value) -> Construction<K> {
    Construction {
        inputs: Vec::new(),
        after: Vec::new(),
        solution: None,
        mode: None,
        resolved: Some(value),
        resolved_in: BTreeMap::new(),
    }
}

fn frame(origin: [f64; 3], x: [f64; 3], z: [f64; 3]) -> Reading<Construction<kinds::Frame>> {
    let unit = |v: [f64; 3]| {
        FiniteVector3::new(v.into())
            .and_then(UnitVector3::normalized_nonzero)
            .ok_or("helix frame is degenerate")
    };
    Ok(resolved(FrameValue {
        origin: FinitePoint3::new(origin.into()).ok_or("helix origin is not finite")?,
        x_axis: unit(x)?,
        y_axis: unit(topology::cross(z, x))?,
        z_axis: unit(z)?,
    }))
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
    Ok(in_space(&sketch.frame, point))
}

fn in_space(frame: &SketchFrame, point: Point2) -> [f64; 3] {
    let v = topology::cross(frame.normal, frame.u_axis);
    std::array::from_fn(|i| frame.origin[i] + point.u * frame.u_axis[i] + point.v * v[i])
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

/// The one circle among the selections of `source`. No stored field proves which list holds
/// the circle, so the shape of the selection names the list. A list that is not read stays
/// unaccounted when another list gives the circle, and gives the reason when none does.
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
    let mut unread = None;
    if !others.is_empty() {
        match features::load(context.topology, source.ordinal, source.record) {
            Ok(state) => {
                for key in others {
                    match state.circle(source.record, key) {
                        Ok(Some(circle)) => {
                            found.push((key, edge_circle(source, context, &circle, key)?));
                        }
                        Ok(None) => {}
                        Err(refusal) => {
                            unread.get_or_insert(refusal.within(key));
                        }
                    }
                }
            }
            Err(refusal) => unread = Some(refusal),
        }
    }
    if found.len() > 1 {
        return Err("helix axisType CIRCLE has more than one selected circle".into());
    }
    let (key, circle) = found.pop().ok_or_else(|| {
        let need = "helix axisType CIRCLE needs one selected circle";
        unread.map_or_else(|| need.to_owned(), |refusal| format!("{need}; {refusal}"))
    })?;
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
    let v = topology::cross(frame.normal, frame.u_axis);
    let (sin, cos) = angle.sin_cos();
    Ok(Some(AxisCircle {
        center: in_space(frame, center),
        normal: frame.normal,
        x: std::array::from_fn(|i| cos * frame.u_axis[i] + sin * v[i]),
        radius,
        selection: picks::path(&selected, context)?,
    }))
}

fn edge_circle(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    circle: &EdgeCircle,
    key: &str,
) -> Reading<AxisCircle> {
    let radial = topology::sub(circle.start, circle.center);
    let picked = picks::edge_picks(
        source,
        key,
        &[circle.edge.as_str()],
        context.state(source).as_deref(),
    )?;
    Ok(AxisCircle {
        center: circle.center,
        normal: circle.normal,
        x: topology::unit(radial)?,
        radius: dot(radial, radial).sqrt(),
        selection: picks::selection(picked)?,
    })
}

fn hand(source: &Source<'_>) -> Reading<Hand> {
    match source.tag("handedness") {
        Some("CW") => Ok(Hand::Right),
        Some("CCW") => Ok(Hand::Left),
        _ => Err("helix handedness requires CW or CCW".into()),
    }
}

fn on_face(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<(Helix, Option<Assumption>)> {
    if source.tag("helixType") != Some("TURNS") {
        return Err("helix helixType requires TURNS when a cylindrical face is the axis".into());
    }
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
    let reverse = source.flag("oppositeDirection")?;
    let hand = hand(source)?;
    let face =
        crate::reader::helix::on_face(source.record, source.ordinal, context.topology, reverse)?;
    source.usage.account(&["entities"]);
    source.usage.remark(
        "helicalPitch",
        "a helix on a cylindrical face takes its height from the face, so the pitch states no value",
    );
    let turns = source.quantity("revolutions", PositiveReal::new)?;
    let height = PositiveLength::new(face.height).ok_or("helix face height is not positive")?;
    let (start, assumed) = match turned(source, context, face.radius)? {
        Some(start) => (start, crate::reader::helix::FACE_ANGLE_ASSUMED),
        None => (
            HelixStart::Point(resolved(
                FinitePoint3::new(face.start().into()).ok_or("helix start is not finite")?,
            )),
            crate::reader::helix::FACE_FRAME_ASSUMED,
        ),
    };
    Ok((
        Helix {
            placement: frame(face.origin, face.x, face.z)?,
            start: Some(start),
            shape: HelixShape::Helix {
                law: Some(HelixLaw::HeightTurns {
                    height: Some(Dimension::Literal(height)),
                    turns: Some(super::bound(context.owned(source, "Turns"), turns)),
                }),
                taper: None,
            },
            hand: Some(Dimension::Literal(hand)),
        },
        Some((OnshapeLossCode::HelixFaceFrameAssumed, assumed)),
    ))
}

pub(super) fn sweep(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<Option<(FeatureOperation, Option<Assumption>)>> {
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
    if source.flag("pathOppositeDirection")?
        || source.flag("hasTwist")?
        || source.flag("hasScale")?
        || source.flag("keepProfileOrientation")?
        || !matches!(source.tag("profileControl"), None | Some("NONE"))
    {
        return Ok(None);
    }
    let (helix, assumed) = decode(helix, context)?;
    let profile = features::profile(source.record, "profiles", context.topology)?;
    source.usage.account(&["profiles", "path"]);
    Ok(Some((
        FeatureOperation::HelicalSweep(Box::new(HelicalSweep {
            section: HelicalSection::Profile(picks::profile(&profile, context)?),
            helix,
            output: SolidOutput {
                body: Some(BodyForm::Solid),
                boolean: Some(super::boolean(source)?),
            },
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
        })),
        assumed,
    )))
}
